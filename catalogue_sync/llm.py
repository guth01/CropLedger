"""Optional Gemini assistant for the uncertain middle of the matching problem.

Guardrails:
* The LLM never touches prices or stock - it only names products.
* It may only choose among candidates the rules retrieved (index into a list we send).
* Every answer carries a confidence and a reason that is written to the report.
* Responses are cached on disk, so a re-run is reproducible and free.
* Any failure (no key, network, bad JSON) degrades to rules-only behaviour.
"""
from __future__ import annotations

import hashlib
import json
import logging
import os
import time
from pathlib import Path
from typing import Any

log = logging.getLogger(__name__)

EXPAND_SCHEMA = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "canonical_name": {"type": "string"},
                    "alternate_names": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["id", "canonical_name", "alternate_names"],
            },
        }
    },
    "required": ["items"],
}

ADJUDICATE_SCHEMA = {
    "type": "object",
    "properties": {
        "decisions": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "choice": {"type": "integer", "description": "candidate number, or 0 if none is the same product"},
                    "confidence": {"type": "number"},
                    "reason": {"type": "string"},
                },
                "required": ["id", "choice", "confidence", "reason"],
            },
        }
    },
    "required": ["decisions"],
}

EXPAND_PROMPT = """You help match a vegetable/fruit/grocery supplier's product names to an Indian
organic store's catalogue. For each supplier product below, give:
- canonical_name: the plain English product name without origin, grade or size words
- alternate_names: other names the SAME product is commonly sold under in India
  (English variants, Hindi and regional names in Latin script, e.g. "gobi" for cauliflower).
  Max 6. Do not include different products, varieties of a different colour, or processed forms.

Products (JSON):
{payload}
"""

ADJUDICATE_PROMPT = """You are verifying product matches between a farmer's delivery sheet and a
store catalogue. For each case decide which numbered catalogue candidate is the SAME product.

Rules:
- Same product means the same item in the same form: fresh produce must not match a juice,
  drink, pickle, powder, seed or other processed product that only mentions it.
- Colour/variety matters (yellow capsicum is not red capsicum). Origin or grade words in the
  farmer name (e.g. "Ooty", "Green", "Desi") may be absent from the catalogue name.
- Ignore pack sizes and prices; they are checked separately.
- If no candidate is the same product, answer choice 0.
- If two or more candidates could equally be the product (near-duplicate listings, or a
  generic farmer name like "Banana" against several varieties), give your best choice
  but a confidence of at most 0.6 so a person reviews it.
- confidence: 0.0-1.0, your probability that the decision is correct.
- reason: one short sentence a store manager can read.

Cases (JSON):
{payload}
"""


class GeminiAssistant:
    def __init__(self, cfg: dict, cache_path: Path, enabled: bool = True):
        self.cfg = cfg.get("llm", {})
        self.cache_path = cache_path
        self.model = os.getenv("GEMINI_MODEL") or self.cfg.get("model", "gemini-2.5-flash")
        self.status = "disabled"
        self.calls = 0
        self.cache_hits = 0
        self._client = None
        self._cache: dict[str, Any] = {}
        if cache_path.exists():
            try:
                self._cache = json.loads(cache_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                log.warning("LLM cache unreadable; starting a new one")

        if not enabled or not self.cfg.get("enabled", True):
            self.status = "disabled (--no-llm or config)"
            return
        key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
        if not key:
            self.status = "disabled (no GEMINI_API_KEY in .env) - running rules-only"
            return
        try:
            from google import genai
            from google.genai import types

            self._types = types
            self._client = genai.Client(
                api_key=key,
                http_options=types.HttpOptions(timeout=int(self.cfg.get("timeout_seconds", 60)) * 1000),
            )
            self.status = f"enabled ({self.model})"
        except ImportError:
            self.status = "disabled (google-genai not installed)"

    @property
    def available(self) -> bool:
        return self._client is not None

    # ------------------------------------------------------------------ core
    def _generate(self, prompt: str, schema: dict) -> dict | None:
        key = hashlib.sha256(f"{self.model}\n{prompt}".encode("utf-8")).hexdigest()
        if key in self._cache:
            self.cache_hits += 1
            return self._cache[key]
        if not self.available:
            return None

        types = self._types
        config = types.GenerateContentConfig(
            temperature=self.cfg.get("temperature", 0),
            response_mime_type="application/json",
            response_json_schema=schema,
        )
        retries = int(self.cfg.get("max_retries", 3))
        for attempt in range(1, retries + 1):
            try:
                self.calls += 1
                resp = self._client.models.generate_content(model=self.model, contents=prompt, config=config)
                data = json.loads(resp.text)
                self._cache[key] = data
                self._save_cache()
                return data
            except json.JSONDecodeError as exc:
                log.warning("Gemini returned invalid JSON (attempt %d/%d): %s", attempt, retries, exc)
            except Exception as exc:  # network / quota / auth errors from the SDK
                log.warning("Gemini call failed (attempt %d/%d): %s", attempt, retries, exc)
                msg = str(exc).lower()
                if "api key" in msg or "permission" in msg or "not found" in msg:
                    break  # not transient
            if attempt < retries:
                time.sleep(min(2 ** attempt, 10))
        self.status += " - last call failed, fell back to rules"
        return None

    def _save_cache(self) -> None:
        try:
            self.cache_path.parent.mkdir(parents=True, exist_ok=True)
            self.cache_path.write_text(json.dumps(self._cache, ensure_ascii=False, indent=1), encoding="utf-8")
        except OSError as exc:
            log.warning("Could not write LLM cache: %s", exc)

    # ------------------------------------------------------------- features
    def expand_names(self, items: list[dict]) -> dict[int, list[str]]:
        """items: [{id, name, category}] -> {id: [alternate names incl. canonical]}"""
        if not items:
            return {}
        payload = json.dumps(items, ensure_ascii=False, indent=1)
        data = self._generate(EXPAND_PROMPT.format(payload=payload), EXPAND_SCHEMA)
        out: dict[int, list[str]] = {}
        valid_ids = {i["id"] for i in items}
        for row in (data or {}).get("items", []):
            if not isinstance(row, dict) or row.get("id") not in valid_ids:
                continue
            names = [row.get("canonical_name", "")] + list(row.get("alternate_names") or [])
            out[row["id"]] = [str(n).strip() for n in names if str(n).strip()][:8]
        return out

    def adjudicate(self, cases: list[dict]) -> dict[int, dict]:
        """cases: [{id, farmer:{...}, candidates:[{n, name, category, sizes}]}]
        -> {id: {choice: int (0 = none), confidence: float, reason: str}}"""
        if not cases:
            return {}
        payload = json.dumps(cases, ensure_ascii=False, indent=1)
        data = self._generate(ADJUDICATE_PROMPT.format(payload=payload), ADJUDICATE_SCHEMA)
        out: dict[int, dict] = {}
        n_cands = {c["id"]: len(c["candidates"]) for c in cases}
        for row in (data or {}).get("decisions", []):
            try:
                cid, choice = int(row["id"]), int(row["choice"])
                conf = float(row["confidence"])
            except (KeyError, TypeError, ValueError):
                continue
            if cid not in n_cands or not (0 <= choice <= n_cands[cid]):
                log.warning("Discarding LLM answer outside the candidate list: %s", row)
                continue
            out[cid] = {"choice": choice, "confidence": max(0.0, min(1.0, conf)),
                        "reason": str(row.get("reason", ""))[:300]}
        return out
