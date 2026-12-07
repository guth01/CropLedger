"""End-to-end orchestration: read -> match -> verify -> apply -> report."""
from __future__ import annotations

import csv
import hashlib
import logging
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

from . import report
from .excel_io import InputError, load_workbook, safe_save, locate_columns, pick_sheet, read_catalogue, read_farmer
from .llm import GeminiAssistant
from .matcher import Matcher, SynonymIndex
from .models import Candidate, CatalogueProduct, Decision, FarmerItem, Issue, Variant
from .normalize import clean_text, tidy_number, tokens

log = logging.getLogger(__name__)
UPDATE_FILL = PatternFill("solid", fgColor="FFF2CC")
APPLIED_TAG = "catalogue-sync:"


@dataclass
class Change:
    excel_row: int
    item_code: str
    product: str
    variant: str
    field: str
    old: object
    new: object
    farmer_row: int
    farmer_name: str


@dataclass
class RunResult:
    decisions: list[Decision]
    changes: list[Change]
    issues: list[Issue]
    llm_status: str
    updated_path: Path | None
    report_path: Path
    started: datetime
    inputs: dict = field(default_factory=dict)
    llm_stats: dict = field(default_factory=dict)


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# ---------------------------------------------------------------------------
# Overrides
# ---------------------------------------------------------------------------
def load_overrides(path: Path, issues: list[Issue]) -> dict[str, dict]:
    """overrides.csv: farmer_product_name, action (match|unmatched|skip), item_code, note"""
    if not path.exists():
        return {}
    out = {}
    with open(path, newline="", encoding="utf-8-sig") as fh:
        for i, row in enumerate(csv.DictReader(fh), start=2):
            name = clean_text(row.get("farmer_product_name"))
            action = clean_text(row.get("action"))
            if not name or name.startswith("#"):
                continue
            if action not in {"match", "unmatched", "skip"}:
                issues.append(Issue("ERROR", "Overrides", i, name, f"Unknown action '{action}' (use match/unmatched/skip)"))
                continue
            out[name] = {"action": action, "item_code": (row.get("item_code") or "").strip(),
                         "note": (row.get("note") or "").strip()}
    return out


# ---------------------------------------------------------------------------
# Matching stage
# ---------------------------------------------------------------------------
def _farmer_brief(it: FarmerItem) -> dict:
    return {"name": it.name, "category": it.category,
            "pack": f"{it.pack_size:g} {it.unit}" if it.pack_size else it.unit}


def _cand_brief(c: Candidate, n: int) -> dict:
    return {"n": n, "name": c.product.parent_name, "category": c.product.category,
            "sizes": c.product.variant_summary()[:120]}


def match_items(items: list[FarmerItem], products: list[CatalogueProduct], cfg: dict,
                llm: GeminiAssistant, overrides: dict[str, dict], issues: list[Issue]) -> list[Decision]:
    stop = set(cfg["stopwords"])
    m = cfg["matching"]
    syn = SynonymIndex(cfg.get("synonyms", []), stop)
    matcher = Matcher(products, cfg, syn)
    by_code: dict[str, list[tuple[CatalogueProduct, Variant]]] = defaultdict(list)
    for p in products:
        for v in p.variants:
            by_code[v.item_code].append((p, v))

    decisions: list[Decision] = []
    pending: list[Decision] = []

    for it in items:
        d = Decision(item=it)
        decisions.append(d)

        ov = overrides.get(clean_text(it.name))
        if ov:
            d.method = "override"
            if ov["note"]:
                d.reasons.append(f"Override: {ov['note']}")
            if ov["action"] == "skip":
                d.status = "SKIPPED"
                d.reasons.append("Skipped by override")
                continue
            if ov["action"] == "unmatched":
                d.status = "UNMATCHED"
                d.reasons.append("Marked as not in catalogue by override")
                continue
            hits = by_code.get(ov["item_code"], [])
            if len(hits) == 1:
                d.product, d.variant = hits[0]
                d.confidence = 1.0
                d.status = "MATCHED"
                continue
            issues.append(Issue("ERROR", "Overrides", None, it.name,
                                f"item_code '{ov['item_code']}' matches {len(hits)} catalogue rows; override ignored"))
            d.method = ""

        d.candidates = matcher.rank(it)
        if matcher.is_confident(d.candidates):
            d.product, d.confidence, d.method, d.status = d.candidates[0].product, d.candidates[0].score, "rule", "MATCHED"
        else:
            pending.append(d)

    # ---- LLM step 1: alternate names widen the candidate search for unresolved rows.
    # They only *retrieve* candidates; an LLM-suggested name may itself be wrong
    # ("banana" -> "raw banana"), so the decision is left to step 2.
    if pending and llm.available:
        alt = llm.expand_names([{"id": i, "name": d.item.name, "category": d.item.category}
                                for i, d in enumerate(pending)])
        for i, d in enumerate(pending):
            names = alt.get(i, [])
            extra = [t for t in (tokens(n, stop) for n in names) if t]
            if extra:
                d.candidates = matcher.rank(d.item, extra_names=extra)
                d.reasons.append("LLM alternate names: " + ", ".join(names))

    # ---- LLM step 2: adjudicate rows that have plausible candidates
    floor = m["llm_candidate_floor"]
    verdicts: dict[int, dict] = {}
    cases, case_cands = [], {}
    if llm.available:
        for i, d in enumerate(pending):
            cands = [c for c in d.candidates if c.score >= floor]
            if cands:
                case_cands[i] = cands
                cases.append({"id": i, "farmer": _farmer_brief(d.item),
                              "candidates": [_cand_brief(c, n + 1) for n, c in enumerate(cands)]})
        verdicts = llm.adjudicate(cases)
        if cases and not verdicts:
            issues.append(Issue("WARNING", "LLM", None, "", "No usable LLM answer; uncertain rows decided by rules only"))

    for i, d in enumerate(pending):
        best = d.candidates[0].score if d.candidates else 0.0
        v = verdicts.get(i)
        if v is not None:
            d.llm_reason = v["reason"]
            accept = v["confidence"] >= m["llm_accept_confidence"]
            if v["choice"] > 0:
                chosen = case_cands[i][v["choice"] - 1]
                d.product, d.confidence = chosen.product, round(v["confidence"], 2)
                d.method = "llm"
                if accept:
                    d.status = "MATCHED"
                else:
                    d.status = "REVIEW"
                    d.reasons.append(f"LLM suggests '{chosen.product.parent_name}' with low confidence ({v['confidence']:.2f})")
            elif accept:
                d.status, d.method = "UNMATCHED", "llm"
                d.reasons.append("LLM: none of the candidates is the same product")
            else:
                d.status, d.method = ("REVIEW" if best >= m["review_score"] else "UNMATCHED"), "llm"
                d.reasons.append("LLM unsure whether any candidate matches")
        else:
            d.method = d.method or "rule"
            if best >= m["review_score"]:
                d.status = "REVIEW"
                top = d.candidates[0]
                second = d.candidates[1].score if len(d.candidates) > 1 else 0
                d.reasons.append(f"Best candidate '{top.product.parent_name}' scored {top.score:.2f} "
                                 f"(auto-match needs {m['auto_match_score']:.2f} with margin {m['min_margin']:.2f}; runner-up {second:.2f})")
                d.product, d.confidence = top.product, top.score
            else:
                d.status = "UNMATCHED"
                d.reasons.append("No catalogue product is similar enough" if not d.candidates
                                 else f"Best candidate scored only {best:.2f}")
    return decisions


# ---------------------------------------------------------------------------
# Verification stage: pack size, blocking data issues, duplicates
# ---------------------------------------------------------------------------
def verify(decisions: list[Decision], cfg: dict, products: list[CatalogueProduct]) -> None:
    matcher = Matcher(products, cfg, SynonymIndex([], set()))
    for d in decisions:
        if d.status != "MATCHED":
            continue
        if d.variant is None:
            var, note, approx = matcher.resolve_variant(d.item, d.product)
            if var is None:
                d.status = "REVIEW"
                d.reasons.append(note)
                continue
            d.variant, d.variant_note = var, note
            if approx:
                d.reasons.append(note)
        if d.item.blocking:
            d.status = "REVIEW"
            d.reasons.extend(d.item.blocking)
            continue
        d.status = "UPDATED"

    # Two farmer rows hitting the same catalogue row: sum stock only if prices agree
    by_row: dict[int, list[Decision]] = defaultdict(list)
    for d in decisions:
        if d.status == "UPDATED":
            by_row[d.variant.excel_row].append(d)
    for row, ds in by_row.items():
        if len(ds) > 1:
            prices = {(x.item.sale_price, x.item.mrp) for x in ds}
            if len(prices) > 1:
                for x in ds:
                    x.status = "REVIEW"
                    x.reasons.append(f"Several farmer rows map to catalogue row {row} with different prices")
            else:
                for x in ds:
                    x.reasons.append(f"Combined with other farmer rows for catalogue row {row}")


# ---------------------------------------------------------------------------
# Apply stage
# ---------------------------------------------------------------------------
def apply_updates(ws, cols: dict[str, int], decisions: list[Decision], cfg: dict,
                  issues: list[Issue]) -> list[Change]:
    changes: list[Change] = []
    hl = cfg["output"].get("highlight_updates", True)
    comments = cfg["output"].get("add_cell_comments", True)

    def set_cell(d: Decision, fld: str, new):
        cell = ws.cell(d.variant.excel_row, cols[fld])
        old = cell.value
        new = tidy_number(new)
        changes.append(Change(d.variant.excel_row, d.variant.item_code, d.product.parent_name,
                              d.variant.child_name or f"{d.variant.quantity:g} {d.variant.unit}",
                              fld, old, new, d.item.excel_row, d.item.name))
        if old == new:
            return
        cell.value = new
        if hl:
            cell.fill = UPDATE_FILL
        if comments:
            cell.comment = Comment(f"Was: {old}\nSource: farmer row {d.item.excel_row} '{d.item.name}'",
                                   "catalogue-sync")

    for d in decisions:
        if d.status != "UPDATED":
            continue
        it = d.item
        if it.sale_price is not None:
            set_cell(d, "price", it.sale_price)
        if it.mrp is not None:
            set_cell(d, "mrp", it.mrp)
        if it.packs is not None:
            cell_val = ws.cell(d.variant.excel_row, cols["stock"]).value
            old_stock = cell_val if isinstance(cell_val, (int, float)) else None
            if old_stock is None:
                issues.append(Issue("WARNING", "Catalogue", d.variant.excel_row, d.product.parent_name,
                                    f"Existing stock '{cell_val}' is blank/non-numeric; treated as 0"))
                old_stock = 0
            set_cell(d, "stock", old_stock + it.packs)
    return changes


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
def run(cfg: dict, products_path: Path, farmer_path: Path, out_dir: Path, *, use_llm: bool = True,
        dry_run: bool = False, force: bool = False, base_dir: Path = Path(".")) -> RunResult:
    started = datetime.now()
    issues: list[Issue] = []
    out_dir.mkdir(parents=True, exist_ok=True)

    farmer_tag = f"{APPLIED_TAG}{sha256(farmer_path)[:16]}" if farmer_path.exists() else ""
    farmer_ws = pick_sheet(load_workbook(farmer_path, data_only=True), cfg.get("farmer_sheet"))
    items = read_farmer(farmer_ws, cfg, issues)
    cat_ws = pick_sheet(load_workbook(products_path, data_only=True), cfg.get("products_sheet"))
    products, _ = read_catalogue(cat_ws, cfg, issues)
    if not items:
        raise InputError("The farmer extract contains no product rows")

    llm = GeminiAssistant(cfg, base_dir / cfg["paths"]["llm_cache"], enabled=use_llm)
    log.info("LLM: %s", llm.status)
    overrides = load_overrides(base_dir / cfg["paths"]["overrides"], issues)

    decisions = match_items(items, products, cfg, llm, overrides, issues)
    verify(decisions, cfg, products)

    # Write into a fresh copy of the original workbook (formulas/formatting preserved)
    out_wb = load_workbook(products_path, data_only=False)
    applied = (out_wb.properties.keywords or "").split()
    if farmer_tag in applied and not dry_run and not force:
        raise InputError(f"{products_path.name} already contains the stock from {farmer_path.name} "
                         f"(fingerprint {farmer_tag}). Re-applying would add stock twice. "
                         f"Run against the original catalogue, or use --force / --dry-run.")
    out_ws = pick_sheet(out_wb, cfg.get("products_sheet"))
    _, cols = locate_columns(out_ws, cfg["product_columns"], cfg["required_product_columns"], "Product")
    changes = apply_updates(out_ws, cols, decisions, cfg, issues)

    updated_path = None
    if not dry_run:
        updated_path = out_dir / cfg["output"]["updated_products_name"].format(stem=products_path.stem)
        out_wb.properties.keywords = " ".join(applied + [farmer_tag])  # fingerprint of applied extracts
        safe_save(out_wb, updated_path)

    result = RunResult(
        decisions=decisions, changes=changes, issues=issues, llm_status=llm.status,
        updated_path=updated_path, report_path=out_dir / cfg["output"]["report_name"], started=started,
        inputs={"Products file": products_path.name, "Farmer file": farmer_path.name,
                "Stock mode": cfg.get("stock_mode", "packs"), "Dry run": dry_run},
        llm_stats={"API calls": llm.calls, "Cache hits": llm.cache_hits},
    )
    report.write_report(result, cfg)
    return result
