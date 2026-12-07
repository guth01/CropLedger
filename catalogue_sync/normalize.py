"""Text, number and unit normalisation helpers (pure functions, no I/O)."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from typing import Any

# Letters incl. Devanagari (vowel signs are not matched by \w, so list the block explicitly)
_WORD_RE = re.compile(r"[a-z0-9ऀ-ॿ]+")
_BRACKET_RE = re.compile(r"\(([^)]*)\)|\[([^\]]*)\]")
# A hyphen/pipe with whitespace on at least one side separates the name from qualifiers
# ("Palak / Spinach - Natural"); in-word hyphens ("semi-ripe") are kept.
_QUALIFIER_SPLIT_RE = re.compile(r"\s+[-|–—]\s*|\s*[-|–—]\s+")
_SIZE_IN_NAME_RE = re.compile(
    r"[,(]?\s*(\d+(?:\.\d+)?)\s*(kgs?|kilogram|gms?|grams?|g|ml|ltr|litre|liter|l|pcs?|pieces?|nos|bundles?|bunch)\b\.?\)?",
    re.IGNORECASE,
)
_RANGE_WEIGHT_RE = re.compile(
    r"(\d+(?:\.\d+)?)\s*(?:-|to|–)\s*(\d+(?:\.\d+)?)\s*(kg|gm|g|gms|grams?)\b|(?:approx\.?\s*)?(\d+(?:\.\d+)?)\s*(kg|gm|g|gms|grams?)\b",
    re.IGNORECASE,
)


def clean_text(value: Any) -> str:
    """Lower-case, Unicode-normalise and collapse whitespace."""
    if value is None:
        return ""
    s = unicodedata.normalize("NFKC", str(value)).lower()
    s = s.replace("&", " and ").replace("’", "'")
    return re.sub(r"\s+", " ", s).strip()


def header_key(value: Any) -> str:
    """Normalise a column header for alias lookup ("Delivered Qnty" -> "delivered qnty")."""
    return re.sub(r"[^a-z0-9]+", " ", clean_text(value)).strip()


def to_number(value: Any) -> tuple[float | None, str | None]:
    """Parse a cell into a float.

    Returns (number, problem). number is None for blanks or unparsable values;
    problem is a short description when the raw value was present but unusable.
    """
    if value is None:
        return None, None
    if isinstance(value, bool):
        return None, f"boolean value {value!r}"
    if isinstance(value, (int, float)):
        if value != value:  # NaN
            return None, None
        return float(value), None
    s = str(value).strip()
    if not s or s.lower() in {"na", "n/a", "nan", "none", "null", "-"}:
        return None, None
    s2 = re.sub(r"(?i)(rs\.?|inr|₹|,|\s)", "", s)
    try:
        return float(s2), None
    except ValueError:
        return None, f"non-numeric value {value!r}"


def tidy_number(x: float) -> int | float:
    """Return an int when the float is whole (keeps Excel cells looking native)."""
    return int(round(x)) if abs(x - round(x)) < 1e-9 else round(x, 4)


def tokens(text: str, stopwords: set[str]) -> list[str]:
    out = []
    for t in _WORD_RE.findall(clean_text(text)):
        if t in stopwords or t.isdigit():
            continue
        if re.fullmatch(r"\d+(\.\d+)?[a-z]*", t):  # sizes like 250gm / 1kg
            continue
        out.append(t)
    return out


@dataclass
class NameParts:
    aliases: list[list[str]]   # alternative token lists for the core product name
    aux: list[str]             # tokens from brackets / qualifiers (weak evidence)
    size_hint: tuple[float, str] | None = None


def split_product_name(name: str, stopwords: set[str]) -> NameParts:
    """Split a catalogue/farmer product name into core aliases and auxiliary words.

    "Raw Banana (For Curry) - Natural" -> aliases [[raw, banana]], aux [curry]
    "Palak / Spinach - Natural"        -> aliases [[palak, spinach], [palak], [spinach]]
    "Cauliflower, 1 pc"                -> aliases [[cauliflower]], size_hint (1, 'pc')
    """
    s = clean_text(name)
    size_hint = None
    m = _SIZE_IN_NAME_RE.search(s)
    if m:
        size_hint = (float(m.group(1)), m.group(2).lower())
        s = (s[: m.start()] + " " + s[m.end():]).strip(" ,")

    aux_text = " ".join(a or b for a, b in _BRACKET_RE.findall(s))
    s = _BRACKET_RE.sub(" ", s)
    parts = _QUALIFIER_SPLIT_RE.split(s)
    core = parts[0]
    aux_text += " " + " ".join(parts[1:])

    alias_strings = [core]
    if "/" in core:
        segs = [p.strip() for p in core.split("/") if p.strip()]
        # "Coriander/Dhaniya Powder" -> "coriander powder", "dhaniya powder": single-word
        # alternatives share the trailing noun of the last segment.
        last = segs[-1].split() if segs else []
        if len(last) > 1 and all(len(s.split()) == 1 for s in segs[:-1]):
            tail = " ".join(last[1:])
            segs = [f"{s} {tail}" for s in segs[:-1]] + [segs[-1]]
        alias_strings += segs
    aliases = []
    for a in alias_strings:
        tk = tokens(a.replace("/", " "), stopwords)
        if tk and tk not in aliases:
            aliases.append(tk)
    if not aliases:  # name made only of stopwords, e.g. "Fresh Organic"
        aliases = [tokens(s, set()) or [s]]
    return NameParts(aliases=aliases, aux=tokens(aux_text, stopwords), size_hint=size_hint)


# ---------------------------------------------------------------------------
# Units
# ---------------------------------------------------------------------------
@dataclass(frozen=True)
class Measure:
    dimension: str   # mass / volume / count / bundle / punnet
    base: float      # amount in base unit (g, ml, piece, ...)

    def close_to(self, other: "Measure", rel_tol: float = 0.01) -> bool:
        if self.dimension != other.dimension:
            return False
        return abs(self.base - other.base) <= rel_tol * max(abs(self.base), abs(other.base), 1e-9)


def parse_unit(unit: Any, units_cfg: dict) -> tuple[str, float] | None:
    """Map a unit string to (dimension, factor). Handles '250gm' style units too."""
    u = clean_text(unit).replace(".", "")
    if not u:
        return None
    if u in units_cfg:
        dim, factor = units_cfg[u]
        return dim, float(factor)
    letters = re.sub(r"[^a-z]", "", u)
    if letters in units_cfg:
        dim, factor = units_cfg[letters]
        return dim, float(factor)
    if letters.endswith("s") and letters[:-1] in units_cfg:
        dim, factor = units_cfg[letters[:-1]]
        return dim, float(factor)
    return None


def to_measure(qty: float | None, unit: Any, units_cfg: dict) -> Measure | None:
    if qty is None:
        return None
    pu = parse_unit(unit, units_cfg)
    if not pu:
        return None
    return Measure(pu[0], qty * pu[1])


def approx_weight_from_text(text: str) -> float | None:
    """Approximate weight in grams stated in a variant name ("950 - 1050 gm" -> 1000)."""
    s = clean_text(text)
    m = _RANGE_WEIGHT_RE.search(s)
    if not m:
        return None
    if m.group(1):
        lo, hi, u = float(m.group(1)), float(m.group(2)), m.group(3)
        val = (lo + hi) / 2
    else:
        val, u = float(m.group(4)), m.group(5)
    return val * (1000 if u.startswith("kg") else 1)
