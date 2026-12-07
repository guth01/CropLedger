"""Tests: normalisation, matching traps, end-to-end preservation, dirty input and LLM guardrails.

Run:  python -m pytest -q
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

import openpyxl
import pytest
import yaml

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from catalogue_sync import pipeline  # noqa: E402
from catalogue_sync.excel_io import InputError, load_workbook  # noqa: E402
from catalogue_sync.llm import GeminiAssistant  # noqa: E402
from catalogue_sync.normalize import (  # noqa: E402
    approx_weight_from_text, split_product_name, to_measure, to_number,
)

PRODUCTS = ROOT / "Product Details XL.xls"
FARMER = ROOT / "Farmer Extract XL.xls"
FARMER_HEADERS = ["Product name", "Product Category", "Ordered Quantity", "Delivered Qnty", "Unit",
                  "Cost Price", "Pack Size", "Count of Pack", "Sale Price", "MRP"]


@pytest.fixture()
def cfg(tmp_path):
    c = yaml.safe_load((ROOT / "config.yaml").read_text(encoding="utf-8"))
    c["paths"]["overrides"] = str(tmp_path / "overrides.csv")
    c["paths"]["llm_cache"] = str(tmp_path / "llm_cache.json")
    return c


def run(cfg, tmp_path, farmer=FARMER, **kw):
    kw.setdefault("use_llm", False)
    return pipeline.run(cfg, PRODUCTS, farmer, tmp_path / "out", base_dir=tmp_path, **kw)


def by_name(res):
    return {d.item.name: d for d in res.decisions}


def make_farmer(tmp_path, rows, headers=FARMER_HEADERS, name="farmer.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    for r in rows:
        ws.append(r)
    p = tmp_path / name
    wb.save(p)
    return p


# --------------------------------------------------------------- normalisation
def test_name_splitting():
    stop = {"natural"}
    p = split_product_name("Raw Banana (For Curry) - Natural", stop)
    assert p.aliases[0] == ["raw", "banana"] and "curry" in p.aux
    p = split_product_name("Palak / Spinach - Natural", stop)
    assert ["palak"] in p.aliases and ["spinach"] in p.aliases
    p = split_product_name("Coriander/Dhaniya Powder - Lightly Roasted", stop)
    assert ["coriander"] not in p.aliases and ["coriander", "powder"] in p.aliases
    p = split_product_name("Rose Apple/Panneer - Natural", stop)
    assert ["rose", "apple"] in p.aliases and ["panneer"] in p.aliases
    p = split_product_name("Cauliflower, 1 pc", stop)
    assert p.aliases[0] == ["cauliflower"] and p.size_hint == (1.0, "pc")


def test_units_and_numbers(cfg):
    u = cfg["units"]
    assert to_measure(0.25, "kg", u).close_to(to_measure(250, "gm", u))
    assert to_measure(250, "250gm", u).base == 250
    assert not to_measure(1, "kg", u).close_to(to_measure(1, "Piece", u))
    assert to_number("₹ 1,250") == (1250.0, None)
    assert to_number("abc")[0] is None and to_number("abc")[1]
    assert to_number(None) == (None, None)
    assert approx_weight_from_text("950 - 1050 gm") == 1000
    assert approx_weight_from_text("आधा किलो") is None


# --------------------------------------------------------- end-to-end (rules)
def test_expected_outcomes_rules_only(cfg, tmp_path):
    d = by_name(run(cfg, tmp_path))
    assert d["Yellow Capsicum"].status == "UPDATED"
    assert d["Yellow Capsicum"].variant.quantity == 250          # not the 500 g variant
    assert d["Palak"].product.parent_name.startswith("Palak / Spinach")  # not Baby/Malbar spinach
    assert d["Beetroot Ooty"].status == "UNMATCHED"               # never the Kanji drink
    assert d["Rose Apple"].status == "REVIEW"                     # product exists, 250 g variant does not
    for n in ("Cauliflower, 1 pc", "Lettuce Green", "Mint Leaves"):
        assert d[n].status == "UNMATCHED"


def test_output_values_and_preservation(cfg, tmp_path):
    res = run(cfg, tmp_path)
    before = load_workbook(PRODUCTS, data_only=False).worksheets[0]
    after = openpyxl.load_workbook(res.updated_path).worksheets[0]
    expected = {  # (row, column) -> value   E=price F=mrp G=stock
        (517, "E"): 55, (517, "F"): 55, (517, "G"): 8,       # Yellow Capsicum 250 g: 2 kg / 0.25 = 8 packs
        (89, "G"): 1035,                                     # Palak 990 + 45
        (527, "E"): 21, (527, "F"): 25, (527, "G"): 5,       # Raw Banana
        (522, "G"): 8,                                       # Papaya 3 + 5
    }
    for (r, c), v in expected.items():
        assert after[f"{c}{r}"].value == v, (r, c)
    changed = {(c.excel_row, c.field) for c in res.changes}
    col_field = {"E": "price", "F": "mrp", "G": "stock"}
    diffs = 0
    for row_b, row_a in zip(before.iter_rows(), after.iter_rows()):
        for cb, ca in zip(row_b, row_a):
            if cb.value != ca.value:
                diffs += 1
                assert (cb.row, col_field.get(cb.column_letter)) in changed, f"unexpected change {cb.coordinate}"
    assert diffs == 7  # 2 Palak/Papaya price/mrp cells already equal the new values
    assert before.max_row == after.max_row and before.max_column == after.max_column


def test_double_application_is_blocked(cfg, tmp_path):
    first = run(cfg, tmp_path)
    assert run(cfg, tmp_path).updated_path is not None        # from the original again: safe
    chained = tmp_path / "chained.xlsx"
    shutil.copy(first.updated_path, chained)
    with pytest.raises(InputError, match="already contains"):  # updated file + same extract
        pipeline.run(cfg, chained, FARMER, tmp_path / "out2", base_dir=tmp_path, use_llm=False)
    forced = pipeline.run(cfg, chained, FARMER, tmp_path / "out2", base_dir=tmp_path, use_llm=False, force=True)
    assert forced.updated_path is not None


def test_locked_output_is_left_intact(cfg, tmp_path, monkeypatch):
    first = run(cfg, tmp_path)
    original = first.updated_path.read_bytes()

    def locked(src, dst):
        raise PermissionError(13, "Permission denied", str(dst))

    monkeypatch.setattr("catalogue_sync.excel_io.os.replace", locked)
    with pytest.raises(InputError, match="open in another program"):
        run(cfg, tmp_path)
    assert first.updated_path.read_bytes() == original
    assert not list(first.updated_path.parent.glob(".*.tmp*"))


def test_dry_run_writes_no_catalogue(cfg, tmp_path):
    res = run(cfg, tmp_path, dry_run=True)
    assert res.updated_path is None and res.report_path.exists()


# ------------------------------------------------------------- messy inputs
def test_dirty_data_and_renamed_columns(cfg, tmp_path):
    headers = ["MRP", "Sale Price", "Pack Size", "Unit", "Delivered Quantity", "Product", "Product Category"]
    rows = [
        [55, 55, 0.25, "Kg", 2, "Yelow Capsicum", "Vegetables"],           # typo + reordered columns
        [30, 29, 1, "bundle", "abc", "Spinach Palak", "Leafy Vegetables"],  # word order, bad quantity
        [25, 30, 1, "pc", 4, "Raw Banana", "Vegetables"],                   # sale price above MRP
        [None, None, 1, "kg", 5, "Papaya", "Fruits"],                       # missing prices
        [55, 55, 0.25, "kg", 1.1, "Yellow Capsicum", "Vegetables"],         # not whole packs
        [None, None, None, None, None, None, None],                         # blank row
        [10, 10, 1, "kg", 1, None, "Fruits"],                               # no name
    ]
    res = run(cfg, tmp_path, farmer=make_farmer(tmp_path, rows, headers))
    d = {x.item.excel_row: x for x in res.decisions}
    assert d[2].status == "UPDATED" and d[2].variant.quantity == 250
    assert d[3].status == "UPDATED" and d[3].item.packs is None          # prices only, stock untouched
    assert d[4].status == "REVIEW" and "Sale price above MRP" in d[4].reasons
    assert d[5].status == "UPDATED"                                     # stock only, prices kept
    after = openpyxl.load_workbook(res.updated_path).worksheets[0]
    assert after["E522"].value == 55 and after["G522"].value == 8
    assert d[6].status == "REVIEW"                                      # 1.1 kg / 0.25 kg = 4.4 packs
    assert len(res.decisions) == 5                                      # blank + nameless rows skipped
    msgs = " ".join(i.message for i in res.issues)
    assert "non-numeric" in msgs and "missing" in msgs.lower()


def test_missing_required_column(cfg, tmp_path):
    p = make_farmer(tmp_path, [["Papaya", 5]], headers=["Product name", "Delivered Qnty"])
    with pytest.raises(InputError, match="required column"):
        run(cfg, tmp_path, farmer=p)


def test_override_resolves_review(cfg, tmp_path):
    (tmp_path / "overrides.csv").write_text(
        "farmer_product_name,action,item_code,note\nMint Leaves,skip,,not stocked\n", encoding="utf-8")
    assert by_name(run(cfg, tmp_path))["Mint Leaves"].status == "SKIPPED"


# --------------------------------------------------------- LLM guardrails (stubbed)
class StubLLM(GeminiAssistant):
    """Behaves like Gemini without network calls."""

    def __init__(self, cfg, path, verdict):
        super().__init__(cfg, path, enabled=False)
        self.verdict = verdict
        self.seen_cases = []

    @property
    def available(self):
        return True

    def expand_names(self, items):
        return {i["id"]: ["phool gobhi"] if "Cauliflower" in i["name"] else [] for i in items}

    def adjudicate(self, cases):
        self.seen_cases = cases
        return {c["id"]: self.verdict(c) for c in cases}


def test_llm_rejection_and_out_of_range_choice(cfg, tmp_path, monkeypatch):
    def verdict(case):
        if case["farmer"]["name"] == "Beetroot Ooty":
            return {"choice": 0, "confidence": 0.95, "reason": "Kanji is a drink, not fresh beetroot"}
        return {"choice": 0, "confidence": 0.5, "reason": "unsure"}

    stub = StubLLM(cfg, tmp_path / "c.json", verdict)
    monkeypatch.setattr(pipeline, "GeminiAssistant", lambda *a, **k: stub)
    d = by_name(run(cfg, tmp_path, use_llm=True))
    assert d["Beetroot Ooty"].status == "UNMATCHED" and "drink" in d["Beetroot Ooty"].llm_reason
    assert any(c["farmer"]["name"] == "Beetroot Ooty" for c in stub.seen_cases)
    assert d["Yellow Capsicum"].method == "rule"           # confident rows never go to the LLM

    # Out-of-range answers from the real parser are discarded
    real = GeminiAssistant(cfg, tmp_path / "c2.json", enabled=False)
    real._generate = lambda prompt, schema: {"decisions": [{"id": 0, "choice": 9, "confidence": 1, "reason": "x"}]}
    assert real.adjudicate([{"id": 0, "farmer": {}, "candidates": [{"n": 1}]}]) == {}


def test_llm_synonyms_alone_never_auto_apply(cfg, tmp_path, monkeypatch):
    """A wrong LLM alternate name ("banana" -> "raw banana") must not decide the match."""
    stub = StubLLM(cfg, tmp_path / "c.json", lambda c: {"choice": 1, "confidence": 0.5, "reason": "several varieties"})
    stub.expand_names = lambda items: {i["id"]: ["raw banana"] for i in items}
    monkeypatch.setattr(pipeline, "GeminiAssistant", lambda *a, **k: stub)
    p = make_farmer(tmp_path, [["Banana", "Fruits", 4, 4, "Piece", 20, 1, None, 25, 25]])
    d = by_name(run(cfg, tmp_path, farmer=p, use_llm=True))
    assert d["Banana"].status == "REVIEW"


def test_llm_low_confidence_goes_to_review(cfg, tmp_path, monkeypatch):
    stub = StubLLM(cfg, tmp_path / "c.json", lambda c: {"choice": 1, "confidence": 0.6, "reason": "maybe"})
    monkeypatch.setattr(pipeline, "GeminiAssistant", lambda *a, **k: stub)
    d = by_name(run(cfg, tmp_path, use_llm=True))
    assert all(x.status != "UPDATED" for x in d.values() if x.method == "llm")
