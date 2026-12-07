"""Writes the audit workbook that accompanies every run."""
from __future__ import annotations

from collections import Counter
from typing import TYPE_CHECKING

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

if TYPE_CHECKING:
    from .pipeline import RunResult

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
STATUS_FILL = {
    "UPDATED": PatternFill("solid", fgColor="E2EFDA"),
    "REVIEW": PatternFill("solid", fgColor="FFF2CC"),
    "UNMATCHED": PatternFill("solid", fgColor="FCE4D6"),
    "SKIPPED": PatternFill("solid", fgColor="EDEDED"),
}


def _sheet(wb: Workbook, title: str, headers: list[str], rows: list[list], widths: dict[int, int] | None = None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for r in rows:
        ws.append(r)
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    for i, h in enumerate(headers, start=1):
        longest = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if i - 1 < len(r) and r[i - 1] is not None])
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(i, min(max(10, longest + 2), 60))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    return ws


def _fmt(x):
    return "" if x is None else (f"{x:g}" if isinstance(x, float) else x)


def write_report(res: "RunResult", cfg: dict) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    counts = Counter(d.status for d in res.decisions)
    methods = Counter(d.method for d in res.decisions if d.status == "UPDATED")

    # ---- Summary
    summary = [
        ["Run started", res.started.strftime("%Y-%m-%d %H:%M:%S")],
        *[[k, str(v)] for k, v in res.inputs.items()],
        ["Updated catalogue", res.updated_path.name if res.updated_path else "(dry run - not written)"],
        ["LLM", res.llm_status],
        *[[f"LLM {k}", v] for k, v in res.llm_stats.items()],
        ["", ""],
        ["Farmer rows processed", len(res.decisions)],
        ["Updated", counts.get("UPDATED", 0)],
        ["Needs manual review", counts.get("REVIEW", 0)],
        ["Unmatched / new products", counts.get("UNMATCHED", 0)],
        ["Skipped", counts.get("SKIPPED", 0)],
        *[[f"  matched by {k}", v] for k, v in methods.items()],
        ["Catalogue cells changed", sum(1 for c in res.changes if c.old != c.new)],
        ["Data issues (errors / warnings / info)",
         " / ".join(str(sum(1 for i in res.issues if i.severity == s)) for s in ("ERROR", "WARNING", "INFO"))],
    ]
    ws = _sheet(wb, "Summary", ["Item", "Value"], summary, {1: 38, 2: 70})
    for r in ws.iter_rows(min_row=2):
        r[0].font = Font(bold=True)

    # ---- Match Details: one line per farmer row, full decision trail
    rows = []
    for d in res.decisions:
        it = d.item
        cands = d.candidates
        rows.append([
            it.excel_row, it.name, it.category, _fmt(it.pack_size), it.unit, _fmt(it.delivered),
            _fmt(it.packs), _fmt(it.sale_price), _fmt(it.mrp), d.status, d.method,
            d.product.parent_name if d.product else "",
            (d.variant.child_name or f"{d.variant.quantity:g} {d.variant.unit}") if d.variant else "",
            d.variant.excel_row if d.variant else "", d.variant.item_code if d.variant else "",
            round(d.confidence, 2) if d.product else "",
            " | ".join(f"{c.product.parent_name} ({c.score:.2f})" for c in cands[:3]),
            d.llm_reason, "; ".join(d.reasons),
        ])
    ws = _sheet(wb, "Match Details",
                ["Farmer row", "Farmer product", "Category", "Pack size", "Unit", "Delivered", "Packs (+stock)",
                 "Sale price", "MRP", "Status", "Method", "Matched catalogue product", "Variant",
                 "Catalogue row", "Item code", "Confidence", "Top candidates (score)", "LLM reason", "Notes"],
                rows, {2: 24, 12: 34, 17: 60, 18: 50, 19: 60})
    for r in ws.iter_rows(min_row=2):
        fill = STATUS_FILL.get(r[9].value)
        if fill:
            r[9].fill = fill

    # ---- Update Log
    _sheet(wb, "Update Log",
           ["Catalogue row", "Item code", "Product", "Variant", "Field", "Old value", "New value", "Changed?",
            "Farmer row", "Farmer product"],
           [[c.excel_row, c.item_code, c.product, c.variant, c.field, c.old, c.new,
             "yes" if c.old != c.new else "no (same value)", c.farmer_row, c.farmer_name] for c in res.changes],
           {3: 34})

    # ---- Review Required
    _sheet(wb, "Review Required",
           ["Farmer row", "Farmer product", "Pack", "Sale price", "MRP", "Packs", "Suggested product",
            "Why review is needed", "Candidates (score / sizes)", "LLM reason", "How to resolve"],
           [[d.item.excel_row, d.item.name, f"{_fmt(d.item.pack_size)} {d.item.unit}", _fmt(d.item.sale_price),
             _fmt(d.item.mrp), _fmt(d.item.packs), d.product.parent_name if d.product else "",
             "; ".join(d.reasons),
             "\n".join(f"{c.product.parent_name} ({c.score:.2f}) [{c.product.variant_summary()}]" for c in d.candidates[:4]),
             d.llm_reason,
             "Add a row to overrides.csv (action=match + item_code, or action=unmatched) and re-run"]
            for d in res.decisions if d.status == "REVIEW"],
           {2: 22, 7: 30, 8: 55, 9: 60, 10: 45, 11: 40})

    # ---- Unmatched Products (ready to be onboarded as new products)
    _sheet(wb, "Unmatched Products",
           ["Farmer row", "Product name", "Category", "Delivered", "Unit", "Pack size", "Packs", "Cost price",
            "Sale price", "MRP", "Closest catalogue names (score)", "Reason"],
           [[d.item.excel_row, d.item.name, d.item.category, _fmt(d.item.delivered), d.item.unit,
             _fmt(d.item.pack_size), _fmt(d.item.packs), _fmt(d.item.cost), _fmt(d.item.sale_price),
             _fmt(d.item.mrp), " | ".join(f"{c.product.parent_name} ({c.score:.2f})" for c in d.candidates[:3]),
             "; ".join(d.reasons + ([f"LLM: {d.llm_reason}"] if d.llm_reason else []))]
            for d in res.decisions if d.status == "UNMATCHED"],
           {11: 55, 12: 60})

    # ---- Data Issues
    order = {"ERROR": 0, "WARNING": 1, "INFO": 2}
    issues = sorted(res.issues, key=lambda i: (order.get(i.severity, 3), i.source, i.row or 0))
    _sheet(wb, "Data Issues", ["Severity", "Source", "Row", "Product", "Issue"],
           [[i.severity, i.source, i.row or "", i.product, i.message] for i in issues], {4: 40, 5: 80})

    from .excel_io import safe_save

    safe_save(wb, res.report_path)
