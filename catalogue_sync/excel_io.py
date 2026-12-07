"""Reading the two workbooks into typed records, with validation."""
from __future__ import annotations

import logging
import os
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .models import CatalogueProduct, FarmerItem, Issue, Variant
from .normalize import (
    approx_weight_from_text,
    clean_text,
    header_key,
    split_product_name,
    to_measure,
    to_number,
)

log = logging.getLogger(__name__)


class InputError(Exception):
    """Raised for problems that make a run impossible (missing file, missing columns)."""


def load_workbook(path: Path, data_only: bool) -> Workbook:
    """Open .xlsx content regardless of extension; fall back to xlrd for real legacy .xls."""
    if not path.exists():
        raise InputError(f"File not found: {path}")
    if zipfile.is_zipfile(path):
        with open(path, "rb") as fh:  # file object bypasses openpyxl's extension check
            return openpyxl.load_workbook(fh, data_only=data_only)
    try:  # genuine BIFF .xls
        import pandas as pd

        frames = pd.read_excel(path, sheet_name=None, header=None, engine="xlrd")
    except ImportError as exc:
        raise InputError(f"{path.name} is a legacy .xls file; install 'xlrd' to read it") from exc
    log.warning("%s is a legacy .xls file: values are converted, original formatting is not kept", path.name)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, df in frames.items():
        ws = wb.create_sheet(str(name))
        for row in df.itertuples(index=False):
            ws.append([None if (isinstance(v, float) and v != v) else v for v in row])
    return wb


def safe_save(wb: Workbook, path: Path) -> None:
    """Save via a temporary file so a locked target (open in Excel) is never left half-written."""
    tmp = path.with_name(f".{path.stem}.tmp{path.suffix}")
    wb.save(tmp)
    try:
        os.replace(tmp, path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise InputError(f"Cannot write '{path.name}': it is open in another program (probably Excel). "
                         f"Close it and run again.") from None


def pick_sheet(wb: Workbook, name: str | None) -> Worksheet:
    if name is None:
        return wb.worksheets[0]
    if name not in wb.sheetnames:
        raise InputError(f"Sheet '{name}' not found; available: {wb.sheetnames}")
    return wb[name]


def locate_columns(ws: Worksheet, aliases: dict[str, list[str]], required: list[str],
                   label: str, scan_rows: int = 10) -> tuple[int, dict[str, int]]:
    """Find the header row and map logical field -> 1-based column index."""
    best: tuple[int, dict[str, int]] = (0, {})
    for r in range(1, min(scan_rows, ws.max_row) + 1):
        headers = {header_key(c.value): c.column for c in ws[r] if c.value is not None}
        found: dict[str, int] = {}
        for fld, names in aliases.items():
            for n in names:
                col = headers.get(header_key(n))
                if col is not None and col not in found.values():
                    found[fld] = col
                    break
        if len(found) > len(best[1]):
            best = (r, found)
    row, cols = best
    missing = [f for f in required if f not in cols]
    if missing:
        raise InputError(
            f"{label}: required column(s) {missing} not found. Add the header text to the "
            f"'{label.lower()}_columns' aliases in config.yaml."
        )
    return row, cols


def _cell(ws: Worksheet, r: int, cols: dict[str, int], fld: str) -> Any:
    c = cols.get(fld)
    return ws.cell(r, c).value if c else None


def _row_empty(ws: Worksheet, r: int, cols: dict[str, int]) -> bool:
    return all(ws.cell(r, c).value in (None, "") for c in cols.values())


# ---------------------------------------------------------------------------
# Catalogue
# ---------------------------------------------------------------------------
def read_catalogue(ws: Worksheet, cfg: dict, issues: list[Issue]) -> tuple[list[CatalogueProduct], dict[str, int]]:
    header_row, cols = locate_columns(ws, cfg["product_columns"], cfg["required_product_columns"], "Product")
    stop = set(cfg["stopwords"])
    units = cfg["units"]
    products: dict[str, CatalogueProduct] = {}
    ids, codes = Counter(), Counter()

    for r in range(header_row + 1, ws.max_row + 1):
        if _row_empty(ws, r, cols):
            continue
        parent = str(_cell(ws, r, cols, "parent_name") or "").strip()
        if not parent:
            issues.append(Issue("WARNING", "Catalogue", r, "", "Row has no product name; it cannot be matched"))
            continue
        nums = {}
        for fld in ("price", "mrp", "stock", "quantity"):
            val, prob = to_number(_cell(ws, r, cols, fld))
            if prob:
                issues.append(Issue("WARNING", "Catalogue", r, parent, f"{fld}: {prob}"))
            nums[fld] = val
        unit = str(_cell(ws, r, cols, "unit") or "").strip()
        child = str(_cell(ws, r, cols, "child_name") or "").strip()
        measure = to_measure(nums["quantity"], unit, units)
        if unit and measure is None and nums["quantity"] is not None:
            issues.append(Issue("INFO", "Catalogue", r, parent, f"Unrecognised unit '{unit}'"))
        approx = None
        if measure and measure.dimension == "count":
            approx = approx_weight_from_text(child)
        v = Variant(
            excel_row=r,
            item_code=str(_cell(ws, r, cols, "item_code") or ""),
            product_id=str(_cell(ws, r, cols, "product_id") or ""),
            child_name=child,
            quantity=nums["quantity"],
            unit=unit,
            measure=measure,
            approx_grams=approx,
            price=nums["price"],
            mrp=nums["mrp"],
            stock=nums["stock"],
        )
        if v.price is not None and v.mrp is not None and v.price > v.mrp:
            issues.append(Issue("INFO", "Catalogue", r, parent, f"Existing price {v.price:g} is above MRP {v.mrp:g}"))
        if v.product_id:
            ids[v.product_id] += 1
        if v.item_code:
            codes[v.item_code] += 1

        key = clean_text(parent)
        if key not in products:
            products[key] = CatalogueProduct(
                key=len(products),
                parent_name=parent,
                category=str(_cell(ws, r, cols, "category") or "").strip(),
                parts=split_product_name(parent, stop),
            )
        products[key].variants.append(v)

    for pid, n in ids.items():
        if n > 1:
            issues.append(Issue("INFO", "Catalogue", None, pid, f"product_id '{pid}' is used by {n} rows (rows are identified by position instead)"))
    for code, n in codes.items():
        if n > 1:
            issues.append(Issue("INFO", "Catalogue", None, code, f"item_code '{code}' is used by {n} rows"))
    log.info("Catalogue: %d rows, %d distinct products", sum(len(p.variants) for p in products.values()), len(products))
    return list(products.values()), cols


# ---------------------------------------------------------------------------
# Farmer extract
# ---------------------------------------------------------------------------
def read_farmer(ws: Worksheet, cfg: dict, issues: list[Issue]) -> list[FarmerItem]:
    header_row, cols = locate_columns(ws, cfg["farmer_columns"], cfg["required_farmer_columns"], "Farmer")
    stop = set(cfg["stopwords"])
    units = cfg["units"]
    items: list[FarmerItem] = []

    for r in range(header_row + 1, ws.max_row + 1):
        if _row_empty(ws, r, cols):
            continue
        name = str(_cell(ws, r, cols, "name") or "").strip()
        if not name:
            issues.append(Issue("ERROR", "Farmer", r, "", "Product name is missing; row skipped"))
            continue

        def num(fld: str) -> float | None:
            val, prob = to_number(_cell(ws, r, cols, fld))
            if prob:
                issues.append(Issue("WARNING", "Farmer", r, name, f"{fld}: {prob} (ignored)"))
            if val is not None and val < 0:
                issues.append(Issue("ERROR", "Farmer", r, name, f"{fld} is negative ({val:g}); ignored"))
                return None
            return val

        it = FarmerItem(
            excel_row=r,
            name=name,
            category=str(_cell(ws, r, cols, "category") or "").strip(),
            ordered=num("ordered"),
            delivered=num("delivered"),
            unit=str(_cell(ws, r, cols, "unit") or "").strip(),
            cost=num("cost"),
            pack_size=num("pack_size"),
            pack_count_sheet=num("pack_count"),
            sale_price=num("sale_price"),
            mrp=num("mrp"),
            raw={f: _cell(ws, r, cols, f) for f in cols},
        )
        it.parts = split_product_name(name, stop)
        validate_farmer_item(it, cfg, units, issues)
        items.append(it)

    log.info("Farmer extract: %d product rows", len(items))
    return items


def validate_farmer_item(it: FarmerItem, cfg: dict, units: dict, issues: list[Issue]) -> None:
    def add(sev: str, msg: str) -> None:
        issues.append(Issue(sev, "Farmer", it.excel_row, it.name, msg))

    if not it.unit:
        add("WARNING", "Unit is missing")
    elif to_measure(1, it.unit, units) is None:
        add("WARNING", f"Unrecognised unit '{it.unit}' (add it to 'units' in config.yaml)")

    # Pack size: fall back to Delivered / Count of Pack if missing
    if (it.pack_size is None or it.pack_size == 0) and it.delivered and it.pack_count_sheet:
        it.pack_size = it.delivered / it.pack_count_sheet
        add("WARNING", f"Pack size missing; derived {it.pack_size:g} from Delivered / Count of Pack")
    if it.pack_size is None or it.pack_size == 0:
        add("ERROR", "Pack size is missing or zero; the catalogue variant cannot be identified")
        it.blocking.append("Pack size missing")
    else:
        it.pack_measure = to_measure(it.pack_size, it.unit, units)

    # Size written inside the name (e.g. "Cauliflower, 1 pc") should agree with the pack
    if it.parts and it.parts.size_hint and it.pack_measure:
        hint = to_measure(it.parts.size_hint[0], it.parts.size_hint[1], units)
        if hint and not hint.close_to(it.pack_measure):
            add("WARNING", f"Size in name ({it.parts.size_hint[0]:g} {it.parts.size_hint[1]}) differs from pack size ({it.pack_size:g} {it.unit})")

    # Quantities
    if it.delivered is None:
        add("WARNING", "Delivered quantity missing; stock will not change (prices still updated)")
    else:
        if it.ordered is not None and it.delivered > it.ordered:
            add("WARNING", f"Delivered ({it.delivered:g}) exceeds ordered ({it.ordered:g})")
        elif it.ordered is not None and it.delivered < it.ordered:
            add("INFO", f"Short delivery: {it.delivered:g} of {it.ordered:g} {it.unit} delivered")
        if it.pack_size:
            packs = it.delivered / it.pack_size
            if cfg.get("stock_mode", "packs") == "delivered_qty":
                it.packs = it.delivered
            elif abs(packs - round(packs)) > 1e-6:
                add("ERROR", f"Delivered {it.delivered:g} is not a whole number of {it.pack_size:g} packs ({packs:.3f})")
                it.blocking.append("Delivered quantity is not a whole number of packs")
            else:
                it.packs = float(round(packs))
            if it.pack_count_sheet is not None and abs(it.pack_count_sheet - packs) > 1e-6:
                add("WARNING", f"'Count of Pack' ({it.pack_count_sheet:g}) disagrees with Delivered / Pack Size ({packs:g}); computed value used")

    # Prices
    if it.sale_price is None:
        add("WARNING", "Sale price missing; existing catalogue price kept")
    if it.mrp is None:
        add("WARNING", "MRP missing; existing catalogue MRP kept")
    if it.sale_price is not None and it.mrp is not None and it.sale_price > it.mrp:
        add("ERROR", f"Sale price {it.sale_price:g} is above MRP {it.mrp:g}")
        if cfg.get("block_sale_price_above_mrp", True):
            it.blocking.append("Sale price above MRP")
    # Cost price is per farmer unit (e.g. per kg); sale price is per pack -> compare per unit
    if it.sale_price is not None and it.cost is not None and it.pack_size:
        sale_per_unit = it.sale_price / it.pack_size
        if sale_per_unit < it.cost:
            add("WARNING", f"Sale price {sale_per_unit:g}/{it.unit} is below cost price {it.cost:g}/{it.unit}")
    if it.sale_price == 0 or it.mrp == 0:
        add("ERROR", "Sale price / MRP of zero")
        it.blocking.append("Zero price")
