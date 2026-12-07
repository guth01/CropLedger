"""Plain data classes shared across the pipeline."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from .normalize import Measure, NameParts


@dataclass
class Issue:
    severity: str          # ERROR / WARNING / INFO
    source: str            # Farmer / Catalogue / LLM / System
    row: int | None
    product: str
    message: str


@dataclass
class Variant:
    excel_row: int
    item_code: str
    product_id: str
    child_name: str
    quantity: float | None
    unit: str
    measure: Measure | None
    approx_grams: float | None   # weight stated in the variant name, for per-piece items
    price: float | None
    mrp: float | None
    stock: float | None


@dataclass
class CatalogueProduct:
    key: int
    parent_name: str
    category: str
    parts: NameParts
    variants: list[Variant] = field(default_factory=list)

    def variant_summary(self) -> str:
        return ", ".join(
            f"{v.quantity:g} {v.unit}" if v.quantity is not None else (v.child_name or "?")
            for v in self.variants
        )


@dataclass
class FarmerItem:
    excel_row: int
    name: str
    category: str
    ordered: float | None
    delivered: float | None
    unit: str
    cost: float | None
    pack_size: float | None
    pack_count_sheet: float | None
    sale_price: float | None
    mrp: float | None
    parts: NameParts | None = None
    pack_measure: Measure | None = None
    packs: float | None = None           # stock increment in sellable packs
    blocking: list[str] = field(default_factory=list)  # reasons the row cannot auto-apply
    raw: dict[str, Any] = field(default_factory=dict)


@dataclass
class Candidate:
    product: CatalogueProduct
    score: float
    evidence: str


@dataclass
class Decision:
    item: FarmerItem
    status: str = "UNMATCHED"            # UPDATED / REVIEW / UNMATCHED / SKIPPED
    method: str = ""                     # rule / rule+llm-synonyms / llm / override
    product: CatalogueProduct | None = None
    variant: Variant | None = None
    confidence: float = 0.0
    candidates: list[Candidate] = field(default_factory=list)
    reasons: list[str] = field(default_factory=list)
    llm_reason: str = ""
    variant_note: str = ""
