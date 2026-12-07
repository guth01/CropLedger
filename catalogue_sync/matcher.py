"""Deterministic product matching: candidate scoring and variant (pack size) resolution."""
from __future__ import annotations

from functools import lru_cache

from rapidfuzz import fuzz

from .models import Candidate, CatalogueProduct, FarmerItem, Variant
from .normalize import clean_text, tokens


class SynonymIndex:
    """Interchangeable names from config + (optionally) the LLM."""

    def __init__(self, groups: list[list[str]], stopwords: set[str]):
        self.stop = stopwords
        self.groups: list[list[list[str]]] = []
        for g in groups:
            self.add_group(g)

    def add_group(self, names: list[str]) -> None:
        toks = []
        for n in names:
            t = tokens(n, self.stop) or clean_text(n).split()
            if t and t not in toks:
                toks.append(t)
        if len(toks) > 1:
            self.groups.append(toks)

    def expand(self, base: list[str]) -> list[list[str]]:
        """Return the name plus every synonym substitution of a contiguous phrase in it."""
        out = [base]
        for group in self.groups:
            for phrase in group:
                n = len(phrase)
                for i in range(len(base) - n + 1):
                    if base[i:i + n] == phrase:
                        for alt in group:
                            if alt != phrase:
                                cand = base[:i] + alt + base[i + n:]
                                if cand not in out:
                                    out.append(cand)
        return out


@lru_cache(maxsize=200_000)
def _tok_sim(a: str, b: str) -> float:
    if a == b:
        return 1.0
    # Typos are tolerated only on longer words that start with the same letter, so short
    # words cannot drift into unrelated products ("patta" vs "atta", "red" vs "rd").
    if min(len(a), len(b)) < 5 or a[0] != b[0]:
        return 0.0
    return fuzz.ratio(a, b) / 100.0


class Matcher:
    def __init__(self, products: list[CatalogueProduct], cfg: dict, synonyms: SynonymIndex):
        self.products = products
        self.cfg = cfg
        self.m = cfg["matching"]
        self.syn = synonyms
        self.cat_map = {clean_text(k): {clean_text(c) for c in v} for k, v in cfg.get("category_map", {}).items()}
        self.neutral = {clean_text(c) for c in cfg.get("neutral_categories", [])}
        self.weak = {clean_text(k): float(v) for k, v in (cfg.get("weak_words") or {}).items()}

    # ---------------------------------------------------------------- scoring
    def _coverage(self, src: list[str], dst: list[str]) -> float:
        thr = self.m["token_similarity"]
        if not src:
            return 0.0
        total = weight_sum = 0.0
        for s in src:
            w = self.weak.get(s, 1.0)
            best = max((_tok_sim(s, d) for d in dst), default=0.0)
            total += w * (best if best >= thr else 0.0)
            weight_sum += w
        return total / weight_sum

    def _pair_score(self, farmer: list[str], alias: list[str]) -> float:
        precision = self._coverage(alias, farmer)   # catalogue words explained by farmer name
        recall = self._coverage(farmer, alias)      # farmer words found in catalogue name
        if precision == 0 or recall == 0:
            return 0.0
        b2 = self.m["precision_weight_beta"] ** 2
        fbeta = (1 + b2) * precision * recall / (b2 * precision + recall)
        seq = fuzz.token_sort_ratio(" ".join(farmer), " ".join(alias)) / 100.0
        return 0.8 * fbeta + 0.2 * seq

    def _category_adjust(self, farmer_cat: str, product_cat: str) -> tuple[float, str]:
        fc, pc = clean_text(farmer_cat), clean_text(product_cat)
        if fc not in self.cat_map or not pc:
            return 0.0, ""
        if pc in self.cat_map[fc]:
            return self.m["category_bonus"], "category agrees"
        if pc in self.neutral:
            return 0.0, ""
        return -self.m["category_penalty"], f"category mismatch ({farmer_cat} vs {product_cat})"

    def score(self, item: FarmerItem, product: CatalogueProduct,
              extra_names: list[list[str]] | None = None) -> tuple[float, str]:
        farmer_names: list[list[str]] = []
        for base in item.parts.aliases + (extra_names or []):
            for e in self.syn.expand(base):
                if e not in farmer_names:
                    farmer_names.append(e)
        prod_names: list[list[str]] = []
        for a in product.parts.aliases:
            for e in self.syn.expand(a):
                if e not in prod_names:
                    prod_names.append(e)

        best, how = 0.0, ""
        for f in farmer_names:
            for a in prod_names:
                s = self._pair_score(f, a)
                if s > best:
                    best, how = s, f"'{' '.join(f)}' ~ '{' '.join(a)}'"
        # Words only in brackets/qualifiers ("Kanji Drink (Beetroot)") are weak evidence:
        # enough to surface a candidate, never enough to auto-match it.
        if product.parts.aux:
            for f in farmer_names:
                s = 0.45 * self._coverage(f, product.parts.aux)
                if s > best:
                    best, how = s, f"only in qualifier text: '{' '.join(product.parts.aux)}'"
        if best == 0:
            return 0.0, ""
        adj, note = self._category_adjust(item.category, product.category)
        final = max(0.0, min(1.0, best + adj))
        return round(final, 4), how + (f"; {note}" if note else "")

    def rank(self, item: FarmerItem, extra_names: list[list[str]] | None = None) -> list[Candidate]:
        scored = []
        for p in self.products:
            s, how = self.score(item, p, extra_names)
            if s > 0:
                scored.append(Candidate(p, s, how))
        scored.sort(key=lambda c: (-c.score, c.product.key))
        return scored[: self.m["top_k_candidates"]]

    def is_confident(self, cands: list[Candidate]) -> bool:
        if not cands or cands[0].score < self.m["auto_match_score"]:
            return False
        runner_up = cands[1].score if len(cands) > 1 else 0.0
        return cands[0].score - runner_up >= self.m["min_margin"]

    # ------------------------------------------------------- variant resolution
    def resolve_variant(self, item: FarmerItem, product: CatalogueProduct) -> tuple[Variant | None, str, bool]:
        """Pick the catalogue row whose pack size equals the farmer pack size.

        Returns (variant, note, approximate?). variant is None when no unique row fits.
        """
        if item.pack_measure is None:
            return None, "Farmer pack size/unit could not be interpreted", False
        pm = item.pack_measure
        exact = [v for v in product.variants if v.measure and v.measure.close_to(pm)]
        if len(exact) == 1:
            return exact[0], "", False
        if len(exact) > 1:
            return None, f"{len(exact)} catalogue rows have the same pack size ({item.pack_size:g} {item.unit})", False

        if self.cfg.get("allow_approx_weight_variants") and pm.dimension == "mass":
            tol = self.cfg.get("approx_weight_tolerance", 0.1)
            approx = [v for v in product.variants
                      if v.approx_grams and abs(v.approx_grams - pm.base) <= tol * pm.base]
            if len(approx) == 1:
                v = approx[0]
                return v, (f"Sold per {v.unit} of '{v.child_name}' (~{v.approx_grams:g} g) "
                           f"vs farmer {item.pack_size:g} {item.unit} packs"), True

        dims = {v.measure.dimension for v in product.variants if v.measure}
        if dims and pm.dimension not in dims:
            return None, (f"Unit conflict: farmer sells in {item.unit}, catalogue in "
                          f"{', '.join(sorted({v.unit for v in product.variants}))}"), False
        return None, (f"Pack size {item.pack_size:g} {item.unit} not in catalogue "
                      f"(available: {product.variant_summary()})"), False
