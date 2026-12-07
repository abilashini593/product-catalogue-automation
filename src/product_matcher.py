"""Intelligent fuzzy product matching with variant, unit, and ambiguity handling."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import Any

import pandas as pd
from rapidfuzz import fuzz

import config
from src.data_cleaner import (
    canonicalize_unit,
    clean_text,
    extract_catalogue_name_variants,
    normalize_category,
    normalize_product_name,
)
from src.validator import validate_unit_and_pack_compatibility

logger = logging.getLogger(__name__)


@dataclass
class CatalogueEntry:
    """Preprocessed catalogue record ready for fast deterministic matching."""

    excel_row: int
    product_id: str
    item_code: str
    parent_name: str
    child_name: str
    quantity: Any
    unit: str
    category: str
    sub_category: str
    price: Any
    mrp_price: Any
    stock: Any
    name_variants: list[str]
    variant_tokens: list[set[str]]
    cat_norm: str
    sub_cat_norm: str


@dataclass
class MatchCandidate:
    """Scored candidate from the product catalogue."""

    entry: CatalogueEntry
    score: float
    raw_name_score: float
    unit_compatible: bool
    pack_matches: bool
    stock_to_add: float | int | None
    compatibility_reason: str
    match_method: str


@dataclass
class MatchResult:
    """Final classification outcome for a single farmer extract row."""

    status: str  # "MATCHED", "MANUAL_REVIEW", "UNMATCHED"
    best_candidate: MatchCandidate | None = None
    candidates: list[MatchCandidate] = field(default_factory=list)
    reason: str = ""


def _categories_compatible(farmer_cat: str, cat_norm: str, sub_cat_norm: str) -> tuple[bool, bool]:
    """Return (is_match, is_conflict) between farmer category and catalogue categories."""
    if not farmer_cat or (not cat_norm and not sub_cat_norm):
        return False, False

    cat_texts = {t for t in (cat_norm, sub_cat_norm) if t}
    if farmer_cat in cat_texts:
        return True, False

    for group in config.CATEGORY_GROUPS.values():
        if farmer_cat in group:
            if cat_texts & group:
                return True, False
            # Only flag a hard conflict if catalogue belongs to another recognized group
            for other_group in config.CATEGORY_GROUPS.values():
                if other_group is not group and (cat_texts & other_group):
                    return False, True
            if cat_texts & {"ready to eat", "drinks", "pickles", "personal care", "festival special", "puja (prayer) samagri", "for eco-system"}:
                return False, True
    return False, False


def _has_non_generic_overlap(f_tokens: set[str], c_tokens: set[str]) -> bool:
    """Ensure candidate matches on at least one meaningful non-generic token."""
    f_specific = f_tokens - config.GENERIC_WORDS
    c_specific = c_tokens - config.GENERIC_WORDS

    if not f_specific or not c_specific:
        # Fallback if the entire product name consists of generic tokens
        return len(f_tokens & c_tokens) > 0

    if f_specific & c_specific:
        return True

    # Allow fuzzy spelling similarity between individual specific tokens (e.g. capiscum vs capsicum)
    for ft in f_specific:
        for ct in c_specific:
            if len(ft) >= 4 and len(ct) >= 4 and fuzz.ratio(ft, ct) >= 75.0:
                return True
    return False


def _product_type_clash(f_tokens: set[str], c_tokens: set[str]) -> bool:
    """Detect incompatible secondary product-form tokens (e.g. 'drink' or 'pickle')."""
    f_types = f_tokens & config.PRODUCT_TYPE_WORDS
    c_types = c_tokens & config.PRODUCT_TYPE_WORDS
    for tok in f_types - c_types:
        if not any(fuzz.ratio(tok, ct) >= 75.0 for ct in c_tokens):
            return True
    for tok in c_types - f_types:
        if not any(fuzz.ratio(tok, ft) >= 75.0 for ft in f_tokens):
            return True
    return False


class ProductMatcher:
    """Deterministic RapidFuzz + rule-based product catalogue matcher."""

    def __init__(
        self,
        catalogue_df: pd.DataFrame,
        auto_threshold: float = config.AUTO_MATCH_THRESHOLD,
        review_threshold: float = config.REVIEW_THRESHOLD,
        ambiguity_margin: float = config.AMBIGUITY_MARGIN,
    ) -> None:
        self.auto_threshold = auto_threshold
        self.review_threshold = review_threshold
        self.ambiguity_margin = ambiguity_margin
        self.entries: list[CatalogueEntry] = []
        self._by_product_id: dict[str, list[CatalogueEntry]] = {}
        self._by_item_code: dict[str, list[CatalogueEntry]] = {}
        self._build_index(catalogue_df)

    def _build_index(self, df: pd.DataFrame) -> None:
        for _, row in df.iterrows():
            pid = clean_text(row.get("product_id"))
            icode = clean_text(row.get("item_code"))
            parent = clean_text(row.get("parent_product_name"))
            child = clean_text(row.get("child_product_name"))
            variants = extract_catalogue_name_variants(parent, child)
            v_tokens = [set(v.split()) for v in variants]
            entry = CatalogueEntry(
                excel_row=int(row["_excel_row"]),
                product_id=pid,
                item_code=icode,
                parent_name=parent,
                child_name=child,
                quantity=row.get("quantity"),
                unit=clean_text(row.get("unit")),
                category=clean_text(row.get("Category")),
                sub_category=clean_text(row.get("Sub-category")),
                price=row.get("price"),
                mrp_price=row.get("mrp_price"),
                stock=row.get("stock"),
                name_variants=variants,
                variant_tokens=v_tokens,
                cat_norm=normalize_category(row.get("Category")),
                sub_cat_norm=normalize_category(row.get("Sub-category")),
            )
            self.entries.append(entry)
            if pid:
                self._by_product_id.setdefault(pid.lower(), []).append(entry)
            if icode:
                self._by_item_code.setdefault(icode.lower(), []).append(entry)

    def _score_entry(
        self,
        f_clean: str,
        f_tokens: set[str],
        f_cat_norm: str,
        f_unit_info: tuple[str, str, float] | None,
        delivered_qty: float,
        pack_size: float | None,
        raw_unit: str,
        entry: CatalogueEntry,
    ) -> MatchCandidate | None:
        if not entry.name_variants or not f_clean:
            return None

        best_raw_score = 0.0
        best_c_tokens: set[str] = set()

        for c_var, c_toks in zip(entry.name_variants, entry.variant_tokens):
            if not c_var:
                continue
            s_sort = fuzz.token_sort_ratio(f_clean, c_var)
            s_set = fuzz.token_set_ratio(f_clean, c_var)
            s_ratio = fuzz.ratio(f_clean, c_var)
            # Blend rewards exact/reordered matches while dampening uncontrolled subset matches
            combined = 0.65 * s_sort + 0.25 * s_set + 0.10 * s_ratio
            if s_sort >= 95.0:
                combined = max(combined, s_sort)
            if combined > best_raw_score:
                best_raw_score = combined
                best_c_tokens = c_toks

        if best_raw_score < 35.0:
            return None

        score = best_raw_score
        if not _has_non_generic_overlap(f_tokens, best_c_tokens):
            score = min(score, config.GENERIC_ONLY_SCORE_CAP)

        if _product_type_clash(f_tokens, best_c_tokens):
            score -= config.PRODUCT_TYPE_CLASH_PENALTY

        cat_match, cat_conflict = _categories_compatible(
            f_cat_norm, entry.cat_norm, entry.sub_cat_norm
        )
        if cat_match:
            score = min(100.0, score + config.CATEGORY_MATCH_BONUS)
        elif cat_conflict:
            score -= config.CATEGORY_CONFLICT_PENALTY

        score = max(0.0, min(100.0, round(score, 2)))

        compat = validate_unit_and_pack_compatibility(
            farmer_unit_info=f_unit_info,
            delivered_qty=delivered_qty,
            farmer_pack_size=pack_size,
            catalogue_qty_raw=entry.quantity,
            catalogue_unit_raw=entry.unit,
            raw_farmer_unit=raw_unit,
        )

        return MatchCandidate(
            entry=entry,
            score=score,
            raw_name_score=round(best_raw_score, 2),
            unit_compatible=compat.compatible,
            pack_matches=compat.pack_matches,
            stock_to_add=compat.stock_to_add,
            compatibility_reason=compat.reason,
            match_method="fuzzy",
        )

    def match(
        self,
        farmer_row: dict[str, Any],
        delivered_qty: float,
        pack_size: float | None,
        unit_info: tuple[str, str, float] | None,
    ) -> MatchResult:
        """Match a validated farmer row against the catalogue."""
        raw_name = clean_text(farmer_row.get("Product name"))
        raw_unit = clean_text(farmer_row.get("Unit"))
        f_cat_norm = normalize_category(farmer_row.get("Product Category"))

        # 1. Prefer exact product_id or item_code if supplied in future extracts
        f_pid = clean_text(farmer_row.get("product_id")).lower()
        if f_pid and f_pid in self._by_product_id:
            matches = self._by_product_id[f_pid]
            if len(matches) == 1:
                entry = matches[0]
                compat = validate_unit_and_pack_compatibility(
                    unit_info, delivered_qty, pack_size, entry.quantity, entry.unit, raw_unit
                )
                cand = MatchCandidate(
                    entry=entry,
                    score=100.0,
                    raw_name_score=100.0,
                    unit_compatible=compat.compatible,
                    pack_matches=compat.pack_matches,
                    stock_to_add=compat.stock_to_add,
                    compatibility_reason=compat.reason,
                    match_method="exact_product_id",
                )
                if not compat.compatible or not compat.pack_matches:
                    return MatchResult(
                        status="MANUAL_REVIEW",
                        best_candidate=cand,
                        candidates=[cand],
                        reason=compat.reason,
                    )
                return MatchResult(status="MATCHED", best_candidate=cand, candidates=[cand])
            # Duplicate catalogue product_id entries
            cands = [
                MatchCandidate(
                    entry=e,
                    score=100.0,
                    raw_name_score=100.0,
                    unit_compatible=False,
                    pack_matches=False,
                    stock_to_add=None,
                    compatibility_reason="Duplicate product_id in catalogue",
                    match_method="exact_product_id",
                )
                for e in matches
            ]
            return MatchResult(
                status="MANUAL_REVIEW",
                best_candidate=cands[0],
                candidates=cands,
                reason=f"Duplicate catalogue candidates found for product_id {f_pid!r}",
            )

        f_icode = clean_text(farmer_row.get("item_code")).lower()
        if f_icode and f_icode in self._by_item_code:
            matches = self._by_item_code[f_icode]
            if len(matches) == 1:
                entry = matches[0]
                compat = validate_unit_and_pack_compatibility(
                    unit_info, delivered_qty, pack_size, entry.quantity, entry.unit, raw_unit
                )
                cand = MatchCandidate(
                    entry=entry,
                    score=100.0,
                    raw_name_score=100.0,
                    unit_compatible=compat.compatible,
                    pack_matches=compat.pack_matches,
                    stock_to_add=compat.stock_to_add,
                    compatibility_reason=compat.reason,
                    match_method="exact_item_code",
                )
                if not compat.compatible or not compat.pack_matches:
                    return MatchResult(
                        status="MANUAL_REVIEW",
                        best_candidate=cand,
                        candidates=[cand],
                        reason=compat.reason,
                    )
                return MatchResult(status="MATCHED", best_candidate=cand, candidates=[cand])

        # 2. Fuzzy matching across all catalogue entries
        f_clean = normalize_product_name(raw_name, strip_noise=True)
        if not f_clean:
            f_clean = normalize_product_name(raw_name, strip_noise=False)
        f_tokens = set(f_clean.split())

        scored: list[MatchCandidate] = []
        for entry in self.entries:
            cand = self._score_entry(
                f_clean=f_clean,
                f_tokens=f_tokens,
                f_cat_norm=f_cat_norm,
                f_unit_info=unit_info,
                delivered_qty=delivered_qty,
                pack_size=pack_size,
                raw_unit=raw_unit,
                entry=entry,
            )
            if cand is not None:
                scored.append(cand)

        if not scored:
            return MatchResult(
                status="UNMATCHED",
                reason="No catalogue product met minimum similarity threshold",
            )

        scored.sort(
            key=lambda c: (
                c.score,
                1 if (c.unit_compatible and c.pack_matches) else 0,
                1 if c.unit_compatible else 0,
            ),
            reverse=True,
        )
        best = scored[0]
        relevant_candidates = [c for c in scored if c.score >= self.review_threshold]
        top_candidates = (
            relevant_candidates[: config.MAX_CANDIDATES_IN_REPORT]
            if relevant_candidates
            else scored[: config.MAX_CANDIDATES_IN_REPORT]
        )

        if best.score < self.review_threshold:
            return MatchResult(
                status="UNMATCHED",
                best_candidate=best,
                candidates=top_candidates,
                reason=(
                    f"Best similarity score ({best.score:.1f}) is below review threshold "
                    f"({self.review_threshold:.0f})"
                ),
            )

        # Check near-ties within ambiguity margin
        close_competitors = [
            c for c in scored[1:] if (best.score - c.score) <= self.ambiguity_margin
        ]

        if best.score >= self.auto_threshold:
            # If multiple candidates tie on name, check whether pack size + unit uniquely resolves one
            high_group = [best] + close_competitors
            valid_pack_group = [
                c for c in high_group if c.unit_compatible and c.pack_matches
            ]

            if len(valid_pack_group) == 1:
                winner = valid_pack_group[0]
                return MatchResult(
                    status="MATCHED",
                    best_candidate=winner,
                    candidates=top_candidates,
                )

            if len(valid_pack_group) > 1:
                return MatchResult(
                    status="MANUAL_REVIEW",
                    best_candidate=valid_pack_group[0],
                    candidates=top_candidates,
                    reason=(
                        f"Ambiguous match: {len(valid_pack_group)} catalogue candidates "
                        f"have similar high scores within {self.ambiguity_margin:.0f} pts "
                        f"and compatible pack sizes"
                    ),
                )

            # None in the top group had both compatible unit and matching pack size
            if len(high_group) > 1:
                return MatchResult(
                    status="MANUAL_REVIEW",
                    best_candidate=best,
                    candidates=top_candidates,
                    reason=(
                        f"Ambiguous match: multiple variants/candidates scored within "
                        f"{self.ambiguity_margin:.0f} pts and none matched pack size/unit cleanly"
                    ),
                )

            # Single high-scoring candidate, but unit or pack size failed validation
            return MatchResult(
                status="MANUAL_REVIEW",
                best_candidate=best,
                candidates=top_candidates,
                reason=best.compatibility_reason or "Unit or pack size validation failed",
            )

        # Score between review_threshold and auto_threshold (75 - 89.99)
        return MatchResult(
            status="MANUAL_REVIEW",
            best_candidate=best,
            candidates=top_candidates,
            reason=(
                f"Similarity score ({best.score:.1f}) is in the manual review band "
                f"({self.review_threshold:.0f}–{self.auto_threshold - 0.01:.2f})"
            ),
        )
