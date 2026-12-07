"""Data cleaning, text normalization, and unit canonicalization utilities."""

from __future__ import annotations

import math
import re
import unicodedata
from typing import Any

import config

_MULTISPACE_RE = re.compile(r"\s+")
_PACK_PHRASE_RE = re.compile(
    r"\b\d+(?:\.\d+)?\s*(?:kg|kgs|gm|gms|g|gram|grams|ml|ltr|l|pc|pcs|piece|pieces|pack)\b",
    re.IGNORECASE,
)
_PUNCT_TO_SPACE_RE = re.compile(r"[^\w\s]", re.UNICODE)
_DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]+")
_UNIT_WITH_LEADING_NUMBER_RE = re.compile(r"^\s*\d+(?:\.\d+)?\s*([a-zA-Z]+)\s*$")


def clean_text(value: Any) -> str:
    """Safely convert any cell value to a trimmed, single-spaced NFC string."""
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    text = unicodedata.normalize("NFC", str(value)).strip()
    if text.lower() in {"nan", "none", "null"}:
        return ""
    return _MULTISPACE_RE.sub(" ", text)


def singularize_token(token: str) -> str:
    """Normalize common English plural nouns without mangling short or irregular words."""
    if len(token) <= 3:
        return token
    if token == "leaves":
        return "leaf"
    if token.endswith("ies") and len(token) > 4:
        return token[:-3] + "y"
    if token.endswith("oes") and len(token) > 4:
        return token[:-2]
    if token.endswith("es") and len(token) > 4 and token[-3] in {"s", "x", "z", "h"}:
        return token[:-2]
    if token.endswith("s") and not token.endswith(("ss", "us", "is")):
        return token[:-1]
    return token


def normalize_token(token: str) -> str:
    """Normalize a single lowercase alphanumeric token."""
    tok = config.SPELLING_NORMALIZATION.get(token, token)
    tok = singularize_token(tok)
    tok = config.SPELLING_NORMALIZATION.get(tok, tok)
    return tok


def normalize_product_name(name: Any, strip_noise: bool = True) -> str:
    """Clean and normalize a product name for deterministic fuzzy matching."""
    text = clean_text(name)
    if not text:
        return ""

    # Remove Devanagari script phrases when building Latin comparison keys
    text = _DEVANAGARI_RE.sub(" ", text)
    text = text.lower()
    text = _PACK_PHRASE_RE.sub(" ", text)
    text = _PUNCT_TO_SPACE_RE.sub(" ", text)
    text = _MULTISPACE_RE.sub(" ", text).strip()

    if not text:
        return ""

    tokens: list[str] = []
    for raw_tok in text.split():
        tok = normalize_token(raw_tok)
        if not tok:
            continue
        if strip_noise and (tok in config.NOISE_WORDS or tok.isdigit()):
            continue
        tokens.append(tok)

    # Deduplicate consecutive identical tokens while keeping order
    deduped: list[str] = []
    for tok in tokens:
        if not deduped or deduped[-1] != tok:
            deduped.append(tok)
    return " ".join(deduped)


def split_parent_synonyms(parent_name: Any) -> list[str]:
    """Split slash-separated synonyms (e.g. 'Palak / Spinach - Natural') cleanly."""
    cleaned = clean_text(parent_name)
    if not cleaned:
        return []

    variants: list[str] = []
    full_norm = normalize_product_name(cleaned, strip_noise=True)
    if full_norm:
        variants.append(full_norm)

    if "/" in cleaned:
        # Remove trailing/embedded parentheticals after splitting on '/'
        parts = [p.strip() for p in cleaned.split("/") if p.strip()]
        for part in parts:
            part_norm = normalize_product_name(part, strip_noise=True)
            if part_norm and part_norm not in variants:
                variants.append(part_norm)

    return variants


def extract_catalogue_name_variants(parent_name: Any, child_name: Any) -> list[str]:
    """Build normalized candidate strings from both parent and child product names."""
    variants = split_parent_synonyms(parent_name)
    child_norm = normalize_product_name(child_name, strip_noise=True)

    if child_norm and child_norm not in variants:
        variants.append(child_norm)
        if variants:
            base_parent = variants[0]
            combined = f"{base_parent} {child_norm}".strip()
            if combined not in variants:
                variants.append(combined)

    return variants


def canonicalize_unit(raw_unit: Any) -> tuple[str, str, float] | None:
    """Return (dimension, canonical_unit, factor_to_base) or None if unrecognized.

    Also handles malformed unit cells like '250gm' by extracting the trailing unit alpha part.
    """
    text = clean_text(raw_unit).lower()
    if not text:
        return None
    if text in config.UNIT_CANONICAL_MAP:
        return config.UNIT_CANONICAL_MAP[text]

    match = _UNIT_WITH_LEADING_NUMBER_RE.match(text)
    if match:
        suffix = match.group(1).lower()
        if suffix in config.UNIT_CANONICAL_MAP:
            return config.UNIT_CANONICAL_MAP[suffix]
    return None


def normalize_category(raw_category: Any) -> str:
    """Normalize a category string for soft category-compatibility checks."""
    text = clean_text(raw_category).lower()
    if not text or text == "not used":
        return ""
    return text
