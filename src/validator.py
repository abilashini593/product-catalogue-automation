"""Input validation, numeric checks, unit compatibility, and pack-size verification."""

from __future__ import annotations

import logging
import math
from dataclasses import dataclass, field
from typing import Any

import config
from src.data_cleaner import canonicalize_unit, clean_text

logger = logging.getLogger(__name__)


@dataclass
class FarmerValidationResult:
    """Validation outcome for a single farmer extract row."""

    is_valid: bool
    product_name: str
    sale_price: float | None = None
    mrp: float | None = None
    delivered_qty: float | None = None
    pack_size: float | None = None
    unit_info: tuple[str, str, float] | None = None
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class UnitCompatibilityResult:
    """Result of checking unit and pack-size compatibility between farmer and catalogue."""

    compatible: bool
    pack_matches: bool
    stock_to_add: float | int | None = None
    reason: str = ""


def parse_positive_float(
    value: Any,
    field_name: str,
    allow_zero: bool = False,
) -> tuple[float | None, str | None]:
    """Parse a finite numeric value without silently converting missing values to zero."""
    if value is None or isinstance(value, bool):
        return None, f"Missing {field_name}"
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped or stripped.lower() in {"nan", "none", "null", "-", "na", "n/a"}:
            return None, f"Missing {field_name}"
        try:
            num = float(stripped)
        except ValueError:
            return None, f"Invalid non-numeric {field_name}: {value!r}"
    elif isinstance(value, (int, float)):
        num = float(value)
    else:
        try:
            num = float(value)
        except (TypeError, ValueError):
            return None, f"Invalid {field_name}: {value!r}"

    if math.isnan(num) or math.isinf(num):
        return None, f"Missing or non-finite {field_name}"
    if allow_zero:
        if num < 0:
            return None, f"Negative {field_name} is not allowed: {num}"
    else:
        if num <= 0:
            return None, f"{field_name} must be greater than zero: {num}"
    return num, None


def validate_farmer_record(row: dict[str, Any]) -> FarmerValidationResult:
    """Validate all required fields of a farmer extract record."""
    errors: list[str] = []
    warnings: list[str] = []

    product_name = clean_text(row.get("Product name"))
    if not product_name:
        errors.append("Empty or missing Product name")

    sale_price, err = parse_positive_float(row.get("Sale Price"), "Sale Price", allow_zero=False)
    if err:
        errors.append(err)

    mrp, err = parse_positive_float(row.get("MRP"), "MRP", allow_zero=False)
    if err:
        errors.append(err)

    if sale_price is not None and mrp is not None and sale_price > mrp:
        warnings.append(f"Sale Price ({sale_price}) exceeds MRP ({mrp})")

    delivered_qty, err = parse_positive_float(
        row.get("Delivered Qnty"), "Delivered Qnty", allow_zero=True
    )
    if err:
        errors.append(err)

    raw_unit = clean_text(row.get("Unit"))
    unit_info = canonicalize_unit(raw_unit)
    if not raw_unit:
        errors.append("Missing Unit")
    elif unit_info is None:
        errors.append(f"Unrecognized delivery unit: {raw_unit!r}")

    pack_size: float | None = None
    raw_pack = row.get("Pack Size")
    if raw_pack is not None and clean_text(raw_pack) != "":
        pack_size, pack_err = parse_positive_float(raw_pack, "Pack Size", allow_zero=False)
        if pack_err:
            errors.append(pack_err)

    return FarmerValidationResult(
        is_valid=len(errors) == 0,
        product_name=product_name,
        sale_price=sale_price,
        mrp=mrp,
        delivered_qty=delivered_qty,
        pack_size=pack_size,
        unit_info=unit_info,
        errors=errors,
        warnings=warnings,
    )


def validate_unit_and_pack_compatibility(
    farmer_unit_info: tuple[str, str, float] | None,
    delivered_qty: float,
    farmer_pack_size: float | None,
    catalogue_qty_raw: Any,
    catalogue_unit_raw: Any,
    raw_farmer_unit: str = "",
) -> UnitCompatibilityResult:
    """Verify delivery unit compatibility and compute stock units to add."""
    if farmer_unit_info is None:
        return UnitCompatibilityResult(
            compatible=False,
            pack_matches=False,
            reason=f"Unrecognized farmer unit: {raw_farmer_unit!r}",
        )

    cat_unit_text = clean_text(catalogue_unit_raw)
    cat_unit_info = canonicalize_unit(cat_unit_text)
    if cat_unit_info is None:
        return UnitCompatibilityResult(
            compatible=False,
            pack_matches=False,
            reason=f"Unrecognized catalogue unit: {cat_unit_text!r}",
        )

    f_dim, f_canon, f_factor = farmer_unit_info
    c_dim, c_canon, c_factor = cat_unit_info
    farmer_unit_label = clean_text(raw_farmer_unit) or f_canon

    if f_dim != c_dim:
        return UnitCompatibilityResult(
            compatible=False,
            pack_matches=False,
            reason=(
                f"Incompatible units: farmer '{farmer_unit_label}' "
                f"({f_dim}) vs catalogue '{cat_unit_text or c_canon}' ({c_dim})"
            ),
        )

    cat_qty, cat_qty_err = parse_positive_float(
        catalogue_qty_raw, "catalogue quantity", allow_zero=False
    )
    if cat_qty_err or cat_qty is None:
        return UnitCompatibilityResult(
            compatible=False,
            pack_matches=False,
            reason=f"Invalid catalogue pack quantity ({catalogue_qty_raw!r}): {cat_qty_err}",
        )

    cat_pack_base = cat_qty * c_factor
    total_delivered_base = delivered_qty * f_factor

    pack_matches = True
    if farmer_pack_size is not None:
        farmer_pack_base = farmer_pack_size * f_factor
        rel_diff = abs(farmer_pack_base - cat_pack_base) / max(farmer_pack_base, cat_pack_base)
        if rel_diff > config.PACK_MATCH_TOLERANCE:
            return UnitCompatibilityResult(
                compatible=True,
                pack_matches=False,
                reason=(
                    f"Pack size mismatch: farmer pack is {farmer_pack_size:g} {farmer_unit_label} "
                    f"({farmer_pack_base:g} {c_canon}), catalogue SKU is {cat_qty:g} {c_canon}"
                ),
            )

    stock_delta_raw = total_delivered_base / cat_pack_base
    if abs(stock_delta_raw - round(stock_delta_raw)) < 1e-6:
        stock_delta: float | int = int(round(stock_delta_raw))
    else:
        # Non-integer pack division is unsafe to convert automatically if pack sizes exist
        if farmer_pack_size is not None or c_dim in {"piece", "bundle", "punnet"}:
            return UnitCompatibilityResult(
                compatible=True,
                pack_matches=False,
                reason=(
                    f"Delivered quantity ({delivered_qty:g} {farmer_unit_label}) does not divide cleanly "
                    f"into catalogue packs of {cat_qty:g} {c_canon} ({stock_delta_raw:.3f} packs)"
                ),
            )
        stock_delta = round(stock_delta_raw, 4)

    return UnitCompatibilityResult(
        compatible=True,
        pack_matches=pack_matches,
        stock_to_add=stock_delta,
        reason="",
    )


def validate_catalogue_stock_value(stock_val: Any) -> tuple[float | int | None, str | None]:
    """Validate that existing catalogue stock is present and numeric."""
    num, err = parse_positive_float(stock_val, "existing catalogue stock", allow_zero=True)
    if err or num is None:
        return None, err
    if abs(num - round(num)) < 1e-6:
        return int(round(num)), None
    return num, None