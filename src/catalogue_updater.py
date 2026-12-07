"""OpenPyXL cell-level updater for the product catalogue workbook."""

from __future__ import annotations

import logging
from dataclasses import dataclass
from typing import Any

import openpyxl

from src.validator import validate_catalogue_stock_value

logger = logging.getLogger(__name__)


@dataclass
class PlannedUpdate:
    """Validated update to apply to a single row in the catalogue workbook."""

    excel_row: int
    product_id: str
    product_name: str
    new_price: float
    new_mrp: float
    stock_to_add: float | int


@dataclass
class AppliedUpdate:
    """Outcome of applying a PlannedUpdate to the worksheet."""

    success: bool
    excel_row: int
    product_id: str
    old_price: Any = None
    new_price: float | int | None = None
    old_mrp: Any = None
    new_mrp: float | int | None = None
    old_stock: float | int | None = None
    stock_added: float | int | None = None
    new_stock: float | int | None = None
    error: str = ""


def _clean_numeric_output(val: float | int) -> float | int:
    """Store whole numbers as int and fractional numbers rounded cleanly."""
    if isinstance(val, int):
        return val
    if abs(val - round(val)) < 1e-9:
        return int(round(val))
    return round(val, 4)


def apply_catalogue_updates(
    workbook: openpyxl.Workbook,
    sheet_name: str,
    column_indices: dict[str, int],
    updates: list[PlannedUpdate],
) -> list[AppliedUpdate]:
    """Modify only price, mrp_price, and stock cells in-place on the target worksheet."""
    ws = workbook[sheet_name]
    price_col = column_indices["price"]
    mrp_col = column_indices["mrp_price"]
    stock_col = column_indices["stock"]

    results: list[AppliedUpdate] = []
    for item in updates:
        price_cell = ws.cell(row=item.excel_row, column=price_col)
        mrp_cell = ws.cell(row=item.excel_row, column=mrp_col)
        stock_cell = ws.cell(row=item.excel_row, column=stock_col)

        old_price = price_cell.value
        old_mrp = mrp_cell.value
        old_stock, stock_err = validate_catalogue_stock_value(stock_cell.value)
        if stock_err or old_stock is None:
            msg = (
                f"Cannot update row {item.excel_row} (product_id={item.product_id}): "
                f"{stock_err}"
            )
            logger.error(msg)
            results.append(
                AppliedUpdate(
                    success=False,
                    excel_row=item.excel_row,
                    product_id=item.product_id,
                    old_price=old_price,
                    old_mrp=old_mrp,
                    error=msg,
                )
            )
            continue

        new_price_val = _clean_numeric_output(item.new_price)
        new_mrp_val = _clean_numeric_output(item.new_mrp)
        new_stock_val = _clean_numeric_output(old_stock + item.stock_to_add)

        # Update ONLY price, mrp_price, and stock values; preserve all cell styles and other columns
        price_cell.value = new_price_val
        mrp_cell.value = new_mrp_val
        stock_cell.value = new_stock_val

        logger.info(
            "Updated row %d (%s): price %r -> %r, mrp %r -> %r, stock %r + %r -> %r",
            item.excel_row,
            item.product_id,
            old_price,
            new_price_val,
            old_mrp,
            new_mrp_val,
            old_stock,
            item.stock_to_add,
            new_stock_val,
        )

        results.append(
            AppliedUpdate(
                success=True,
                excel_row=item.excel_row,
                product_id=item.product_id,
                old_price=old_price,
                new_price=new_price_val,
                old_mrp=old_mrp,
                new_mrp=new_mrp_val,
                old_stock=old_stock,
                stock_added=_clean_numeric_output(item.stock_to_add),
                new_stock=new_stock_val,
            )
        )

    return results
