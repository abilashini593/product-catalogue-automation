"""Excel report generation for unmatched, ambiguous, and processing log outputs."""

from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from src.excel_handler import save_workbook

logger = logging.getLogger(__name__)

_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_BODY_FONT = Font(name="Calibri", size=11)


@dataclass
class ExecutionSummary:
    """Aggregated metrics for the automation run."""

    total_catalogue_products: int
    total_farmer_records: int
    successfully_matched: int
    automatically_updated: int
    manual_review_required: int
    unmatched_products: int
    failed_records: int
    total_stock_added: float | int


def _write_styled_sheet(
    wb: openpyxl.Workbook,
    sheet_title: str,
    headers: list[str],
    rows: list[list[Any]],
) -> None:
    """Create or populate a formatted worksheet with auto-fitted column widths."""
    ws = wb.create_sheet(title=sheet_title)
    ws.append(headers)

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for row in rows:
        ws.append(row)
        r_idx = ws.max_row
        for c_idx in range(1, len(headers) + 1):
            c = ws.cell(row=r_idx, column=c_idx)
            c.font = _BODY_FONT
            c.alignment = Alignment(vertical="top")

    ws.freeze_panes = "A2"

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for r_idx in range(2, ws.max_row + 1):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(len(str(val)), 60))
        ws.column_dimensions[get_column_letter(col_idx)].width = max(max_len + 4, 14)


def generate_unmatched_report(
    records: list[dict[str, Any]],
    output_path: Path,
) -> Path:
    """Export unmatched farmer products to unmatched_products.xlsx."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    headers = [
        "Farmer Excel Row",
        "Farmer Product Name",
        "Product Category",
        "Ordered Quantity",
        "Delivered Qnty",
        "Unit",
        "Pack Size",
        "Sale Price",
        "MRP",
        "Reason Not Matched",
        "Best Candidate (Reference Only)",
        "Best Similarity Score",
    ]
    rows = [
        [
            rec.get("farmer_row"),
            rec.get("farmer_product_name"),
            rec.get("product_category"),
            rec.get("ordered_qty"),
            rec.get("delivered_qty"),
            rec.get("unit"),
            rec.get("pack_size"),
            rec.get("sale_price"),
            rec.get("mrp"),
            rec.get("reason"),
            rec.get("best_candidate_name"),
            rec.get("best_similarity_score"),
        ]
        for rec in records
    ]
    _write_styled_sheet(wb, "Unmatched Products", headers, rows)
    return save_workbook(wb, output_path)


def generate_ambiguous_report(
    records: list[dict[str, Any]],
    output_path: Path,
) -> Path:
    """Export ambiguous or manual-review matches to ambiguous_matches.xlsx."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    headers = [
        "Farmer Excel Row",
        "Farmer Product Name",
        "Product Category",
        "Delivered Qnty",
        "Unit",
        "Pack Size",
        "Sale Price",
        "MRP",
        "Flag Reason",
        "Candidate Rank",
        "Catalogue product_id",
        "Catalogue Parent Name",
        "Catalogue Child Name",
        "Catalogue Quantity",
        "Catalogue Unit",
        "Catalogue Category",
        "Similarity Score",
        "Unit Compatible",
        "Pack Size Match",
    ]
    rows = [
        [
            rec.get("farmer_row"),
            rec.get("farmer_product_name"),
            rec.get("product_category"),
            rec.get("delivered_qty"),
            rec.get("unit"),
            rec.get("pack_size"),
            rec.get("sale_price"),
            rec.get("mrp"),
            rec.get("flag_reason"),
            rec.get("candidate_rank"),
            rec.get("product_id"),
            rec.get("parent_name"),
            rec.get("child_name"),
            rec.get("catalogue_qty"),
            rec.get("catalogue_unit"),
            rec.get("catalogue_category"),
            rec.get("similarity_score"),
            rec.get("unit_compatible"),
            rec.get("pack_size_match"),
        ]
        for rec in records
    ]
    _write_styled_sheet(wb, "Manual Review", headers, rows)
    return save_workbook(wb, output_path)


def generate_processing_log_report(
    log_entries: list[dict[str, Any]],
    summary: ExecutionSummary,
    output_path: Path,
) -> Path:
    """Export row-by-row processing log and execution summary to processing_log.xlsx."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    log_headers = [
        "Farmer Excel Row",
        "Farmer Product Name",
        "Matched product_id",
        "Matched Product Name",
        "Confidence Score",
        "Processing Status",
        "Old Sale Price",
        "New Sale Price",
        "Old MRP",
        "New MRP",
        "Old Stock",
        "Stock Added",
        "New Stock",
        "Changes / Reason",
    ]
    log_rows = [
        [
            e.get("farmer_row"),
            e.get("farmer_product_name"),
            e.get("matched_product_id"),
            e.get("matched_product_name"),
            e.get("confidence_score"),
            e.get("status"),
            e.get("old_price"),
            e.get("new_price"),
            e.get("old_mrp"),
            e.get("new_mrp"),
            e.get("old_stock"),
            e.get("stock_added"),
            e.get("new_stock"),
            e.get("details"),
        ]
        for e in log_entries
    ]
    _write_styled_sheet(wb, "Processing Log", log_headers, log_rows)

    summary_headers = ["Metric", "Value"]
    summary_rows = [
        ["Total products in existing catalogue", summary.total_catalogue_products],
        ["Total records in farmer extract", summary.total_farmer_records],
        ["Successfully matched products", summary.successfully_matched],
        ["Automatically updated products", summary.automatically_updated],
        ["Products requiring manual review", summary.manual_review_required],
        ["Unmatched products", summary.unmatched_products],
        ["Failed records", summary.failed_records],
        ["Total stock quantity added (packs/units)", summary.total_stock_added],
    ]
    _write_styled_sheet(wb, "Summary", summary_headers, summary_rows)

    return save_workbook(wb, output_path)
