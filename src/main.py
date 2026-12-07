"""Main orchestrator for the E-commerce Product Catalogue Automation."""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path
from typing import Any

# Ensure project root is importable when executed via `python src/main.py`
_PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import config
from src.catalogue_updater import PlannedUpdate, apply_catalogue_updates
from src.data_cleaner import clean_text, normalize_product_name
from src.excel_handler import (
    ExcelInputError,
    load_excel_sheet,
    load_workbook_for_update,
    save_workbook,
)
from src.product_matcher import MatchResult, ProductMatcher
from src.report_generator import (
    ExecutionSummary,
    generate_ambiguous_report,
    generate_processing_log_report,
    generate_unmatched_report,
)
from src.validator import validate_farmer_record

logger = logging.getLogger("product_catalogue_automation")


def configure_logging(log_file: Path = config.AUTOMATION_LOG_FILE) -> None:
    """Configure root file and console logging."""
    log_file.parent.mkdir(parents=True, exist_ok=True)
    root = logging.getLogger()
    root.setLevel(logging.INFO)

    # Avoid duplicate handlers if run_pipeline is called multiple times (e.g. in tests)
    for h in list(root.handlers):
        root.removeHandler(h)

    fmt = logging.Formatter("%(asctime)s | %(levelname)-8s | %(name)s | %(message)s")

    fh = logging.FileHandler(log_file, mode="w", encoding="utf-8")
    fh.setLevel(logging.INFO)
    fh.setFormatter(fmt)

    sh = logging.StreamHandler(sys.stdout)
    sh.setLevel(logging.INFO)
    sh.setFormatter(fmt)

    root.addHandler(fh)
    root.addHandler(sh)


def _format_candidate_name(parent: str, child: str) -> str:
    if child and child != "-":
        return f"{parent} [{child}]"
    return parent


def run_pipeline(
    catalogue_path: Path = config.PRODUCT_CATALOGUE_FILE,
    farmer_path: Path = config.FARMER_EXTRACT_FILE,
    output_dir: Path = config.OUTPUT_DIR,
    catalogue_sheet: str | None = None,
    farmer_sheet: str | None = None,
    auto_threshold: float = config.AUTO_MATCH_THRESHOLD,
    review_threshold: float = config.REVIEW_THRESHOLD,
    ambiguity_margin: float = config.AMBIGUITY_MARGIN,
    log_file: Path = config.AUTOMATION_LOG_FILE,
) -> tuple[ExecutionSummary, list[dict[str, Any]]]:
    """Execute the full end-to-end catalogue update workflow."""
    configure_logging(log_file)
    logger.info("Starting Product Catalogue Automation")
    logger.info("Catalogue input: %s", catalogue_path)
    logger.info("Farmer extract input: %s", farmer_path)

    output_dir = Path(output_dir)
    updated_catalogue_path = output_dir / config.UPDATED_CATALOGUE_FILE.name
    unmatched_report_path = output_dir / config.UNMATCHED_REPORT_FILE.name
    ambiguous_report_path = output_dir / config.AMBIGUOUS_REPORT_FILE.name
    processing_log_path = output_dir / config.PROCESSING_LOG_FILE.name

    if updated_catalogue_path.resolve() == Path(catalogue_path).resolve():
        raise ValueError("Output catalogue path must not overwrite the original input file.")

    # Step 1: Load Excel files
    cat_sheet = load_excel_sheet(
        catalogue_path,
        required_columns=config.CATALOGUE_REQUIRED_COLUMNS,
        sheet_name=catalogue_sheet,
    )
    farmer_sheet_data = load_excel_sheet(
        farmer_path,
        required_columns=config.FARMER_REQUIRED_COLUMNS,
        optional_columns=["product_id", "item_code"],
        sheet_name=farmer_sheet,
    )

    cat_df = cat_sheet.dataframe
    farmer_df = farmer_sheet_data.dataframe
    total_catalogue_products = len(cat_df)
    total_farmer_records = len(farmer_df)

    matcher = ProductMatcher(
        cat_df,
        auto_threshold=auto_threshold,
        review_threshold=review_threshold,
        ambiguity_margin=ambiguity_margin,
    )

    # First pass: validate farmer rows and detect duplicate farmer entries
    validated_rows: list[tuple[dict[str, Any], Any]] = []
    seen_farmer_keys: dict[tuple[str, str, float | None], list[int]] = {}
    for _, row_series in farmer_df.iterrows():
        row_dict = row_series.to_dict()
        val_res = validate_farmer_record(row_dict)
        validated_rows.append((row_dict, val_res))
        if val_res.is_valid and val_res.unit_info is not None:
            norm_name = normalize_product_name(val_res.product_name, strip_noise=True)
            key = (norm_name, val_res.unit_info[1], val_res.pack_size)
            seen_farmer_keys.setdefault(key, []).append(int(row_dict["_excel_row"]))

    duplicate_farmer_rows = {
        row_num
        for row_nums in seen_farmer_keys.values()
        if len(row_nums) > 1
        for row_num in row_nums
    }

    # Second pass: match validated rows and detect duplicate target catalogue rows
    staged_matches: list[tuple[dict[str, Any], Any, MatchResult | None]] = []
    target_row_claims: dict[int, list[int]] = {}

    for row_dict, val_res in validated_rows:
        excel_row = int(row_dict["_excel_row"])
        if not val_res.is_valid or excel_row in duplicate_farmer_rows:
            staged_matches.append((row_dict, val_res, None))
            continue

        for warn in val_res.warnings:
            logger.warning("Row %d (%s): %s", excel_row, val_res.product_name, warn)

        match_res = matcher.match(
            farmer_row=row_dict,
            delivered_qty=val_res.delivered_qty,
            pack_size=val_res.pack_size,
            unit_info=val_res.unit_info,
        )
        staged_matches.append((row_dict, val_res, match_res))
        if match_res.status == "MATCHED" and match_res.best_candidate is not None:
            cat_excel_row = match_res.best_candidate.entry.excel_row
            target_row_claims.setdefault(cat_excel_row, []).append(excel_row)

    duplicate_target_rows = {
        f_row
        for f_rows in target_row_claims.values()
        if len(f_rows) > 1
        for f_row in f_rows
    }

    # Build update plan and report records
    planned_updates: list[PlannedUpdate] = []
    planned_by_farmer_row: dict[int, tuple[dict[str, Any], Any, MatchResult]] = {}
    unmatched_records: list[dict[str, Any]] = []
    ambiguous_records: list[dict[str, Any]] = []
    log_entries: list[dict[str, Any]] = []

    successfully_matched = 0
    manual_review_count = 0
    unmatched_count = 0
    failed_count = 0

    for row_dict, val_res, match_res in staged_matches:
        f_row = int(row_dict["_excel_row"])
        f_name = val_res.product_name or clean_text(row_dict.get("Product name"))

        if not val_res.is_valid:
            failed_count += 1
            reason = "; ".join(val_res.errors)
            logger.error("FAILED farmer row %d (%s): %s", f_row, f_name or "<empty>", reason)
            log_entries.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "matched_product_id": "",
                    "matched_product_name": "",
                    "confidence_score": None,
                    "status": "FAILED",
                    "old_price": None,
                    "new_price": row_dict.get("Sale Price"),
                    "old_mrp": None,
                    "new_mrp": row_dict.get("MRP"),
                    "old_stock": None,
                    "stock_added": None,
                    "new_stock": None,
                    "details": reason,
                }
            )
            continue

        if f_row in duplicate_farmer_rows:
            manual_review_count += 1
            reason = "Duplicate farmer product entry in extract; flagged to prevent double-counting"
            logger.warning("MANUAL_REVIEW farmer row %d (%s): %s", f_row, f_name, reason)
            ambiguous_records.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "product_category": clean_text(row_dict.get("Product Category")),
                    "delivered_qty": val_res.delivered_qty,
                    "unit": clean_text(row_dict.get("Unit")),
                    "pack_size": val_res.pack_size,
                    "sale_price": val_res.sale_price,
                    "mrp": val_res.mrp,
                    "flag_reason": reason,
                    "candidate_rank": None,
                    "product_id": "",
                    "parent_name": "",
                    "child_name": "",
                    "catalogue_qty": None,
                    "catalogue_unit": "",
                    "catalogue_category": "",
                    "similarity_score": None,
                    "unit_compatible": None,
                    "pack_size_match": None,
                }
            )
            log_entries.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "matched_product_id": "",
                    "matched_product_name": "",
                    "confidence_score": None,
                    "status": "MANUAL_REVIEW",
                    "old_price": None,
                    "new_price": val_res.sale_price,
                    "old_mrp": None,
                    "new_mrp": val_res.mrp,
                    "old_stock": None,
                    "stock_added": None,
                    "new_stock": None,
                    "details": reason,
                }
            )
            continue

        assert match_res is not None

        if f_row in duplicate_target_rows and match_res.best_candidate is not None:
            manual_review_count += 1
            best = match_res.best_candidate
            reason = (
                f"Multiple farmer rows matched catalogue product_id "
                f"{best.entry.product_id}; flagged to prevent overwrite"
            )
            logger.warning("MANUAL_REVIEW farmer row %d (%s): %s", f_row, f_name, reason)
            ambiguous_records.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "product_category": clean_text(row_dict.get("Product Category")),
                    "delivered_qty": val_res.delivered_qty,
                    "unit": clean_text(row_dict.get("Unit")),
                    "pack_size": val_res.pack_size,
                    "sale_price": val_res.sale_price,
                    "mrp": val_res.mrp,
                    "flag_reason": reason,
                    "candidate_rank": 1,
                    "product_id": best.entry.product_id,
                    "parent_name": best.entry.parent_name,
                    "child_name": best.entry.child_name,
                    "catalogue_qty": best.entry.quantity,
                    "catalogue_unit": best.entry.unit,
                    "catalogue_category": best.entry.category,
                    "similarity_score": best.score,
                    "unit_compatible": best.unit_compatible,
                    "pack_size_match": best.pack_matches,
                }
            )
            log_entries.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "matched_product_id": best.entry.product_id,
                    "matched_product_name": _format_candidate_name(
                        best.entry.parent_name, best.entry.child_name
                    ),
                    "confidence_score": best.score,
                    "status": "MANUAL_REVIEW",
                    "old_price": best.entry.price,
                    "new_price": val_res.sale_price,
                    "old_mrp": best.entry.mrp_price,
                    "new_mrp": val_res.mrp,
                    "old_stock": best.entry.stock,
                    "stock_added": None,
                    "new_stock": None,
                    "details": reason,
                }
            )
            continue

        if match_res.status == "UNMATCHED":
            unmatched_count += 1
            best = match_res.best_candidate
            best_name = (
                _format_candidate_name(best.entry.parent_name, best.entry.child_name)
                if best is not None
                else ""
            )
            best_score = best.score if best is not None else 0.0
            logger.info("UNMATCHED farmer row %d (%s): %s", f_row, f_name, match_res.reason)
            unmatched_records.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "product_category": clean_text(row_dict.get("Product Category")),
                    "ordered_qty": row_dict.get("Ordered Quantity"),
                    "delivered_qty": val_res.delivered_qty,
                    "unit": clean_text(row_dict.get("Unit")),
                    "pack_size": val_res.pack_size,
                    "sale_price": val_res.sale_price,
                    "mrp": val_res.mrp,
                    "reason": match_res.reason,
                    "best_candidate_name": best_name,
                    "best_similarity_score": best_score,
                }
            )
            log_entries.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "matched_product_id": "",
                    "matched_product_name": "",
                    "confidence_score": best_score,
                    "status": "UNMATCHED",
                    "old_price": None,
                    "new_price": val_res.sale_price,
                    "old_mrp": None,
                    "new_mrp": val_res.mrp,
                    "old_stock": None,
                    "stock_added": None,
                    "new_stock": None,
                    "details": match_res.reason,
                }
            )
            continue

        if match_res.status == "MANUAL_REVIEW":
            manual_review_count += 1
            best = match_res.best_candidate
            logger.warning("MANUAL_REVIEW farmer row %d (%s): %s", f_row, f_name, match_res.reason)
            for rank, cand in enumerate(match_res.candidates, start=1):
                ambiguous_records.append(
                    {
                        "farmer_row": f_row,
                        "farmer_product_name": f_name,
                        "product_category": clean_text(row_dict.get("Product Category")),
                        "delivered_qty": val_res.delivered_qty,
                        "unit": clean_text(row_dict.get("Unit")),
                        "pack_size": val_res.pack_size,
                        "sale_price": val_res.sale_price,
                        "mrp": val_res.mrp,
                        "flag_reason": match_res.reason,
                        "candidate_rank": rank,
                        "product_id": cand.entry.product_id,
                        "parent_name": cand.entry.parent_name,
                        "child_name": cand.entry.child_name,
                        "catalogue_qty": cand.entry.quantity,
                        "catalogue_unit": cand.entry.unit,
                        "catalogue_category": cand.entry.category,
                        "similarity_score": cand.score,
                        "unit_compatible": cand.unit_compatible,
                        "pack_size_match": cand.pack_matches,
                    }
                )
            log_entries.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": f_name,
                    "matched_product_id": best.entry.product_id if best else "",
                    "matched_product_name": (
                        _format_candidate_name(best.entry.parent_name, best.entry.child_name)
                        if best
                        else ""
                    ),
                    "confidence_score": best.score if best else None,
                    "status": "MANUAL_REVIEW",
                    "old_price": best.entry.price if best else None,
                    "new_price": val_res.sale_price,
                    "old_mrp": best.entry.mrp_price if best else None,
                    "new_mrp": val_res.mrp,
                    "old_stock": best.entry.stock if best else None,
                    "stock_added": None,
                    "new_stock": None,
                    "details": match_res.reason,
                }
            )
            continue

        # MATCHED -> stage update
        successfully_matched += 1
        best = match_res.best_candidate
        assert best is not None and best.stock_to_add is not None
        planned = PlannedUpdate(
            excel_row=best.entry.excel_row,
            product_id=best.entry.product_id,
            product_name=_format_candidate_name(best.entry.parent_name, best.entry.child_name),
            new_price=val_res.sale_price,
            new_mrp=val_res.mrp,
            stock_to_add=best.stock_to_add,
        )
        planned_updates.append(planned)
        planned_by_farmer_row[f_row] = (row_dict, val_res, match_res)

    # Step 6: Load original workbook via OpenPyXL and apply validated cell-level updates
    wb = load_workbook_for_update(catalogue_path)
    try:
        applied_results = apply_catalogue_updates(
            workbook=wb,
            sheet_name=cat_sheet.sheet_name,
            column_indices=cat_sheet.column_indices,
            updates=planned_updates,
        )
        save_workbook(wb, updated_catalogue_path)
    finally:
        wb.close()

    applied_by_cat_row = {res.excel_row: res for res in applied_results}
    automatically_updated = 0
    total_stock_added: float = 0.0

    for f_row, (row_dict, val_res, match_res) in planned_by_farmer_row.items():
        best = match_res.best_candidate
        assert best is not None
        applied = applied_by_cat_row[best.entry.excel_row]
        if applied.success:
            automatically_updated += 1
            if applied.stock_added is not None:
                total_stock_added += float(applied.stock_added)
            log_entries.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": val_res.product_name,
                    "matched_product_id": best.entry.product_id,
                    "matched_product_name": _format_candidate_name(
                        best.entry.parent_name, best.entry.child_name
                    ),
                    "confidence_score": best.score,
                    "status": "UPDATED",
                    "old_price": applied.old_price,
                    "new_price": applied.new_price,
                    "old_mrp": applied.old_mrp,
                    "new_mrp": applied.new_mrp,
                    "old_stock": applied.old_stock,
                    "stock_added": applied.stock_added,
                    "new_stock": applied.new_stock,
                    "details": f"Matched via {best.match_method}; catalogue row {best.entry.excel_row} updated",
                }
            )
        else:
            failed_count += 1
            log_entries.append(
                {
                    "farmer_row": f_row,
                    "farmer_product_name": val_res.product_name,
                    "matched_product_id": best.entry.product_id,
                    "matched_product_name": _format_candidate_name(
                        best.entry.parent_name, best.entry.child_name
                    ),
                    "confidence_score": best.score,
                    "status": "FAILED",
                    "old_price": applied.old_price,
                    "new_price": val_res.sale_price,
                    "old_mrp": applied.old_mrp,
                    "new_mrp": val_res.mrp,
                    "old_stock": None,
                    "stock_added": None,
                    "new_stock": None,
                    "details": applied.error,
                }
            )

    log_entries.sort(key=lambda item: int(item["farmer_row"]))

    clean_total_stock: float | int = (
        int(round(total_stock_added))
        if abs(total_stock_added - round(total_stock_added)) < 1e-6
        else round(total_stock_added, 4)
    )
    summary = ExecutionSummary(
        total_catalogue_products=total_catalogue_products,
        total_farmer_records=total_farmer_records,
        successfully_matched=successfully_matched,
        automatically_updated=automatically_updated,
        manual_review_required=manual_review_count,
        unmatched_products=unmatched_count,
        failed_records=failed_count,
        total_stock_added=clean_total_stock,
    )

    # Step 7: Generate reports
    generate_unmatched_report(unmatched_records, unmatched_report_path)
    generate_ambiguous_report(ambiguous_records, ambiguous_report_path)
    generate_processing_log_report(log_entries, summary, processing_log_path)

    logger.info("Automation completed successfully.")
    return summary, log_entries


def _print_summary(summary: ExecutionSummary, output_dir: Path) -> None:
    print("\n" + "=" * 62)
    print("PRODUCT CATALOGUE AUTOMATION - EXECUTION SUMMARY")
    print("=" * 62)
    print(f"Total products in existing catalogue : {summary.total_catalogue_products}")
    print(f"Total records in farmer extract      : {summary.total_farmer_records}")
    print(f"Successfully matched products        : {summary.successfully_matched}")
    print(f"Automatically updated products       : {summary.automatically_updated}")
    print(f"Products requiring manual review     : {summary.manual_review_required}")
    print(f"Unmatched products                   : {summary.unmatched_products}")
    print(f"Failed records                       : {summary.failed_records}")
    print(f"Total stock quantity added           : {summary.total_stock_added}")
    print("-" * 62)
    print(f"Outputs written to: {output_dir}")
    print("=" * 62 + "\n")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Automated E-commerce Product Catalogue Updater"
    )
    parser.add_argument(
        "--catalogue",
        type=Path,
        default=config.PRODUCT_CATALOGUE_FILE,
        help="Path to the existing Product Details Excel file.",
    )
    parser.add_argument(
        "--farmer",
        type=Path,
        default=config.FARMER_EXTRACT_FILE,
        help="Path to the Farmer Extract Excel file.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=config.OUTPUT_DIR,
        help="Directory where updated catalogue and reports will be saved.",
    )
    parser.add_argument(
        "--catalogue-sheet",
        type=str,
        default=None,
        help="Optional worksheet name in Product Details Excel.",
    )
    parser.add_argument(
        "--farmer-sheet",
        type=str,
        default=None,
        help="Optional worksheet name in Farmer Extract Excel.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        summary, _ = run_pipeline(
            catalogue_path=args.catalogue,
            farmer_path=args.farmer,
            output_dir=args.output_dir,
            catalogue_sheet=args.catalogue_sheet,
            farmer_sheet=args.farmer_sheet,
        )
        _print_summary(summary, args.output_dir)
        return 0
    except (ExcelInputError, ValueError) as exc:
        logger.error("Fatal error: %s", exc)
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        logger.exception("Unexpected error during automation: %s", exc)
        print(f"UNEXPECTED ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
