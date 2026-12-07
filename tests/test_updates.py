"""Tests for OpenPyXL catalogue updates, field preservation, and idempotency."""

from pathlib import Path

import openpyxl

import config
from src.main import run_pipeline


def _build_sample_workbooks(tmp_path: Path):
    cat_path = tmp_path / "catalogue.xlsx"
    cat_wb = openpyxl.Workbook()
    ws = cat_wb.active
    ws.title = "CatalogueSheet"
    ws.append(config.CATALOGUE_REQUIRED_COLUMNS)
    ws.append(
        [
            "P100",
            "Green Capsicum - Natural",
            "एक किलो",
            "CODE100",
            100,
            150,
            50,
            1,
            "kg",
            "child_product",
            "Veggies & Fruits",
            "Vegetables",
            "Sudh Desi",
            "Enabled",
        ]
    )
    ws.append(
        [
            "P101",
            "Untouched Product",
            "-",
            "CODE101",
            75,
            80,
            12,
            500,
            "gm",
            "simple_product",
            "Groceries",
            "Spices-Masala",
            "Sudh Desi",
            "Enabled",
        ]
    )
    ws.column_dimensions["B"].width = 35
    cat_wb.save(cat_path)
    cat_wb.close()

    farmer_path = tmp_path / "farmer.xlsx"
    f_wb = openpyxl.Workbook()
    f_ws = f_wb.active
    f_ws.title = "Extract"
    f_ws.append(config.FARMER_REQUIRED_COLUMNS)
    f_ws.append(["Capsicum Green", "Vegetables", 25, 20, "kg", 80, 1, 20, 120, 180])
    f_wb.save(farmer_path)
    f_wb.close()

    return cat_path, farmer_path


def test_stock_addition_and_field_preservation(tmp_path: Path):
    cat_path, farmer_path = _build_sample_workbooks(tmp_path)
    out_dir = tmp_path / "output"

    summary, _ = run_pipeline(
        catalogue_path=cat_path,
        farmer_path=farmer_path,
        output_dir=out_dir,
        log_file=tmp_path / "automation.log",
    )

    assert summary.automatically_updated == 1
    assert summary.total_stock_added == 20

    upd_wb = openpyxl.load_workbook(out_dir / config.UPDATED_CATALOGUE_FILE.name)
    assert upd_wb.sheetnames == ["CatalogueSheet"]
    ws = upd_wb["CatalogueSheet"]
    assert ws.column_dimensions["B"].width == 35

    # Row 2 updated: stock 50 + 20 = 70, price 100 -> 120, mrp 150 -> 180
    assert ws.cell(2, 1).value == "P100"
    assert ws.cell(2, 2).value == "Green Capsicum - Natural"
    assert ws.cell(2, 4).value == "CODE100"
    assert ws.cell(2, 5).value == 120
    assert ws.cell(2, 6).value == 180
    assert ws.cell(2, 7).value == 70
    assert ws.cell(2, 9).value == "kg"
    assert ws.cell(2, 14).value == "Enabled"

    # Row 3 completely untouched
    assert ws.cell(3, 5).value == 75
    assert ws.cell(3, 6).value == 80
    assert ws.cell(3, 7).value == 12
    upd_wb.close()


def test_duplicate_farmer_entries_safeguard(tmp_path: Path):
    cat_path, _ = _build_sample_workbooks(tmp_path)
    farmer_path = tmp_path / "farmer_dup.xlsx"
    f_wb = openpyxl.Workbook()
    f_ws = f_wb.active
    f_ws.append(config.FARMER_REQUIRED_COLUMNS)
    f_ws.append(["Green Capsicum", "Vegetables", 10, 10, "kg", 80, 1, 10, 120, 180])
    f_ws.append(["Green Capsicum", "Vegetables", 10, 10, "kg", 80, 1, 10, 120, 180])
    f_wb.save(farmer_path)
    f_wb.close()

    out_dir = tmp_path / "output"
    summary, _ = run_pipeline(
        catalogue_path=cat_path,
        farmer_path=farmer_path,
        output_dir=out_dir,
        log_file=tmp_path / "automation.log",
    )
    assert summary.automatically_updated == 0
    assert summary.manual_review_required == 2

    upd_wb = openpyxl.load_workbook(out_dir / config.UPDATED_CATALOGUE_FILE.name)
    assert upd_wb.active.cell(2, 7).value == 50  # stock untouched
    upd_wb.close()


def test_real_dataset_and_idempotency(tmp_path: Path):
    out1 = tmp_path / "run1"
    out2 = tmp_path / "run2"

    s1, _ = run_pipeline(
        catalogue_path=config.PRODUCT_CATALOGUE_FILE,
        farmer_path=config.FARMER_EXTRACT_FILE,
        output_dir=out1,
        log_file=tmp_path / "run1.log",
    )
    s2, _ = run_pipeline(
        catalogue_path=config.PRODUCT_CATALOGUE_FILE,
        farmer_path=config.FARMER_EXTRACT_FILE,
        output_dir=out2,
        log_file=tmp_path / "run2.log",
    )

    assert s1 == s2
    assert s1.total_catalogue_products == 814
    assert s1.total_farmer_records == 9
    assert s1.automatically_updated == 3
    assert s1.manual_review_required == 2
    assert s1.unmatched_products == 4
    assert s1.failed_records == 0
    assert s1.total_stock_added == 57

    wb1 = openpyxl.load_workbook(out1 / config.UPDATED_CATALOGUE_FILE.name)
    wb2 = openpyxl.load_workbook(out2 / config.UPDATED_CATALOGUE_FILE.name)
    ws1, ws2 = wb1.active, wb2.active
    for r in range(1, ws1.max_row + 1):
        for c in range(1, ws1.max_column + 1):
            assert ws1.cell(r, c).value == ws2.cell(r, c).value
    wb1.close()
    wb2.close()
