"""Tests for data validation, unit compatibility, and Excel format handling."""

from pathlib import Path

import openpyxl
import pytest

from src.data_cleaner import canonicalize_unit
from src.excel_handler import ExcelInputError, detect_excel_format, load_excel_sheet
from src.validator import validate_farmer_record, validate_unit_and_pack_compatibility


def test_missing_sale_price_rejected():
    res = validate_farmer_record(
        {
            "Product name": "Palak",
            "Product Category": "Leafy Vegetables",
            "Delivered Qnty": 10,
            "Unit": "Bundle",
            "Pack Size": 1,
            "Sale Price": None,
            "MRP": 30,
        }
    )
    assert not res.is_valid
    assert any("Sale Price" in err for err in res.errors)


def test_invalid_or_negative_delivered_quantity_rejected():
    res_neg = validate_farmer_record(
        {
            "Product name": "Palak",
            "Product Category": "Leafy Vegetables",
            "Delivered Qnty": -5,
            "Unit": "Bundle",
            "Pack Size": 1,
            "Sale Price": 29,
            "MRP": 30,
        }
    )
    assert not res_neg.is_valid
    assert any("Delivered Qnty" in err for err in res_neg.errors)

    res_str = validate_farmer_record(
        {
            "Product name": "Palak",
            "Product Category": "Leafy Vegetables",
            "Delivered Qnty": "invalid",
            "Unit": "Bundle",
            "Pack Size": 1,
            "Sale Price": 29,
            "MRP": 30,
        }
    )
    assert not res_str.is_valid
    assert any("Delivered Qnty" in err for err in res_str.errors)


def test_incompatible_units_flagged():
    unit_info = canonicalize_unit("kg")
    compat = validate_unit_and_pack_compatibility(
        farmer_unit_info=unit_info,
        delivered_qty=5.0,
        farmer_pack_size=1.0,
        catalogue_qty_raw=1,
        catalogue_unit_raw="Piece",
        raw_farmer_unit="kg",
    )
    assert not compat.compatible
    assert "Incompatible units" in compat.reason


def test_pack_size_unit_conversion():
    unit_info = canonicalize_unit("kg")
    compat = validate_unit_and_pack_compatibility(
        farmer_unit_info=unit_info,
        delivered_qty=2.0,
        farmer_pack_size=0.25,
        catalogue_qty_raw=250,
        catalogue_unit_raw="gm",
        raw_farmer_unit="kg",
    )
    assert compat.compatible
    assert compat.pack_matches
    assert compat.stock_to_add == 8


def test_missing_or_corrupted_excel_raises(tmp_path: Path):
    with pytest.raises(ExcelInputError):
        detect_excel_format(tmp_path / "does_not_exist.xlsx")

    bad_file = tmp_path / "corrupt.xls"
    bad_file.write_bytes(b"NOT AN EXCEL FILE")
    with pytest.raises(ExcelInputError):
        detect_excel_format(bad_file)


def test_ooxml_with_xls_extension_detected_and_missing_columns_caught(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Product name", "WrongCol2"])
    ws.append(["Palak", "b"])
    real_xlsx = tmp_path / "temp.xlsx"
    wb.save(real_xlsx)
    wb.close()

    disguised_xls = tmp_path / "disguised.xls"
    disguised_xls.write_bytes(real_xlsx.read_bytes())

    assert detect_excel_format(disguised_xls) == "xlsx"
    with pytest.raises(ExcelInputError, match="Missing required columns"):
        load_excel_sheet(disguised_xls, required_columns=["Product name", "Sale Price"])
