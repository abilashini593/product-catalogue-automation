"""Tests for intelligent fuzzy product matching and ambiguity detection."""

import pandas as pd

from src.product_matcher import ProductMatcher
from src.validator import validate_farmer_record


def _make_catalogue() -> pd.DataFrame:
    rows = [
        {
            "_excel_row": 2,
            "product_id": "P1",
            "parent_product_name": "Green Capsicum - Natural",
            "child_product_name": "आधा किलो",
            "item_code": "ITEM001",
            "price": 60,
            "mrp_price": 70,
            "stock": 50,
            "quantity": 500,
            "unit": "gm",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Vegetables",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "_excel_row": 3,
            "product_id": "P2",
            "parent_product_name": "Organic Red Tomato",
            "child_product_name": "एक किलो",
            "item_code": "ITEM002",
            "price": 40,
            "mrp_price": 45,
            "stock": 20,
            "quantity": 1,
            "unit": "kg",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Vegetables",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "_excel_row": 4,
            "product_id": "P3",
            "parent_product_name": "Gongura Leaves - Natural",
            "child_product_name": "-",
            "item_code": "ITEM003",
            "price": 30,
            "mrp_price": 30,
            "stock": 10,
            "quantity": 1,
            "unit": "Bundle",
            "type": "simple_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Leafy Vegetables",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "_excel_row": 5,
            "product_id": "P4",
            "parent_product_name": "Kanji Traditional Drink (Beetroot)",
            "child_product_name": "250 ml",
            "item_code": "ITEM004",
            "price": 99,
            "mrp_price": 120,
            "stock": 5,
            "quantity": 250,
            "unit": "ml",
            "type": "child_product",
            "Category": "Ready to Eat",
            "Sub-category": "Drinks",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "_excel_row": 6,
            "product_id": "P5",
            "parent_product_name": "Desi Cow Ghee - Bilona",
            "child_product_name": "500 ml",
            "item_code": "ITEM005",
            "price": 1100,
            "mrp_price": 1200,
            "stock": 10,
            "quantity": 500,
            "unit": "ml",
            "type": "child_product",
            "Category": "Dairy Products",
            "Sub-category": "All Products",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "_excel_row": 7,
            "product_id": "P6",
            "parent_product_name": "Desi Cow Ghee - Traditional",
            "child_product_name": "500 ml",
            "item_code": "ITEM006",
            "price": 1150,
            "mrp_price": 1250,
            "stock": 12,
            "quantity": 500,
            "unit": "ml",
            "type": "child_product",
            "Category": "Dairy Products",
            "Sub-category": "All Products",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "_excel_row": 8,
            "product_id": "P7",
            "parent_product_name": "Turmeric Powder - Natural",
            "child_product_name": "200 gm",
            "item_code": "ITEM007",
            "price": 110,
            "mrp_price": 120,
            "stock": 15,
            "quantity": 200,
            "unit": "gm",
            "type": "child_product",
            "Category": "Groceries",
            "Sub-category": "Spices-Masala",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
    ]
    return pd.DataFrame(rows)


def _match_one(matcher: ProductMatcher, farmer_row: dict):
    val = validate_farmer_record(farmer_row)
    assert val.is_valid
    return matcher.match(farmer_row, val.delivered_qty, val.pack_size, val.unit_info)


def test_exact_product_name_match():
    matcher = ProductMatcher(_make_catalogue())
    res = _match_one(
        matcher,
        {
            "Product name": "Green Capsicum",
            "Product Category": "Vegetables",
            "Delivered Qnty": 5,
            "Unit": "kg",
            "Pack Size": 0.5,
            "Sale Price": 65,
            "MRP": 75,
        },
    )
    assert res.status == "MATCHED"
    assert res.best_candidate.entry.product_id == "P1"
    assert res.best_candidate.score >= 90.0
    assert res.best_candidate.stock_to_add == 10


def test_different_word_sequence_match():
    matcher = ProductMatcher(_make_catalogue())
    res1 = _match_one(
        matcher,
        {
            "Product name": "Capsicum Green",
            "Product Category": "Vegetables",
            "Delivered Qnty": 2,
            "Unit": "kg",
            "Pack Size": 0.5,
            "Sale Price": 65,
            "MRP": 75,
        },
    )
    assert res1.status == "MATCHED"
    assert res1.best_candidate.entry.product_id == "P1"

    res2 = _match_one(
        matcher,
        {
            "Product name": "Red Tomato Organic",
            "Product Category": "Vegetables",
            "Delivered Qnty": 10,
            "Unit": "kg",
            "Pack Size": 1,
            "Sale Price": 42,
            "MRP": 48,
        },
    )
    assert res2.status == "MATCHED"
    assert res2.best_candidate.entry.product_id == "P2"


def test_minor_spelling_difference_identifies_match():
    matcher = ProductMatcher(_make_catalogue())
    res = _match_one(
        matcher,
        {
            "Product name": "Turmaric Powdr",
            "Product Category": "Groceries",
            "Delivered Qnty": 2,
            "Unit": "kg",
            "Pack Size": 0.2,
            "Sale Price": 115,
            "MRP": 125,
        },
    )
    assert res.status in {"MATCHED", "MANUAL_REVIEW"}
    assert res.best_candidate is not None
    assert res.best_candidate.entry.product_id == "P7"
    assert res.best_candidate.score >= 75.0


def test_two_similar_catalogue_products_flagged_ambiguous():
    matcher = ProductMatcher(_make_catalogue())
    res = _match_one(
        matcher,
        {
            "Product name": "Desi Cow Ghee",
            "Product Category": "Dairy Products",
            "Delivered Qnty": 5,
            "Unit": "ltr",
            "Pack Size": 0.5,
            "Sale Price": 1120,
            "MRP": 1220,
        },
    )
    assert res.status == "MANUAL_REVIEW"
    assert len(res.candidates) >= 2
    ids = {c.entry.product_id for c in res.candidates}
    assert {"P5", "P6"}.issubset(ids)


def test_unmatched_and_no_generic_word_false_positive():
    matcher = ProductMatcher(_make_catalogue())
    res_cauli = _match_one(
        matcher,
        {
            "Product name": "Cauliflower, 1 pc",
            "Product Category": "Vegetables",
            "Delivered Qnty": 4,
            "Unit": "Piece",
            "Pack Size": 1,
            "Sale Price": 55,
            "MRP": 55,
        },
    )
    assert res_cauli.status == "UNMATCHED"

    res_mint = _match_one(
        matcher,
        {
            "Product name": "Mint Leaves",
            "Product Category": "Leafy Vegetables",
            "Delivered Qnty": 2,
            "Unit": "Bundle",
            "Pack Size": 1,
            "Sale Price": 35,
            "MRP": 35,
        },
    )
    assert res_mint.status == "UNMATCHED"

    res_beet = _match_one(
        matcher,
        {
            "Product name": "Beetroot Ooty",
            "Product Category": "Vegetables",
            "Delivered Qnty": 1.5,
            "Unit": "kg",
            "Pack Size": 0.5,
            "Sale Price": 59,
            "MRP": 60,
        },
    )
    assert res_beet.status == "UNMATCHED"


def test_exact_product_id_preferred():
    matcher = ProductMatcher(_make_catalogue())
    res = _match_one(
        matcher,
        {
            "product_id": "P2",
            "Product name": "Tomato",
            "Product Category": "Vegetables",
            "Delivered Qnty": 3,
            "Unit": "kg",
            "Pack Size": 1,
            "Sale Price": 44,
            "MRP": 50,
        },
    )
    assert res.status == "MATCHED"
    assert res.best_candidate.entry.product_id == "P2"
    assert res.best_candidate.match_method == "exact_product_id"
