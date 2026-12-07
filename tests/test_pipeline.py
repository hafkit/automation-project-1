"""
Comprehensive automated test suite for the Product Catalogue Updater.
Covers stock math, price replacement, fuzzy matching, ambiguity detection,
attribute validation, missing/invalid values, duplicate conflicts, rerun
protection, and real output Excel workbook verification.
"""

from __future__ import annotations

import sys
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import config
from src.main import run_pipeline


def _write_xlsx(path: Path, sheet_name: str, df: pd.DataFrame) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    return path


def _sample_catalogue_df() -> pd.DataFrame:
    return pd.DataFrame([
        {
            "product_id": "101",
            "parent_product_name": "Yellow Capsicum - Natural",
            "child_product_name": "250 gm",
            "item_code": "ITEM101",
            "price": 69,
            "mrp_price": 70,
            "stock": 5,
            "quantity": 250,
            "unit": "gm",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Salads",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "product_id": "102",
            "parent_product_name": "Yellow Capsicum - Natural",
            "child_product_name": "500 gm",
            "item_code": "ITEM102",
            "price": 125,
            "mrp_price": 130,
            "stock": 10,
            "quantity": 500,
            "unit": "gm",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Salads",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "product_id": "103",
            "parent_product_name": "Raw Banana (For Curry) - Natural",
            "child_product_name": "1 pc",
            "item_code": "ITEM103",
            "price": 25,
            "mrp_price": 25,
            "stock": 3,
            "quantity": 1,
            "unit": "Piece",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Vegetables",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "product_id": "104",
            "parent_product_name": "Papaya",
            "child_product_name": "950 - 1050 gm",
            "item_code": "ITEM104",
            "price": 55,
            "mrp_price": 60,
            "stock": 2,
            "quantity": 1,
            "unit": "Piece",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Fruits",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "product_id": "105",
            "parent_product_name": "Rose Apple/Panneer - Natural",
            "child_product_name": "500 gm",
            "item_code": "ITEM105",
            "price": 145,
            "mrp_price": 150,
            "stock": 4,
            "quantity": 500,
            "unit": "gm",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Fruits",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "product_id": "106",
            "parent_product_name": "Green Apple - Fresh",
            "child_product_name": "500 gm",
            "item_code": "ITEM106",
            "price": 160,
            "mrp_price": 180,
            "stock": 8,
            "quantity": 500,
            "unit": "gm",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Fruits",
            "Brand": "FarmA",
            "Status": "Enabled",
        },
        {
            "product_id": "107",
            "parent_product_name": "Green Apples - Organic",
            "child_product_name": "500 gm",
            "item_code": "ITEM107",
            "price": 165,
            "mrp_price": 185,
            "stock": 6,
            "quantity": 500,
            "unit": "gm",
            "type": "child_product",
            "Category": "Veggies & Fruits",
            "Sub-category": "Fruits",
            "Brand": "FarmB",
            "Status": "Enabled",
        },
    ])


def test_stock_increment_price_replace_and_column_preservation(tmp_path: Path):
    """Verify price/MRP replacement, stock addition, column/row preservation, and fuzzy variations."""
    cat_df = _sample_catalogue_df()
    # Shuffle catalogue columns & use non-default sheet name to verify schema-agnostic loading
    shuffled_cols = list(reversed(cat_df.columns.tolist()))
    cat_path = _write_xlsx(tmp_path / "cat.xlsx", "InventorySheet", cat_df[shuffled_cols])

    farmer_df = pd.DataFrame([
        {
            "Product name": "  Yelow Capsicm!! ",  # spelling variation + punctuation
            "Product Category": "Vegetables",
            "Delivered Qnty": 4,
            "Unit": "kg",
            "Pack Size": 0.25,                   # 250 gm -> matches 101, not 102
            "Sale Price": 55,
            "MRP": 58,
        },
        {
            "Product name": "Banana Raw",        # reversed word order
            "Product Category": "Vegetables",
            "Delivered Qnty": 7,
            "Unit": "Piece",
            "Pack Size": 1,
            "Sale Price": 21,
            "MRP": 25,
        },
        {
            "Product name": "Papayas",           # plural variation
            "Product Category": "Fruits",
            "Delivered Qnty": 5,
            "Unit": "kg",
            "Pack Size": 1,
            "Sale Price": 50,
            "MRP": 55,
        },
        {
            "Product name": "Cauliflower, 1 pc", # unmatched
            "Product Category": "Vegetables",
            "Delivered Qnty": 3,
            "Unit": "Piece",
            "Pack Size": 1,
            "Sale Price": 40,
            "MRP": 45,
        },
    ])
    farmer_path = _write_xlsx(tmp_path / "farmer.xlsx", "ExtractData", farmer_df)
    out_dir = tmp_path / "out"

    res = run_pipeline(cat_path, farmer_path, output_dir=out_dir)
    assert res["status"] == "SUCCESS"
    assert res["updated_products"] == 3
    assert res["unmatched"] == 1
    assert res["total_stock_added"] == 16  # 4 + 7 + 5

    updated = pd.read_excel(out_dir / config.UPDATED_CATALOGUE_FILE)
    assert list(updated.columns) == shuffled_cols
    assert len(updated) == len(cat_df)  # no new rows inserted

    row_101 = updated[updated["product_id"] == 101].iloc[0]
    assert row_101["price"] == 55
    assert row_101["mrp_price"] == 58
    assert row_101["stock"] == 9          # 5 + 4
    assert row_101["item_code"] == "ITEM101"
    assert row_101["Brand"] == "Sudh Desi"

    # 500gm Yellow Capsicum must remain untouched
    row_102 = updated[updated["product_id"] == 102].iloc[0]
    assert row_102["price"] == 125
    assert row_102["stock"] == 10

    row_103 = updated[updated["product_id"] == 103].iloc[0]
    assert row_103["price"] == 21
    assert row_103["stock"] == 10         # 3 + 7

    row_104 = updated[updated["product_id"] == 104].iloc[0]
    assert row_104["price"] == 50
    assert row_104["mrp_price"] == 55
    assert row_104["stock"] == 7          # 2 + 5

    wb_rep = openpyxl.load_workbook(out_dir / config.MATCHING_REPORT_FILE)
    assert "All_Results" in wb_rep.sheetnames
    assert wb_rep["All_Results"].max_row == 1 + len(farmer_df)
    assert "Catalogue_Status" in wb_rep.sheetnames
    assert wb_rep["Catalogue_Status"].max_row == 1 + len(cat_df)


def test_ambiguity_and_pack_mismatch_not_auto_updated(tmp_path: Path):
    """Verify ambiguous matches and pack-size mismatches route to Manual_Review and do not update."""
    cat_df = _sample_catalogue_df()
    cat_path = _write_xlsx(tmp_path / "cat.xlsx", "Product Details", cat_df)

    farmer_df = pd.DataFrame([
        {
            "Product name": "Green Apple",       # ties between 106 ("Green Apple - Fresh") and 107 ("Green Apples - Organic")
            "Product Category": "Fruits",
            "Delivered Qnty": 10,
            "Unit": "kg",
            "Pack Size": 0.5,
            "Sale Price": 150,
            "MRP": 170,
        },
        {
            "Product name": "Rose Apple",        # 0.25 kg vs 0.5 kg catalogue
            "Product Category": "Fruits",
            "Delivered Qnty": 2,
            "Unit": "kg",
            "Pack Size": 0.25,
            "Sale Price": 45,
            "MRP": 50,
        },
    ])
    farmer_path = _write_xlsx(tmp_path / "farmer.xlsx", "Farmer Extract", farmer_df)
    out_dir = tmp_path / "out"

    res = run_pipeline(cat_path, farmer_path, output_dir=out_dir)
    assert res["auto_matched"] == 0
    assert res["manual_review"] == 2
    assert res["updated_products"] == 0

    updated = pd.read_excel(out_dir / config.UPDATED_CATALOGUE_FILE)
    assert updated.loc[updated["product_id"] == 105, "stock"].iloc[0] == 4
    assert updated.loc[updated["product_id"] == 106, "stock"].iloc[0] == 8
    assert updated.loc[updated["product_id"] == 107, "stock"].iloc[0] == 6


def test_missing_invalid_values_and_duplicate_farmer_conflicts(tmp_path: Path):
    """Verify missing prices, negative quantities, and conflicting duplicates are safely flagged."""
    cat_df = _sample_catalogue_df()
    cat_path = _write_xlsx(tmp_path / "cat.xlsx", "Product Details", cat_df)

    farmer_df = pd.DataFrame([
        {
            "Product name": "Papaya",            # Blank Sale Price -> must NOT become 0
            "Product Category": "Fruits",
            "Delivered Qnty": 3,
            "Unit": "kg",
            "Pack Size": 1,
            "Sale Price": None,
            "MRP": 55,
        },
        {
            "Product name": "Raw Banana",        # Negative delivered qty -> blocked
            "Product Category": "Vegetables",
            "Delivered Qnty": -2,
            "Unit": "Piece",
            "Pack Size": 1,
            "Sale Price": 20,
            "MRP": 25,
        },
        {
            "Product name": "Yellow Capsicum",   # Conflicting duplicate entries
            "Product Category": "Vegetables",
            "Delivered Qnty": 2,
            "Unit": "kg",
            "Pack Size": 0.25,
            "Sale Price": 55,
            "MRP": 55,
        },
        {
            "Product name": "Yellow Capsicum",
            "Product Category": "Vegetables",
            "Delivered Qnty": 3,
            "Unit": "kg",
            "Pack Size": 0.25,
            "Sale Price": 62,
            "MRP": 65,
        },
        {
            "Product name": "",                  # Missing product name
            "Product Category": "Vegetables",
            "Delivered Qnty": 1,
            "Unit": "Piece",
            "Pack Size": 1,
            "Sale Price": 10,
            "MRP": 10,
        },
    ])
    farmer_path = _write_xlsx(tmp_path / "farmer.xlsx", "Farmer Extract", farmer_df)
    out_dir = tmp_path / "out"

    res = run_pipeline(cat_path, farmer_path, output_dir=out_dir)
    assert res["updated_products"] == 0
    assert res["manual_review"] == 5
    assert res["data_error_issues"] >= 4

    updated = pd.read_excel(out_dir / config.UPDATED_CATALOGUE_FILE)
    assert updated.loc[updated["product_id"] == 104, "price"].iloc[0] == 55  # untouched, NOT 0
    assert updated.loc[updated["product_id"] == 103, "stock"].iloc[0] == 3   # untouched, NOT 1
    assert updated.loc[updated["product_id"] == 101, "stock"].iloc[0] == 5   # untouched


def test_rerun_protection_prevents_duplicate_stock_addition(tmp_path: Path):
    """Verify running the same files twice skips stock addition unless --force is passed."""
    cat_df = _sample_catalogue_df()
    cat_path = _write_xlsx(tmp_path / "cat.xlsx", "Product Details", cat_df)
    farmer_df = pd.DataFrame([
        {
            "Product name": "Papaya",
            "Product Category": "Fruits",
            "Delivered Qnty": 5,
            "Unit": "kg",
            "Pack Size": 1,
            "Sale Price": 55,
            "MRP": 55,
        },
    ])
    farmer_path = _write_xlsx(tmp_path / "farmer.xlsx", "Farmer Extract", farmer_df)
    out_dir = tmp_path / "out"

    first = run_pipeline(cat_path, farmer_path, output_dir=out_dir)
    assert first["status"] == "SUCCESS"
    assert pd.read_excel(out_dir / config.UPDATED_CATALOGUE_FILE).loc[3, "stock"] == 7

    # Second run on identical files must be blocked
    second = run_pipeline(cat_path, farmer_path, output_dir=out_dir)
    assert second["status"] == "SKIPPED_DUPLICATE_RUN"
    assert pd.read_excel(out_dir / config.UPDATED_CATALOGUE_FILE).loc[3, "stock"] == 7

    # Even if updated catalogue is fed back in with the SAME Farmer Extract, still blocked
    third = run_pipeline(out_dir / config.UPDATED_CATALOGUE_FILE, farmer_path, output_dir=out_dir)
    assert third["status"] == "SKIPPED_DUPLICATE_RUN"


def test_real_deliverables_open_cleanly():
    """Verify the generated deliverables in output/ open cleanly with openpyxl and contain required sheets."""
    cat_out = config.OUTPUT_DIR / config.UPDATED_CATALOGUE_FILE
    rep_out = config.OUTPUT_DIR / config.MATCHING_REPORT_FILE

    assert cat_out.exists()
    assert rep_out.exists()

    wb_cat = openpyxl.load_workbook(cat_out)
    assert len(wb_cat.sheetnames) >= 1
    ws_cat = wb_cat.active
    assert ws_cat.max_row == 815  # 1 header + 814 catalogue rows

    wb_rep = openpyxl.load_workbook(rep_out)
    expected_sheets = {
        "Successfully Matched",
        "Manual_Review",
        "Unmatched_Products",
        "Data_Quality_Issues",
        "Summary",
    }
    assert expected_sheets.issubset(set(wb_rep.sheetnames))


def test_child_variant_and_parenthetical_descriptor_matching(tmp_path: Path):
    """Verify matching works when distinguishing variants sit in child_product_name or descriptors."""
    cat_df = pd.DataFrame([
        {
            "product_id": "201",
            "parent_product_name": "Millet Flours (Unpolished Natural Millets)",
            "child_product_name": "Little",
            "item_code": "M1",
            "price": 80,
            "mrp_price": 80,
            "stock": 10,
            "quantity": 500,
            "unit": "gm",
            "type": "child_product",
            "Category": "Groceries",
            "Sub-category": "Flours",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "product_id": "202",
            "parent_product_name": "Millet Flours (Unpolished Natural Millets)",
            "child_product_name": "Foxtail",
            "item_code": "M2",
            "price": 70,
            "mrp_price": 70,
            "stock": 10,
            "quantity": 500,
            "unit": "gm",
            "type": "child_product",
            "Category": "Groceries",
            "Sub-category": "Flours",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
        {
            "product_id": "203",
            "parent_product_name": "Desi / Native Tomatoes.",
            "child_product_name": "एक किलो =>",
            "item_code": "T1",
            "price": 45,
            "mrp_price": 50,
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
            "product_id": "204",
            "parent_product_name": "Millet Noodles (with Masala)",
            "child_product_name": "kodo",
            "item_code": "N1",
            "price": 109,
            "mrp_price": 110,
            "stock": 1,
            "quantity": 200,
            "unit": "gm",
            "type": "child_product",
            "Category": "Ready to Cook",
            "Sub-category": "Ready To Cook",
            "Brand": "Sudh Desi",
            "Status": "Enabled",
        },
    ])
    cat_path = _write_xlsx(tmp_path / "cat.xlsx", "Product Details", cat_df)
    farmer_df = pd.DataFrame([
        {
            "Product name": "Little Millet Flour",
            "Product Category": "Groceries",
            "Delivered Qnty": 3,
            "Unit": "kg",
            "Pack Size": 0.5,
            "Sale Price": 82,
            "MRP": 85,
        },
        {
            "Product name": "Desi Tomatoes",
            "Product Category": "Vegetables",
            "Delivered Qnty": 5,
            "Unit": "kg",
            "Pack Size": 1,
            "Sale Price": 42,
            "MRP": 48,
        },
        {
            "Product name": "Kodo Millet Noodles",
            "Product Category": "Ready to Cook",
            "Delivered Qnty": 4,
            "Unit": "gm",
            "Pack Size": 200,
            "Sale Price": 105,
            "MRP": 110,
        },
    ])
    farmer_path = _write_xlsx(tmp_path / "farmer.xlsx", "Farmer Extract", farmer_df)
    out_dir = tmp_path / "out"

    res = run_pipeline(cat_path, farmer_path, output_dir=out_dir)
    assert res["status"] == "SUCCESS"
    assert res["auto_matched"] == 3
    assert res["updated_products"] == 3

    updated = pd.read_excel(out_dir / config.UPDATED_CATALOGUE_FILE)
    assert updated.loc[updated["product_id"] == 201, "stock"].iloc[0] == 13
    assert updated.loc[updated["product_id"] == 201, "price"].iloc[0] == 82
    assert updated.loc[updated["product_id"] == 202, "stock"].iloc[0] == 10  # Foxtail untouched
    assert updated.loc[updated["product_id"] == 203, "stock"].iloc[0] == 25
    assert updated.loc[updated["product_id"] == 204, "stock"].iloc[0] == 5

