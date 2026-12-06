"""Unit + end-to-end tests. Run with:  python -m pytest -q"""
import copy
import sys
import warnings
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
warnings.filterwarnings("ignore")

from update_products import (DEFAULT_CONFIG, Normalizer, name_score, parse_amount,  # noqa: E402
                             run, to_number, weight_from_text)

PRODUCT_HEADER = ["product_id", "parent_product_name", "child_product_name", "item_code",
                  "price", "mrp_price", "stock", "quantity", "unit", "type", "Category",
                  "Sub-category", "Brand", "Status"]
FARMER_HEADER = ["Product name", "Product Category", "Ordered Quantity", "Delivered Qnty",
                 "Unit", "Cost Price", "Pack Size", "Count of Pack", "Sale Price", "MRP"]
PRODUCTS = [
    ["a", "Yellow Capsicum - Natural", "250", "C1", 69, 70, 0, 250, "gm", "child_product", "Veggies & Fruits", "Salads", "X", "Enabled"],
    ["b", "Yellow Capsicum - Natural", "500", "C2", 125, 130, 2, 500, "gm", "child_product", "Veggies & Fruits", "Salads", "X", "Enabled"],
    ["c", "Palak / Spinach - Natural", "-", "C3", 29, 30, 10, 1, "Bundle", "simple_product", "Veggies & Fruits", "Leafy Vegetables", "X", "Enabled"],
    ["d", "Mango Pickle", "500", "C4", 100, 100, 5, 500, "gm", "child_product", "Groceries", "Pickles", "X", "Enabled"],
    ["e", "Hidden Item Palak", "x", "C5", 1, 1, 1, 1, "Bundle", "simple_product", "Not Used", "Not Used", "X", "Enabled"],
]


@pytest.fixture
def cfg():
    return copy.deepcopy(DEFAULT_CONFIG)


def build(tmp_path, farmer_rows):
    pw = openpyxl.Workbook(); ws = pw.active; ws.append(PRODUCT_HEADER)
    for r in PRODUCTS:
        ws.append(r)
    pp = tmp_path / "products.xlsx"; pw.save(pp)
    fw = openpyxl.Workbook(); fs = fw.active; fs.append(FARMER_HEADER)
    for r in farmer_rows:
        fs.append(r)
    fp = tmp_path / "farmer.xlsx"; fw.save(fp)
    return pp, fp


def cell(path, row, col):
    return openpyxl.load_workbook(path).active.cell(row, col).value


# ---------------- unit tests ----------------
def test_to_number_handles_messy_values():
    assert to_number("₹1,200") == 1200
    assert to_number(" 45 ") == 45
    assert to_number("-") is None and to_number(None) is None and to_number("abc") is None
    assert to_number(2.5) == 2.5


def test_unit_conversion():
    assert parse_amount(0.25, "kg") == ("weight", 250)
    assert parse_amount(250, "250gm") == ("weight", 250)      # odd unit in catalogue
    assert parse_amount(1, "Bundle") == ("bundle", 1)
    assert parse_amount(None, "kg") == (None, None)


def test_weight_range_in_variant_name():
    assert weight_from_text("950 - 1050 gm") == 1000
    assert weight_from_text("1 kg") == 1000
    assert weight_from_text("आधा किलो") is None


def test_matching_ignores_word_order_and_tolerates_typos(cfg):
    n = Normalizer(cfg)
    target = n.clean("Yellow Capsicum - Natural")
    assert name_score(n.clean("Capsicum Yellow"), target) >= 95
    assert name_score(n.clean("Yelow Capsicm"), target) >= 88
    assert name_score(n.clean("Red Capsicum"), target) < 88


# ---------------- end-to-end tests ----------------
def test_end_to_end(tmp_path, cfg):
    pp, fp = build(tmp_path, [
        ["Yelow Capsicm", "Vegetables", 2, 2, "kg", 150, 0.25, 8, 55, 55],       # typo, 250 gm pack
        ["Spinach Palak", "Leafy Vegetables", 5, 5, "Bundle", 20, 1, 5, None, 31],  # reordered, blank price
        ["Dragon Fruit", "Fruits", 1, 1, "kg", 100, 1, 1, 200, 220],             # not in catalogue
        ["Mango Pickle", "Pickles", 3, 3, "Piece", 50, 1, 3, 90, 80],            # sale > MRP
    ])
    out = run(pp, fp, tmp_path / "out", cfg)
    s = {r.f.name: r.status for r in out["results"]}
    assert s == {"Yelow Capsicm": "UPDATED", "Spinach Palak": "UPDATED",
                 "Dragon Fruit": "UNMATCHED", "Mango Pickle": "REVIEW"}
    new = tmp_path / "out" / "products_Updated.xlsx"
    assert [cell(new, 2, c) for c in (5, 6, 7)] == [55, 55, 8]      # price, mrp overwritten; 0 + 8 packs
    assert [cell(new, 3, c) for c in (5, 6, 7)] == [125, 130, 2]    # 500 gm variant untouched
    assert [cell(new, 4, c) for c in (5, 6, 7)] == [29, 31, 15]     # blank price kept; stock 10 + 5
    assert [cell(new, 5, c) for c in (5, 6, 7)] == [100, 100, 5]    # review row not written
    assert [cell(new, 6, c) for c in (5, 6, 7)] == [1, 1, 1]        # "Not Used" never a target
    assert out["summary"]["Integrity check (only price/MRP/stock cells changed)"] == "PASSED"


def test_pack_size_without_variant_goes_to_review(tmp_path, cfg):
    pp, fp = build(tmp_path, [["Yellow Capsicum", "Vegetables", 1, 1, "kg", 1, 1, 1, 100, 110]])
    out = run(pp, fp, tmp_path / "out", cfg)           # 1 kg pack; only 250 gm / 500 gm exist
    assert out["results"][0].status == "REVIEW"
    assert out["changes"] == {}


def test_duplicate_farmer_lines_are_merged(tmp_path, cfg):
    pp, fp = build(tmp_path, [
        ["Palak", "Leafy Vegetables", 5, 5, "Bundle", 20, 1, 5, 29, 30],
        ["Palak", "Leafy Vegetables", 3, 3, "Bundle", 20, 1, 3, 29, 30],
    ])
    out = run(pp, fp, tmp_path / "out", cfg)
    assert cell(tmp_path / "out" / "products_Updated.xlsx", 4, 7) == 18     # 10 + 5 + 3


def test_stock_mode_delivered(tmp_path, cfg):
    cfg["stock_mode"] = "delivered"
    pp, fp = build(tmp_path, [["Yellow Capsicum", "Vegetables", 2, 2, "kg", 150, 0.25, 8, 55, 55]])
    run(pp, fp, tmp_path / "out", cfg)
    assert cell(tmp_path / "out" / "products_Updated.xlsx", 2, 7) == 2      # literal delivered qty


def test_missing_required_column_gives_clear_error(tmp_path, cfg):
    from update_products import SyncError
    pp, fp = build(tmp_path, [])
    wb = openpyxl.load_workbook(fp); wb.active["D1"].value = "Something else"; wb.save(fp)
    with pytest.raises(SyncError):
        run(pp, fp, tmp_path / "out", cfg)