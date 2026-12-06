"""
Streamlit UI for the Farmer Extract -> Product Excel updater.

Run with:   streamlit run app.py
"""
from __future__ import annotations

import copy
import tempfile
import warnings
from pathlib import Path

import pandas as pd
import streamlit as st

from update_products import DEFAULT_CONFIG, SyncError, run

warnings.filterwarnings("ignore")

SAMPLE_PRODUCTS = Path("input/Product_Details_XL.xlsx")
SAMPLE_FARMER = Path("input/Farmer_Extract_XL.xlsx")


def process_files(product_name: str, product_bytes: bytes,
                  farmer_name: str, farmer_bytes: bytes, cfg: dict) -> dict:
    """Run the updater on uploaded bytes. Returns what the UI needs to display."""
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        (td / "in").mkdir()
        p_path = td / "in" / product_name
        f_path = td / "in" / farmer_name
        p_path.write_bytes(product_bytes)
        f_path.write_bytes(farmer_bytes)
        out = run(p_path, f_path, td / "out", cfg)
        summary = out["summary"]
        updated_file = Path(summary["Updated product file"])
        report_file = Path(summary["Report"])
        return {
            "summary": summary,
            "updated_name": updated_file.name,
            "updated_bytes": updated_file.read_bytes(),
            "report_bytes": report_file.read_bytes(),
            "sheets": {k: (v.astype(str) if k == "Summary" else v)         # Summary mixes text/numbers
                       for k, v in pd.read_excel(report_file, sheet_name=None).items()},
        }


def show_table(df: pd.DataFrame) -> None:
    """Full-width table that works on both old and new Streamlit versions."""
    try:
        st.dataframe(df, width="stretch", hide_index=True)
    except TypeError:                                   # older Streamlit
        st.dataframe(df, use_container_width=True, hide_index=True)


def build_config(stock_mode: str, auto: int, review: int, margin: int, excluded: str) -> dict:
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    cfg["stock_mode"] = stock_mode
    cfg["auto_threshold"] = auto
    cfg["review_threshold"] = review
    cfg["ambiguity_margin"] = margin
    cfg["exclude_categories"] = [c.strip() for c in excluded.split(",") if c.strip()]
    return cfg


# --------------------------------------------------------------------------- #
# Page
# --------------------------------------------------------------------------- #
st.set_page_config(page_title="Farmer Extract → Product Updater", page_icon="🥬", layout="wide")
st.title("🥬 Farmer Extract → Product Excel Updater")
st.caption("Upload the Product Excel and the Farmer Extract. The tool matches products, updates "
           "Sale Price, MRP and Stock, and reports anything it is not sure about.")

with st.sidebar:
    st.header("Settings")
    stock_label = st.radio(
        "Stock rule",
        ["Add packs (Delivered ÷ Pack Size)", "Add Delivered Qnty as written"],
        help="The catalogue counts stock per pack. E.g. 2 kg delivered in 0.25 kg packs = +8 packs.")
    stock_mode = "packs" if stock_label.startswith("Add packs") else "delivered"
    with st.expander("Matching thresholds (advanced)"):
        auto = st.slider("Auto-update at or above", 50, 100, DEFAULT_CONFIG["auto_threshold"])
        review = st.slider("Unmatched below", 0, 100, DEFAULT_CONFIG["review_threshold"])
        margin = st.slider("Ambiguity margin (points)", 0, 20, DEFAULT_CONFIG["ambiguity_margin"],
                           help="If the runner-up product is this close, flag for review.")
        excluded = st.text_input("Ignore catalogue categories", ", ".join(DEFAULT_CONFIG["exclude_categories"]))
    st.markdown("**Decision zones**\n\n"
                f"- ≥ {auto} and clear winner → **update**\n"
                f"- {review}–{auto} or close runner-up → **review**\n"
                f"- < {review} → **unmatched**")

col1, col2 = st.columns(2)
with col1:
    product_up = st.file_uploader("1. Product Excel (catalogue)", type=["xlsx", "xls"])
with col2:
    farmer_up = st.file_uploader("2. Farmer Extract Excel", type=["xlsx", "xls"])

use_sample = False
if SAMPLE_PRODUCTS.exists() and SAMPLE_FARMER.exists():
    use_sample = st.checkbox("Use the sample files from the input/ folder instead")

can_run = use_sample or (product_up is not None and farmer_up is not None)
if st.button("▶ Run update", type="primary", disabled=not can_run):
    try:
        if use_sample:
            args = (SAMPLE_PRODUCTS.name, SAMPLE_PRODUCTS.read_bytes(),
                    SAMPLE_FARMER.name, SAMPLE_FARMER.read_bytes())
        else:
            args = (product_up.name, product_up.getvalue(), farmer_up.name, farmer_up.getvalue())
        cfg = build_config(stock_mode, auto, review, margin, excluded)
        with st.spinner("Matching products and updating..."):
            st.session_state["result"] = process_files(*args, cfg)
    except SyncError as e:
        st.session_state.pop("result", None)
        st.error(f"Could not process the files: {e}")
    except Exception as e:                                    # never show a raw traceback to the user
        st.session_state.pop("result", None)
        st.error(f"Unexpected error: {type(e).__name__}: {e}")

res = st.session_state.get("result")
if res:
    s = res["summary"]
    st.success("Done. The integrity check passed: only Sale Price, MRP and Stock cells were changed.")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Updated", s["Updated"])
    m2.metric("Needs review", s["Needs manual review"])
    m3.metric("Unmatched", s["Unmatched (additional products)"])
    m4.metric("Farmer lines read", s["Farmer lines read"])

    d1, d2 = st.columns(2)
    d1.download_button("⬇ Download updated Product Excel", res["updated_bytes"],
                       file_name=res["updated_name"],
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    d2.download_button("⬇ Download full report", res["report_bytes"], file_name="Update_Report.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    sheets = res["sheets"]
    tabs = st.tabs(["✅ Updated", "⚠️ Needs review", "❓ Unmatched", "📝 Warnings", "📊 Summary"])
    notes = {
        "Updated": "These rows were written to the catalogue (old → new values shown).",
        "Needs Review": "Nothing was written for these. Check the reason, then fix manually.",
        "Unmatched": "Not found in the catalogue. Create them as new products or ignore.",
        "Warnings": "Notes such as a blank price being kept or a pack matched approximately.",
        "Summary": "Run details and the settings used.",
    }
    for tab, name in zip(tabs, ["Updated", "Needs Review", "Unmatched", "Warnings", "Summary"]):
        with tab:
            df = sheets.get(name, pd.DataFrame())
            st.caption(notes[name])
            if df.empty:
                st.info("Nothing here.")
            else:
                show_table(df)
else:
    st.info("Upload both files (or tick the sample option) and press **Run update**.")