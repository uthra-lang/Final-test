"""
Streamlit front-end for the Input Analyzation pipeline.

Run with:  streamlit run streamlit_app.py

This solves the FileNotFoundError you saw: input_analyzation.py's CONFIG has
hardcoded absolute paths that only exist in a local/sandbox filesystem. On
Streamlit Cloud there is no such file, so pd.read_excel(...) fails at open().
This wrapper instead takes files via st.file_uploader, saves them to a temp
folder that *does* exist at runtime, builds a cfg dict pointing at those temp
paths, and calls input_analyzation.main(cfg).
"""

import os
import tempfile
from datetime import date

import streamlit as st

import input_analyzation as ia

st.set_page_config(page_title="Input Analyzation", layout="centered")
st.title("Input Analyzation Pipeline")

region = st.selectbox("Region", ["MY", "SG", "PH"])

st.subheader("Required files")
content_file = st.file_uploader("Content File (.xlsx)", type="xlsx")
inventory_file = st.file_uploader(f"Inventory File - {region} (.xlsx)", type="xlsx")
ecom_file = st.file_uploader("Ecom / zeCOM Tracking File (.xlsx)", type="xlsx")
lazada_sc_file = st.file_uploader("Lazada SC Report (.xlsx)", type="xlsx")
shopee_zip = st.file_uploader("Shopee Mass-Update ZIP (.zip)", type="zip")
zalora_sc_file = st.file_uploader("Zalora SC Report (.xlsx)", type="xlsx")

tiktok_active_file = None
tiktok_inactive_file = None
if region == "MY":
    tiktok_active_file = st.file_uploader("TikTok SC Report - Active (.xlsx)", type="xlsx")
    tiktok_inactive_file = st.file_uploader("TikTok SC Report - Inactive (.xlsx)", type="xlsx")

run = st.button("Run pipeline")

if run:
    required = [content_file, ecom_file, lazada_sc_file, shopee_zip, zalora_sc_file]
    if region == "MY":
        required += [tiktok_active_file, tiktok_inactive_file]
    if any(f is None for f in required):
        st.error("Please upload all required files for this region before running.")
        st.stop()

    tmp_dir = tempfile.mkdtemp(prefix="input_analyzation_")

    def save(uploaded_file):
        if uploaded_file is None:
            return None
        path = os.path.join(tmp_dir, uploaded_file.name)
        with open(path, "wb") as f:
            f.write(uploaded_file.getbuffer())
        return path

    cfg = dict(ia.CONFIG)  # start from defaults, override with uploaded paths
    cfg["region"] = region
    cfg["content_file"] = save(content_file)
    cfg["inventory_file"] = {"MY": None, "SG": None, "PH": None}
    cfg["inventory_file"][region] = save(inventory_file)
    cfg["ecom_file"] = save(ecom_file)
    cfg["ecom_sheet"] = dict(ia.CONFIG["ecom_sheet"])  # keep sheet-name map as-is
    cfg["lazada_sc_file"] = save(lazada_sc_file)
    cfg["shopee_zip"] = save(shopee_zip)
    cfg["zalora_sc_file"] = save(zalora_sc_file)
    cfg["tiktok_active_file"] = save(tiktok_active_file)
    cfg["tiktok_inactive_file"] = save(tiktok_inactive_file)
    cfg["output_file"] = os.path.join(tmp_dir, "GED_Input_Analyzation_output.xlsx")
    cfg["execution_date"] = date.today()

    with st.spinner("Running pipeline... this can take a few minutes on large files."):
        try:
            output_path = ia.main(cfg)
        except Exception as e:
            st.exception(e)
            st.stop()

    st.success("Done!")
    with open(output_path, "rb") as f:
        st.download_button(
            "Download output workbook",
            data=f.read(),
            file_name=os.path.basename(output_path),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
