"""
Input Analyzation Pipeline
===========================
Implements the "Master Prompt - Input Analyzation" logic:
  1. Populate Base Data (Color No / EAN) from the Content File
  2. Populate Launch Info (dates + Lazada/Shopee/Zalora/TikTok flags + RRP) from the Ecom
     tracking file (zeCOM_Tracking_File)
  3. Quantity calculation from the region inventory file
  4. Marketplace status calculation (Lazada / Shopee / Zalora / TikTok) against each
     Seller-Center report, using the General Status Priority (SC report > NO/OFF >
     Future Launch > No Stock Listing > To List)
  5. Build the "Input" worksheet (records still "To List"), with Missing Details /
     Dual-Size / Invalid-Size / Socks validation
  6. Write everything back into two worksheets: "Input Analyzation" and "Input",
     then rename the workbook's summary sheet per region.

HOW TO USE
----------
1. Edit the CONFIG block below (file paths + REGION).
2. Run:  python input_analyzation.py
   Add --inspect to just dump header rows of the Ecom tracking file for a region so you
   can double check the ECOM_COLUMNS mapping before running for real.
3. Output workbook is written to CONFIG["output_file"].

IMPORTANT / PLEASE VERIFY BEFORE TRUSTING THE OUTPUT
------------------------------------------------------
* The provided file set only fully supports the **MY** region end-to-end (Content file +
  PUMA_MY inventory + zeCOM "MY" sheet + Lazada/Zalora/TikTok SC reports + Shopee ZIP).
  The zeCOM tracking file only has "MY" and "SG" data sheets — there is no "PH" sheet /
  PIM file in this upload batch, and there is no SG or PH *inventory* file, so:
    - SG can be run for statuses/launch info, but Quantity will default to 0 unless you
      supply an SG inventory file (RETAIL_PROD + QTY columns) in CONFIG.
    - PH cannot be run until a PH Ecom source (matched on "PIM Article#") and a PH
      inventory file (EAN + Avail_Qty) are supplied.
* Two fields referenced by the prompt for "Missing Details" — "Regional Display Name
  (English)" (Title) and "Long Description (English)" — do not exist in the uploaded
  Content_file (it only has 13 technical columns: Color_No, EAN, UPC, sizes, divisions,
  etc). The script looks for those columns by name and will WARN + skip that specific
  check (never silently mark everything "Missing") if they aren't found. If your real
  content file has them under different names, add them to CONTENT_COLUMN_ALIASES below.
"""

import os
import re
import sys
import zipfile
import shutil
import warnings
from datetime import datetime, date
from calendar import monthrange

import pandas as pd
import numpy as np

warnings.filterwarnings("ignore")

# ============================================================================
# CONFIG - EDIT ME
# ============================================================================
CONFIG = {
    "region": "MY",  # "MY" | "SG" | "PH"

    "content_file": "/mnt/user-data/uploads/Content_file_11_06_2026.xlsx",
    "content_sheet": "content",

    # Inventory file per region (set the ones you have, leave None otherwise -> Qty=0)
    "inventory_file": {
        "MY": "/mnt/user-data/uploads/PUMA_MY_B2C_Channel_Inventory_01_07_2026.xlsx",
        "SG": None,
        "PH": None,
    },
    "inventory_sheet": "Sheet1",

    # Ecom / launch-date / RRP tracking file
    "ecom_file": "/mnt/user-data/uploads/zeCOM_Tracking_File_11_06.xlsx",
    "ecom_sheet": {"MY": "MY", "SG": "SG", "PH": None},   # PH sheet not supplied

    # Seller Center reports
    "lazada_sc_file": "/mnt/user-data/uploads/pricestock300163185538export1782747641974_0629-23-40-41_Lazada_SC.xlsx",
    "shopee_zip": "/mnt/user-data/uploads/mass_update_sales_info_341487315_20260630120838.zip",
    "zalora_sc_file": "/mnt/user-data/uploads/SellerStatusTemplate_2026-07-01T103623_0800_Zalora_SC.xlsx",
    "tiktok_active_file": "/mnt/user-data/uploads/Tiktoksellercenter_batchedit_20260630_sales_information_template_Active.xlsx",
    "tiktok_inactive_file": "/mnt/user-data/uploads/Tiktoksellercenter_batchedit_20260630_sales_information_template_Inactive.xlsx",

    "output_file": "/mnt/user-data/outputs/GED_Input_Analyzation_output.xlsx",

    # Dynamic execution context (leave as-is for a live run)
    "execution_date": date.today(),
}

SHEET_TITLE_BY_REGION = {
    "SG": "GED Input Analyzation – SG",
    "MY": "GED Input Analyzation – MY",
    "PH": "GED Input Analyzation – PH",
}

# ============================================================================
# Ecom tracking file column map (0-indexed columns), header row = 3 (0-indexed),
# data starts at row 4 (0-indexed) -> confirmed by inspecting the real workbook.
# ============================================================================
ECOM_COLUMNS = {
    "MY": {
        "header_row": 3,
        "key": 2,                              # Style# (matches Content "Color No")
        "shopee_lazada_dates": 21,              # 'Shopee & Lazada Launch Dates'
        "tiktok_zalora_dates": 20,              # 'Tiktok & Zalora Launch Dates'
        "lazada": 23,
        "shopee": 24,
        "zalora": 25,                           # 'Zalora MP'
        "tiktok": 26,
        "rrp": 48,                              # 'MY RRP' under 'LAZADA, ZALORA & TIKTOK ONLY'
    },
    "SG": {
        "header_row": 3,
        "key": 3,                               # 'STYLE#'
        "shopee_lazada_dates": 19,              # single 'Launch Dates' col (SG has no split col)
        "tiktok_zalora_dates": 19,
        "lazada": 22,
        "shopee": 23,
        "zalora": 24,
        "tiktok": 25,
        "rrp": 49,                              # 'SG RRP' under 'BAU'
    },
    "PH": None,  # not available in this upload batch - fill in once PH source is provided
}

# Content file column aliases (helps if header text varies slightly)
CONTENT_COLUMN_ALIASES = {
    "color_no": ["Color_No", "Color No"],
    "ean": ["EAN"],
    "print_size": ["Print Size Code (UK)"],
    "division": ["Product Division"],
    "title": ["Regional Display Name (English)", "Title"],
    "long_desc": ["Long Description (English)", "Long Desc"],
}

INVENTORY_COLUMNS = {
    "MY": {"key_col": "Style", "qty_col": "QtyAvailable"},
    "SG": {"key_col": "RETAIL_PROD", "qty_col": "QTY"},
    "PH": {"key_col": "EAN", "qty_col": "Avail_Qty", "via_content_color": True},
}

SIZE_REPLACEMENTS = {
    "46240": "6-8", "46335": "9-11", "41974": "1-12", "46054": "1-2",
    "46178": "5-6", "46115": "3-4", "46145": "3-5", "46065": "12-2",
    "46366": "10-12", "46364": "8-12",
}

DUAL_SIZES = {
    "S/M", "L/XL", "M/L", "XXS/S", "XS/S", "S/S", "M/S", "L/S", "XL/S", "XXL/S",
    "XXS/L", "XS/L", "S/L", "L/L", "XL/L", "XXL/L", "8/S", "10/S", "12/S", "14/S",
    "16/S", "18/S", "6/L", "8/L", "10/L", "12/L", "6/S", "14/L", "16/L", "18/L",
}

SOCKS_ACCEPTED_SIZES = {"2.5-5", "6-8", "9-11"}

INVALID_SIZES = {
    "12-2", "1-12", "10-11", "9-11.5", "12-1.5", "12-1½", "9-1.5", "1-2",
    "5-6", "3-4", "3-5", "10-12", "8-12",
}


# ============================================================================
# Helpers
# ============================================================================
def read_excel_any(path, sheet_name=0, header=None, nrows=None):
    """Robust excel reader - calamine handles malformed workbook metadata that
    trips up openpyxl on some seller-center exports."""
    try:
        return pd.read_excel(path, sheet_name=sheet_name, header=header,
                              engine="calamine", nrows=nrows)
    except Exception:
        return pd.read_excel(path, sheet_name=sheet_name, header=header,
                              engine="openpyxl", nrows=nrows)


def find_col(df_columns, aliases):
    cols_lower = {str(c).strip().lower(): c for c in df_columns}
    for alias in aliases:
        key = alias.strip().lower()
        if key in cols_lower:
            return cols_lower[key]
    return None


def underscore_before_last2(value):
    """ABC12345 -> ABC123_45  (keeps leading zeros, no dash removal)"""
    if value is None:
        return None
    s = str(value).strip()
    if len(s) < 2:
        return s
    if "_" in s:
        return s  # already formatted
    return s[:-2] + "_" + s[-2:]


def month_end(d: date):
    last_day = monthrange(d.year, d.month)[1]
    return date(d.year, d.month, last_day)


def to_date_or_none(v):
    if isinstance(v, (datetime, date, pd.Timestamp)):
        try:
            return pd.Timestamp(v).date()
        except Exception:
            return None
    return None


def clean_ean(v):
    if pd.isna(v):
        return None
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = str(v).strip()
    return s.split(".")[0] if s.replace(".", "", 1).isdigit() and "." in s else s


# ============================================================================
# STEP 1 + partial 2: Content file
# ============================================================================
def load_content(cfg):
    df = pd.read_excel(cfg["content_file"], sheet_name=cfg["content_sheet"], engine="calamine")

    col_color = find_col(df.columns, CONTENT_COLUMN_ALIASES["color_no"])
    col_ean = find_col(df.columns, CONTENT_COLUMN_ALIASES["ean"])
    col_size = find_col(df.columns, CONTENT_COLUMN_ALIASES["print_size"])
    col_div = find_col(df.columns, CONTENT_COLUMN_ALIASES["division"])
    col_title = find_col(df.columns, CONTENT_COLUMN_ALIASES["title"])
    col_desc = find_col(df.columns, CONTENT_COLUMN_ALIASES["long_desc"])

    missing = [n for n, c in [("color_no", col_color), ("ean", col_ean)] if c is None]
    if missing:
        raise ValueError(f"Content file missing required column(s): {missing}")

    out = pd.DataFrame({
        "Color No": df[col_color].astype(str).str.strip(),
        "EAN": df[col_ean].apply(clean_ean),
    })
    out["Print Size Code (UK)"] = df[col_size].astype(str).str.strip() if col_size else np.nan
    out["Product Division"] = df[col_div].astype(str).str.strip() if col_div else np.nan
    if col_title:
        out["Title"] = df[col_title]
    else:
        print("[WARN] Content file has no Title/'Regional Display Name (English)' column - "
              "Missing:Title check will be skipped.")
        out["Title"] = np.nan
    if col_desc:
        out["Long Desc"] = df[col_desc]
    else:
        print("[WARN] Content file has no Long Description column - "
              "Missing:Long Desc check will be skipped.")
        out["Long Desc"] = np.nan

    out = out.drop_duplicates(subset=["Color No", "EAN"]).reset_index(drop=True)
    return out, (col_title is not None), (col_desc is not None)


# ============================================================================
# STEP 2: Ecom / launch info
# ============================================================================
def load_ecom(cfg, region):
    sheet = cfg["ecom_sheet"].get(region)
    colmap = ECOM_COLUMNS.get(region)
    if sheet is None or colmap is None:
        print(f"[WARN] No Ecom source configured for region={region}. "
              f"Launch dates / RRP / marketplace flags will be blank.")
        return pd.DataFrame(columns=[
            "key", "Shopee & Lazada Launch Dates", "Tiktok & Zalora Launch Dates",
            "Lazada", "Shopee", "Zalora", "TikTok", "RRP"])

    raw = read_excel_any(cfg["ecom_file"], sheet_name=sheet, header=None)
    header_row = colmap["header_row"]
    data = raw.iloc[header_row + 1:].reset_index(drop=True)

    def col(idx):
        return data[idx] if idx in data.columns else pd.Series([np.nan] * len(data))

    out = pd.DataFrame({
        "key": col(colmap["key"]).astype(str).str.strip(),
        "Shopee & Lazada Launch Dates": col(colmap["shopee_lazada_dates"]),
        "Tiktok & Zalora Launch Dates": col(colmap["tiktok_zalora_dates"]),
        "Lazada": col(colmap["lazada"]),
        "Shopee": col(colmap["shopee"]),
        "Zalora": col(colmap["zalora"]),
        "TikTok": col(colmap["tiktok"]) if colmap.get("tiktok") is not None else np.nan,
        "RRP": col(colmap["rrp"]),
    })
    out = out[out["key"].notna() & (out["key"] != "nan") & (out["key"] != "")]
    out = out.drop_duplicates(subset="key", keep="first").reset_index(drop=True)
    return out


# ============================================================================
# STEP 3: Quantity
# ============================================================================
def load_quantity(cfg, region, content_df):
    inv_path = cfg["inventory_file"].get(region)
    icfg = INVENTORY_COLUMNS[region]

    if not inv_path:
        print(f"[WARN] No inventory file configured for region={region}. Quantity = 0 for all rows.")
        return pd.Series(dtype=float, name="Quantity")

    inv = pd.read_excel(inv_path, sheet_name=cfg["inventory_sheet"], engine="calamine")

    if icfg.get("via_content_color"):  # PH: match EAN -> Color No via content, then sum
        key_col = find_col(inv.columns, [icfg["key_col"]])
        qty_col = find_col(inv.columns, [icfg["qty_col"]])
        inv["_EAN"] = inv[key_col].apply(clean_ean)
        merged = inv.merge(content_df[["EAN", "Color No"]], left_on="_EAN", right_on="EAN", how="left")
        grouped = merged.groupby("Color No")[qty_col].sum(min_count=1)
        return grouped.fillna(0).rename("Quantity")

    # MY / SG: group directly by (underscored) style/product key
    key_col = find_col(inv.columns, [icfg["key_col"]])
    qty_col = find_col(inv.columns, [icfg["qty_col"]])
    if key_col is None or qty_col is None:
        raise ValueError(f"Inventory file for {region} missing expected columns "
                          f"'{icfg['key_col']}' / '{icfg['qty_col']}'. Found: {list(inv.columns)}")

    inv["_key"] = inv[key_col].apply(underscore_before_last2)
    grouped = inv.groupby("_key")[qty_col].sum(min_count=1)
    return grouped.fillna(0).rename("Quantity")


# ============================================================================
# STEP 4: Seller-Center reports
# ============================================================================
def load_lazada_sc(cfg):
    raw = read_excel_any(cfg["lazada_sc_file"], sheet_name="template", header=None)
    header_row = 0
    data = raw.iloc[header_row + 1:].reset_index(drop=True)
    header = raw.iloc[header_row]
    idx_pid = header[header == "Product ID"].index
    idx_sku = header[header == "SellerSKU"].index
    if len(idx_pid) == 0 or len(idx_sku) == 0:
        raise ValueError("Could not locate 'Product ID' / 'SellerSKU' columns in Lazada SC report.")
    pid_col, sku_col = idx_pid[0], idx_sku[0]
    data = data[data[sku_col].notna()]
    m = dict(zip(data[sku_col].apply(clean_ean), data[pid_col].astype(str)))
    return m


def load_shopee_sc(cfg, tmp_dir="/home/claude/work/mass_update_zip"):
    if os.path.isdir(tmp_dir):
        shutil.rmtree(tmp_dir)
    os.makedirs(tmp_dir, exist_ok=True)
    with zipfile.ZipFile(cfg["shopee_zip"]) as z:
        z.extractall(tmp_dir)

    frames = []
    for fname in sorted(os.listdir(tmp_dir)):
        if not fname.lower().endswith((".xlsx", ".xls")):
            continue
        fpath = os.path.join(tmp_dir, fname)
        raw = read_excel_any(fpath, sheet_name=0, header=None)
        # header text row = the row containing literal 'Product ID'
        header_row_idx = None
        for r in range(min(6, len(raw))):
            if (raw.iloc[r] == "Product ID").any():
                header_row_idx = r
                break
        if header_row_idx is None:
            continue
        header = raw.iloc[header_row_idx]
        data = raw.iloc[header_row_idx + 1:].reset_index(drop=True)
        data.columns = header.values
        # keep only rows that look like real data (Product ID present)
        if "Product ID" not in data.columns:
            continue
        data = data[data["Product ID"].notna()]
        frames.append(data)

    if not frames:
        print("[WARN] No usable sheets found inside the Shopee mass-update ZIP.")
        return {}

    combined = pd.concat(frames, ignore_index=True, sort=False)

    sku_col = "SKU" if "SKU" in combined.columns else None
    parent_col = "Parent SKU" if "Parent SKU" in combined.columns else None
    gtin_col = "GTIN" if "GTIN" in combined.columns else None

    if sku_col is None:
        print("[WARN] Shopee combined report has no SKU column - Shopee status "
              "matching will fall back to General Status Priority for all rows.")
        return {}

    # Prompt rule: "If SKU is blank, replace it with Parent SKU"
    if parent_col:
        combined[sku_col] = combined[sku_col].where(combined[sku_col].notna(), combined[parent_col])

    # EAN cross-check key: prefer GTIN when populated, otherwise fall back to the
    # (Parent-SKU-filled) SKU column, since in practice Seller Center sales-info
    # exports often leave GTIN blank and carry the EAN in SKU instead.
    if gtin_col and combined[gtin_col].notna().any():
        key_col = gtin_col
    else:
        key_col = sku_col

    combined = combined[combined[key_col].notna()]
    m = dict(zip(combined[key_col].apply(clean_ean), combined["Product ID"].astype(str)))
    return m


def load_zalora_sc(cfg):
    df = pd.read_excel(cfg["zalora_sc_file"], sheet_name="ProductStatuses", engine="calamine")
    df["_EAN"] = df["SellerSku"].apply(clean_ean)
    df["_ShopSku"] = df["ShopSku"]
    m = {}
    for ean, shopsku in zip(df["_EAN"], df["_ShopSku"]):
        if ean is None:
            continue
        m[ean] = shopsku if pd.notna(shopsku) and str(shopsku).strip() != "" else ""  # "" -> QC Pending
    return m


def load_tiktok_sc(cfg):
    frames = []
    for path in [cfg["tiktok_active_file"], cfg["tiktok_inactive_file"]]:
        raw = read_excel_any(path, sheet_name="Template", header=None)
        header_row_idx = None
        for r in range(min(6, len(raw))):
            if (raw.iloc[r] == "Product ID").any():
                header_row_idx = r
                break
        if header_row_idx is None:
            continue
        header = raw.iloc[header_row_idx]
        data = raw.iloc[header_row_idx + 1:].reset_index(drop=True)
        data.columns = header.values
        data = data[data["Product ID"].notna()]
        frames.append(data)
    if not frames:
        return {}
    combined = pd.concat(frames, ignore_index=True, sort=False)
    ean_col = "Seller SKU"  # confirmed = EAN in the sample data
    combined = combined[combined[ean_col].notna()]
    m = dict(zip(combined[ean_col].apply(clean_ean), combined["Product ID"].astype(str)))
    return m


# ============================================================================
# STEP 4b: General Status Priority
# ============================================================================
def general_status(ean, sc_map, flag_value, launch_date_raw, qty, exec_date):
    """Implements Priority 1-5. Returns the status string."""
    pid = sc_map.get(ean) if sc_map else None
    if pid not in (None, ""):
        return str(pid)

    flag = str(flag_value).strip().upper() if pd.notna(flag_value) else ""
    if flag in ("NO", "OFF"):
        return flag_value  # not found in SC -> retain NO/OFF verbatim

    ldate = to_date_or_none(launch_date_raw)
    if ldate is not None:
        if ldate > month_end(exec_date):
            return "Future Launch"
        if ldate.year < exec_date.year and (qty == 0 or pd.isna(qty)):
            return "No Stock Listing"

    return "To List"


def zalora_status(ean, zalora_map, flag_value, launch_date_raw, qty, exec_date):
    if ean in zalora_map:
        shopsku = zalora_map[ean]
        if shopsku in (None, "", "nan"):
            return "QC Pending/Rejection"
        return str(shopsku)
    return general_status(ean, {}, flag_value, launch_date_raw, qty, exec_date)


# ============================================================================
# STEP 5: Missing details / size validation
# ============================================================================
def apply_size_replacements(v):
    if v is None:
        return v
    key = str(v).strip()
    return SIZE_REPLACEMENTS.get(key, v)


def missing_details(row):
    missing = []
    if row.get("_has_title") and (pd.isna(row["Title"]) or str(row["Title"]).strip() == ""):
        missing.append("Missing : Title")
    if row.get("_has_desc") and (pd.isna(row["Long Desc"]) or str(row["Long Desc"]).strip() == ""):
        missing.append("Missing : Long Desc")

    size_val = row.get("Print Size Code (UK) Adj")
    if pd.isna(size_val) or str(size_val).strip() in ("", "-"):
        missing.append("Missing : Size")

    if pd.isna(row.get("RRP")) or str(row.get("RRP")).strip() == "":
        missing.append("Missing : RRP")

    return missing


def final_input_status(row):
    miss = missing_details(row)
    if miss:
        # combine, e.g. "Missing : Title, Long Desc, Size, RRP"
        labels = [m.split(" : ")[1] for m in miss]
        return "Missing : " + ", ".join(labels)

    division = str(row.get("Product Division", "")).strip()
    size = str(row.get("Print Size Code (UK) Adj", "")).strip()

    if division == "Apparel" and size in DUAL_SIZES:
        return "Skipped : Dual Size"

    if division == "Socks":
        if size in SOCKS_ACCEPTED_SIZES:
            return "To List"
        return "To List, Skipped : Invalid Size"

    if size in INVALID_SIZES:
        return "To List, Skipped : Invalid Size"

    return "To List"


# ============================================================================
# MAIN
# ============================================================================
def main(cfg=None):
    if cfg is None:
        cfg = CONFIG
    region = cfg["region"]
    exec_date = cfg["execution_date"]

    print(f"Running Input Analyzation pipeline for region={region}, execution_date={exec_date}")

    content_df, has_title, has_desc = load_content(cfg)
    ecom_df = load_ecom(cfg, region)
    qty_series = load_quantity(cfg, region, content_df)

    print("Loading Lazada SC report...")
    lazada_map = load_lazada_sc(cfg)
    print(f"  {len(lazada_map)} Lazada EANs loaded.")

    print("Loading Shopee SC report (extracting ZIP)...")
    shopee_map = load_shopee_sc(cfg)
    print(f"  {len(shopee_map)} Shopee EANs loaded.")

    print("Loading Zalora SC report...")
    zalora_map = load_zalora_sc(cfg)
    print(f"  {len(zalora_map)} Zalora EANs loaded.")

    tiktok_map = {}
    if region == "MY":
        print("Loading TikTok SC reports (Active + Inactive)...")
        tiktok_map = load_tiktok_sc(cfg)
        print(f"  {len(tiktok_map)} TikTok EANs loaded.")

    # ---- Merge base -----------------------------------------------------
    df = content_df.merge(ecom_df, left_on="Color No", right_on="key", how="left")
    df = df.merge(qty_series, left_on="Color No", right_index=True, how="left")
    df["Quantity"] = df["Quantity"].fillna(0)
    df["_has_title"] = has_title
    df["_has_desc"] = has_desc

    # ---- Marketplace statuses --------------------------------------------
    def row_status_lazada(r):
        return general_status(r["EAN"], lazada_map, r.get("Lazada"),
                               r.get("Shopee & Lazada Launch Dates"), r["Quantity"], exec_date)

    def row_status_shopee(r):
        return general_status(r["EAN"], shopee_map, r.get("Shopee"),
                               r.get("Shopee & Lazada Launch Dates"), r["Quantity"], exec_date)

    def row_status_zalora(r):
        return zalora_status(r["EAN"], zalora_map, r.get("Zalora"),
                              r.get("Tiktok & Zalora Launch Dates"), r["Quantity"], exec_date)

    def row_status_tiktok(r):
        return general_status(r["EAN"], tiktok_map, r.get("TikTok"),
                               r.get("Tiktok & Zalora Launch Dates"), r["Quantity"], exec_date)

    df["Lazada Status"] = df.apply(row_status_lazada, axis=1)
    df["Shopee Status"] = df.apply(row_status_shopee, axis=1)
    df["Zalora Status"] = df.apply(row_status_zalora, axis=1)
    if region == "MY":
        df["TikTok Status"] = df.apply(row_status_tiktok, axis=1)

    # ---- Size adjustment (for validation & display) -----------------------
    df["Print Size Code (UK) Adj"] = df["Print Size Code (UK)"].apply(apply_size_replacements)

    # ============================ Input sheet ==============================
    status_cols = ["Lazada Status", "Shopee Status", "Zalora Status"] + \
                  (["TikTok Status"] if region == "MY" else [])

    to_list_mask = df[status_cols].apply(lambda col: col == "To List").any(axis=1)
    input_df = df[to_list_mask].drop_duplicates(subset="EAN").copy()

    input_df["Missing Details / Input Status"] = input_df.apply(final_input_status, axis=1)

    # ---- Push finalized "To List" back into Input Analyzation ------------
    final_map = dict(zip(input_df["EAN"], input_df["Missing Details / Input Status"]))

    def refresh(status, ean):
        if status == "To List" and ean in final_map:
            return final_map[ean]
        return status

    for c in status_cols:
        df[c] = df.apply(lambda r, c=c: refresh(r[c], r["EAN"]), axis=1)

    # ============================ Build output workbook =====================
    if region == "MY":
        analyzation_cols = ["Color No", "EAN", "Shopee & Lazada Launch Dates",
                             "Tiktok & Zalora Launch Dates", "Lazada", "Shopee", "Zalora",
                             "TikTok", "Quantity", "Lazada Status", "Shopee Status",
                             "Zalora Status", "TikTok Status"]
    else:
        analyzation_cols = ["Color No", "EAN", "Shopee & Lazada Launch Dates",
                             "Tiktok & Zalora Launch Dates", "Lazada", "Shopee", "Zalora",
                             "Quantity", "Lazada Status", "Shopee Status", "Zalora Status"]

    analyzation_out = df[analyzation_cols].copy()

    input_out_cols = list(content_df.columns) + ["Missing Details / Input Status"]
    input_out_cols = [c for c in input_out_cols if c not in ("_has_title", "_has_desc")]
    input_out = input_df[[c for c in input_out_cols if c in input_df.columns]].copy()

    with pd.ExcelWriter(cfg["output_file"], engine="openpyxl") as writer:
        analyzation_out.to_excel(writer, sheet_name="Input Analyzation", index=False)
        input_out.to_excel(writer, sheet_name="Input", index=False)

    # Rename "Input Analyzation" sheet's tab per region-specific final title
    from openpyxl import load_workbook
    wb = load_workbook(cfg["output_file"])
    ws = wb["Input Analyzation"]
    ws.title = SHEET_TITLE_BY_REGION[region][:31]  # Excel sheet name limit
    wb.save(cfg["output_file"])

    print(f"\nDone. {len(analyzation_out)} rows in Input Analyzation, "
          f"{len(input_out)} rows in Input.")
    print(f"Output written to: {cfg['output_file']}")
    return cfg["output_file"]


if __name__ == "__main__":
    if "--inspect" in sys.argv:
        region = CONFIG["region"]
        sheet = CONFIG["ecom_sheet"].get(region)
        raw = read_excel_any(CONFIG["ecom_file"], sheet_name=sheet, header=None)
        for r in range(6):
            print(f"ROW {r}")
            for c in range(raw.shape[1]):
                v = raw.iat[r, c]
                if pd.notna(v):
                    print(" ", c, repr(v))
        sys.exit(0)

    main()
