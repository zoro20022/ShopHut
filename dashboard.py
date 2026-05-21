#!/usr/bin/env python3
server = app.server
"""
Should-Cost & Vendor Analysis Dashboard
========================================
Standalone Dash app. Run with:  python dashboard.py
(Or just double-click run.bat / run.sh.)

All data files live in the ./data folder next to this script.

Patches included in this version:
  • Vendor_ID / Material / Plant trimmed of stray ".0" floats from Excel
  • SAP merge replaced with explicit per-day loop (no silent dtype drops)
  • RFQ dates parsed dayfirst=True so "06-03-2026" reads as 6 March
  • RFQ aggregation uses unique vendors (`.nunique()`) and L1 = min landed price
  • Delta (flat paise/kg from base_sheet & maida_delta) applies to CMP only,
    not to Should-Cost — reflects price uplift from premium-quality vendors
  • Buying quantities converted KG → MT (÷ 1000)
  • Objective A consolidates across vendors (no per-vendor split) for ALL
    granularities including Daily
  • Objective A logs which Plant×Vendor×Material combos got skipped + why
"""

import os
from pathlib import Path
from dash.dash_table.Format import Format, Scheme
# ── DATA DIR ────────────────────────────────────────────────────────────────
BASE_PATH = str(Path(__file__).parent / "data")


def _find(pattern: str) -> str:
    """Find one file in ./data matching the given glob pattern."""
    matches = sorted(Path(BASE_PATH).glob(pattern))
    if not matches:
        raise FileNotFoundError(
            f"\n\n  ❌ No file matches: {pattern}\n"
            f"     in folder: {BASE_PATH}\n"
            f"     → Drop the missing source file into the 'data/' folder.\n"
        )
    return str(matches[-1])


def _load_logo_src() -> str:
    """Load britannia_logo.png from data/ and return a base64 data URI."""
    import base64
    logo_path = Path(BASE_PATH) / "britannia_logo.png"
    if logo_path.exists():
        with open(logo_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode()
        ext = logo_path.suffix.lower().lstrip(".")
        mime = "image/png" if ext == "png" else f"image/{ext}"
        return f"data:{mime};base64,{b64}"
    # fallback — keep SVG placeholder if file missing
    return ""

_BRITANNIA_LOGO_SRC = _load_logo_src()


def p(filename: str) -> str:
    return os.path.join(BASE_PATH, filename)


FILES = {
    "price_sw":      _find("*Price Dashboard - SW*.xlsx"),
    "price_ne":      _find("*Price Dashboard - NE*.xlsx"),
    "consolidated":  _find("*Consolidated Price Dashboard*.xlsx"),
    "vendor_master": _find("vendor_master*.csv"),
    "freight_data":  _find("df_freight*.csv"),
    "plant_master":  _find("plant_master*.csv"),
    "rfq_dump":      _find("RFQ_Dump*.xlsx"),
    "sap_dump":      _find("SAP*DUMP*.xlsx"),
    "maida_delta":   _find("*MaidaMaster_Delta*.csv"),
    "maida_master":  _find("*Consolidated Maida & Wheat*.xlsx"),
    "grn_sob":       _find("*SOB optim*spot*.xlsx"),
    "consumption":   _find("*Material*Wise*.csv"),
}

SHEETS = {
    "wheat_sw":   "Wheat Prices_Daily",
    "wheat_ne":   "Wheat Price trend_Daily",
    "bran_sw":    "By product revised Rate",
    "bran_ne":    "By-Product Revised Rate",
    "maida":      "Domestic Maida prices_Daily ",
    "base_sheet": "Base Sheet",
}

ANALYSIS = {
    "target_plant":  "BID1",
    "start_date":    "2025-01-01",
    "end_date":      "2026-03-31",
    "lookback_days": 30,
}

print("✅ Configuration loaded.")
print(f"   Data folder : {BASE_PATH}")
print(f"   Files found : {len(FILES)} source files")


import pandas as pd
import numpy as np

import sys, subprocess, socket, importlib, urllib.parse, time

def _ensure(pkg, mod=None):
    try:
        importlib.import_module(mod or pkg)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

_ensure("dash")
_ensure("plotly")

from dash import (
    Dash, dcc, html, dash_table,
    Input, Output, State, MATCH, ALL, ctx, ClientsideFunction,
)
from dash.dash_table.Format import Format, Scheme
from dash.exceptions import PreventUpdate
from dash import no_update

import plotly.graph_objects as go
from plotly.subplots import make_subplots

ALL_OPT = "__ALL__"


print("✅ Imports complete.")

# ── GRN / SOB data ───────────────────────────────────────────────────────────
_grn_raw = pd.read_excel(FILES["grn_sob"], sheet_name="GRN data")
_grn_raw["Supplier"] = _grn_raw["Supplier"].astype(str).str.strip()
_grn_raw["Quantity"] = pd.to_numeric(_grn_raw["Quantity"].astype(str).str.replace(",", ""), errors="coerce")
_grn_raw["Posting Date"] = pd.to_datetime(_grn_raw["Posting Date"], dayfirst=True, errors="coerce")

def _compute_sob_metrics(grn: pd.DataFrame) -> dict:
    """
    Returns dict keyed by Vendor_ID (str):
      unsatisfied_ratio : |neg| / (|neg| + |pos|)
      max_cap_mt        : max monthly +ve qty (MT) over last 12 months
    """
    cutoff = grn["Posting Date"].max() - pd.DateOffset(months=12)
    g12 = grn[grn["Posting Date"] >= cutoff].copy()
    g12["YM"] = g12["Posting Date"].dt.to_period("M")

    result = {}
    for vid, grp in g12.groupby("Supplier"):
        pos = grp.loc[grp["Quantity"] > 0, "Quantity"].sum()
        neg = grp.loc[grp["Quantity"] < 0, "Quantity"].abs().sum()
        denom = pos + neg
        ratio = (neg / denom) if denom > 0 else None

        # max monthly delivered qty (positive only) in MT
        monthly = grp[grp["Quantity"] > 0].groupby("YM")["Quantity"].sum()
        max_cap = float(monthly.max()) / 1000 if not monthly.empty else None

        avg_cap = float(monthly.mean()) / 1000 if not monthly.empty else None
        result[str(vid)] = {"unsatisfied_ratio": ratio, "max_cap_mt": max_cap, "avg_qty_mt": avg_cap}
    return result

_SOB_METRICS = _compute_sob_metrics(_grn_raw)

# ── Vendor-wise SOB: dynamic last 6 months of GRN data ─────────────────────
_grn_raw["Posting Date"] = pd.to_datetime(_grn_raw["Posting Date"], dayfirst=True, errors="coerce")
_grn_max_date = _grn_raw["Posting Date"].max()
if pd.isna(_grn_max_date):
    _sob_end   = pd.Timestamp.today().normalize()
    _sob_start = _sob_end - pd.DateOffset(months=6)
else:
    _sob_end   = _grn_max_date.normalize()
    _sob_start = (_sob_end - pd.DateOffset(months=6) + pd.Timedelta(days=1)).normalize()
_SOB_RANGE_LABEL = f"{_sob_start:%b-%y} → {_sob_end:%b-%y}"
print(f"   Vendor SOB GRN window: {_SOB_RANGE_LABEL}")
_grn_6m    = _grn_raw[
    (_grn_raw["Posting Date"] >= _sob_start) &
    (_grn_raw["Posting Date"] <= _sob_end) &
    (_grn_raw["Quantity"] > 0)
].copy()
_grn_6m["YM"] = _grn_6m["Posting Date"].dt.to_period("M")

def _build_vendor_sob_table() -> pd.DataFrame:
    """
    Returns a DataFrame with vendor-wise SOB metrics:
      Vendor_ID | Avg Monthly GRN (MT) | Pending PO (MT) | Coverage Days
    Pending PO = Still to be delivered (qty) summed across all plants for each vendor.
    Coverage Days = pending_po / (avg_monthly_mt / 25)
    """
    # Avg monthly GRN per vendor over the 6-month window
    if not _grn_6m.empty:
        monthly = (_grn_6m.groupby(["Supplier", "YM"])["Quantity"]
                         .sum().reset_index())
        avg_monthly = (monthly.groupby("Supplier")["Quantity"]
                              .mean().div(1000).reset_index()
                              .rename(columns={"Supplier": "Vendor_ID",
                                               "Quantity": "Avg_Monthly_MT"}))
    else:
        avg_monthly = pd.DataFrame(columns=["Vendor_ID", "Avg_Monthly_MT"])
    avg_monthly["Vendor_ID"] = avg_monthly["Vendor_ID"].astype(str)

    # Pending PO per vendor (all plants, all materials)
    sap_p = sap_dump_df.copy()
    sap_p["Vendor_ID"] = sap_p["Vendor_ID"].astype(str).str.strip()
    pending_vend = (
        sap_p[sap_p["Still to be delivered (qty)"].notna() &
              (sap_p["Still to be delivered (qty)"] > 0)]
        .groupby("Vendor_ID")["Still to be delivered (qty)"]
        .sum().div(1000).reset_index()
        .rename(columns={"Still to be delivered (qty)": "Pending_PO_MT"})
    )

    # Vendor name lookup
    name_col = next((c for c in vendor_master.columns
                     if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
    vm_disp = vendor_master[["Vendor_ID"] + ([name_col] if name_col else [])].copy()
    vm_disp["Vendor_ID"] = vm_disp["Vendor_ID"].astype(str)
    if name_col:
        vm_disp = vm_disp.rename(columns={name_col: "Vendor_Name"})
    else:
        vm_disp["Vendor_Name"] = ""

    merged = avg_monthly.merge(pending_vend, on="Vendor_ID", how="outer")
    merged = merged.merge(vm_disp[["Vendor_ID","Vendor_Name"]], on="Vendor_ID", how="left")
    merged["Avg_Monthly_MT"] = merged["Avg_Monthly_MT"].fillna(0)
    merged["Pending_PO_MT"]  = merged["Pending_PO_MT"].fillna(0)
    merged["Vendor_Name"]    = merged["Vendor_Name"].fillna("")

    def _cov(row):
        avg = row["Avg_Monthly_MT"]
        pend = row["Pending_PO_MT"]
        if avg > 0:
            return round(pend / (avg / 25), 1)
        return 0.0
    merged["Coverage_Days"] = merged.apply(_cov, axis=1)
    merged = merged.sort_values("Coverage_Days").reset_index(drop=True)
    return merged





# ──────────────────────────────────────────────────────────────────────────────
# E1–E5 — Extract
# ──────────────────────────────────────────────────────────────────────────────





def extract_wheat(file_path: str, sheet_name: str, header_row_idx: int) -> pd.DataFrame:
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
    clusters = df_raw.iloc[header_row_idx, 6:].tolist()
    data_start = header_row_idx + 1
    dates      = df_raw.iloc[data_start:, 0]
    price_data = df_raw.iloc[data_start:, 6:].copy()
    price_data.columns = clusters
    price_data.insert(0, "Date", dates)
    price_data = price_data.dropna(subset=["Date"])
    return price_data


raw_wheat_sw = extract_wheat(FILES["price_sw"], SHEETS["wheat_sw"], header_row_idx=2)
raw_wheat_ne = extract_wheat(FILES["price_ne"], SHEETS["wheat_ne"], header_row_idx=1)
print(f"✅ Wheat SW extracted: {raw_wheat_sw.shape}")
print(f"✅ Wheat NE extracted: {raw_wheat_ne.shape}")


def extract_bran(file_path: str, sheet_name: str) -> pd.DataFrame:
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
    clusters   = df_raw.iloc[2, 5:].tolist()
    dates      = pd.to_datetime(df_raw.iloc[3:, 0], errors="coerce", dayfirst=True)
    price_data = df_raw.iloc[3:, 5:].copy()
    price_data.columns = clusters
    price_data.insert(0, "Date", dates)
    price_data = price_data.dropna(subset=["Date"])
    return price_data


raw_bran_sw = extract_bran(FILES["price_sw"], SHEETS["bran_sw"])
raw_bran_ne = extract_bran(FILES["price_ne"], SHEETS["bran_ne"])
print(f"✅ Bran SW extracted: {raw_bran_sw.shape}")
print(f"✅ Bran NE extracted: {raw_bran_ne.shape}")


def extract_maida(file_path: str, sheet_name: str) -> pd.DataFrame:
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
    clusters   = df_raw.iloc[1, 4:].tolist()
    dates      = pd.to_datetime(df_raw.iloc[122:, 0], errors="coerce", dayfirst=True)
    price_data = df_raw.iloc[122:, 4:].copy()
    price_data.columns = clusters
    price_data.insert(0, "Date", dates)
    price_data = price_data.dropna(subset=["Date"])
    return price_data


raw_maida = extract_maida(FILES["consolidated"], SHEETS["maida"])
print(f"✅ Maida extracted: {raw_maida.shape}")


vendor_master   = pd.read_csv(FILES["vendor_master"])
freight_data    = pd.read_csv(FILES["freight_data"])
plant_master    = pd.read_csv(FILES["plant_master"])
maida_delta_raw = pd.read_csv(FILES["maida_delta"])
base_sheet_raw  = pd.read_excel(FILES["maida_master"], sheet_name=SHEETS["base_sheet"], header=1)

print(f"✅ vendor_master  : {vendor_master.shape}")
print(f"✅ freight_data   : {freight_data.shape}")
print(f"✅ plant_master   : {plant_master.shape}")
print(f"✅ maida_delta    : {maida_delta_raw.shape}")
print(f"✅ base_sheet     : {base_sheet_raw.shape}")


def extract_rfq_dump(file_path: str) -> pd.DataFrame:
    df = pd.read_excel(file_path)
    for col in df.columns:
        if "date" in col.lower():
            df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True)
    target_cols = [
        "Plant Code", "RFQ Quantity", "Material Code",
        "Submitted Date", "Vendor", "Open Spot PO Qty", "Landed price(INR / Kgs)",
        "BID TYPE DESCRIPTION", "RFQ Stats Desc",
        "Bag Qty(MT)", "Tanker Qty(MT)"
    ]
    existing_cols = [c for c in target_cols if c in df.columns]
    return df[existing_cols]


def extract_sap_dump(file_path: str) -> pd.DataFrame:
    df = pd.read_excel(file_path, sheet_name="Data")
    for col in df.columns:
        if "date" in col.lower():
            df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True)

    # Print actual columns to help debug
    print("SAP dump columns:", df.columns.tolist())

    # Dynamic column finders
    def _find_col(keywords):
        return next((c for c in df.columns if any(k in c.lower() for k in keywords)), None)

    _po_col       = _find_col(["purchasing document","po number","po no"])
    _item_col     = _find_col(["item","line item","po item"])
    _plant_col    = _find_col(["plant","plnt"]) or ("ac" if "ac" in df.columns else None)
    _mat_col      = _find_col(["material"])
    _qty_col      = _find_col(["order quantity","order qty"])
    _price_col    = _find_col(["net price"])
    _del_col      = _find_col(["still to be delivered"])
    _vendor_col   = _find_col(["supplier/supplying","supplying plant","supplier"])
    _created_col  = _find_col(["created by"])
    _docdate_col  = _find_col(["document date","doc. date","pstng date","posting date"])

    print("Mapped → Plant:", _plant_col, "| Material:", _mat_col,
          "| Date:", _docdate_col, "| Vendor:", _vendor_col,
          "| Created By:", _created_col, "| PO:", _po_col)

    keep = {c: c for c in [_po_col, _item_col, _plant_col, _mat_col, _qty_col,
                            _price_col, _del_col, _vendor_col, _created_col, _docdate_col] if c}
    df = df[[c for c in keep]].copy()

    # Rename to standard names
    rename = {}
    if _po_col:      rename[_po_col]      = "PO_Document"
    if _item_col:    rename[_item_col]    = "PO_Item"
    if _plant_col:   rename[_plant_col]   = "Plant"
    if _mat_col:     rename[_mat_col]     = "Material"
    if _qty_col:     rename[_qty_col]     = "Order Quantity"
    if _price_col:   rename[_price_col]   = "Net Price"
    if _del_col:     rename[_del_col]     = "Still to be delivered (qty)"
    if _vendor_col:  rename[_vendor_col]  = "Supplier/Supplying Plant"
    if _created_col: rename[_created_col] = "Created By"
    if _docdate_col: rename[_docdate_col] = "Document Date"
    df = df.rename(columns=rename)

    if "Vendor_ID" not in df.columns and "Supplier/Supplying Plant" in df.columns:
        df["Vendor_ID"] = (
            df["Supplier/Supplying Plant"].astype(str)
            .str.split().str[0]
            .str.replace(r"\.0$", "", regex=True).str.strip()
        )
    if "Material" in df.columns:
        df["Material"] = df["Material"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    if "Plant" in df.columns:
        df["Plant"] = df["Plant"].astype(str).str.strip()
    return df


rfq_dump_df = extract_rfq_dump(FILES["rfq_dump"])
sap_dump_df = extract_sap_dump(FILES["sap_dump"])
sap_dump_df["_Date_norm"] = pd.to_datetime(
    sap_dump_df["Document Date"], errors="coerce", dayfirst=True
).dt.normalize()
print("Min/max SAP Date:", sap_dump_df["Document Date"].min(), sap_dump_df["Document Date"].max())
print("NaT count:", sap_dump_df["Document Date"].isna().sum())
print("Rows with day≤12 (suspicious):", 
      (sap_dump_df["Document Date"].dt.day <= 12).sum())

print(f"✅ RFQ dump  : {rfq_dump_df.shape}")
print(f"✅ SAP dump  : {sap_dump_df.shape}")
print(f"   SAP Vendors extracted: {sap_dump_df['Vendor_ID'].nunique()} unique IDs")

# Detect the latest RFQ submission date — used to auto-fill "As of date" in Tool 1
_rfq_dates = pd.to_datetime(
    rfq_dump_df.get("Submitted Date", pd.Series(dtype="object")),
    errors="coerce", dayfirst=True
).dropna()
RFQ_LATEST_DATE = (
    _rfq_dates.max().strftime("%Y-%m-%d")
    if not _rfq_dates.empty
    else ANALYSIS["end_date"]
)
print(f"   Latest RFQ date auto-detected: {RFQ_LATEST_DATE}")


# ──────────────────────────────────────────────────────────────────────────────
# T1–T3 — Transform
# ──────────────────────────────────────────────────────────────────────────────

def transform_to_long(wide_df: pd.DataFrame, dedup_strategy: str = "first") -> pd.DataFrame:
    wide_df = wide_df.copy()
    wide_df.columns = [c if c == "Date" else str(c).strip() for c in wide_df.columns]
    price_cols = [c for c in wide_df.columns if c != "Date" and c not in ("", "nan", "None")]
    wide_df = wide_df[["Date"] + price_cols]

    if dedup_strategy == "min":
        price_part = wide_df.drop(columns=["Date"])
        price_part = price_part.T.groupby(level=0).min().T
        price_part.insert(0, "Date", wide_df["Date"].values)
        wide_df = price_part

    df_long = wide_df.melt(id_vars="Date", var_name="Cluster", value_name="Price")
    df_long["Date"] = pd.to_datetime(df_long["Date"], errors="coerce")
    df_long = df_long.dropna(subset=["Date"])
    df_long = df_long.sort_values("Date")
    df_long = df_long.drop_duplicates(subset=["Date", "Cluster"], keep="first")
    return df_long


def make_continuous(df_long: pd.DataFrame) -> pd.DataFrame:
    df_long = df_long.copy()
    df_long["Date"] = pd.to_datetime(df_long["Date"])
    segments = []
    for cluster, group in df_long.groupby("Cluster"):
        group = group.drop_duplicates("Date", keep="first").set_index("Date")
        full_idx = pd.date_range(group.index.min(), group.index.max(), freq="D")
        group = group.reindex(full_idx)
        group["Price"] = group["Price"].ffill()
        group["Cluster"] = cluster
        segments.append(group.reset_index().rename(columns={"index": "Date"}))
    return pd.concat(segments, ignore_index=True)


# Wheat
wheat_sw_long = transform_to_long(raw_wheat_sw); wheat_sw_long["Price"] = wheat_sw_long["Price"].fillna(0)
wheat_ne_long = transform_to_long(raw_wheat_ne); wheat_ne_long["Price"] = wheat_ne_long["Price"].fillna(0)
wheat_df = pd.concat([wheat_sw_long, wheat_ne_long], ignore_index=True)
wheat_df["Date"]  = pd.to_datetime(wheat_df["Date"])
wheat_df["Price"] = pd.to_numeric(wheat_df["Price"], errors="coerce").fillna(0) / 100
wheat_df = make_continuous(wheat_df)

# Bran
bran_sw_long = transform_to_long(raw_bran_sw, dedup_strategy="min")
bran_ne_long = transform_to_long(raw_bran_ne, dedup_strategy="min")
bran_df = pd.concat([bran_sw_long, bran_ne_long], ignore_index=True)
bran_df["Date"] = pd.to_datetime(bran_df["Date"])
_pcols = bran_df.columns.drop(["Date", "Cluster"])
bran_df[_pcols] = bran_df[_pcols].ffill()
bran_df["Price"] = pd.to_numeric(bran_df["Price"], errors="coerce") / 100
bran_df = make_continuous(bran_df)

# Maida
maida_df = transform_to_long(raw_maida)
maida_df["Date"] = pd.to_datetime(maida_df["Date"])
maida_df["Price"] = pd.to_numeric(maida_df["Price"], errors="coerce") 
maida_df = maida_df.drop_duplicates(subset=["Date", "Cluster"], keep="first")
maida_df = make_continuous(maida_df)

print(f"✅ wheat_df  : {wheat_df.shape}  | {wheat_df['Date'].min().date()} → {wheat_df['Date'].max().date()}")
print(f"✅ bran_df   : {bran_df.shape}   | {bran_df['Date'].min().date()} → {bran_df['Date'].max().date()}")
print(f"✅ maida_df  : {maida_df.shape}  | {maida_df['Date'].min().date()} → {maida_df['Date'].max().date()}")


def transform_base_sheet(raw_df: pd.DataFrame) -> pd.DataFrame:
    cols = ["Plant", "Material", "Wheat Cluster", "Bran Cluster",
            "Maida Cluster", "Maida Extraction", "Delta"]
    df = raw_df[cols].copy()
    df["Maida Extraction"] = pd.to_numeric(df["Maida Extraction"], errors="coerce").fillna(0.72)
    df["Material"]         = df["Material"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    df["Delta"]            = pd.to_numeric(df["Delta"] / 100,      errors="coerce").fillna(0)
    df["Plant"]            = df["Plant"].astype(str)
    df["Wheat Cluster"]    = df["Wheat Cluster"].astype(str)
    df["Bran Cluster"]     = df["Bran Cluster"].astype(str)
    df["Maida Cluster"]    = df["Maida Cluster"].astype(str)
    return df


def transform_maida_delta(raw_df: pd.DataFrame) -> pd.DataFrame:
    df = raw_df.copy()
    df["Plant"]    = df["Plant"].astype(str)
    df["Material"] = df["Material"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    df["Validity_Date"] = pd.to_datetime(df["Validity"], format="%b-%y", errors="coerce")
    df = df.dropna(subset=["Validity_Date"])
    latest_idx = df.groupby(["Plant", "Material"])["Validity_Date"].idxmax()
    return df.loc[latest_idx, ["Plant", "Material", "Delta"]]


base_sheet   = transform_base_sheet(base_sheet_raw)
latest_delta = transform_maida_delta(maida_delta_raw)

base_sheet = pd.merge(base_sheet, latest_delta, on=["Plant", "Material"], how="left",
                      suffixes=("", "_new"))
base_sheet["Delta"] = (base_sheet["Delta_new"] / 100).fillna(base_sheet["Delta"])
base_sheet.drop(columns=["Delta_new"], inplace=True)

print(f"✅ base_sheet : {base_sheet.shape}")
print("\n--- Base Sheet diagnostic ---")
print(base_sheet[["Plant", "Material", "Maida Extraction"]].head(10))
print(f"Maida Extraction range: {base_sheet['Maida Extraction'].min()} to {base_sheet['Maida Extraction'].max()}")
print(f"Maida Extraction mean:  {base_sheet['Maida Extraction'].mean():.4f}")


def clean_text(s) -> str:
    import re
    return re.sub(r"\s+", " ", str(s).strip()).lower()


plant_master["Plant_ID"]          = plant_master["Plant_ID"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
plant_master["Plant_State_Key"]   = plant_master["Plant_State"].map(clean_text)
plant_master["Plant_Cluster_Key"] = plant_master["Plant_Cluster"].map(clean_text)

vendor_master = vendor_master[vendor_master["Status"].astype(str).str.lower() == "approved"].copy()
vendor_master["Vendor_ID"]          = vendor_master["Vendor_ID"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
for _c in ("Maida_Extraction", "Milling_Cost"):
    if _c in vendor_master.columns:
        vendor_master[_c] = pd.to_numeric(
            vendor_master[_c].astype(str).str.replace("%","",regex=False).str.strip(),
            errors="coerce"
        )
vendor_master["Vendor_Cluster_Key"] = vendor_master["Vendor_Cluster"].map(clean_text)
vendor_master["Bran_Key"]           = vendor_master["Bran_Vendor_State"].map(clean_text)

freight_data["Plant_ID"]  = freight_data["Plant_ID"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
freight_data["Vendor_ID"] = freight_data["Vendor_ID"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

for _df in [wheat_df, bran_df, maida_df]:
    _df["Cluster_Key"] = _df["Cluster"].map(clean_text)

# Fuzzy-snap Bran_Key to nearest known bran Cluster_Key (fixes spaces/typos between files)
import difflib as _dl
_known_bran_keys = bran_df["Cluster_Key"].dropna().unique().tolist()
def _snap_bran(k):
    m = _dl.get_close_matches(k, _known_bran_keys, n=1, cutoff=0.6)
    return m[0] if m else k
vendor_master["Bran_Key"] = vendor_master["Bran_Key"].map(_snap_bran)

base_sheet["Maida_Cluster_Key"]  = base_sheet["Maida Cluster"].map(clean_text)
base_sheet["Wheat_Cluster_Key"]  = base_sheet["Wheat Cluster"].map(clean_text)
base_sheet["Bran_Cluster_Key"]   = base_sheet["Bran Cluster"].map(clean_text)
base_sheet["Plant"]              = base_sheet["Plant"].astype(str)
base_sheet["Material"]           = base_sheet["Material"].astype(str)

print("✅ All reference keys standardized.")


# ─────────────────────────────────────────────────────────────────────────────
# Domain helpers (shared across all tabs)
# ─────────────────────────────────────────────────────────────────────────────

def get_plants_in_scope(scope_mode, scope_value):
    if not scope_value:
        return []
    if scope_mode == "plant":
        return [str(scope_value)]
    if scope_mode == "state":
        return plant_master[plant_master["Plant_State"] == scope_value]["Plant_ID"].astype(str).unique().tolist()
    if scope_mode == "cluster":
        return plant_master[plant_master["Plant_Cluster"] == scope_value]["Plant_ID"].astype(str).unique().tolist()
    if scope_mode == "global":
        return plant_master["Plant_ID"].astype(str).unique().tolist()
    return []


def vendors_for_plants(plant_ids):
    if not plant_ids:
        return []
    fd = freight_data[freight_data["Plant_ID"].astype(str).isin(plant_ids)]
    approved = set(vendor_master["Vendor_ID"].astype(str).unique())
    return sorted(set(fd["Vendor_ID"].astype(str).unique()) & approved)


def materials_for_plants(plant_ids):
    if not plant_ids:
        return []
    bs = base_sheet[base_sheet["Plant"].astype(str).isin(plant_ids)]
    return sorted(bs["Material"].astype(str).unique().tolist())


def selection_options(scope_mode):
    if scope_mode == "plant":
        return [{"label": pid, "value": pid} for pid in sorted(plant_master["Plant_ID"].astype(str).unique())]
    if scope_mode == "state":
        return [{"label": s, "value": s} for s in sorted(plant_master["Plant_State"].dropna().unique())]
    if scope_mode == "cluster":
        return [{"label": c, "value": c} for c in sorted(plant_master["Plant_Cluster"].dropna().unique())]
    if scope_mode == "global":
        return [{"label": "All Plants", "value": "ALL"}]
    return []


# ─────────────────────────────────────────────────────────────────────────────
# 🛒 TOOL 1 — Purchase Helper
#  "Where should I buy from today?"
#
#  Logic:
#   • For every approved vendor that serves the plants in scope:
#       1. Get their wheat & bran source clusters (vendor_master)
#       2. Get the latest available wheat & bran price as of `as_of_date`
#          (forward-filled — already done by make_continuous)
#       3. Compute today's Should-Cost using avg freight across plants in scope
#       4. Build the daily SC trend over the last `trend_days` days
#       5. Look up the most recent RFQ & PO for that vendor + material
#   • Rank vendors by today's SC (cheapest first).
# ─────────────────────────────────────────────────────────────────────────────

def build_purchase_helper(scope_mode, scope_value, material_code,
                          as_of_date, trend_days=30, quoted_only_3m=False,
                          coeff_yield=0.72, coeff_bran=0.28, coeff_proc=1.00):
    """
    Returns: dict with 'leaderboard' (list of dicts) and 'meta' info.
    """
    plants = get_plants_in_scope(scope_mode, scope_value)
    if not plants or not material_code:
        return {"leaderboard": [], "meta": {"as_of": None, "vendors_eval": 0,
                                            "wheat_latest": None, "bran_latest": None}}

    as_of = pd.to_datetime(as_of_date)
    trend_start = as_of - pd.Timedelta(days=trend_days - 1)

    # Maida CMP for scope: avg latest CMP across maida clusters of (plants × material)
    maida_cmp_today = None
    if material_code:
        scope_keys = (base_sheet[
            (base_sheet["Plant"].astype(str).isin(plants)) &
            (base_sheet["Material"].astype(str) == str(material_code).strip())
        ]["Maida_Cluster_Key"].dropna().unique().tolist())
        if scope_keys:
            cmp_vals = []
            for k in scope_keys:
                sub = maida_df[(maida_df["Cluster_Key"] == k) &
                               (maida_df["Date"] <= as_of) &
                               (maida_df["Price"] > 0)].sort_values("Date")
                if not sub.empty:
                    cmp_vals.append(float(sub["Price"].iloc[-1]))
            if cmp_vals:
                maida_cmp_today = round(sum(cmp_vals) / len(cmp_vals), 2)

    # Filter vendors who serve at least one plant in scope
    fd = freight_data[freight_data["Plant_ID"].astype(str).isin(plants)].copy()
    fd = fd.dropna(subset=["Freight_Rate_Per_KG"])
    fd = fd[fd["Freight_Rate_Per_KG"] > 0]
    fd["Vendor_ID"] = fd["Vendor_ID"].astype(str)
    fd["Plant_ID"]  = fd["Plant_ID"].astype(str)

    # Pull Vendor_Name too (fall back gracefully if column is named differently)
    name_col = None
    for cand in ["Vendor_Name", "Vendor Name", "Name", "VendorName"]:
        if cand in vendor_master.columns:
            name_col = cand
            break
    vm_cols = ["Vendor_ID", "Vendor_Cluster", "Vendor_Cluster_Key", "Bran_Key"]
    if "Maida_Extraction" in vendor_master.columns: vm_cols.append("Maida_Extraction")
    if "Milling_Cost"     in vendor_master.columns: vm_cols.append("Milling_Cost")
    if name_col:
        vm_cols.append(name_col)
    vm = vendor_master[vm_cols].copy()
    vm["Vendor_ID"] = vm["Vendor_ID"].astype(str)
    rename_map = {"Vendor_Cluster_Key": "V_Wheat_Key",
                  "Bran_Key":           "V_Bran_Key"}
    if name_col:
        rename_map[name_col] = "Vendor_Name"
    vm = vm.rename(columns=rename_map)
    if "Vendor_Name" not in vm.columns:
        vm["Vendor_Name"] = ""

    fd = fd.merge(vm, on="Vendor_ID", how="inner")
    if fd.empty:
        return {"leaderboard": [], "meta": {"as_of": str(as_of.date()),
                                            "vendors_eval": 0,
                                            "wheat_latest": None,
                                            "bran_latest": None}}

    # One row per Vendor x Plant — use plant-specific freight rate
    grp_keys = ["Vendor_ID", "Vendor_Cluster", "Vendor_Name", "V_Wheat_Key", "V_Bran_Key", "Plant_ID"]
    for c in ("Maida_Extraction","Milling_Cost"):
        if c in fd.columns: grp_keys.append(c)
    fd_agg = (fd.groupby(grp_keys, as_index=False, dropna=False)
                .agg(Avg_Freight=("Freight_Rate_Per_KG", "mean")))
    vendor_plant_count = fd.groupby("Vendor_ID")["Plant_ID"].nunique()
    fd_agg["Plants_Served"] = fd_agg["Vendor_ID"].map(vendor_plant_count).fillna(1).astype(int)

    # Trim wheat/bran to relevant window (a bit earlier to ensure ffill works)
    pad_start = trend_start - pd.Timedelta(days=30)
    w = wheat_df[(wheat_df["Date"] >= pad_start) & (wheat_df["Date"] <= as_of)
                 & (wheat_df["Price"] > 0)].copy()
    b = bran_df [(bran_df ["Date"] >= pad_start) & (bran_df ["Date"] <= as_of)
                 & (bran_df ["Price"]  > 0)].copy()

    # ── Pre-process RFQ & SAP once per call (avoids re-copy inside vendor loop) ──
    _mat_str = str(material_code).strip()
    _rfq_pre = rfq_dump_df.copy()
    _rfq_pre["Plant Code"]     = _rfq_pre["Plant Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    _rfq_pre["Material Code"]  = _rfq_pre["Material Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    _rfq_pre["Vendor_str"]     = _rfq_pre["Vendor"].astype(str).str.strip()
    _rfq_pre["Submitted Date"] = pd.to_datetime(_rfq_pre["Submitted Date"], errors="coerce", dayfirst=True)
    _rfq_pre = _rfq_pre[
        (_rfq_pre["Plant Code"].isin(plants)) &
        (_rfq_pre["Material Code"] == _mat_str) &
        (_rfq_pre["Submitted Date"].notna()) &
        (_rfq_pre["Submitted Date"] <= as_of)
    ]

    _sap_pre = sap_dump_df.copy()
    _sap_pre["Plant"]     = _sap_pre["Plant"].astype(str).str.strip()
    _sap_pre["Material"]  = _sap_pre["Material"].astype(str).str.strip()
    _sap_pre["Vendor_ID"] = _sap_pre["Vendor_ID"].astype(str).str.strip()
    _sap_pre = _sap_pre[(_sap_pre["Plant"].isin(plants)) & (_sap_pre["Material"] == _mat_str)]
    _sap_pending_scope = _sap_pre[_sap_pre["Still to be delivered (qty)"].gt(0)]

    _sap_pending_all = sap_dump_df.copy()
    _sap_pending_all["Material"]  = _sap_pending_all["Material"].astype(str).str.strip()
    _sap_pending_all["Vendor_ID"] = _sap_pending_all["Vendor_ID"].astype(str).str.strip()
    _sap_pending_all = _sap_pending_all[
        (_sap_pending_all["Material"] == _mat_str) &
        (_sap_pending_all["Still to be delivered (qty)"].gt(0))
    ]
    # ─────────────────────────────────────────────────────────────────────────

    rows = []
    wheat_latest_dates = []
    bran_latest_dates = []

    for _, vrow in fd_agg.iterrows():
        wkey  = vrow["V_Wheat_Key"]
        bkey  = vrow["V_Bran_Key"]
        f_    = vrow["Avg_Freight"]
        plant = str(vrow["Plant_ID"]).strip()  # specific plant for this row

        w_ven = w[w["Cluster_Key"] == wkey][["Date", "Price"]].sort_values("Date")
        b_ven = b[b["Cluster_Key"] == bkey][["Date", "Price"]].sort_values("Date")

        if w_ven.empty or b_ven.empty:
            continue

        # Latest available price as of `as_of`
        w_today_row = w_ven[w_ven["Date"] <= as_of].tail(1)
        b_today_row = b_ven[b_ven["Date"] <= as_of].tail(1)
        if w_today_row.empty or b_today_row.empty:
            continue

        w_today = float(w_today_row["Price"].iloc[0])
        b_today = float(b_today_row["Price"].iloc[0])
        wheat_latest_dates.append(w_today_row["Date"].iloc[0])
        bran_latest_dates.append(b_today_row["Date"].iloc[0])

        sc_today = (w_today - coeff_bran * b_today + coeff_proc) / coeff_yield + f_

        # Trend: build a daily SC series for the trend window using ffill semantics
        trend_idx = pd.date_range(trend_start, as_of, freq="D")
        w_series = (w_ven.set_index("Date")["Price"]
                          .reindex(pd.date_range(w_ven["Date"].min(), as_of, freq="D"))
                          .ffill().reindex(trend_idx))
        b_series = (b_ven.set_index("Date")["Price"]
                          .reindex(pd.date_range(b_ven["Date"].min(), as_of, freq="D"))
                          .ffill().reindex(trend_idx))

        sc_series = (w_series - coeff_bran * b_series + coeff_proc) / coeff_yield + f_
        sc_series = sc_series.dropna()

        if len(sc_series) >= 2:
            trend_pct = (sc_series.iloc[-1] - sc_series.iloc[0]) / sc_series.iloc[0] * 100
            trend_vals = [round(float(v), 3) for v in sc_series.tolist()]
            trend_dates = [d.strftime("%Y-%m-%d") for d in sc_series.index]
        else:
            trend_pct = 0.0
            trend_vals = [round(float(sc_today), 3)]
            trend_dates = [as_of.strftime("%Y-%m-%d")]

        # Last RFQ — use pre-filtered _rfq_pre (no re-copy inside loop)
        last_rfq_price = None
        last_rfq_days  = None
        today_rfq_price = None
        today_rfq_by_plant = {}
        rfq_match = _rfq_pre[
            (_rfq_pre["Plant Code"] == plant) &
            (_rfq_pre["Vendor_str"] == vrow["Vendor_ID"])
        ]
        if not rfq_match.empty:
            price_col = "Landed price(INR / Kgs)" if "Landed price(INR / Kgs)" in rfq_match.columns \
                        else next((c for c in rfq_match.columns
                                   if "landed" in c.lower()
                                   and ("kg" in c.lower() or "price" in c.lower())), None)
            if price_col:
                latest_rfq = rfq_match.sort_values("Submitted Date").tail(1).iloc[0]
                lp = latest_rfq[price_col]
                if pd.notna(lp) and lp > 0:
                    last_rfq_price = round(float(lp), 2)
                    last_rfq_days  = (as_of - latest_rfq["Submitted Date"]).days
                # Today's RFQ: quoted on as_of date exactly
                today_match = rfq_match[
                    rfq_match["Submitted Date"].dt.normalize() == as_of.normalize()
                ]
                if not today_match.empty and price_col:
                    tp = today_match.sort_values("Submitted Date").tail(1).iloc[0][price_col]
                    if pd.notna(tp) and tp > 0:
                        today_rfq_price = round(float(tp), 2)
                    # Per-plant today RFQ prices
                    today_rfq_by_plant = {}
                    for plant_id, grp in today_match.groupby("Plant Code"):
                        best = grp.sort_values("Submitted Date").tail(1).iloc[0][price_col]
                        if pd.notna(best) and best > 0:
                            today_rfq_by_plant[str(plant_id).strip()] = round(float(best), 2)

        # Last PO from SAP — use pre-filtered _sap_pre (no re-copy inside loop)
        last_po_price = None
        last_po_days  = None
        sap_match = _sap_pre[
            (_sap_pre["Plant"] == plant) &
            (_sap_pre["Vendor_ID"] == vrow["Vendor_ID"]) &
            (_sap_pre["Document Date"].notna()) &
            (_sap_pre["Document Date"] <= as_of)
        ]
        if not sap_match.empty:
            latest_po = sap_match.sort_values("Document Date").tail(1).iloc[0]
            np_ = latest_po["Net Price"]
            if pd.notna(np_) and np_ > 0:
                last_po_price = round(float(np_), 2)
                last_po_days  = (as_of - latest_po["Document Date"]).days

        sob = _SOB_METRICS.get(vrow["Vendor_ID"], {})

        # Pending POs in scope — use pre-filtered _sap_pending_scope
        pending_rows = _sap_pending_scope[
            (_sap_pending_scope["Plant"] == plant) &
            (_sap_pending_scope["Vendor_ID"] == vrow["Vendor_ID"])
        ]
        pending_by_plant = (
            pending_rows.groupby("Plant")["Still to be delivered (qty)"]
            .sum().div(1000).round(2).to_dict()
            if not pending_rows.empty else {}
        )
        pending_scope_mt = round(float(pending_rows["Still to be delivered (qty)"].sum()) / 1000, 2) if not pending_rows.empty else None

        # Pending POs across ALL plants — use pre-filtered _sap_pending_all
        all_pending_rows = _sap_pending_all[_sap_pending_all["Vendor_ID"] == vrow["Vendor_ID"]]
        pending_all_mt = round(float(all_pending_rows["Still to be delivered (qty)"].sum()) / 1000, 2) if not all_pending_rows.empty else None
        pending_all_by_plant = (
            all_pending_rows.groupby("Plant")["Still to be delivered (qty)"]
            .sum().div(1000).round(2).to_dict()
            if not all_pending_rows.empty else {}
        )

        rows.append({
            "Vendor_ID":         vrow["Vendor_ID"],
            "Vendor_Name":       str(vrow.get("Vendor_Name", "") or ""),
            "Vendor_Cluster":    vrow["Vendor_Cluster"],
            "Plant":             plant,
            "Material":          str(material_code).strip(),
            "Maida_CMP_Today":   maida_cmp_today,
            "Today_SC":          round(float(sc_today), 2),
            "Trend_Pct":         round(float(trend_pct), 2),
            "Trend_Series":      trend_vals,
            "Trend_Dates":       trend_dates,
            "Avg_Freight":       round(float(f_), 3),
            "Maida_Extraction":  (round(float(vrow["Maida_Extraction"]),3) if "Maida_Extraction" in vrow.index and pd.notna(vrow["Maida_Extraction"]) else None),
            "Milling_Cost":      (round(float(vrow["Milling_Cost"]),3)     if "Milling_Cost"     in vrow.index and pd.notna(vrow["Milling_Cost"])     else None),
            "Wheat_Today":       round(float(w_today), 3),
            "Bran_Today":        round(float(b_today), 3),
            "Last_RFQ_Price":    last_rfq_price,
            "Last_RFQ_Days_Ago": last_rfq_days,
            "Today_RFQ_Price":   today_rfq_price,
            "Today_RFQ_By_Plant": today_rfq_by_plant,
            "Last_PO_Price":     last_po_price,
            "Last_PO_Days_Ago":  last_po_days,
            "Plants_Served":     int(vrow["Plants_Served"]),
            "Unsatisfied_Ratio": sob.get("unsatisfied_ratio"),
            "Max_Cap_MT":        sob.get("max_cap_mt"),
            "Avg_Qty_MT":        sob.get("avg_qty_mt"),
            "Pending_PO_MT":       pending_scope_mt,
            "Pending_By_Plant":    pending_by_plant,
            "Pending_All_MT":      pending_all_mt,
            "Pending_All_By_Plant": pending_all_by_plant,
        })

    rows.sort(key=lambda r: r["Today_SC"])
    for i, r in enumerate(rows, 1):
        r["Rank"] = i

    # Optional filter — keep only vendors who quoted any RFQ in the last 90 days
    # (relative to as_of_date) for THIS material across plants in scope
    if quoted_only_3m and rows:
        cutoff = as_of - pd.Timedelta(days=90)
        rfq_recent = _rfq_pre[
            (_rfq_pre["Plant Code"].isin(plants)) &
            (_rfq_pre["Submitted Date"] >= cutoff)
        ]
        active_pairs = set(zip(rfq_recent["Vendor_str"], rfq_recent["Plant Code"]))
        rows = [r for r in rows if (r["Vendor_ID"], r["Plant"]) in active_pairs]
        # Re-rank after filtering
        for i, r in enumerate(rows, 1):
            r["Rank"] = i

    meta = {
        "as_of":         str(as_of.date()),
        "vendors_eval":  len(rows),
        "plants_count":  len(plants),
        "wheat_latest":  str(max(wheat_latest_dates).date()) if wheat_latest_dates else None,
        "bran_latest":   str(max(bran_latest_dates).date()) if bran_latest_dates else None,
        "trend_days":    trend_days,
    }

    return {"leaderboard": rows, "meta": meta}


# ── Tab 1 Startup Cache ───────────────────────────────────────────────────────
_T1_CACHE: dict = {}
_T1_TODAY = None

def _warm_t1_cache():
    global _T1_TODAY
    _T1_TODAY = pd.Timestamp.today().normalize()
    t0 = time.time()
    cutoff = _T1_TODAY - pd.Timedelta(days=30)
    recent = sap_dump_df[sap_dump_df["_Date_norm"] >= cutoff]
    combos = (
        recent[["Plant", "Material"]]
        .drop_duplicates()
        .assign(Plant=lambda d: d["Plant"].astype(str).str.strip(),
                Material=lambda d: d["Material"].astype(str).str.strip())
        .values.tolist()
    )
    print(f"   Warming T1 cache for {len(combos)} plant×material combos…")
    for plant, mat in combos:
        key = (plant, mat, str(_T1_TODAY.date()))
        try:
            _T1_CACHE[key] = build_purchase_helper("plant", plant, mat, _T1_TODAY, 30)
        except Exception:
            pass
    print(f"✅ T1 cache ready — {len(_T1_CACHE)} combos in {time.time() - t0:.1f}s")

_warm_t1_cache()
# ─────────────────────────────────────────────────────────────────────────────# ─────────────────────────────────────────────────────────────────────────────
# 💰 TOOL 2 — Savings Review
#  "How much did we save / could have saved?"
#
#  Logic:
#   • Pull every PO from SAP for plants in scope, optional material filter,
#     within [start_date, end_date].
#   • Group by (Vendor, Material).
#   • For each group:
#       Avg_Buying_Price  = Σ(NetPrice × OrderQty) / Σ(OrderQty)   ← qty-weighted
#       Total_Qty_MT      = Σ(OrderQty) / 1000
#       Total_Spend       = Σ(NetPrice × OrderQty)
#       Avg_SC            = mean of daily SC across [start, end] for that
#                            (vendor, material) using vendor's source clusters
#                            and avg freight across plants involved.
#       Saved_Per_Kg      = Avg_SC − Avg_Buying_Price
#       Saved_Rs          = Saved_Per_Kg × Σ(OrderQty)        ← in ₹
#       Verdict           = "saved" if Saved_Rs > 0 else "missed"
# ─────────────────────────────────────────────────────────────────────────────

from functools import lru_cache
import json as _json

@lru_cache(maxsize=32)
def _build_savings_analysis_cached(scope_mode, scope_value, material_filter,
                                   start_date, end_date):
    """Internal cached version — args must all be hashable (strings/None)."""
    return _json.dumps(_build_savings_analysis_impl(
        scope_mode, scope_value, material_filter, start_date, end_date),
        default=str)


def build_savings_analysis(scope_mode, scope_value, material_filter,
                           start_date, end_date):
    # Normalize args to make cache keys deterministic
    key = (str(scope_mode) if scope_mode else None,
           str(scope_value) if scope_value else None,
           str(material_filter) if material_filter else None,
           str(start_date) if start_date else None,
           str(end_date) if end_date else None)
    return _json.loads(_build_savings_analysis_cached(*key))


def _build_savings_analysis_impl(scope_mode, scope_value, material_filter,
                                 start_date, end_date):
    """
    Returns: dict with
      'kpis'       — totals
      'scorecard'  — per (Vendor, Material) summary rows
      'po_detail'  — every individual PO row with computed daily SC
                     (used by drill-down modal)
    """
    import time
    _t0 = time.time()
    plants = get_plants_in_scope(scope_mode, scope_value)
    if not plants:
        return {"kpis": {}, "scorecard": [], "po_detail": []}

    start_dt = pd.to_datetime(start_date)
    end_dt   = pd.to_datetime(end_date)

    # 1. Filter SAP POs to scope + window + (optional) material
    sap = sap_dump_df.copy()
    sap["Plant"]    = sap["Plant"].astype(str).str.strip()
    sap["Material"] = sap["Material"].astype(str).str.strip()
    sap["Vendor_ID"] = sap["Vendor_ID"].astype(str).str.strip()
    sap["Date"]     = sap["_Date_norm"]

    sap = sap[
        (sap["Plant"].isin(plants)) &
        (sap["Date"] >= start_dt) &
        (sap["Date"] <= end_dt) &
        (sap["Order Quantity"].notna()) &
        (sap["Order Quantity"] > 0) &
        (sap["Net Price"].notna()) &
        (sap["Net Price"] > 0)
    ].copy()

    if material_filter and material_filter != ALL_OPT:
        sap = sap[sap["Material"] == str(material_filter).strip()]

    if sap.empty:
        return {"kpis": {"total_saved": 0, "total_missed": 0,
                         "win_rate": 0, "tonnage_mt": 0,
                         "n_pos": 0, "n_combos": 0},
                "scorecard": [], "po_detail": []}

    # 2. Vendor master (source keys for SC)
    vm = vendor_master[["Vendor_ID", "Vendor_Cluster",
                        "Vendor_Cluster_Key", "Bran_Key"]].copy()
    vm["Vendor_ID"] = vm["Vendor_ID"].astype(str)
    vm = vm.rename(columns={"Vendor_Cluster_Key": "V_Wheat_Key",
                            "Bran_Key":           "V_Bran_Key"})

    # 3. Freight per (Plant, Vendor)
    fd = freight_data.copy()
    fd["Plant_ID"]  = fd["Plant_ID"].astype(str)
    fd["Vendor_ID"] = fd["Vendor_ID"].astype(str)
    fd = fd.dropna(subset=["Freight_Rate_Per_KG"])
    fd = fd[fd["Freight_Rate_Per_KG"] > 0]

    # 4. Pre-filter daily wheat & bran to window
    w = wheat_df[(wheat_df["Date"] >= start_dt) & (wheat_df["Date"] <= end_dt)
                 & (wheat_df["Price"] > 0)].copy()
    b = bran_df [(bran_df ["Date"] >= start_dt) & (bran_df ["Date"] <= end_dt)
                 & (bran_df ["Price"]  > 0)].copy()

    # 5. Build per-PO records — fully vectorized (replaces .iterrows() loop)
    sap = sap.merge(vm, on="Vendor_ID", how="left")
    sap = sap.merge(fd[["Plant_ID", "Vendor_ID", "Freight_Rate_Per_KG"]],
                    left_on=["Plant", "Vendor_ID"],
                    right_on=["Plant_ID", "Vendor_ID"],
                    how="left")

    # Defensive: wheat/bran must be unique per (Date, Cluster_Key) for the merge
    # to be 1-to-1. transform_to_long + make_continuous already guarantee this,
    # but a stale data file could break the assumption — fail loud, not silent.
    w_keyed = w[["Date", "Cluster_Key", "Price"]].rename(
        columns={"Cluster_Key": "V_Wheat_Key", "Price": "W_Price"})
    b_keyed = b[["Date", "Cluster_Key", "Price"]].rename(
        columns={"Cluster_Key": "V_Bran_Key",  "Price": "B_Price"})
    assert not w_keyed.duplicated(["Date", "V_Wheat_Key"]).any(), \
        "wheat_df has duplicate (Date, Cluster_Key) — SC merge would inflate POs"
    assert not b_keyed.duplicated(["Date", "V_Bran_Key"]).any(), \
        "bran_df has duplicate (Date, Cluster_Key) — SC merge would inflate POs"

    sap = sap.merge(w_keyed, on=["Date", "V_Wheat_Key"], how="left")
    sap = sap.merge(b_keyed, on=["Date", "V_Bran_Key"],  how="left")

    # Vectorized SC: NaN propagates from missing W/B; freight defaults to 0
    # to match the original `f_p = r.get("Freight_Rate_Per_KG", 0) or 0` behavior.
    freight_filled = sap["Freight_Rate_Per_KG"].fillna(0)
    sap["SC_On_Day"] = (sap["W_Price"] - 0.28 * sap["B_Price"] + 1.00) / 0.72 + freight_filled


    sc_null = sap[sap["SC_On_Day"].isna()][["Plant","Vendor_ID","V_Wheat_Key","V_Bran_Key","W_Price","B_Price"]].drop_duplicates()
    print("⚠️ SC missing for:", sc_null.to_string())

    # Vectorized derived columns
    sap["Qty_KG"]       = sap["Order Quantity"].astype(float)
    sap["Qty_MT"]       = sap["Qty_KG"] / 1000
    sap["Buying_Price"] = sap["Net Price"].astype(float)
    sap["Spend_Rs"]     = sap["Qty_KG"] * sap["Buying_Price"]
    sap["Saved_Per_Kg"] = sap["SC_On_Day"] - sap["Buying_Price"]
    sap["Saved_Rs"]     = sap["Saved_Per_Kg"] * sap["Qty_KG"]

    # Build po_records — preserve None (not NaN) for missing-SC POs to match
    # original semantics. Where SC_On_Day is NaN, Saved_* must also be None
    # (not NaN), otherwise downstream `(r.get("Saved_Rs") or 0)` checks misfire.
    sap_out = sap.copy()
    sap_out["Date_str"] = sap_out["Date"].dt.strftime("%Y-%m-%d")

    sc_missing = sap_out["SC_On_Day"].isna()

    if "PO_Document" not in sap_out.columns:
        sap_out["PO_Document"] = None

    po_records = []
    for rec in sap_out[[
            "PO_Document", "Date_str", "Plant", "Vendor_ID", "Material",
            "Qty_KG", "Qty_MT", "Buying_Price", "SC_On_Day",
            "Spend_Rs", "Saved_Per_Kg", "Saved_Rs",
            "W_Price", "B_Price", "Freight_Rate_Per_KG",
        ]].to_dict("records"):
        sc_raw = rec["SC_On_Day"]
        if sc_raw is None or (isinstance(sc_raw, float) and pd.isna(sc_raw)):
            sc_val = sp = sr = None
        else:
            sc_val = round(sc_raw, 2)
            sp     = round(rec["Saved_Per_Kg"], 2)
            sr     = round(rec["Saved_Rs"],     2)
        po_doc = rec["PO_Document"]
        def _safe(v, dec=2):
            if v is None or (isinstance(v, float) and pd.isna(v)): return None
            return round(float(v), dec)
        po_records.append({
            "PO_Document":  str(po_doc) if po_doc is not None else "—",
            "Date":         rec["Date_str"],
            "Plant":        rec["Plant"],
            "Vendor_ID":    rec["Vendor_ID"],
            "Material":     rec["Material"],
            "Qty_KG":       round(rec["Qty_KG"], 2),
            "Qty_MT":       round(rec["Qty_MT"], 3),
            "Buying_Price": round(rec["Buying_Price"], 2),
            "SC_On_Day":    sc_val,
            "Spend_Rs":     round(rec["Spend_Rs"], 2),
            "Saved_Per_Kg": sp,
            "Saved_Rs":     sr,
            "W_Price":      _safe(rec.get("W_Price")),
            "B_Price":      _safe(rec.get("B_Price")),
            "Freight":      _safe(rec.get("Freight_Rate_Per_KG")),
        })

    po_df = pd.DataFrame(po_records)
    if po_df.empty:
        return {"kpis": {"total_saved": 0, "total_missed": 0,
                         "win_rate": 0, "tonnage_mt": 0,
                         "n_pos": 0, "n_combos": 0},
                "scorecard": [], "po_detail": []}

    # 6. Build per-(Vendor, Material) scorecard with window-avg SC
    #    Avg_SC for the combo = mean of daily SC across [start, end]
    #    (using avg freight across the plants we actually bought from for that combo)
    # Build vendor name lookup for scorecard
    _sc_vname_col = next((c for c in vendor_master.columns if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
    _sc_vname_map = {}
    if _sc_vname_col:
        _sc_vname_map = vendor_master.set_index("Vendor_ID")[_sc_vname_col].astype(str).to_dict()

    scorecard_rows = []
    for (vendor, material), grp in po_df.groupby(["Vendor_ID", "Material"]):
        plants_in_combo = grp["Plant"].unique().tolist()
        # Avg freight across these plants for this vendor
        f_match = fd[(fd["Vendor_ID"] == vendor) & (fd["Plant_ID"].isin(plants_in_combo))]
        avg_freight = f_match["Freight_Rate_Per_KG"].mean() if not f_match.empty else 0

        # Vendor's source keys
        vrow = vm[vm["Vendor_ID"] == vendor]
        if vrow.empty:
            continue
        wkey = vrow.iloc[0]["V_Wheat_Key"]
        bkey = vrow.iloc[0]["V_Bran_Key"]

        # Daily SC across the window
        w_v = w[w["Cluster_Key"] == wkey][["Date", "Price"]].rename(columns={"Price": "W"})
        b_v = b[b["Cluster_Key"] == bkey][["Date", "Price"]].rename(columns={"Price": "B"})
        merged = w_v.merge(b_v, on="Date", how="inner")
        if merged.empty:
            avg_sc_window = None
        else:
            merged["SC"] = (merged["W"] - 0.28 * merged["B"] + 1.00) / 0.72 + (avg_freight or 0)
            avg_sc_window = float(merged["SC"].mean())

        total_qty_kg = grp["Qty_KG"].sum()
        total_spend  = grp["Spend_Rs"].sum()
        avg_buy      = total_spend / total_qty_kg if total_qty_kg > 0 else 0

        if avg_sc_window is None:
            saved_per_kg = None
            saved_rs     = None
            verdict      = "no-data"
        else:
            saved_per_kg = avg_sc_window - avg_buy
            saved_rs     = saved_per_kg * total_qty_kg
            verdict      = "saved" if saved_rs >= 0 else "missed"

        scorecard_rows.append({
            "Vendor_ID":      vendor,
            "Vendor_Name":    _sc_vname_map.get(str(vendor), ""),
            "Material":       material,
            "N_POs":          len(grp),
            "Qty_MT":         round(total_qty_kg / 1000, 3),
            "Total_Spend":    round(total_spend, 2),
            "Avg_Buying":     round(avg_buy, 2),
            "Avg_SC_Window":  round(avg_sc_window, 2) if avg_sc_window is not None else None,
            "Saved_Per_Kg":   round(saved_per_kg, 2) if saved_per_kg is not None else None,
            "Saved_Rs":       round(saved_rs, 2) if saved_rs is not None else None,
            "Verdict":        verdict,
            "Plants":         ", ".join(sorted(plants_in_combo)),
        })

    scorecard_rows.sort(key=lambda r: -(r["Saved_Rs"] or 0))

    # 7. KPIs
# 7. KPIs
    sc_df = pd.DataFrame(scorecard_rows)
    if sc_df.empty:
        kpis = {"total_saved": 0, "total_missed": 0, "win_rate": 0,
                "tonnage_mt": 0, "n_pos": 0, "n_combos": 0,
                "total_spend": 0, "overall_avg_buy": 0}
    else:
        saved_mask  = sc_df["Saved_Rs"].fillna(0) > 0
        missed_mask = sc_df["Saved_Rs"].fillna(0) < 0
        total_saved  = float(sc_df.loc[saved_mask,  "Saved_Rs"].sum())
        total_missed = float(-sc_df.loc[missed_mask, "Saved_Rs"].sum())  # absolute ₹
        n_with_data  = int((sc_df["Saved_Rs"].notna()).sum())
        win_rate     = (saved_mask.sum() / n_with_data * 100) if n_with_data else 0
        
        tonnage      = float(sc_df["Qty_MT"].sum())
        n_pos        = int(sc_df["N_POs"].sum())
        n_combos     = len(sc_df)
        
        # New calculations for Total Spend and Weighted Avg Buy Price
        total_spend = float(sc_df["Total_Spend"].sum())
        overall_avg_buy = total_spend / (tonnage * 1000) if tonnage > 0 else 0

        kpis = {
            "total_saved":  total_saved,
            "total_missed": total_missed,
            "win_rate":     win_rate,
            "tonnage_mt":   tonnage,
            "n_pos":        n_pos,
            "n_combos":     n_combos,
            "total_spend":  total_spend,
            "overall_avg_buy": overall_avg_buy
        }

    print(f"  [t2] step X: {time.time()-_t0:.2f}s"); _t0 = time.time()    

    return {"kpis": kpis, "scorecard": scorecard_rows, "po_detail": po_records}


# ─────────────────────────────────────────────────────────────────────────────
# Sparkline as inline SVG → data URI (works in any Dash html.Img)
# ─────────────────────────────────────────────────────────────────────────────

def sparkline_uri(values, width=140, height=32, color="#2563eb"):
    if not values or len(values) < 2:
        return None
    v_clean = [v for v in values if v is not None and not pd.isna(v)]
    if len(v_clean) < 2:
        return None
    vmin, vmax = min(v_clean), max(v_clean)
    rng = (vmax - vmin) or 1
    n = len(values)
    pts = []
    for i, v in enumerate(values):
        if v is None or pd.isna(v):
            continue
        x = (i / max(n - 1, 1)) * (width - 6) + 3
        y = height - 4 - ((v - vmin) / rng) * (height - 8)
        pts.append(f"{x:.1f},{y:.1f}")
    polyline = " ".join(pts)
    # Trend direction colors the line
    delta = values[-1] - values[0] if values[-1] is not None and values[0] is not None else 0
    stroke = color
    last_x, last_y = pts[-1].split(",")
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{width}" height="{height}" viewBox="0 0 {width} {height}">'
        f'<polyline fill="none" stroke="{stroke}" stroke-width="1.6" '
        f'stroke-linejoin="round" stroke-linecap="round" points="{polyline}"/>'
        f'<circle cx="{last_x}" cy="{last_y}" r="2.2" fill="{stroke}"/>'
        f'</svg>'
    )
    return "data:image/svg+xml;utf8," + urllib.parse.quote(svg)


# ─────────────────────────────────────────────────────────────────────────────
# 🎨 Theme: Minimalist light/dark via CSS variables
#    Persisted to localStorage → survives page reload.
# ─────────────────────────────────────────────────────────────────────────────

CUSTOM_INDEX = """
<!DOCTYPE html>
<html>
<head>
    {%metas%}
    <title>{%title%}</title>
    {%favicon%}
    {%css%}
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Inter:ital,opsz,wght@0,14..32,100..900;1,14..32,100..900&display=swap" rel="stylesheet">
    <style>
      :root {
        --bg:           #030712;
        --bg-mesh:      radial-gradient(at 0% 0%, rgba(99, 102, 241, 0.15) 0px, transparent 50%),
                        radial-gradient(at 100% 0%, rgba(168, 85, 247, 0.15) 0px, transparent 50%),
                        radial-gradient(at 100% 100%, rgba(236, 72, 153, 0.1) 0px, transparent 50%),
                        radial-gradient(at 0% 100%, rgba(59, 130, 246, 0.1) 0px, transparent 50%);
        --glass:        rgba(17, 24, 39, 0.7);
        --glass-strong: rgba(31, 41, 55, 0.88);
        --glass-nav:    rgba(3, 7, 18, 0.82);
        --surface:      rgba(31, 41, 55, 0.5);
        --surface-2:    rgba(55, 65, 81, 0.5);
        --surface-3:    rgba(75, 85, 99, 0.5);
        --border:       rgba(255, 255, 255, 0.07);
        --border-strong:rgba(255, 255, 255, 0.13);
        --text:         #f9fafb;
        --text-muted:   #9ca3af;
        --text-faint:   #4b5563;
        --accent:       #6366f1;
        --accent-hover: #818cf8;
        --accent-soft:  rgba(99, 102, 241, 0.12);
        --success:      #10b981;
        --success-bg:   rgba(16, 185, 129, 0.1);
        --danger:       #ef4444;
        --danger-bg:    rgba(239, 68, 68, 0.1);
        --warning:      #f59e0b;
        --warning-bg:   rgba(245, 158, 11, 0.1);
        --blur:         blur(14px) saturate(170%);
        --blur-light:   blur(8px) saturate(140%);
        --shadow:       0 2px 8px rgba(0,0,0,0.18), 0 1px 2px rgba(0,0,0,0.1);
        --shadow-lg:    0 16px 32px rgba(0,0,0,0.28), 0 6px 12px rgba(0,0,0,0.14);
        --shadow-glow:  0 0 18px rgba(99, 102, 241, 0.28);
        --radius:       14px;
        --radius-sm:    8px;
        --radius-xs:    6px;

        /* ── control sizing tokens ── */
        --ctrl-h:       32px;
        --ctrl-fs:      12px;
        --ctrl-px:      10px;
        --ctrl-gap:     8px;
      }
      [data-theme="light"] {
        --bg:           #f4f6fb;
        --bg-mesh:      radial-gradient(at 0% 0%, rgba(99, 102, 241, 0.07) 0px, transparent 50%),
                        radial-gradient(at 100% 0%, rgba(168, 85, 247, 0.07) 0px, transparent 50%),
                        radial-gradient(at 50% 50%, rgba(255, 255, 255, 0.6) 0px, transparent 100%);
        --glass:        rgba(255, 255, 255, 0.72);
        --glass-strong: rgba(255, 255, 255, 0.94);
        --glass-nav:    rgba(244, 246, 251, 0.82);
        --surface:      rgba(241, 245, 249, 0.82);
        --surface-2:    rgba(226, 232, 240, 0.82);
        --surface-3:    rgba(203, 213, 225, 0.82);
        --border:       rgba(0, 0, 0, 0.055);
        --border-strong:rgba(0, 0, 0, 0.1);
        --text:         #0f172a;
        --text-muted:   #64748b;
        --text-faint:   #94a3b8;
        --accent:       #4f46e5;
        --accent-hover: #4338ca;
        --accent-soft:  rgba(79, 70, 229, 0.08);
        --success:      #059669;
        --success-bg:   rgba(5, 150, 105, 0.08);
        --danger:       #dc2626;
        --danger-bg:    rgba(220, 38, 38, 0.08);
        --warning:      #d97706;
        --warning-bg:   rgba(217, 119, 6, 0.08);
        --shadow:       0 1px 4px rgba(0,0,0,0.08), 0 1px 2px rgba(0,0,0,0.05);
        --shadow-lg:    0 10px 24px rgba(0,0,0,0.1), 0 4px 8px rgba(0,0,0,0.06);
        --shadow-glow:  0 0 14px rgba(79, 70, 229, 0.14);
        --radius:       14px;
        --radius-sm:    8px;
        --radius-xs:    6px;
      }
      [data-theme="dark"] {
        --bg:           #000000;
        --bg-mesh:      radial-gradient(at 0% 0%, rgba(99, 102, 241, 0.18) 0px, transparent 50%),
                        radial-gradient(at 100% 0%, rgba(168, 85, 247, 0.18) 0px, transparent 50%),
                        radial-gradient(at 100% 100%, rgba(236, 72, 153, 0.12) 0px, transparent 50%),
                        radial-gradient(at 0% 100%, rgba(59, 130, 246, 0.12) 0px, transparent 50%);
        --glass:        rgba(10, 14, 26, 0.92);
        --glass-strong: rgba(16, 22, 38, 0.97);
        --glass-nav:    rgba(6, 8, 18, 0.95);
        --surface:      rgba(18, 24, 42, 0.95);
        --surface-2:    rgba(26, 34, 56, 0.95);
        --surface-3:    rgba(36, 46, 70, 0.95);
        --border:       rgba(255, 255, 255, 0.09);
        --border-strong:rgba(255, 255, 255, 0.16);
        --text:         #f1f5f9;
        --text-muted:   #94a3b8;
        --text-faint:   #475569;
        --accent:       #6366f1;
        --accent-hover: #818cf8;
        --accent-soft:  rgba(99, 102, 241, 0.18);
        --success:      #10b981;
        --success-bg:   rgba(16, 185, 129, 0.12);
        --danger:       #ef4444;
        --danger-bg:    rgba(239, 68, 68, 0.12);
        --warning:      #f59e0b;
        --warning-bg:   rgba(245, 158, 11, 0.12);
        --shadow:       0 2px 10px rgba(0,0,0,0.5), 0 1px 3px rgba(0,0,0,0.3);
        --shadow-lg:    0 20px 40px rgba(0,0,0,0.6), 0 8px 16px rgba(0,0,0,0.4);
        --shadow-glow:  0 0 20px rgba(99, 102, 241, 0.32);
        --radius:       14px;
        --radius-sm:    8px;
        --radius-xs:    6px;
      }

      * { box-sizing: border-box; }
      html, body, #react-entry-point, #_dash-app-content {
        background: var(--bg); background-image: var(--bg-mesh);
        background-attachment: fixed;
        color: var(--text); margin: 0; padding: 0;
        font-family: 'Inter', -apple-system, "SF Pro Text",
                     "Segoe UI", Roboto, "Helvetica Neue", sans-serif;
        -webkit-font-smoothing: antialiased;
        font-size: 13px;
        transition: background 220ms ease, color 220ms ease;
      }

      /* ── Header ── */
      .app-header {
        position: sticky; top: 0; z-index: 200;
        background: var(--glass-nav);
        -webkit-backdrop-filter: var(--blur);
        backdrop-filter: var(--blur);
        border-bottom: 1px solid var(--border);
        padding: 10px 24px;
        display: flex; align-items: center; justify-content: space-between;
        box-shadow: 0 1px 0 var(--border);
      }
      .app-brand {
        font-size: 14px; font-weight: 700; letter-spacing: -.025em;
        display: flex; align-items: center; gap: 9px;
      }
      .britannia-logo {
        height: 32px; width: auto; object-fit: contain;
        filter: drop-shadow(0 1px 3px rgba(0,0,0,0.18));
        flex-shrink: 0;
      }
      .app-sub {
        font-size: 11px; color: var(--text-muted);
        margin-left: 10px; font-weight: 400; opacity: 0.8;
      }
      .theme-btn {
        background: var(--surface-2);
        -webkit-backdrop-filter: var(--blur-light); backdrop-filter: var(--blur-light);
        border: 1px solid var(--border-strong);
        color: var(--text); width: 30px; height: 30px;
        border-radius: var(--radius-sm);
        cursor: pointer; font-size: 14px; display: inline-flex;
        align-items: center; justify-content: center;
        transition: all 130ms ease; box-shadow: var(--shadow);
      }
      .theme-btn:hover { background: var(--surface-3); transform: scale(1.06); }

      /* ── Container ── */
      .container { max-width: 1600px; margin: 0 auto; padding: 20px 24px 80px; }

      /* ── Glass card ── */
      .card {
        background: var(--glass);
        -webkit-backdrop-filter: var(--blur);
        backdrop-filter: var(--blur);
        border: 1px solid var(--border);
        border-radius: var(--radius); padding: 16px; margin-bottom: 14px;
        box-shadow: var(--shadow);
        transition: box-shadow 170ms ease;
        overflow: visible !important;
      }
      .card:hover { box-shadow: var(--shadow-lg); }
      .card h3, .card h4 { margin: 0 0 4px 0; font-size: 13px; font-weight: 600; }

      /* ── Labels ── */
      .label {
        font-size: 10px; font-weight: 700; color: var(--text-muted);
        text-transform: uppercase; letter-spacing: .08em;
        margin-bottom: 5px; display: block; line-height: 1;
      }

      /* ── Filter row ── */
      .filter-row {
        display: flex; gap: var(--ctrl-gap);
        flex-wrap: wrap; align-items: flex-end;
        position: relative; z-index: 100;
      }
      .filter-cell {
        flex: 1 1 140px; min-width: 120px;
        position: relative; z-index: 100;
      }

      /* ── Datepicker z-index fix ── */
      .SingleDatePicker { position: relative; }
      .SingleDatePicker_picker {
        z-index: 10000 !important;
        position: absolute !important;
        top: auto !important;
        bottom: 100% !important;
      }

      /* ── Compact Select / Dropdown controls ── */
      .Select-control {
        height: var(--ctrl-h) !important;
        min-height: var(--ctrl-h) !important;
        border-radius: var(--radius-xs) !important;
        border: 1px solid var(--border-strong) !important;
        background: var(--surface) !important;
        -webkit-backdrop-filter: var(--blur-light) !important;
        backdrop-filter: var(--blur-light) !important;
        display: flex; align-items: center;
        padding: 0 var(--ctrl-px) !important;
        transition: border-color 130ms ease, box-shadow 130ms ease;
        cursor: pointer;
      }
      .Select-control:hover {
        border-color: var(--accent) !important;
        box-shadow: 0 0 0 3px var(--accent-soft) !important;
      }
      .is-focused .Select-control, .is-focused:not(.is-open) .Select-control {
        border-color: var(--accent) !important;
        box-shadow: 0 0 0 3px var(--accent-soft) !important;
        outline: none !important;
      }
      .Select-value, .Select-placeholder, .Select-input {
        font-size: var(--ctrl-fs) !important;
        line-height: var(--ctrl-h) !important;
        height: var(--ctrl-h) !important;
        padding: 0 !important;
        color: var(--text) !important;
      }
      .Select-placeholder { color: var(--text-muted) !important; }
      .Select-input input  {
        font-size: var(--ctrl-fs) !important;
        color: var(--text) !important;
        padding: 0 !important; height: auto !important;
      }
      .Select-arrow-zone { padding: 0 4px 0 0 !important; width: 20px !important; }
      .Select-arrow {
        border-top-color: var(--text-muted) !important;
        border-width: 4px 4px 0 !important;
      }
      .is-open .Select-arrow { border-bottom-color: var(--text-muted) !important; }
      .Select-clear-zone { width: 20px !important; }

      /* Dropdown menu */
      .Select-menu-outer {
        background: var(--glass-strong) !important;
        -webkit-backdrop-filter: var(--blur) !important;
        backdrop-filter: var(--blur) !important;
        border: 1px solid var(--border-strong) !important;
        border-radius: var(--radius-sm) !important;
        box-shadow: var(--shadow-lg) !important;
        z-index: 99999 !important;
        overflow: hidden;
        margin-top: 4px !important;
      }
      .is-open { z-index: 99999 !important; }
      .Select-menu { max-height: 200px !important; padding: 4px !important; }
      .Select-option {
        font-size: var(--ctrl-fs) !important;
        padding: 7px 10px !important;
        border-radius: var(--radius-xs) !important;
        color: var(--text) !important;
        background: transparent !important;
        cursor: pointer;
        transition: background 100ms ease;
      }
      .Select-option:hover,
      .Select-option.is-focused {
        background: var(--accent-soft) !important;
        color: var(--accent-hover) !important;
      }
      .Select-option.is-selected {
        background: var(--accent-soft) !important;
        color: var(--accent) !important;
        font-weight: 600;
      }
      .Select--multi .Select-value {
        background: var(--accent-soft) !important;
        border: 1px solid rgba(99,102,241,0.3) !important;
        border-radius: 4px !important;
        color: var(--accent-hover) !important;
        font-size: 11px !important;
        margin: 3px 3px 0 0 !important;
        padding: 2px 6px !important;
        line-height: 1.5 !important; height: auto !important;
      }
      .Select--multi .Select-value-label { color: var(--accent-hover) !important; }
      .Select--multi .Select-value-icon  {
        border-right: 1px solid rgba(99,102,241,0.3) !important;
        color: var(--accent) !important;
        padding: 2px 5px !important;
      }

      /* ── Date inputs ── */
      .DateInput_input {
        height: var(--ctrl-h) !important;
        font-size: var(--ctrl-fs) !important;
        padding: 0 var(--ctrl-px) !important;
        border-radius: var(--radius-xs) !important;
        background: var(--surface) !important;
        border: 1px solid var(--border-strong) !important;
        color: var(--text) !important;
        line-height: var(--ctrl-h) !important;
        transition: border-color 130ms ease, box-shadow 130ms ease;
      }
      .DateInput_input:hover,
      .DateInput_input__focused {
        border-color: var(--accent) !important;
        box-shadow: 0 0 0 3px var(--accent-soft) !important;
        outline: none !important;
      }
      .DateInput, .DateRangePickerInput {
        background: transparent !important;
        border: none !important;
      }
      .DateRangePickerInput_arrow { color: var(--text-muted); font-size: 12px; padding: 0 4px; }

      /* ── Buttons ── */
      .btn {
        height: var(--ctrl-h); padding: 0 16px;
        border-radius: var(--radius-xs);
        font-weight: 600; font-size: var(--ctrl-fs);
        cursor: pointer; border: 1px solid transparent;
        display: inline-flex; align-items: center; gap: 5px;
        transition: all 130ms ease; letter-spacing: -.01em;
        white-space: nowrap;
      }
      .btn-primary {
        background: var(--accent); color: #fff;
        box-shadow: 0 2px 10px rgba(99,102,241,0.32);
      }
      .btn-primary:hover {
        background: var(--accent-hover);
        box-shadow: 0 4px 16px rgba(99,102,241,0.42);
        transform: translateY(-1px);
      }
      .btn-secondary {
        background: var(--surface-2); color: var(--text);
        -webkit-backdrop-filter: var(--blur-light); backdrop-filter: var(--blur-light);
        border-color: var(--border-strong); box-shadow: var(--shadow);
      }
      .btn-secondary:hover {
        background: var(--surface-3); border-color: var(--accent);
        color: var(--accent-hover); transform: translateY(-1px);
      }

      /* ── Pills ── */
      .pill {
        display: inline-block; padding: 2px 8px;
        border-radius: 999px; font-size: 10px;
        font-weight: 700; letter-spacing: .03em;
      }
      .pill-success { background: var(--success-bg); color: var(--success); }
      .pill-danger  { background: var(--danger-bg);  color: var(--danger); }
      .pill-warning { background: var(--warning-bg); color: var(--warning); }
      .pill-muted   { background: var(--surface-3);  color: var(--text-muted); }

      /* ── KPI cards ── */
      .kpi-grid {
        display: grid; gap: 12px;
        grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
        margin-bottom: 16px;
      }
      .kpi {
        background: var(--glass);
        -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur);
        border: 1px solid var(--border); border-radius: var(--radius);
        padding: 16px 18px; box-shadow: var(--shadow);
        position: relative;
        transition: transform 150ms ease, box-shadow 150ms ease;
      }
      .kpi::before {
        content: ""; position: absolute; top: 0; left: 0; right: 0; height: 2px;
        background: linear-gradient(90deg, var(--accent), transparent);
        border-radius: var(--radius) var(--radius) 0 0;
      }
      .kpi:hover { transform: translateY(-2px); box-shadow: var(--shadow-lg); }
      .kpi-label {
        font-size: 10px; color: var(--text-muted);
        text-transform: uppercase; letter-spacing: .08em;
        font-weight: 700; margin-bottom: 8px;
      }
      .kpi-value {
        font-size: 22px; font-weight: 700; line-height: 1.15;
        letter-spacing: -.025em; font-feature-settings: 'tnum';
      }
      .kpi-sub   { font-size: 11px; color: var(--text-muted); margin-top: 5px; }
      .kpi-success .kpi-value { color: var(--success); }
      .kpi-danger  .kpi-value { color: var(--danger); }
      .kpi-accent  .kpi-value { color: var(--accent); }

      /* ── Hero card ── */
      .hero {
        background: linear-gradient(130deg,
          rgba(79,70,229,0.88) 0%, rgba(37,84,214,0.92) 100%);
        -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur);
        color: #fff; border-radius: var(--radius); padding: 22px 24px;
        margin-bottom: 16px;
        box-shadow: 0 10px 36px rgba(79,70,229,0.28),
                    0 1px 0 rgba(255,255,255,0.13) inset;
        border: 1px solid rgba(255,255,255,0.15);
        display: flex; align-items: center; flex-wrap: wrap; gap: 20px;
      }
      .hero-eyebrow {
        font-size: 10px; font-weight: 700; letter-spacing: .1em;
        text-transform: uppercase; opacity: .82;
      }
      .hero-vendor  { font-size: 20px; font-weight: 700; margin: 3px 0 0; }
      .hero-cluster { font-size: 12px; opacity: .88; }
      .hero-price   {
        font-size: 32px; font-weight: 700;
        font-feature-settings: 'tnum'; letter-spacing: -.025em;
      }
      .hero-meta    { font-size: 12px; opacity: .9; }
      .hero-meta strong { font-weight: 600; }

      /* ── Leaderboard table ── */
      .lb-table-wrap { overflow-x: auto; width: 100%; -webkit-overflow-scrolling: touch; }
      .lb-table {
        width: 100%; border-collapse: separate; border-spacing: 0;
        font-size: 12px; background: transparent;
      }
      .lb-table th {
        text-align: left; padding: 9px 12px;
        background: var(--surface-2); color: var(--text-muted);
        font-size: 10px; font-weight: 700; text-transform: uppercase;
        letter-spacing: .06em; border-bottom: 1px solid var(--border);
        position: sticky; top: 0; z-index: 2;
        -webkit-backdrop-filter: var(--blur-light); backdrop-filter: var(--blur-light);
      }
      .lb-table th:first-child { border-radius: var(--radius-sm) 0 0 0; }
      .lb-table th:last-child  { border-radius: 0 var(--radius-sm) 0 0; }

      /* ── Freeze first 4 identifier columns: #, Vendor, Name, Cluster ── */
      .lb-table th:nth-child(1), .lb-table td:nth-child(1) { position: sticky; left: 0;     z-index: 3; }
      .lb-table th:nth-child(2), .lb-table td:nth-child(2) { position: sticky; left: 40px;  z-index: 3; }
      .lb-table th:nth-child(3), .lb-table td:nth-child(3) { position: sticky; left: 128px; z-index: 3; }
      .lb-table th:nth-child(4), .lb-table td:nth-child(4) { position: sticky; left: 296px; z-index: 3; }
      /* header corners sit above frozen body cells */
      .lb-table th:nth-child(1), .lb-table th:nth-child(2), .lb-table th:nth-child(3), .lb-table th:nth-child(4) { z-index: 5; }
      /* frozen body cells need an opaque bg so scrolling columns don't show through */
      .lb-table td:nth-child(1), .lb-table td:nth-child(2), .lb-table td:nth-child(3), .lb-table td:nth-child(4) {
        background: var(--surface); 
      }
      /* shadow on the right edge of the frozen block (4th col) */
      .lb-table th:nth-child(4), .lb-table td:nth-child(4) {
        box-shadow: 3px 0 5px -2px rgba(0,0,0,0.25);
      }
      .lb-table td {
        padding: 9px 12px; border-bottom: 1px solid var(--border);
        vertical-align: middle; color: var(--text);
        background: var(--glass); transition: background 100ms ease;
      }
      .lb-table tr:last-child td { border-bottom: none; }
      .lb-table tr:hover td {
        background: var(--glass-strong) !important; cursor: pointer;
      }
      .lb-table .num {
        font-feature-settings: 'tnum'; font-variant-numeric: tabular-nums;
      }
      .lb-rank {
        display: inline-flex; align-items: center; justify-content: center;
        width: 22px; height: 22px; border-radius: 6px;
        background: var(--surface-2); color: var(--text);
        font-size: 11px; font-weight: 700;
        border: 1px solid var(--border);
      }
      .lb-rank-1 {
        background: linear-gradient(135deg, var(--accent), var(--accent-hover));
        color: #fff; border-color: transparent;
        box-shadow: 0 2px 6px rgba(99,102,241,0.32);
      }

      /* ── Dark mode overrides ── */
      [data-theme="dark"] * { color: var(--text); }

      [data-theme="dark"] input,
      [data-theme="dark"] textarea,
      [data-theme="dark"] select {
        background-color: #ffffff !important;
        color: #0f172a !important;
        caret-color: #0f172a !important;
      }
      [data-theme="dark"] input::placeholder,
      [data-theme="dark"] textarea::placeholder { color: #94a3b8 !important; opacity: 1 !important; }
      [data-theme="dark"] .Select-control {
        background-color: #ffffff !important;
        border-color: rgba(0,0,0,0.15) !important;
      }
      [data-theme="dark"] .DateInput_input,
      [data-theme="dark"] .DateInput,
      [data-theme="dark"] .SingleDatePickerInput,
      [data-theme="dark"] .DateRangePickerInput {
        background-color: #ffffff !important;
        color: #0f172a !important;
      }
      /* Single-value selected text — always black in dark mode */
      [data-theme="dark"] .Select-value,
      [data-theme="dark"] .Select-value-label,
      [data-theme="dark"] .Select-placeholder,
      [data-theme="dark"] .Select-input input,
      [data-theme="dark"] .Select-input,
      [data-theme="dark"] .Select-single-value { color: #0f172a !important; }
      /* Arrow */
      [data-theme="dark"] .Select-arrow { border-top-color: var(--text-muted) !important; }
      [data-theme="dark"] .is-open .Select-arrow { border-bottom-color: var(--text-muted) !important; }

      /* Dropdown menu panel */
      [data-theme="dark"] .Select-menu-outer {
        background: #0d1120 !important;
        border-color: var(--border-strong) !important;
      }
      [data-theme="dark"] .Select-option {
        background: transparent !important;
        color: var(--text) !important;
      }
      [data-theme="dark"] .Select-option:hover,
      [data-theme="dark"] .Select-option.is-focused {
        background: var(--accent-soft) !important;
        color: var(--accent-hover) !important;
      }
      [data-theme="dark"] .Select-option.is-selected {
        background: rgba(99,102,241,0.22) !important;
        color: #a5b4fc !important;
        font-weight: 600;
      }
      /* VirtualizedSelect (if used) */
      [data-theme="dark"] .VirtualizedSelectOption {
        background: transparent !important;
        color: var(--text) !important;
      }
      [data-theme="dark"] .VirtualizedSelectFocusedOption {
        background: var(--accent-soft) !important;
        color: var(--accent-hover) !important;
      }

      /* Multi-select tags */
      [data-theme="dark"] .Select--multi .Select-value {
        background: rgba(99,102,241,0.2) !important;
        border: 1px solid rgba(99,102,241,0.4) !important;
        color: #c7d2fe !important;
      }
      [data-theme="dark"] .Select--multi .Select-value-label { color: #c7d2fe !important; }
      [data-theme="dark"] .Select--multi .Select-value-icon {
        color: #818cf8 !important;
        border-right-color: rgba(99,102,241,0.4) !important;
      }
      [data-theme="dark"] .Select--multi .Select-value-icon:hover {
        background: rgba(99,102,241,0.35) !important;
        color: #fff !important;
      }

      /* Date inputs */
      [data-theme="dark"] .DateInput_input {
        background: var(--surface) !important;
        color: var(--text) !important;
        border-color: var(--border-strong) !important;
      }
      [data-theme="dark"] .DateRangePickerInput,
      [data-theme="dark"] .SingleDatePickerInput {
        background: transparent !important;
        border-color: transparent !important;
      }

      /* Labels, text, misc */
      [data-theme="dark"] label, [data-theme="dark"] .label { color: var(--text-muted) !important; }
      [data-theme="dark"] p  { color: var(--text) !important; }
      [data-theme="dark"] h3, [data-theme="dark"] h4 { color: var(--text) !important; }

      /* Sliders */
      [data-theme="dark"] .rc-slider-rail  { background: var(--surface-3) !important; }
      [data-theme="dark"] .rc-slider-track { background: var(--accent) !important; }
      [data-theme="dark"] .rc-slider-handle { border-color: var(--accent) !important; background: #1a1e30 !important; }

      /* Calendar */
      [data-theme="dark"] .CalendarMonth_caption,
      [data-theme="dark"] .CalendarMonth_caption strong { color: var(--text) !important; }
      [data-theme="dark"] .DayPicker_weekHeader_li small { color: var(--text-muted) !important; }
      [data-theme="dark"] .CalendarDay__default { color: var(--text) !important; }
      [data-theme="dark"] .DayPickerNavigation_svg { fill: var(--text) !important; }

      /* DataTable */
      [data-theme="dark"] .dash-spreadsheet td,
      [data-theme="dark"] .dash-spreadsheet th { color: var(--text) !important; }

      /* Plotly */
      [data-theme="dark"] .js-plotly-plot text,
      [data-theme="dark"] .js-plotly-plot .gtitle { fill: var(--text) !important; }
      [data-theme="dark"] .js-plotly-plot .xtick text,
      [data-theme="dark"] .js-plotly-plot .ytick text { fill: var(--text-muted) !important; }

      /* ── Calendar popup ── */
      .SingleDatePicker_picker,
      .DayPicker, .DayPicker__horizontal,
      .DayPicker__withBorder {
        z-index: 9999 !important; position: relative;
        background: var(--glass-strong) !important;
        -webkit-backdrop-filter: var(--blur) !important;
        backdrop-filter: var(--blur) !important;
        border: 1px solid var(--border-strong) !important;
        border-radius: var(--radius) !important;
        box-shadow: var(--shadow-lg) !important;
      }
      .SingleDatePickerInput, .SingleDatePicker { position: relative; z-index: auto; }
      .CalendarMonth, .CalendarMonthGrid,
      .DayPicker_transitionContainer, .DayPicker_focusRegion {
        background: transparent !important; color: var(--text) !important;
      }
      .CalendarMonth_table { background: transparent !important; }
      .CalendarMonth_caption,
      .CalendarMonth_caption strong { color: var(--text) !important; font-weight: 700 !important; }
      .DayPicker_weekHeader_li small,
      .DayPicker_weekHeader ul { color: var(--text-muted) !important; }
      .CalendarDay__default {
        background: transparent !important; color: var(--text) !important;
        border: 1px solid var(--border) !important;
        font-size: 12px !important;
      }
      .CalendarDay__default:hover {
        background: var(--accent-soft) !important; color: var(--accent-hover) !important;
      }
      .CalendarDay__selected, .CalendarDay__selected:hover,
      .CalendarDay__selected_start, .CalendarDay__selected_end {
        background: var(--accent) !important; color: #fff !important;
        border-color: var(--accent) !important;
      }
      .CalendarDay__blocked_out_of_range,
      .CalendarDay__blocked_out_of_range:hover {
        color: var(--text-faint) !important; background: transparent !important;
      }
      .DayPickerNavigation_button {
        background: var(--surface-2) !important;
        border: 1px solid var(--border-strong) !important;
        border-radius: 6px !important;
      }
      .DayPickerNavigation_svg { fill: var(--text) !important; }

      /* ── Tabs ── */
      .dash-tabs {
        border-bottom: 1px solid var(--border) !important;
        background: transparent !important;
      }
      .dash-tab {
        background: transparent !important; color: var(--text-muted) !important;
        border: none !important; padding: 10px 16px !important;
        font-weight: 500 !important; font-size: 12px !important;
        border-bottom: 2px solid transparent !important;
        transition: all 130ms ease; letter-spacing: -.01em;
      }
      .dash-tab:hover { color: var(--text) !important; }
      .dash-tab--selected {
        background: transparent !important; color: var(--accent) !important;
        border-bottom-color: var(--accent) !important; font-weight: 700 !important;
      }

      /* ── DataTable ── */
      .dash-table-container .dash-spreadsheet-container .dash-spreadsheet-inner {
        background: var(--glass) !important;
        -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur);
      }
      .dash-table-container .dash-header,
      .dash-table-container th {
        background: var(--surface-2) !important; color: var(--text-muted) !important;
        border-bottom: 1px solid var(--border-strong) !important;
        font-weight: 700 !important; font-size: 11px !important;
      }
      .dash-table-container td, .dash-cell {
        background: var(--glass) !important; color: var(--text) !important;
        border-bottom: 1px solid var(--border) !important;
        font-size: 12px !important;
      }
      .dash-table-container .dash-cell:hover,
      .dash-table-container tr:hover td { background: var(--glass-strong) !important; }

      /* ── Modal ── */
      .modal-backdrop {
        position: fixed; inset: 0;
        background: rgba(8,14,31,0.55);
        -webkit-backdrop-filter: blur(8px); backdrop-filter: blur(8px);
        z-index: 9999; display: flex; align-items: center;
        justify-content: center; padding: 20px;
      }
      [data-theme="dark"] .modal-backdrop { background: rgba(0,0,0,0.72); }
      .modal-card {
        background: var(--glass-strong);
        -webkit-backdrop-filter: var(--blur); backdrop-filter: var(--blur);
        border: 1px solid var(--border); border-radius: var(--radius);
        box-shadow: var(--shadow-lg); width: min(940px, 96vw);
        max-height: 90vh; display: flex; flex-direction: column; overflow: hidden;
      }
      .modal-head {
        padding: 14px 18px; border-bottom: 1px solid var(--border);
        display: flex; justify-content: space-between; align-items: center;
        background: var(--surface-2);
      }
      .modal-title { font-size: 14px; font-weight: 700; color: var(--text); }
      .modal-close {
        background: transparent; border: none; cursor: pointer;
        font-size: 22px; color: var(--text-muted); padding: 0 4px;
        line-height: 1; font-weight: 300; border-radius: var(--radius-xs);
        transition: color 120ms ease, background 120ms ease;
      }
      .modal-close:hover { color: var(--text); background: var(--surface-3); }
      .modal-body {
        padding: 18px; overflow-y: auto;
        max-height: calc(90vh - 60px); background: var(--glass);
      }

      /* ── Misc ── */
      .sparkline    { height: 28px; vertical-align: middle; }
      .empty-state  { text-align: center; padding: 36px 20px;
                      color: var(--text-muted); font-size: 12px; }
      .status-line  { font-size: 11px; color: var(--text-muted); margin: 5px 0; }
      .delta-up     { color: var(--danger);  font-weight: 600; }
      .delta-down   { color: var(--success); font-weight: 600; }
      .delta-flat   { color: var(--text-muted); font-weight: 600; }

      /* ── Scrollbar ── */
      ::-webkit-scrollbar { width: 5px; height: 5px; }
      ::-webkit-scrollbar-track { background: transparent; }
      ::-webkit-scrollbar-thumb {
        background: var(--border-strong); border-radius: 99px;
      }
      ::-webkit-scrollbar-thumb:hover { background: var(--text-faint); }
    </style>

    <script>
      (function() {
        function paintDark() {
          const isDark = document.documentElement.getAttribute('data-theme') === 'dark'
                      || document.body.getAttribute('data-theme') === 'dark';
          if (!isDark) return;

          /* Keep inputs/selects/toggles WHITE with BLACK text in dark mode */
          document.querySelectorAll(
            'input, textarea, select, .DateInput, .DateInput_input, ' +
            '.SingleDatePickerInput, .DateRangePickerInput, ' +
            '.DateRangePickerInput__withBorder, .Select-control'
          ).forEach(el => {
            el.style.backgroundColor = '#ffffff';
            el.style.color = '#0f172a';
            el.style.caretColor = '#0f172a';
          });

          document.querySelectorAll(
            '.Select-value-label, .Select-placeholder, .Select-input input, ' +
            '.Select-value, .Select-single-value, .Select-option, ' +
            '.Select--single > .Select-control .Select-value, ' +
            '.VirtualizedSelectOption, .Select-noresults, ' +
            '.DateInput_input, .DateRangePickerInput_arrow'
          ).forEach(el => {
            el.style.color = '#0f172a';
            el.style.setProperty('color', '#0f172a', 'important');
          });
        }

        function init() {
          paintDark();
          const observer = new MutationObserver(paintDark);
          observer.observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['data-theme'] });
          observer.observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] });
        }

        if (document.readyState === 'loading') {
          document.addEventListener('DOMContentLoaded', init);
        } else { init(); }
      })();
    </script>
</head>
<body>
    {%app_entry%}
    <footer>{%config%}{%scripts%}{%renderer%}</footer>
</body>
</html>
"""

# ─────────────────────────────────────────────────────────────────────────────
# Reusable layout pieces
# ─────────────────────────────────────────────────────────────────────────────

def _scope_filter(tab_id, include_material=True, include_vendor=False):
    """Scope mode + selection + (optional vendor) + (optional material)."""
    cells = [
        html.Div([
            html.Label("Scope", className="label"),
            dcc.Dropdown(
                id={"tab": tab_id, "role": "scope-mode"},
                options=[{"label": "Plant",   "value": "plant"},
                         {"label": "State",   "value": "state"},
                         {"label": "Cluster", "value": "cluster"},
                         {"label": "Global",  "value": "global"}],
                value="state", clearable=False,
            ),
        ], className="filter-cell"),
        html.Div([
            html.Label("Selection", id={"tab": tab_id, "role": "selection-label"},
                       className="label"),
            dcc.Dropdown(id={"tab": tab_id, "role": "selection-value"},
                         clearable=False),
        ], className="filter-cell", style={"flex": "2 1 200px"}),
    ]
    if include_vendor:
        cells.append(html.Div([
            html.Label("Vendor", className="label"),
            dcc.Dropdown(id={"tab": tab_id, "role": "vendor"},
                         clearable=False, value=ALL_OPT),
        ], className="filter-cell"))
    if include_material:
        cells.append(html.Div([
            html.Label("Material", className="label",
                       style={"fontSize": "11px", "color": "var(--text-muted)"}),
            dcc.Dropdown(id={"tab": tab_id, "role": "material"},
                         clearable=False, value=ALL_OPT,
                         style={"fontSize": "12px", "opacity": "0.85"}),
        ], className="filter-cell", style={"flex": "1 1 160px"}))
    return cells


# ─────────────────────────────────────────────────────────────────────────────
# Tab 1: Purchase Helper
# ─────────────────────────────────────────────────────────────────────────────

def tool1_layout():
    return html.Div([
        # Coverage carry-over panel
        html.Div(id="t1-cov-plants"),

        # Hidden nav buttons (kept for callback compatibility)
        html.Button(id="t1-btn-prev", n_clicks=0, style={"display":"none"}),
        html.Button(id="t1-btn-next", n_clicks=0, style={"display":"none"}),
        # Hidden material selector (kept for callback compatibility — material comes from ribbon)
        dcc.Dropdown(id={"tab": "t1", "role": "material"}, value=ALL_OPT,
                     style={"display": "none"}),

        # Filters
        html.Div([
            html.Div(_scope_filter("t1", include_material=False), className="filter-row",
                     style={"position": "relative", "zIndex": 500}),
            html.Div([
                html.Div([
                    html.Label("As of date", className="label"),
                    dcc.DatePickerSingle(
                        id={"tab": "t1", "role": "as-of-date"},
                        date=RFQ_LATEST_DATE,
                        display_format="YYYY-MM-DD"),
                ], className="filter-cell"),
                html.Div([
                    dcc.RadioItems(
                        id={"tab": "t1", "role": "trend-days"},
                        options=[{"label": " 30d", "value": 30}],
                        value=30, inline=True,
                        style={"display": "none"},
                    ),
                ], style={"display": "none"}),
                html.Div([
                    html.Label("Activity filter", className="label"),
                    dcc.Checklist(
                        id={"tab": "t1", "role": "quoted-3m"},
                        options=[{"label": " Quoted in last 3 months only",
                                  "value": "yes"}],
                        value=[], inline=True,
                        inputStyle={"marginRight": "6px"},
                        labelStyle={"fontSize": "13px",
                                    "color": "var(--text)"},
                    ),
                    dcc.Checklist(
                        id="t1-quoted-today",
                        options=[{"label": " Quoted today only",
                                  "value": "yes"}],
                        value=["yes"], inline=True,
                        inputStyle={"marginRight": "6px"},
                        labelStyle={"fontSize": "13px",
                                    "color": "var(--accent)",
                                    "fontWeight": "600"},
                        style={"marginTop": "6px"},
                    ),
                ], className="filter-cell", style={"flex": "1 1 240px"}),
                html.Div([
                    html.Button("▶ Run", id={"tab": "t1", "role": "run-btn"},
                                n_clicks=0, className="btn btn-primary"),
                    html.Button("⬇ CSV", id="t1-download-btn",
                                n_clicks=0, className="btn btn-secondary",
                                style={"marginLeft": "8px"}),
                    dcc.Download(id="t1-download"),
                ], style={"flex": "0 0 auto", "alignSelf": "flex-end"}),
            ], className="filter-row", style={"marginTop": "12px", "position": "relative", "zIndex": 10}),
        ], className="card", style={"overflow": "visible", "position": "relative", "zIndex": 500}),

        # --- State Plant Ribbon (top, persists when switching to plant) ---
        html.Div(id="t1-state-plant-ribbon", style={"display": "none"}),

        # Material Ribbon
        html.Div(id="t1-material-ribbon", style={"display": "none"}),

        # Hero hidden — replaced by minimal trend card below
        html.Div(id="t1-hero", style={"display": "none"}),

        # Plant History Chart (Added previously)
        html.Div(id="t1-plant-history-chart"),

        # Vendor highlight panel
        html.Div(id="t1-vendor-panel", style={"display":"none"}, className="card"),
        dcc.Store(id="t1-selected-vendor", data=None),
        dcc.Store(id="t1-sort-store", data={"col": "Today_SC", "asc": True}),

        # Leaderboard
        html.Div([
            html.Div(id="t1-status", className="status-line"),
            dcc.Input(
                id="t1-row-search", type="text", debounce=True, value="",
                placeholder="🔍 Search Vendor Code, Name, Cluster, Plant, State…",
                style={"width": "100%", "maxWidth": "420px",
                       "padding": "8px 12px", "borderRadius": "8px",
                       "border": "1px solid var(--border-strong)",
                       "background": "var(--surface)", "color": "var(--text)",
                       "fontSize": "13px", "marginBottom": "12px"},
            ),
            html.Div(id="t1-leaderboard"),
        ], className="card"),

        # Buying Trend Card (moved to bottom)
        html.Div(id="t1-trend-card"),

        # Inspector panel — tiny collapsed bar
        html.Details([
            html.Summary("🔍 Inspect a vendor",
                         style={"cursor":"pointer","fontSize":"11px","fontWeight":"600",
                                "color":"var(--text-muted)","padding":"4px 10px",
                                "userSelect":"none","listStyle":"none",
                                "display":"inline-block","background":"var(--surface-2)",
                                "border":"1px solid var(--border)","borderRadius":"6px"}),
            html.Div(id="t1-inspector", style={"marginTop":"8px"}),
        ], style={"marginBottom":"6px"}),

        # Formula Editor — tiny collapsed bar
        html.Details([
            html.Summary("⚙️ Formula & What-If",
                         style={"cursor":"pointer","fontSize":"11px","fontWeight":"600",
                                "color":"var(--text-muted)","padding":"4px 10px",
                                "userSelect":"none","listStyle":"none",
                                "display":"inline-block","background":"var(--surface-2)",
                                "border":"1px solid var(--border)","borderRadius":"6px"}),
            html.Div([
            html.P("SC = (W − bran_coeff × B + processing) / maida_yield + F",
                   style={"color": "var(--text-muted)", "fontSize": "12px",
                          "marginBottom": "16px", "marginTop": "8px"}),
            html.Div([
                html.Div([
                    html.Label("Maida Yield (÷)", className="label"),
                    dcc.Input(id="t1-coeff-yield", type="number", value=0.72,
                              step=0.01, min=0.01, max=1.0,
                              style={"width": "100%", "padding": "8px 10px",
                                     "borderRadius": "8px", "border": "1px solid var(--border-strong)",
                                     "background": "var(--surface)", "color": "var(--text)",
                                     "fontSize": "13px"}),
                ], className="filter-cell", style={"flex": "1 1 120px"}),
                html.Div([
                    html.Label("Bran Coeff (×B)", className="label"),
                    dcc.Input(id="t1-coeff-bran", type="number", value=0.28,
                              step=0.01, min=0.0, max=1.0,
                              style={"width": "100%", "padding": "8px 10px",
                                     "borderRadius": "8px", "border": "1px solid var(--border-strong)",
                                     "background": "var(--surface)", "color": "var(--text)",
                                     "fontSize": "13px"}),
                ], className="filter-cell", style={"flex": "1 1 120px"}),
                html.Div([
                    html.Label("Processing Cost (+)", className="label"),
                    dcc.Input(id="t1-coeff-proc", type="number", value=1.00,
                              step=0.1, min=0.0,
                              style={"width": "100%", "padding": "8px 10px",
                                     "borderRadius": "8px", "border": "1px solid var(--border-strong)",
                                     "background": "var(--surface)", "color": "var(--text)",
                                     "fontSize": "13px"}),
                ], className="filter-cell", style={"flex": "1 1 120px"}),
            ], className="filter-row", style={"marginBottom": "20px"}),

            html.Hr(style={"border": "none", "borderTop": "1px solid var(--border)",
                           "margin": "0 0 20px"}),

            html.H4("🧮 What-If SC Calculator",
                    style={"margin": "0 0 12px", "fontSize": "14px"}),
            html.Div([
                html.Div([
                    html.Label("Avg Wheat W (₹/kg)", className="label"),
                    dcc.Input(id="t1-wi-wheat", type="number", placeholder="e.g. 24.5",
                              step=0.1,
                              style={"width": "100%", "padding": "8px 10px",
                                     "borderRadius": "8px", "border": "1px solid var(--border-strong)",
                                     "background": "var(--surface)", "color": "var(--text)",
                                     "fontSize": "13px"}),
                ], className="filter-cell", style={"flex": "1 1 140px"}),
                html.Div([
                    html.Label("Avg Bran B (₹/kg)", className="label"),
                    dcc.Input(id="t1-wi-bran", type="number", placeholder="e.g. 14.0",
                              step=0.1,
                              style={"width": "100%", "padding": "8px 10px",
                                     "borderRadius": "8px", "border": "1px solid var(--border-strong)",
                                     "background": "var(--surface)", "color": "var(--text)",
                                     "fontSize": "13px"}),
                ], className="filter-cell", style={"flex": "1 1 140px"}),
                html.Div([
                    html.Label("Avg Freight F (₹/kg)", className="label"),
                    dcc.Input(id="t1-wi-freight", type="number", placeholder="e.g. 1.2",
                              step=0.05,
                              style={"width": "100%", "padding": "8px 10px",
                                     "borderRadius": "8px", "border": "1px solid var(--border-strong)",
                                     "background": "var(--surface)", "color": "var(--text)",
                                     "fontSize": "13px"}),
                ], className="filter-cell", style={"flex": "1 1 140px"}),
                html.Div([
                    html.Label("What-If SC", className="label"),
                    html.Div(id="t1-wi-result",
                             style={"fontSize": "26px", "fontWeight": "700",
                                    "color": "var(--accent)", "letterSpacing": "-.02em",
                                    "fontFeatureSettings": "'tnum'",
                                    "padding": "4px 0"}),
                ], className="filter-cell", style={"flex": "1 1 140px"}),
            ], className="filter-row"),
            ], className="card", style={"marginTop":"8px"}),
        ], style={"marginBottom":"6px"}),

        # 🛒 Buying Cart (bottom, tiny pill summary)
        html.Details([
            html.Summary(id="t1-cart-bar",
                         style={"cursor":"pointer","fontSize":"12px","fontWeight":"700",
                                "color":"#fff","padding":"6px 14px",
                                "userSelect":"none","listStyle":"none",
                                "display":"inline-block","background":"var(--accent)",
                                "border":"1px solid var(--accent)","borderRadius":"999px",
                                "boxShadow":"0 2px 8px rgba(59,110,245,0.25)"}),
            html.Div([
                html.Div([
                    html.Button("🗑️ Clear", id="t1-cart-clear-btn", n_clicks=0,
                                className="btn btn-secondary"),
                    html.Button("⬇ Export CSV", id="t1-cart-download-btn", n_clicks=0,
                                className="btn btn-primary",
                                style={"marginLeft":"8px"}),
                    dcc.Download(id="t1-cart-download"),
                ], style={"display":"flex","gap":"6px","marginBottom":"10px","marginTop":"10px"}),
                html.Div(id="t1-cart-status", className="status-line"),
                html.Div(id="t1-cart-summary"),
            ], className="card"),
            dcc.Store(id="t1-cart-store", data=[]),
        ], style={"marginBottom":"10px"}),

        # --- NEW: Floating Ribbon (Hidden default) ---
        html.Div(id="t1-floating-ribbon", style={"display": "none"}),

        # Hidden store with full leaderboard data
        dcc.Store(id="t1-data-store"),
        # Nav store: carries new plant+material from next/prev into run callback
        dcc.Store(id="t1-nav-store", data=None),
        dcc.Store(id="t1-last-state-store", data=None),
    ])


# ─────────────────────────────────────────────────────────────────────────────
# Tab: Buying Intelligence
# ─────────────────────────────────────────────────────────────────────────────

def tab_bi_layout():
    mat_opts = [{"label": m, "value": m} for m in sorted(
        rfq_dump_df["Material Code"].dropna().astype(str)
        .str.replace(r"\.0$", "", regex=True).str.strip().unique()
    )]
    return html.Div([
        # ── Filters ──────────────────────────────────────────────────────────
        html.Div([
            html.Div([
                html.Label("Material", className="filter-label"),
                html.Div([
                    dcc.Dropdown(id="bi-material", options=mat_opts, placeholder="Select material(s)…",
                                 multi=True, clearable=True,
                                 style={"minWidth":"280px"}),
                    html.Button("Select All", id="bi-mat-all-btn", n_clicks=0,
                                style={"marginTop":"4px","fontSize":"11px","padding":"2px 10px",
                                       "background":"var(--glass)","color":"var(--text-muted)",
                                       "border":"1px solid var(--border)","borderRadius":"6px",
                                       "cursor":"pointer","width":"100%"}),
                ]),
            ], style={"display": "flex", "flexDirection": "column", "gap": "4px"}),
            html.Div([
                html.Label("Date Range", className="filter-label"),
                dcc.DatePickerRange(id="bi-daterange",
                                    display_format="DD-MM-YYYY",
                                    style={"fontSize": "13px"}),
            ], style={"display": "flex", "flexDirection": "column", "gap": "4px"}),
            html.Button("Run", id="bi-run-btn", className="run-btn",
                        style={"alignSelf": "flex-end", "height": "36px", "padding": "0 24px"}),
            html.Button("⬇ CSV", id="bi-download-btn", className="run-btn",
                        style={"alignSelf": "flex-end", "height": "36px", "padding": "0 16px",
                               "background": "var(--glass)", "color": "var(--text)",
                               "border": "1px solid var(--border)"}),
            dcc.Download(id="bi-download"),
            html.Div([
                html.Label("View By", className="filter-label", style={"marginBottom": "4px"}),
                dcc.RadioItems(id="bi-view",
                    options=[{"label": "Plant",           "value":"plant"},
                             {"label": "State",           "value":"state"},
                             {"label": "Region",          "value":"region"},
                             {"label": "MoM Corporate",   "value":"mom"}],
                    value="plant", inline=True,
                    inputStyle={"marginRight":"4px"},
                    labelStyle={"marginRight":"14px","fontSize":"13px"}),
            ], style={"display":"flex","flexDirection":"column","gap":"2px","alignSelf":"flex-end"}),
        ], style={"display": "flex", "flexWrap": "wrap", "gap": "16px",
                  "padding": "16px 24px", "alignItems": "flex-end",
                  "background": "var(--glass)", "borderBottom": "1px solid var(--border)"}),

        # ── KPI Strip ────────────────────────────────────────────────────────
        html.Div(id="bi-kpi-strip", style={"padding": "16px 24px"}),

        # ── Search ───────────────────────────────────────────────────────────
        html.Div([
            dcc.Input(
                id="bi-search", type="text", debounce=True, value="",
                placeholder="🔍 Search plant, state, region…",
                style={"width":"100%","maxWidth":"360px","padding":"8px 12px",
                       "borderRadius":"8px","border":"1px solid var(--border-strong)",
                       "background":"var(--surface)","color":"var(--text)",
                       "fontSize":"13px"},
            ),
        ], style={"padding":"0 24px 8px"}),

        # ── Table ────────────────────────────────────────────────────────────
        html.Div(id="bi-table", style={"padding": "0 24px 32px", "overflowX": "auto"}),

        dcc.Store(id="bi-data-store"),
        dcc.Store(id="bi-sort-store", data={"col":None,"asc":True}),
    ], style={"minHeight": "80vh"})


# ─────────────────────────────────────────────────────────────────────────────
# Tab 2: Savings Review
# ─────────────────────────────────────────────────────────────────────────────

def tool2_layout():
    return html.Div([
        html.Div([
            html.H3("💰  Savings Review", style={"margin": 0}),
            html.P("Did we beat the should-cost? Avg buying price (qty-weighted) "
                   "vs avg should-cost over the window — only for vendors & "
                   "materials we actually bought.",
                   style={"color": "var(--text-muted)", "marginTop": "6px",
                          "marginBottom": 0, "fontSize": "13px"}),
        ], className="card"),

        # Filters
        html.Div([
            html.Div(_scope_filter("t2", include_material=True), className="filter-row"),
            html.Div([
                html.Div([
                    html.Label("Start date", className="label"),
                    dcc.DatePickerSingle(
                        id={"tab": "t2", "role": "start-date"},
                        date=ANALYSIS["start_date"],
                        display_format="YYYY-MM-DD"),
                ], className="filter-cell"),
                html.Div([
                    html.Label("End date", className="label"),
                    dcc.DatePickerSingle(
                        id={"tab": "t2", "role": "end-date"},
                        date=ANALYSIS["end_date"],
                        display_format="YYYY-MM-DD"),
                ], className="filter-cell"),
                html.Div([
                    html.Button("▶ Run", id={"tab": "t2", "role": "run-btn"},
                                n_clicks=0, className="btn btn-primary"),
                    html.Button("⬇ CSV", id="t2-download-btn",
                                n_clicks=0, className="btn btn-secondary",
                                style={"marginLeft": "8px"}),
                    dcc.Download(id="t2-download"),
                ], style={"flex": "0 0 auto", "alignSelf": "flex-end"}),
            ], className="filter-row", style={"marginTop": "12px"}),
        ], className="card"),

        html.Div(id="t2-status", className="status-line"),

        # KPI tiles
        html.Div(id="t2-kpis"),

        # Scorecard
        html.Div([
            html.H4("Vendor × Material Scorecard",
                    style={"margin": "0 0 8px", "fontSize": "14px",
                           "color": "var(--text)"}),
            dcc.Input(
                id="t2-search", type="text", debounce=True, value="",
                placeholder="🔍 Search vendor, material, plant…",
                style={"width":"100%","maxWidth":"360px","padding":"7px 12px",
                       "borderRadius":"8px","border":"1px solid var(--border-strong)",
                       "background":"var(--surface)","color":"var(--text)",
                       "fontSize":"13px","marginBottom":"10px"},
            ),
            html.Div(id="t2-scorecard"),
        ], className="card"),

        # Hidden stores
        dcc.Store(id="t2-data-store"),

        # Modal shell (always in DOM; toggled via display style)
        html.Div([
            html.Div([
                html.Div([
                    html.Div(id="t2-modal-title", className="modal-title"),
                    html.Button("×", id="t2-modal-close", n_clicks=0,
                                className="modal-close"),
                ], className="modal-head"),
                html.Div(id="t2-modal-body", className="modal-body"),
            ], className="modal-card"),
        ], id="t2-modal", className="modal-backdrop", style={"display": "none"}),
    ])


# ─────────────────────────────────────────────────────────────────────────────
# COVERAGE TRACKER — data prep
# ─────────────────────────────────────────────────────────────────────────────

# Parse Material Wise CSV (utf-16, tab-separated, 3-row header)
_mw_raw = pd.read_csv(FILES["consumption"], encoding="utf-16", sep="\t", header=None)

# Row 0 = FY, Row 1 = Quarter, Row 2 = Month name — build combined labels for cols 5..18
_fy_row    = _mw_raw.iloc[0].tolist()
_month_row = _mw_raw.iloc[2].tolist()
COV_MONTH_OPTIONS = []
_COV_MONTH_COL_MAP = {}   # label → col index
for _ci in range(5, len(_mw_raw.columns) - 1):  # exclude last "Grand Total" col
    _fy  = str(_fy_row[_ci]).strip()
    _mon = str(_month_row[_ci]).strip()
    if _fy and _mon and _fy not in ("nan", "") and _mon not in ("nan", ""):
        _lbl = f"{_mon} {_fy}"
        if _lbl not in _COV_MONTH_COL_MAP:
            COV_MONTH_OPTIONS.append({"label": _lbl, "value": _lbl})
            _COV_MONTH_COL_MAP[_lbl] = _ci

# Data starts row 3 (0-indexed), cols: 0=Region,1=State,2=Cluster,3=Plant,4=Material
_mw_data = _mw_raw.iloc[3:].copy().reset_index(drop=True)
_mw_data.columns = range(len(_mw_data.columns))
_mw_data[3] = _mw_data[3].astype(str).str.strip()   # Plant
_mw_data[4] = _mw_data[4].astype(str).str.strip()   # Material

# Pending PO = sum of "Still to be delivered (qty)" per Plant+Material (kg → MT)
_pending_po = (
    sap_dump_df.groupby(["Plant", "Material"])["Still to be delivered (qty)"]
    .sum().reset_index()
    .rename(columns={"Still to be delivered (qty)": "Open PO"})
)
_pending_po["Plant"]    = _pending_po["Plant"].astype(str).str.strip()
_pending_po["Material"] = _pending_po["Material"].astype(str).str.strip()
_pending_po["Open PO"]  = _pending_po["Open PO"] / 1000


def _build_cov_base(month_label: str) -> pd.DataFrame:
    """Build ne_consumption_df for a given month label."""
    col_idx = _COV_MONTH_COL_MAP.get(month_label)
    if col_idx is None:
        return pd.DataFrame()
    df = _mw_data[[3, 4, 1, 0, col_idx]].copy()
    df.columns = ["Plant", "Material", "State", "Region", "Monthly Cons MT"]
    df["Monthly Cons MT"] = pd.to_numeric(
        df["Monthly Cons MT"].astype(str).str.replace(",", ""), errors="coerce"
    ).fillna(0)
    df = df.merge(_pending_po, on=["Plant", "Material"], how="left")
    df["Open PO"]       = df["Open PO"].fillna(0)
    df["Per Day Cons"]  = df["Monthly Cons MT"] / 25
    df["Coverage Days"] = df.apply(
        lambda r: round(r["Open PO"] / r["Per Day Cons"], 1) if r["Per Day Cons"] > 0 else 0, axis=1
    )
    df["Balance To Buy"] = df.apply(
        lambda r: round((45 - r["Coverage Days"]) * r["Per Day Cons"], 1), axis=1
    )
    return df


# ── Dynamic 6-month window: last 6 month columns in the data ───────────────
_6M_LABELS       = [opt["value"] for opt in COV_MONTH_OPTIONS[-6:]]
_6M_COL_INDICES  = [_COV_MONTH_COL_MAP[lbl] for lbl in _6M_LABELS]
_6M_RANGE_LABEL  = (f"{_6M_LABELS[0]} → {_6M_LABELS[-1]}"
                    if _6M_LABELS else "—")

def _build_cov_base_fixed() -> pd.DataFrame:
    """Average consumption across the fixed Nov-25 to Apr-26 window."""
    cols = _6M_COL_INDICES if _6M_COL_INDICES else list(_COV_MONTH_COL_MAP.values())
    if not cols:
        return pd.DataFrame()
    frames = []
    for ci in cols:
        sub = _mw_data[[3, 4, 1, 0, ci]].copy()
        sub.columns = ["Plant", "Material", "State", "Region", "Cons"]
        sub["Cons"] = pd.to_numeric(
            sub["Cons"].astype(str).str.replace(",", ""), errors="coerce"
        ).fillna(0)
        frames.append(sub)
    base = frames[0][["Plant", "Material", "State", "Region"]].copy()
    base["Monthly Cons MT"] = sum(f["Cons"] for f in frames) / len(frames)
    base = base.merge(_pending_po, on=["Plant", "Material"], how="left")
    base["Open PO"]      = base["Open PO"].fillna(0)
    base["Per Day Cons"] = base["Monthly Cons MT"] / 25
    base["Coverage Days"] = base.apply(
        lambda r: round(r["Open PO"] / r["Per Day Cons"], 1) if r["Per Day Cons"] > 0 else 0,
        axis=1
    )
    base["Balance To Buy"] = base.apply(
        lambda r: round((45 - r["Coverage Days"]) * r["Per Day Cons"], 1), axis=1
    )
    return base

print(f"✅ Material Wise CSV loaded: {len(_mw_data)} rows, {len(COV_MONTH_OPTIONS)} month options")
print(f"   Dynamic 6M window: {_6M_RANGE_LABEL} ({len(_6M_COL_INDICES)} columns)")


def _cov_color(days):
    if days >= 45:   return "#22c55e"   # green
    if days >= 20:   return "#f59e0b"   # amber
    return "#ef4444"                    # red


def _build_cov_region_tree(df):
    """Country → Region → State → Plant → Material → Vendor drill-down."""
    rows = []
    def _agg(sub):
        avg_cov = sub["Coverage Days"].mean() if not sub.empty else 0
        return {
            "Open PO":        round(sub["Open PO"].sum(), 1),
            "Monthly Avg Cons": round(sub["Monthly Cons MT"].sum(), 1),
            "Covered Till":   (pd.Timestamp.today() + pd.Timedelta(days=int(avg_cov))).strftime("%d %b").lstrip("0") if avg_cov > 0 else "—",
            "Balance To Buy": round(sub["Balance To Buy"].sum(), 1),
            "_color":         _cov_color(avg_cov),
        }

    # Level 1: Country
    corp = _agg(df)
    rows.append({"_id":"CORP","level":1,"has_children":True,"Label":"🏢 Corporate",**corp,"Material Category":""})

    for region, rdf in df.groupby("Region", sort=True):
        r_id = f"CORP::R:{region}"
        rows.append({"_id":r_id,"level":2,"has_children":True,"Label":f"🧭 {region}",**_agg(rdf),"Material Category":""})
        for state, sdf in rdf.groupby("State", sort=True):
            s_id = f"{r_id}::S:{state}"
            rows.append({"_id":s_id,"level":3,"has_children":True,"Label":f"📍 {state}",**_agg(sdf),"Material Category":""})
            for plant, pdf in sdf.groupby("Plant", sort=True):
                p_id = f"{s_id}::P:{plant}"
                rows.append({"_id":p_id,"level":4,"has_children":True,"Label":f"🏭 {plant}",**_agg(pdf),"Material Category":""})
                
                # Material breakdown
                for _, mrow in pdf.iterrows():
                    cdays = mrow["Coverage Days"]
                    covered_till = (pd.Timestamp.today() + pd.Timedelta(days=int(cdays))).strftime("%d %b").lstrip("0") if cdays > 0 else "—"
                    mid = f"{p_id}::M:{mrow['Material']}"
                    rows.append({
                        "_id": mid, "level": 5, "has_children": True,
                        "Label": f"📦 {mrow['Material']}",
                        "Material Category": "",
                        "Monthly Avg Cons": mrow["Monthly Cons MT"],
                        "Open PO": mrow["Open PO"],
                        "Covered Till": covered_till,
                        "Balance To Buy": mrow["Balance To Buy"],
                        "_color": _cov_color(cdays),
                    })
                    
                    # Vendor breakdown (Level 6)
                    sap_v = sap_dump_df[
                        (sap_dump_df["Plant"].astype(str).str.strip() == str(plant)) &
                        (sap_dump_df["Material"].astype(str).str.strip() == str(mrow["Material"])) &
                        (sap_dump_df["Still to be delivered (qty)"].fillna(0) > 0)
                    ].copy()
                    if not sap_v.empty:
                        sap_v["Vendor_ID"] = sap_v["Vendor_ID"].astype(str)
                        vm_map = vendor_master[["Vendor_ID","Vendor_Cluster"]].drop_duplicates()
                        vm_map = vm_map.copy(); vm_map["Vendor_ID"] = vm_map["Vendor_ID"].astype(str)
                        sap_v = sap_v.merge(vm_map, on="Vendor_ID", how="left")
                        for vid, vg in sap_v.groupby("Vendor_ID"):
                            open_mt = round(vg["Still to be delivered (qty)"].sum() / 1000, 2)
                            vclus = vg["Vendor_Cluster"].iloc[0] if "Vendor_Cluster" in vg.columns else ""
                            net_p = pd.to_numeric(vg["Net Price"], errors="coerce")
                            qty   = vg["Still to be delivered (qty)"]
                            wtd   = round((net_p * qty).sum() / qty.sum(), 2) if qty.sum() > 0 else None
                            rows.append({
                                "_id": f"{mid}::V:{vid}", "level": 6, "has_children": False,
                                "Label": f"🏢 {vid}" + (f" – {vclus}" if vclus else ""),
                                "Material Category": "",
                                "Monthly Avg Cons": "",
                                "Open PO": open_mt,
                                "Covered Till": f"₹{wtd}/kg" if wtd else "—",
                                "Balance To Buy": "",
                                "_color": "",
                            })
    return rows


def _build_cov_tree(df, sort_by="cov_asc"):
    """Flat list: Plant header row + material rows under each plant."""
    # Compute avg coverage per plant for sorting
    plant_avg = df.groupby("Plant")["Coverage Days"].mean().to_dict()
    plants = sorted(df["Plant"].unique(),
                    key=lambda p: (plant_avg.get(p, 0) if "cov" in sort_by else p),
                    reverse=(sort_by == "cov_desc"))
    rows = []
    for plant in plants:
        p_df = df[df["Plant"] == plant]
        pid = f"P:{plant}"
        rows.append({
            "_id": pid, "level": 1, "Label": f"🏭 {plant}",
            "Plant": plant, "Material Category": "",
            "Monthly Avg Cons": "", "Open PO": "",
            "Covered Till": "", "Balance To Buy": "", "_color": "",
        })
        for _, mrow in p_df.iterrows():
            cdays = mrow["Coverage Days"]
            covered_till = (pd.Timestamp.today() + pd.Timedelta(days=int(cdays))).strftime("%d %b").lstrip("0") if cdays > 0 else "—"
            mid = f"{pid}::M:{mrow['Material']}"
            rows.append({
                "_id": mid, "level": 2, "has_children": True,
                "Label": mrow["Material"],
                "Plant": plant,
                "Material Category": "",
                "Monthly Avg Cons": mrow["Monthly Cons MT"],
                "Open PO": mrow["Open PO"],
                "Covered Till": covered_till,
                "Balance To Buy": mrow["Balance To Buy"],
                "_color": _cov_color(cdays),
            })
            # Level-3: vendor breakdown from open POs
            sap_v = sap_dump_df[
                (sap_dump_df["Plant"].astype(str).str.strip() == str(plant)) &
                (sap_dump_df["Material"].astype(str).str.strip() == str(mrow["Material"])) &
                (sap_dump_df["Still to be delivered (qty)"].fillna(0) > 0)
            ].copy()
            if not sap_v.empty:
                sap_v["Vendor_ID"] = sap_v["Vendor_ID"].astype(str)
                vm_map = vendor_master[["Vendor_ID","Vendor_Cluster"]].drop_duplicates()
                vm_map = vm_map.copy(); vm_map["Vendor_ID"] = vm_map["Vendor_ID"].astype(str)
                sap_v = sap_v.merge(vm_map, on="Vendor_ID", how="left")
                for vid, vg in sap_v.groupby("Vendor_ID"):
                    open_mt = round(vg["Still to be delivered (qty)"].sum() / 1000, 2)
                    vclus = vg["Vendor_Cluster"].iloc[0] if "Vendor_Cluster" in vg.columns else ""
                    net_p = pd.to_numeric(vg["Net Price"], errors="coerce")
                    qty   = vg["Still to be delivered (qty)"]
                    wtd   = round((net_p * qty).sum() / qty.sum(), 2) if qty.sum() > 0 else None
                    rows.append({
                        "_id": f"{mid}::V:{vid}", "level": 3, "has_children": False,
                        "Label": f"🏢 {vid}" + (f" – {vclus}" if vclus else ""),
                        "Plant": plant, "Material Category": "",
                        "Monthly Avg Cons": "",
                        "Open PO": open_mt,
                        "Covered Till": f"₹{wtd}/kg" if wtd else "—",
                        "Balance To Buy": "",
                        "_color": "",
                    })
    return rows


COV_COLUMNS = [
    ("Label",              "Name"),
    ("Material Category",  "Category"),
    ("Monthly Avg Cons",   "Avg Cons (MT)"),
    ("Open PO",            "Open PO (MT)"),
    ("Covered Till",       "Covered Till"),
    ("Balance To Buy",     "Balance To Buy (MT)"),
]

COV_CSS = """
.cov-table { width:100%; border-collapse:collapse; font-size:13px; }
.cov-table th { background:var(--surface-raised); color:var(--text-muted);
                padding:8px 10px; text-align:left; border-bottom:2px solid var(--border); position:sticky; top:0; z-index:2; }
.cov-table td { padding:6px 10px; border-bottom:1px solid var(--border); }
.cov-l1 { background:#1e40af44; font-weight:800; border-left:4px solid #6366f1; font-size:14px; }
.cov-l2 { background:#1e40af22; font-weight:700; border-left:4px solid #3b82f6; }
.cov-l3 { background:var(--bg); padding-left:34px; }
.cov-l4 { background:var(--surface); }
.cov-l5 { background:var(--surface-2); }
.cov-l6 { background:var(--surface-3); }
.cov-toggle { cursor:pointer; margin-right:6px; user-select:none; }
.cov-badge { display:inline-block; padding:2px 8px; border-radius:10px;
             font-weight:700; font-size:12px; color:#fff; }
.cov-wrap { overflow:visible; }
"""


def tab_cov_layout():
    return html.Div([
        html.Div([
            html.Span("📦 Coverage Tracker", style={"fontWeight": 700, "fontSize": "16px"}),
            html.Div([
                html.Span(f"📅 Avg Demand: {_6M_RANGE_LABEL}",
                          style={"fontSize":"12px","color":"var(--accent)",
                                 "fontWeight":"600","padding":"4px 12px",
                                 "background":"rgba(96,148,255,0.12)",
                                 "borderRadius":"8px","border":"1px solid rgba(96,148,255,0.25)"}),
            ], style={"display": "flex", "alignItems": "center", "marginLeft": "16px"}),
            # Alert threshold
            html.Div([
                html.Label("🚨 Alert below (days)", className="label",
                           style={"marginRight": "6px", "whiteSpace": "nowrap"}),
                dcc.Input(
                    id="cov-threshold", type="number", value=7,
                    min=1, max=90, step=1,
                    style={"width": "70px", "padding": "6px 10px",
                           "borderRadius": "8px",
                           "border": "1px solid var(--border-strong)",
                           "background": "var(--surface)", "color": "var(--text)",
                           "fontSize": "13px", "fontWeight": "600"},
                ),
            ], style={"display": "flex", "alignItems": "center", "marginLeft": "16px"}),
            html.Button("▶ Load / Refresh", id="cov-run-btn", n_clicks=0,
                        className="btn btn-primary", style={"marginLeft": "16px"}),
            html.Div([
                dcc.RadioItems(
                    id="cov-view-toggle",
                    options=[
                        {"label": " 📦 Material View",  "value": "material"},
                        {"label": " 🧭 Region View",    "value": "region"},
                        {"label": " 🏢 Vendor SOB View","value": "vendor"},
                    ],
                    value="material",
                    inline=True,
                    inputStyle={"marginRight": "4px", "marginLeft": "10px"},
                    labelStyle={"fontSize": "13px", "fontWeight": "600",
                                "color": "var(--text)"},
                ),
            ], style={"marginLeft": "12px"}),
            html.Div([
                dcc.RadioItems(
                    id="cov-sort-radio",
                    options=[
                        {"label": " A→Z",        "value": "name_asc"},
                        {"label": " Coverage ↑",  "value": "cov_asc"},
                        {"label": " Coverage ↓",  "value": "cov_desc"},
                    ],
                    value="name_asc",
                    inline=True,
                    inputStyle={"marginRight": "4px", "marginLeft": "10px"},
                ),
            ], style={"marginLeft": "12px"}),
            html.Button("⬇ Export CSV", id="cov-export-btn", n_clicks=0,
                        className="btn btn-secondary", style={"marginLeft": "8px"}),
            dcc.Checklist(
                id="cov-hide-zero",
                options=[{"label": " Hide 0 / None Per Day (Kg)", "value": "hide"}],
                value=["hide"],
            ),
            dcc.Download(id="cov-download"),
        ], className="filter-row card"),

        # Alert banner: plants below threshold
        html.Div(id="cov-alert-banner"),

        html.Div(id="cov-status", className="status-line"),

        # ── Search bar ────────────────────────────────────────────────────────
        html.Div([
            dcc.Input(
                id="cov-search", type="text", debounce=True, value="",
                placeholder="🔍 Search plant, material, state, region…",
                style={"width":"100%","maxWidth":"400px","padding":"8px 12px",
                       "borderRadius":"8px","border":"1px solid var(--border-strong)",
                       "background":"var(--surface)","color":"var(--text)",
                       "fontSize":"13px"},
            ),
        ], style={"padding":"8px 0 0 0"}),

        dcc.Store(id="cov-tree-store", data=[]),
        dcc.Store(id="cov-open-store", data=[]),
        dcc.Store(id="cov-threshold-store", data=7),
        dcc.Store(id="cov-selected-plants", data=[]),

        dcc.Loading(
            html.Div(id="cov-table-area", className="card cov-wrap",
                     style={"minHeight": "120px"}),
            type="circle",
        ),
    ])


# ─────────────────────────────────────────────────────────────────────────────
# 📋 DAILY BUYING PLANNER — layout + callbacks
#    Step 2 of the morning workflow:
#    Load coverage → tick which plants need RFQs today →
#    add notes → save as a dated record → carry selection to Tab T1
# ─────────────────────────────────────────────────────────────────────────────

import json as _json_mod
from datetime import date as _date_cls

# Persistent log file lives next to the data folder
PLANNER_LOG_PATH = str(Path(BASE_PATH).parent / "buying_planner_log.json")

def _planner_load_log() -> list:
    try:
        if Path(PLANNER_LOG_PATH).exists():
            return _json_mod.loads(Path(PLANNER_LOG_PATH).read_text())
    except Exception:
        pass
    return []

def _planner_save_log(records: list):
    Path(PLANNER_LOG_PATH).write_text(_json_mod.dumps(records, indent=2))

def _planner_today() -> str:
    return _date_cls.today().strftime("%Y-%m-%d")


PLANNER_CSS = """
.plan-plant-card {
  border:1px solid var(--border);
  border-radius:var(--radius-sm);
  padding:12px 16px;
  background:var(--surface);
  transition: border-color 160ms, background 160ms;
  cursor:pointer;
}
.plan-plant-card.selected {
  border-color: var(--accent);
  background: var(--accent-soft);
}
.plan-grid {
  display:grid;
  grid-template-columns:repeat(auto-fill, minmax(280px,1fr));
  gap:12px;
  margin-top:12px;
}
.plan-log-row {
  display:flex; align-items:flex-start; gap:12px;
  padding:12px 16px;
  border-bottom:1px solid var(--border);
  font-size:13px;
}
.plan-log-row:last-child { border-bottom:none; }
.plan-log-date {
  font-weight:700; color:var(--accent);
  min-width:90px; font-size:12px; padding-top:2px;
}
.plan-log-plants { flex:1; }
.plan-log-plant-chip {
  display:inline-block; padding:2px 10px;
  border-radius:999px; font-size:11px; font-weight:600;
  background:var(--accent-soft); color:var(--accent);
  margin:2px 3px;
}
.plan-log-note { font-size:12px; color:var(--text-muted); margin-top:4px; }
"""

def _planner_build_plant_grid(cov_tree, selected_plants, notes_map):
    """Build the clickable plant grid from coverage tree data."""
    if not cov_tree:
        return html.Div(
            "Load Coverage Tracker first (click ▶ Load / Refresh on the Coverage tab), "
            "then come back here.",
            style={"color": "var(--text-muted)", "padding": "20px",
                   "fontSize": "13px", "textAlign": "center"})

    # Collect plant-level coverage summary from tree
    plant_data = {}
    for row in cov_tree:
        if row["level"] == 1:
            plant_data[row["Plant"]] = {"mats": [], "min_cov": 999}
        elif row["level"] == 2:
            p = row["Plant"]
            if p in plant_data:
                till_str = row.get("Covered Till") or ""
                mat = row.get("Label","")
                plant_data[p]["mats"].append((mat, till_str, row.get("_color","#6b7280")))
                # keep numeric days for sorting via _color proxy
                cdays = 0
                if row.get("_color") == "#22c55e": cdays = 45
                elif row.get("_color") == "#f59e0b": cdays = 20
                plant_data[p]["min_cov"] = min(plant_data[p]["min_cov"], cdays)

    selected_set = set(selected_plants or [])
    cards = []
    for plant, info in sorted(plant_data.items(),
                               key=lambda x: x[1]["min_cov"]):
        min_cov   = info["min_cov"]
        is_sel    = plant in selected_set
        cov_color = _cov_color(min_cov)
        mat_pills = [
            html.Span(f"{m}: {t}",
                      style={"display": "inline-block",
                             "padding": "1px 7px", "borderRadius": "999px",
                             "fontSize": "11px", "fontWeight": "600",
                             "marginRight": "4px", "marginBottom": "3px",
                             "background": c + "22", "color": c,
                             "border": f"1px solid {c}55"})
            for m, t, c in sorted(info["mats"], key=lambda x: x[1])
        ]
        cards.append(html.Div([
            html.Div([
                html.Span("✓ " if is_sel else "", style={
                    "color": "var(--accent)", "fontWeight": "900",
                    "fontSize": "15px", "marginRight": "4px"}),
                html.Span(f"🏭 {plant}", style={
                    "fontWeight": "700", "fontSize": "14px"}),
                html.Span(f"  {min_cov:.0f}d", style={
                    "fontSize": "12px", "fontWeight": "700",
                    "color": cov_color, "marginLeft": "8px",
                    "padding": "1px 8px", "borderRadius": "999px",
                    "background": cov_color + "22"}),
            ], style={"marginBottom": "8px"}),
            html.Div(mat_pills),
        ],
        id={"role": "plan-plant-card", "plant": plant},
        n_clicks=0,
        className="plan-plant-card" + (" selected" if is_sel else ""),
        ))

    return html.Div(cards, className="plan-grid")


def tab_planner_layout():
    today = _planner_today()
    log   = _planner_load_log()
    return html.Div([
        # Header card
        html.Div([
            html.H3("📋  Daily Buying Planner", style={"margin": 0}),
            html.P(
                "Every morning: load coverage, tick which plants need RFQs today, "
                "add notes, save. Builds a running log you can review later.",
                style={"color": "var(--text-muted)", "marginTop": "6px",
                       "marginBottom": 0, "fontSize": "13px"}),
        ], className="card"),

        # Today's planner
        html.Div([
            html.Div([
                html.Div([
                    html.Span("📅 Today", style={"fontWeight": "700",
                                                  "fontSize": "14px",
                                                  "marginRight": "10px"}),
                    html.Span(today, style={"fontSize": "13px",
                                            "color": "var(--text-muted)"}),
                ], style={"marginBottom": "14px"}),

                # Coverage month selector
                html.Div([
                    html.Label("Coverage month to display", className="label"),
                    dcc.Dropdown(
                        id="plan-month-dd",
                        options=COV_MONTH_OPTIONS,
                        value=COV_MONTH_OPTIONS[-1]["value"] if COV_MONTH_OPTIONS else None,
                        clearable=False,
                        style={"maxWidth": "220px"},
                    ),
                ], style={"marginBottom": "14px"}),

                html.Div([
                    html.Button("🔄 Refresh from Coverage",
                                id="plan-refresh-btn", n_clicks=0,
                                className="btn btn-secondary"),
                    html.Button("💾 Save Today's Plan",
                                id="plan-save-btn", n_clicks=0,
                                className="btn btn-primary",
                                style={"marginLeft": "10px"}),
                    html.Span(id="plan-save-status",
                              style={"fontSize": "12px", "color": "var(--success)",
                                     "marginLeft": "14px", "fontWeight": "600"}),
                ], style={"marginBottom": "14px", "display": "flex",
                          "alignItems": "center"}),

                # Notes field
                html.Div([
                    html.Label("Notes for today (optional)", className="label"),
                    dcc.Textarea(
                        id="plan-notes",
                        placeholder="e.g. Focus on BID1 & HYD2 — wheat rates dipping. Avoid MPT3 vendor.",
                        style={"width": "100%", "minHeight": "60px",
                               "padding": "10px 12px",
                               "borderRadius": "8px",
                               "border": "1px solid var(--border-strong)",
                               "background": "var(--surface)",
                               "color": "var(--text)", "fontSize": "13px",
                               "resize": "vertical"},
                    ),
                ], style={"marginBottom": "14px"}),

            ], style={"marginBottom": "0"}),

            # Plant cards grid
            html.Div(id="plan-grid-area"),

            # Summary strip
            html.Div(id="plan-summary-strip",
                     style={"marginTop": "14px", "fontSize": "13px",
                            "color": "var(--text-muted)"}),

        ], className="card"),

        # Hidden stores
        dcc.Store(id="plan-selected-plants", data=[]),
        dcc.Store(id="plan-cov-tree",        data=[]),

        # Past log
        html.Div([
            html.H4("🗂  Past Buying Decisions",
                    style={"margin": "0 0 14px", "fontSize": "14px"}),
            html.Div(id="plan-log-area",
                     children=_render_log(log)),
        ], className="card"),
    ])


def _render_log(log: list):
    if not log:
        return html.Div("No records yet — save your first plan above.",
                        style={"color": "var(--text-muted)", "fontSize": "13px",
                               "padding": "12px"})
    rows = []
    for entry in reversed(log[-60:]):   # last 60 days
        plant_chips = [
            html.Span(p, className="plan-log-plant-chip")
            for p in (entry.get("plants") or [])
        ]
        rows.append(html.Div([
            html.Div(entry.get("date", ""), className="plan-log-date"),
            html.Div([
                html.Div(plant_chips if plant_chips
                         else html.Span("(none)", style={"color": "var(--text-muted)"})),
                html.Div(entry.get("notes", ""), className="plan-log-note")
                    if entry.get("notes") else None,
            ], className="plan-log-plants"),
        ], className="plan-log-row"))
    return html.Div(rows,
                    style={"maxHeight": "420px", "overflowY": "auto"})


# ── Planner callbacks are registered after app = Dash(...) below ──────────────

# Main app shell with theme toggle
# ─────────────────────────────────────────────────────────────────────────────

# ── Volume × SC layout (must be defined before app.layout) ───────────────────
def tab_scvol_layout():
    from datetime import date, timedelta
    _today = date.today().isoformat()
    _year_ago = (date.today() - timedelta(days=365)).isoformat()
    _cell = {"marginBottom":"12px"}
    return html.Div([
        html.Div([
            html.H3("📈 Cost Efficiency Graph", style={"margin":0}),
            html.P("Bars = MT purchased · Glowing line = avg Should-Cost · Dot line = avg buying price",
                   style={"color":"var(--text-muted)","marginTop":"6px","marginBottom":0,"fontSize":"13px"}),
        ], className="card"),
        html.Div([
            # ── LEFT SIDEBAR ──────────────────────────────────────────────────
            html.Div([
                html.Div([
                    html.Label("Scope", className="label"),
                    dcc.Dropdown(id={"tab":"scvol","role":"scope-mode"},
                        options=[{"label":"Plant","value":"plant"},{"label":"State","value":"state"},
                                 {"label":"Cluster","value":"cluster"},{"label":"Global","value":"global"}],
                        value="global", clearable=False),
                ], style=_cell),
                html.Div([
                    html.Label("Selection", id={"tab":"scvol","role":"selection-label"}, className="label"),
                    dcc.Dropdown(id={"tab":"scvol","role":"selection-value"}, clearable=False),
                ], style=_cell),
                html.Div([
                    html.Label("Material", className="label"),
                    dcc.Dropdown(id={"tab":"scvol","role":"material"}, clearable=False),
                ], style=_cell),
                html.Hr(style={"borderColor":"rgba(255,255,255,0.07)","margin":"4px 0 12px"}),
                html.Div([
                    html.Label("Start", className="label"),
                    dcc.DatePickerSingle(id="scvol-start", date=_year_ago,
                        display_format="YYYY-MM-DD", with_portal=True,
                        style={"width":"100%"}),
                ], style=_cell),
                html.Div([
                    html.Label("End", className="label"),
                    dcc.DatePickerSingle(id="scvol-end", date=_today,
                        display_format="YYYY-MM-DD", with_portal=True,
                        style={"width":"100%"}),
                ], style=_cell),
                html.Hr(style={"borderColor":"rgba(255,255,255,0.07)","margin":"4px 0 12px"}),
                html.Div([
                    html.Label("Granularity", className="label"),
                    dcc.RadioItems(id="scvol-gran",
                        options=[{"label":" Daily","value":"daily"},
                                 {"label":" Weekly","value":"weekly"},
                                 {"label":" Monthly","value":"monthly"}],
                        value="monthly", inline=False,
                        inputStyle={"marginRight":"6px"},
                        labelStyle={"display":"flex","alignItems":"center","marginBottom":"4px","fontSize":"13px"}),
                ], style=_cell),
                html.Div([
                    html.Label("Bar Aggregation", className="label"),
                    dcc.Dropdown(id="scvol-agg",
                        options=[{"label":"Total (consolidated)","value":"total"}],
                        value="total", clearable=False),
                ], style=_cell),
                html.Hr(style={"borderColor":"rgba(255,255,255,0.07)","margin":"4px 0 12px"}),
                html.Div([
                    html.Label("Sort Bars By", className="label"),
                    dcc.RadioItems(id="scvol-sort-by",
                        options=[
                            {"label":" Chronological",   "value":"chron"},
                            {"label":" Volume ↑",         "value":"vol_asc"},
                            {"label":" Volume ↓",         "value":"vol_desc"},
                            {"label":" Buying Price ↑",   "value":"buy_asc"},
                            {"label":" Buying Price ↓",   "value":"buy_desc"},
                            {"label":" Should-Cost ↑",    "value":"sc_asc"},
                            {"label":" Should-Cost ↓",    "value":"sc_desc"},
                        ],
                        value="chron", inline=False,
                        inputStyle={"marginRight":"6px"},
                        labelStyle={"display":"flex","alignItems":"center","marginBottom":"4px","fontSize":"12px"}),
                ], style={"marginBottom":"12px"}),
                html.Button("▶ Run", id="scvol-run", n_clicks=0,
                            className="btn btn-primary",
                            style={"width":"100%","marginTop":"8px"}),
            ], className="card", style={
                "width":"230px","flexShrink":"0","padding":"16px",
                "display":"flex","flexDirection":"column","alignSelf":"flex-start",
                "position":"sticky","top":"12px"
            }),
            # ── RIGHT MAIN ───────────────────────────────────────────────────
            html.Div([
                dcc.Interval(id="scvol-init", interval=900, max_intervals=1),
                html.Div(id="scvol-region"),
                html.Div(id="scvol-kpis"),
                html.Div(id="scvol-status", className="status-line"),
                html.Div([
                    dcc.Loading(dcc.Graph(id="scvol-chart", config={"displayModeBar":False},
                                          style={"height":"520px"}), type="circle"),
                ], className="card", style={"padding":"16px 8px"}),
            ], style={"flex":"1","minWidth":"0","display":"flex","flexDirection":"column","gap":"8px"}),
        ], style={"display":"flex","gap":"16px","alignItems":"flex-start"}),
    ])


app = Dash(__name__, suppress_callback_exceptions=True,
           title="Britannia · ShopHut")

# Build index string — inject real favicon if logo loaded successfully
_favicon_tag = (
    f'<link rel="icon" type="image/png" href="{_BRITANNIA_LOGO_SRC}" sizes="32x32">\n    '
    if _BRITANNIA_LOGO_SRC else ""
)
app.index_string = CUSTOM_INDEX.replace("{%favicon%}", f"{{%favicon%}}\n    {_favicon_tag}", 1)

app.layout = html.Div([
    # Theme persistence store (localStorage)
    dcc.Store(id="theme-store", storage_type="local"),
    # Init trigger - runs once on mount
    dcc.Store(id="theme-init-trigger", data=0),

    # Header
    html.Div([
        html.Div([
            html.Img(
                src=_BRITANNIA_LOGO_SRC,
                className="britannia-logo",
                title="Britannia Industries",
            ) if _BRITANNIA_LOGO_SRC else None,
            html.Div([
                html.Span("ShopHut", style={"fontWeight":"700","fontSize":"14px","letterSpacing":"-.02em"}),
                html.Span("Procurement intelligence for wheat, bran & maida",
                          className="app-sub"),
            ], style={"display":"flex","flexDirection":"column","gap":"1px"}),
        ], className="app-brand"),
        html.Button("🌙", id="theme-toggle-btn", n_clicks=0,
                    className="theme-btn", title="Toggle theme"),
    ], className="app-header"),

    # Tabs
    html.Div([
        dcc.Tabs(
            id="main-tabs", value="cov",
            parent_className="dash-tabs",
            className="dash-tabs",
            children=[
                dcc.Tab(label="📦 Coverage Tracker",           value="cov",
                        children=[tab_cov_layout()],
                        className="dash-tab",
                        selected_className="dash-tab--selected"),
                dcc.Tab(label="🛒 Purchase Helper Visualiser", value="t1",
                        children=[tool1_layout()],
                        className="dash-tab",
                        selected_className="dash-tab--selected"),
                dcc.Tab(label="📋 Post Purchase Review",       value="ppr",
                        children=html.Div(id="ppr-lazy-mount"),
                        className="dash-tab",
                        selected_className="dash-tab--selected"),
                dcc.Tab(label="📈 Cost Efficiency Graph",          value="scvol",
                        children=[tab_scvol_layout()],
                        className="dash-tab",
                        selected_className="dash-tab--selected"),
                dcc.Tab(label="🧠 RFQ Analytics",               value="bi",
                        children=[tab_bi_layout()],
                        className="dash-tab",
                        selected_className="dash-tab--selected"),
            ]),
    ], className="container"),
    dcc.Markdown("---", style={'marginTop': '40px', 'opacity': '0.3'}),
    dcc.Markdown("ShopHut · Britannia's property",
                 style={'textAlign': 'center', 'paddingBottom': '40px', 'fontSize': '12px', 'color': 'var(--text-muted)'}),
])


# ─────────────────────────────────────────────────────────────────────────────
# Theme: clientside callbacks
#   1. On mount: read localStorage → apply data-theme attribute
#   2. On toggle click: flip theme + persist
# ─────────────────────────────────────────────────────────────────────────────

app.clientside_callback(
    """
    function(_trigger) {
        const saved = localStorage.getItem('sc-theme') || 'dark';
        document.documentElement.setAttribute('data-theme', saved);
        const btn = document.getElementById('theme-toggle-btn');
        if (btn) btn.textContent = (saved === 'dark') ? '☀️' : '🌙';
        return saved;
    }
    """,
    Output("theme-store", "data"),
    Input("theme-init-trigger", "data"),
)

app.clientside_callback(
    """
    function(n_clicks) {
        if (!n_clicks) return window.dash_clientside.no_update;
        const cur = document.documentElement.getAttribute('data-theme') || 'light';
        const next = (cur === 'dark') ? 'light' : 'dark';
        document.documentElement.setAttribute('data-theme', next);
        localStorage.setItem('sc-theme', next);
        const btn = document.getElementById('theme-toggle-btn');
        if (btn) btn.textContent = (next === 'dark') ? '☀️' : '🌙';
        return next;
    }
    """,
    Output("theme-store", "data", allow_duplicate=True),
    Input("theme-toggle-btn", "n_clicks"),
    prevent_initial_call=True,
)


# ─────────────────────────────────────────────────────────────────────────────
# Cascading dropdowns (shared across all tabs)
# ─────────────────────────────────────────────────────────────────────────────

# ── Planner callbacks ─────────────────────────────────────────────────────────

@app.callback(
    Output("plan-cov-tree",   "data"),
    Output("plan-grid-area",  "children"),
    Input ("plan-refresh-btn","n_clicks"),
    State ("plan-month-dd",   "value"),
    State ("plan-selected-plants", "data"),
    prevent_initial_call=True,
)
def _plan_refresh(_n, month, selected):
    if not month:
        raise PreventUpdate
    df   = _build_cov_base(month)
    tree = _build_cov_tree(df, "cov_asc") if not df.empty else []
    grid = _planner_build_plant_grid(tree, selected, {})
    return tree, grid


@app.callback(
    Output("plan-selected-plants", "data"),
    Output("plan-grid-area",       "children", allow_duplicate=True),
    Output("plan-summary-strip",   "children"),
    Input ({"role": "plan-plant-card", "plant": ALL}, "n_clicks"),
    State ("plan-selected-plants", "data"),
    State ("plan-cov-tree",        "data"),
    prevent_initial_call=True,
)
def _plan_toggle_plant(clicks, selected, cov_tree):
    import dash as _dash, json as _j
    ctx = _dash.callback_context
    if not ctx.triggered or not any(clicks):
        raise PreventUpdate
    trig = ctx.triggered[0]["prop_id"]
    try:
        plant = _j.loads(trig.split(".")[0]).get("plant")
    except Exception:
        raise PreventUpdate
    sel_set = set(selected or [])
    if plant in sel_set:
        sel_set.discard(plant)
    else:
        sel_set.add(plant)
    sel_list = sorted(sel_set)
    grid = _planner_build_plant_grid(cov_tree or [], sel_list, {})
    if sel_list:
        summary = html.Span([
            html.Strong(f"{len(sel_list)} plant(s) selected: "),
            html.Span(", ".join(sel_list)),
        ])
    else:
        summary = "No plants selected yet — click cards above."
    return sel_list, grid, summary


@app.callback(
    Output("plan-save-status", "children"),
    Output("plan-log-area",    "children"),
    Input ("plan-save-btn",    "n_clicks"),
    State ("plan-selected-plants", "data"),
    State ("plan-notes",           "value"),
    prevent_initial_call=True,
)
def _plan_save(_n, plants, notes):
    log = _planner_load_log()
    today = _planner_today()
    log = [e for e in log if e.get("date") != today]
    log.append({
        "date":   today,
        "plants": sorted(plants or []),
        "notes":  (notes or "").strip(),
    })
    try:
        _planner_save_log(log)
        status = f"✅ Saved — {today}"
    except Exception as ex:
        status = f"❌ Could not save: {ex}"
    return status, _render_log(log)

@app.callback(
    Output({"tab": MATCH, "role": "selection-label"}, "children"),
    Output({"tab": MATCH, "role": "selection-value"}, "options"),
    Output({"tab": MATCH, "role": "selection-value"}, "value"),
    Input ({"tab": MATCH, "role": "scope-mode"}, "value"),
    State ({"tab": MATCH, "role": "selection-value"}, "value"),
)
def _update_selection(scope_mode, cur_val):
    label = {"plant": "Plant ID", "state": "State",
             "cluster": "Cluster"}.get(scope_mode, "Selection")
    opts = selection_options(scope_mode)
    valid_values = [o["value"] for o in opts]

    # Preserve current value if it's valid for the new scope
    if cur_val in valid_values:
        return label, opts, cur_val

    default = opts[0]["value"] if opts else None
    if scope_mode == "plant":
        target = str(ANALYSIS.get("target_plant", ""))
        if target in valid_values:
            default = target
    return label, opts, default

@app.callback(
    Output("t1-leaderboard", "children", allow_duplicate=True),
    Input ("t1-row-search",  "value"),
    State ("t1-data-store",  "data"),
    prevent_initial_call=True,
)
def _t1_search(q, store):
    if not store:
        raise PreventUpdate
    rows = store.get("rows", [])
    meta = store.get("meta", {})
    q = (q or "").strip().lower()
    if q:
        _pm = plant_master.copy()
        _pm["_pid"] = _pm["Plant_ID"].astype(str)
        _plant_meta = {row["_pid"]: (str(row.get("Plant_State","")).lower(), str(row.get("Plant_Cluster","")).lower())
                       for _, row in _pm.iterrows()}
        def _row_matches(r):
            if (q in str(r.get("Vendor_ID","")).lower() or
                q in str(r.get("Vendor_Name","")).lower() or
                q in str(r.get("Vendor_Cluster","")).lower()):
                return True
            for p in (r.get("Pending_By_Plant") or {}).keys():
                if q in p.lower():
                    return True
                st, cl = _plant_meta.get(p, ("",""))
                if q in st or q in cl:
                    return True
            return False
        rows = [r for r in rows if _row_matches(r)]
    return _build_leaderboard_table(rows, meta)

@app.callback(
    Output("t1-download", "data"),
    Input ("t1-download-btn", "n_clicks"),
    State ("t1-data-store",   "data"),
    prevent_initial_call=True,
)
def _t1_download(_n, store):
    if not store or not store.get("rows"):
        raise PreventUpdate
    rows = store["rows"]
    df = pd.DataFrame([{
        "Rank":            r.get("Rank"),
        "Vendor Code":     r.get("Vendor_ID"),
        "Vendor Name":     r.get("Vendor_Name"),
        "Vendor Cluster":  r.get("Vendor_Cluster"),
        "Wheat (₹/kg)":    r.get("Wheat_Today"),
        "Bran (₹/kg)":     r.get("Bran_Today"),
        "Maida CMP (₹/kg)": r.get("Maida_CMP_Today"),
        "Today's SC (₹/kg)": r.get("Today_SC"),
        "Avg Freight":     r.get("Avg_Freight"),
        f"Δ {store.get('meta', {}).get('trend_days', 30)}d (%)": r.get("Trend_Pct"),
        "Last RFQ Price":  r.get("Last_RFQ_Price"),
        "Last RFQ Days Ago": r.get("Last_RFQ_Days_Ago"),
        "Last PO Price":   r.get("Last_PO_Price"),
        "Last PO Days Ago": r.get("Last_PO_Days_Ago"),
        "Plants Served":   r.get("Plants_Served"),
    } for r in rows])
    fname = f"purchase_helper_{pd.Timestamp.now():%Y%m%d_%H%M%S}.csv"
    return dcc.send_data_frame(df.to_csv, fname, index=False)

# Vendor + material cascading: only fires for tabs that have BOTH dropdowns (a, b)
@app.callback(
    Output({"tab": MATCH, "role": "vendor"},   "options"),
    Output({"tab": MATCH, "role": "vendor"},   "value"),
    Output({"tab": MATCH, "role": "material"}, "options"),
    Output({"tab": MATCH, "role": "material"}, "value"),
    Input ({"tab": MATCH, "role": "scope-mode"},      "value"),
    Input ({"tab": MATCH, "role": "selection-value"}, "value"),
    State ({"tab": MATCH, "role": "vendor"},   "value"),
    State ({"tab": MATCH, "role": "material"}, "value"),
)
def _update_vendor_material(scope_mode, scope_value, cur_v, cur_m):
    plants    = get_plants_in_scope(scope_mode, scope_value)
    vendors   = vendors_for_plants(plants)
    materials = materials_for_plants(plants)
    v_opts = [{"label": "— All Vendors —", "value": ALL_OPT}] + \
             [{"label": v, "value": v} for v in vendors]
    m_opts = [{"label": "— All Materials —", "value": ALL_OPT}] + \
             [{"label": m, "value": m} for m in materials]
    v_val = cur_v if cur_v == ALL_OPT or cur_v in vendors   else ALL_OPT
    m_val = cur_m if cur_m == ALL_OPT or cur_m in materials else ALL_OPT
    return v_opts, v_val, m_opts, m_val


# Tool 1: hidden material dropdown — DEFAULTS TO ALL MATERIALS.
# Material selection happens via the floating ribbon, not this dropdown.
@app.callback(
    Output({"tab": "t1", "role": "material"}, "options"),
    Output({"tab": "t1", "role": "material"}, "value"),
    Input ({"tab": "t1", "role": "scope-mode"},      "value"),
    Input ({"tab": "t1", "role": "selection-value"}, "value"),
    State ({"tab": "t1", "role": "material"}, "value"),
    prevent_initial_call=False,
)
def _t1_materials(scope_mode, scope_value, cur_m):
    plants    = get_plants_in_scope(scope_mode, scope_value)
    materials = materials_for_plants(plants)
    opts = [{"label": "— All Materials —", "value": ALL_OPT}] + \
           [{"label": m, "value": m} for m in materials]
    # State / cluster / global scope must ALWAYS show all materials.
    # A specific material is only ever picked via the plant ribbon, so the only
    # time we preserve a concrete material is when we are in plant scope AND it's
    # still valid for that plant. Anything else → reset to ALL_OPT.
    if scope_mode == "plant" and cur_m in materials:
        val = cur_m
    else:
        val = ALL_OPT
    return opts, val


# Tool 2: material with "All" option
@app.callback(
    Output({"tab": "t2", "role": "material"}, "options"),
    Output({"tab": "t2", "role": "material"}, "value"),
    Input ({"tab": "t2", "role": "scope-mode"},      "value"),
    Input ({"tab": "t2", "role": "selection-value"}, "value"),
    State ({"tab": "t2", "role": "material"}, "value"),
    prevent_initial_call=False,
)
def _t2_materials(scope_mode, scope_value, cur_m):
    plants    = get_plants_in_scope(scope_mode, scope_value)
    materials = materials_for_plants(plants)
    opts = [{"label": "— All Materials —", "value": ALL_OPT}] + \
           [{"label": m, "value": m} for m in materials]
    val = cur_m if cur_m == ALL_OPT or cur_m in materials else ALL_OPT
    return opts, val


# ─────────────────────────────────────────────────────────────────────────────
# Formatting helpers (used by both new tools)
# ─────────────────────────────────────────────────────────────────────────────

def _trend_arrow(pct):
    if pct is None or pd.isna(pct):
        return html.Span("—", className="delta-flat")
    if abs(pct) < 0.3:
        return html.Span(f"→ {pct:+.1f}%", className="delta-flat")
    if pct > 0:
        return html.Span(f"↑ {pct:+.1f}%", className="delta-up")
    return html.Span(f"↓ {pct:+.1f}%", className="delta-down")


def _fmt_money(v, suffix="/kg"):
    if v is None or pd.isna(v):
        return "—"
    return f"₹{v:,.2f}{suffix}"


def _fmt_money_lakh(v):
    """Format ₹ amount in lakhs/crores for big numbers."""
    if v is None or pd.isna(v):
        return "—"
    av = abs(v)
    sign = "−" if v < 0 else ""
    if av >= 1e7:
        return f"{sign}₹{av/1e7:,.2f} Cr"
    if av >= 1e5:
        return f"{sign}₹{av/1e5:,.2f} L"
    if av >= 1000:
        return f"{sign}₹{av/1000:,.1f} K"
    return f"{sign}₹{av:,.0f}"


def _fmt_days(d):
    if d is None or pd.isna(d):
        return "—"
    d = int(d)
    if d == 0: return "today"
    if d == 1: return "yesterday"
    if d < 7:  return f"{d}d ago"
    if d < 30: return f"{d//7}w ago"
    return f"{d//30}mo ago"


def _sc_vs_rfq_cell(sc, rfq_price):
    """Returns a styled Span showing SC minus RFQ.
    Negative = RFQ is cheaper than SC (good for buying).
    Positive = RFQ is above SC (expensive).
    """
    if sc is None or rfq_price is None:
        return html.Span("—", style={"color": "var(--text-muted)"})
    delta = round(rfq_price - sc, 2)   # positive = RFQ above SC (bad)
    if delta < 0:
        # RFQ below SC — green, good
        return html.Span(
            f"▼ ₹{abs(delta):.2f}",
            style={"color": "var(--success)", "fontWeight": "700", "fontSize": "13px"}
        )
    elif delta == 0:
        return html.Span("= 0", style={"color": "var(--text-muted)", "fontWeight": "600"})
    else:
        # RFQ above SC — red, costly
        return html.Span(
            f"▲ ₹{delta:.2f}",
            style={"color": "var(--danger)", "fontWeight": "700", "fontSize": "13px"}
        )


# ─────────────────────────────────────────────────────────────────────────────
# 🛒 TOOL 1 — Purchase Helper callbacks
# ─────────────────────────────────────────────────────────────────────────────

def _build_hero(top_row, meta):
    if not top_row:
        return None
    return html.Div([
        html.Div([
            html.Div([
                html.Span("🏆", style={"fontSize": "24px", "marginRight": "12px"}),
                html.Div([
                    html.Div("Best option today", className="hero-eyebrow"),
                    html.Div(f"Vendor {top_row['Vendor_ID']}", className="hero-vendor"),
                ])
            ], style={"display": "flex", "alignItems": "center"}),
            html.Div(top_row.get("Vendor_Name") or "", style={"marginLeft":"36px","fontSize":"13px","color":"var(--text-muted)","marginTop":"4px"}),
            html.Div(top_row["Vendor_Cluster"], className="hero-cluster", style={"marginLeft": "36px","marginTop":"6px"}),
        ], style={"flex": "1 1 280px"}),
        html.Div([
            html.Div(_fmt_money(top_row["Today_SC"]), className="hero-price"),
            html.Div([
                _trend_arrow(top_row["Trend_Pct"]),
                html.Span(f"  ·  {meta.get('trend_days', 30)}d trend  ·  ",
                          style={"opacity": .8, "fontSize": "12px"}),
                html.Span(f"as of {meta.get('as_of', '—')}", style={"opacity": .8, "fontSize": "12px"}),
            ], className="hero-meta", style={"marginTop": "4px"}),
        ], style={"flex": "1 1 240px", "textAlign": "right"}),
    ], className="hero", style={"padding": "32px", "borderRadius": "24px", "marginBottom": "24px"})


def _build_leaderboard_table(rows, meta, selected_vendor=None, sort_col="Today_SC", sort_asc=True):
    if not rows:
        return html.Div("No vendors found for this scope. "
                        "Try widening scope, picking a different material, "
                        "or unchecking the 'quoted in last 3 months' filter.",
                        className="empty-state")
    # Sort rows
    SORT_KEYS = {
        "Today_SC": "Today_SC", "SC": "Today_SC",
        "RFQ": "Today_RFQ_Price", "Freight": "Avg_Freight",
        "Wheat": "Wheat_Today", "Bran": "Bran_Today",
        "Pend": "Pending_PO_MT", "PendAll": "Pending_All_MT",
        "Trend": "Trend_Pct", "Cap": "Max_Cap_MT", "Avg": "Avg_Qty_MT",
        "Plant": "Plant", "Mat": "Material", "Vendor": "Vendor_ID",
        "Name": "Vendor_Name", "Cluster": "Vendor_Cluster",
        "CMP": "Maida_CMP_Today", "Rank": "Rank",
    }
    sk = SORT_KEYS.get(sort_col, sort_col)
    try:
        rows = sorted(rows, key=lambda r: (r.get(sk) is None, r.get(sk) or 0), reverse=not sort_asc)
    except Exception:
        pass

    def _th(label, col_id, cur_col, asc):
        active = cur_col == col_id
        arrow = (" ↑" if asc else " ↓") if active else ""
        return html.Th(
            html.Span(f"{label}{arrow}",
                      id={"role": "t1-sort-col", "col": col_id},
                      n_clicks=0,
                      style={"cursor": "pointer", "userSelect": "none",
                             "color": "var(--accent)" if active else "inherit",
                             "fontWeight": "700" if active else "inherit"}),
            style={"whiteSpace": "nowrap"}
        )

    header = html.Thead(html.Tr([
        _th("#",      "Rank",    sort_col, sort_asc),
        _th("Vendor", "Vendor",  sort_col, sort_asc),
        _th("Name",    "Name",    sort_col, sort_asc),
        _th("Cluster", "Cluster", sort_col, sort_asc),
        _th("Plant",   "Plant",   sort_col, sort_asc),
        _th("Mat",     "Mat",     sort_col, sort_asc),
        _th("Wheat",   "Wheat",   sort_col, sort_asc),
        _th("Bran",    "Bran",    sort_col, sort_asc),
        _th("Freight", "Freight", sort_col, sort_asc),
        html.Th("M.Ext"),
        html.Th("Milling"),
        _th("CMP",     "CMP",     sort_col, sort_asc),
        _th("SC ₹/kg", "SC",      sort_col, sort_asc),
        _th("RFQ · ΔSC","RFQ",   sort_col, sort_asc),
        html.Th("Trend"),
        _th("Δ30d",    "Trend",   sort_col, sort_asc),
        html.Th("Last RFQ"),
        html.Th("Last PO"),
        _th("Cap MT",  "Cap",     sort_col, sort_asc),
        _th("Avg MT",  "Avg",     sort_col, sort_asc),
        _th("Pend MT", "Pend",    sort_col, sort_asc),
        html.Th("Qty MT"),
        html.Th("🛒"),
    ]))
    # track vendor groups for left-border striping
    vendor_ids = [r["Vendor_ID"] for r in rows]
    vendor_color = {}
    _vc = 0
    for vid in vendor_ids:
        if vid not in vendor_color:
            vendor_color[vid] = _vc % 2
            _vc += 1

    body_rows = []
    for r in rows:
        spark = sparkline_uri(r["Trend_Series"], width=90, height=22, color="#2563eb")
        spark_cell = (html.Img(src=spark, className="sparkline")
                      if spark else html.Span("—", style={"color": "var(--text-muted)"}))
        rfq_cell = (f"{_fmt_money(r['Last_RFQ_Price'])} · {_fmt_days(r['Last_RFQ_Days_Ago'])}"
                    if r["Last_RFQ_Price"] is not None else "—")
        po_cell  = (f"{_fmt_money(r['Last_PO_Price'])} · {_fmt_days(r['Last_PO_Days_Ago'])}"
                    if r["Last_PO_Price"] is not None else "—")
        vname = r.get("Vendor_Name") or "—"
        muted_num = {"textAlign": "right", "color": "var(--text-muted)", "fontSize": "11px"}
        is_sel  = selected_vendor == r["Vendor_ID"]
        is_best = r["Rank"] == 1
        # row background: best=green tint, selected=accent tint, grouped vendor=subtle stripe
        if is_best:
            row_bg = "rgba(34,197,94,0.07)"
        elif vendor_color.get(r["Vendor_ID"]) == 1:
            row_bg = "rgba(255,255,255,0.02)"
        else:
            row_bg = "transparent"
        # SC color by rank
        n = len(rows)
        if r["Rank"] == 1:
            sc_color = "#16a34a"   # green — cheapest
        elif r["Rank"] <= max(2, n // 4):
            sc_color = "#2563eb"   # blue — top quartile
        elif r["Rank"] > n - max(2, n // 4):
            sc_color = "#dc2626"   # red — bottom quartile
        else:
            sc_color = "var(--text)"

        # Merged RFQ cell: price + Δ SC
        rfq_price = r.get("Today_RFQ_Price")
        sc_val    = r.get("Today_SC")
        if rfq_price:
            delta = rfq_price - sc_val if sc_val else None
            delta_str = (f" ({'↑' if delta>0 else '↓'}{abs(delta):.2f})"
                         if delta is not None else "")
            delta_color = "#dc2626" if (delta or 0) > 0 else "#16a34a"
            rfq_merged = html.Span([
                html.Span(_fmt_money(rfq_price), style={"fontWeight":"600"}),
                html.Span(delta_str, style={"fontSize":"10px","color":delta_color}),
            ])
        else:
            rfq_merged = html.Span("—", style={"color":"var(--text-muted)"})

        # Merged pending cell: scope / all — with per-plant breakdown
        p_scope = r.get("Pending_PO_MT")
        p_all   = r.get("Pending_All_MT")
        p_by_plant = r.get("Pending_All_By_Plant") or r.get("Pending_By_Plant") or {}
        if p_scope or p_all:
            plant_chips = [
                html.Span(
                    f"{pl}:{qt:.0f}",
                    style={"background":"var(--surface-2)","borderRadius":"3px",
                           "padding":"1px 4px","fontSize":"9px","color":"var(--text-muted)",
                           "marginRight":"2px","whiteSpace":"nowrap"}
                )
                for pl, qt in sorted(p_by_plant.items()) if qt and qt > 0
            ] if p_by_plant else []
            pend_merged = html.Div([
                html.Div([
                    html.Span(f"{p_scope:.0f}" if p_scope else "—",
                              style={"fontWeight":"600","color":"#d97706" if p_scope else "var(--text-muted)"}),
                    html.Span(" / ", style={"color":"var(--border-strong)"}),
                    html.Span(f"{p_all:.0f}" if p_all else "—",
                              style={"fontSize":"10px","color":"var(--text-muted)"}),
                    html.Span(" MT", style={"fontSize":"10px","color":"var(--text-muted)"}),
                ]),
                html.Div(plant_chips, style={"display":"flex","flexWrap":"wrap","gap":"2px","marginTop":"3px"})
                if plant_chips else None,
            ])
        else:
            pend_merged = html.Span("—", style={"color":"var(--text-muted)"})

        body_rows.append(html.Tr([
            html.Td(html.Span(str(r["Rank"]),
                              className=f"lb-rank {'lb-rank-1' if is_best else ''}")),
            html.Td(html.Span(
                r["Vendor_ID"],
                id={"role":"t1-vendor-select","vendor":r["Vendor_ID"]},
                n_clicks=0,
                style={"cursor":"pointer","padding":"2px 6px","borderRadius":"4px",
                       "fontWeight":"700","userSelect":"none","fontSize":"12px",
                       "background":"var(--accent)" if is_sel else "transparent",
                       "color":"#fff" if is_sel else "inherit"}
            )),
            html.Td(vname, style={"color":"var(--text)","fontSize":"12px",
                                  "maxWidth":"160px","width":"160px","overflow":"hidden",
                                  "textOverflow":"ellipsis","whiteSpace":"nowrap"}, title=vname),
            html.Td(r["Vendor_Cluster"], style={"color":"var(--text-muted)","fontSize":"11px","whiteSpace":"nowrap"}),
            html.Td(html.Span(r.get("Plant","—"),
                              style={"background":"var(--surface-2)","borderRadius":"4px",
                                     "padding":"1px 5px","fontSize":"11px","fontWeight":"600"})),
            html.Td(r.get("Material","—"), style={"fontSize":"11px","color":"var(--text-muted)"}),
            html.Td(_fmt_money(r.get("Wheat_Today")),    className="num", style=muted_num),
            html.Td(_fmt_money(r.get("Bran_Today")),     className="num", style=muted_num),
            html.Td(_fmt_money(r.get("Avg_Freight")),    className="num", style=muted_num),
            html.Td(f"{r['Maida_Extraction']*100:.1f}%" if r.get("Maida_Extraction") is not None else "—",
                    className="num", style=muted_num),
            html.Td(_fmt_money(r.get("Milling_Cost")),   className="num", style=muted_num),
            html.Td(_fmt_money(r.get("Maida_CMP_Today")),className="num", style=muted_num),
            html.Td(_fmt_money(r["Today_SC"]), className="num",
                    style={"textAlign":"right","fontWeight":"700","fontSize":"13px","color":sc_color}),
            html.Td(rfq_merged, className="num", style={"textAlign":"right"}),
            html.Td(spark_cell, style={"textAlign":"center"}),
            html.Td(_trend_arrow(r["Trend_Pct"]), style={"textAlign":"right"}),
            html.Td(rfq_cell, className="num",
                    style={"textAlign":"right","fontSize":"11px","color":"var(--text-muted)"}),
            html.Td(po_cell,  className="num",
                    style={"textAlign":"right","fontSize":"11px","color":"var(--text-muted)"}),
            html.Td(f"{r['Max_Cap_MT']:.0f}" if r.get("Max_Cap_MT") is not None else "—",
                    className="num", style=muted_num),
            html.Td(f"{r['Avg_Qty_MT']:.0f}" if r.get("Avg_Qty_MT") is not None else "—",
                    className="num", style=muted_num),
            html.Td(pend_merged, className="num", style={"textAlign":"right"}),
            html.Td(dcc.Input(
                id={"role":"t1-cart-qty-input","vendor":r["Vendor_ID"]},
                type="number", min=0, step=0.5, placeholder="MT",
                style={"width":"56px","padding":"2px 4px","fontSize":"11px",
                       "border":"1px solid var(--border-strong)","borderRadius":"4px",
                       "background":"var(--surface)","color":"var(--text)","textAlign":"right"}),
                style={"textAlign":"center"}),
            html.Td(html.Button(
                "🛒+", id={"role":"t1-cart-add-row","vendor":r["Vendor_ID"]},
                n_clicks=0,
                style={"background":"var(--accent)","color":"#fff","border":"none",
                       "borderRadius":"4px","padding":"2px 8px","fontSize":"11px",
                       "fontWeight":"700","cursor":"pointer"},
                title="Add to cart"),
                style={"textAlign":"center"}),
        ], style={"background": row_bg,
                  "borderLeft": "3px solid var(--accent)" if is_best else
                                "3px solid var(--border)" if vendor_color.get(r["Vendor_ID"])==1 else
                                "3px solid transparent",
                  "borderBottom": "6px solid var(--surface-2)"}))
    return html.Div(html.Div(html.Table([header, html.Tbody(body_rows)], className="lb-table"), style={"maxHeight":"60vh","overflowY":"auto","overflowX":"auto"}), className="lb-table-wrap")
def _build_inspector_panel(rows):
    """Below-leaderboard inspector: pick a vendor → details + chart."""
    if not rows:
        return html.Div()
    vendor_opts = [
        {"label": (f"#{r['Rank']}  ·  {r['Vendor_ID']}"
                   + (f"  ·  {r.get('Vendor_Name')}" if r.get('Vendor_Name') else "")
                   + f"  ·  {r['Vendor_Cluster']}"
                   + f"  ·  {_fmt_money(r['Today_SC'])}"),
         "value": r["Vendor_ID"]}
        for r in rows
    ]
    return html.Div([
        html.H4("🔍 Inspect a vendor",
                style={"margin": "0 0 12px", "fontSize": "14px",
                       "color": "var(--text)"}),
        html.Div([
            html.Label("Pick a vendor to see formula breakdown + trend chart",
                       className="label"),
            dcc.Dropdown(id="t1-inspect-vendor", options=vendor_opts,
                         value=rows[0]["Vendor_ID"], clearable=False,
                         style={"maxWidth": "640px"}),
        ], style={"marginBottom": "16px"}),
        html.Div(id="t1-inspect-body"),
    ], className="card")


@app.callback(
    Output("t1-hero",          "children"),
    Output("t1-leaderboard",   "children"),
    Output("t1-status",        "children"),
    Output("t1-data-store",    "data"),
    Output("t1-inspector",     "children"),
    Input ({"tab": "t1", "role": "run-btn"},        "n_clicks"),
    Input ("t1-nav-store",                           "data"),
    Input ({"tab": "t1", "role": "scope-mode"},      "value"),
    Input ({"tab": "t1", "role": "selection-value"}, "value"),
    Input ("t1-quoted-today",                        "value"),
    State ({"tab": "t1", "role": "material"},        "value"),
    State ({"tab": "t1", "role": "as-of-date"},      "date"),
    State ({"tab": "t1", "role": "trend-days"},      "value"),
    State ({"tab": "t1", "role": "quoted-3m"},       "value"),
    State ("t1-coeff-yield",  "value"),
    State ("t1-coeff-bran",   "value"),
    State ("t1-coeff-proc",   "value"),
    State ("t1-sort-store",   "data"),
    prevent_initial_call=True,
)
def _run_tool1(_n, nav_data, scope_mode, scope_val, quoted_today,
               material, as_of, trend_days, quoted_3m,
               coeff_yield, coeff_bran, coeff_proc, sort_data):
    # Guard: skip auto-run if no selection yet
    if ctx.triggered_id not in ("t1-nav-store", {"tab": "t1", "role": "run-btn"}):
        if not scope_val:
            raise PreventUpdate
    # If triggered by nav-store, use its fresh values (avoids stale-State race condition)
    triggered_id = ctx.triggered_id
    if triggered_id == "t1-nav-store" and nav_data:
        scope_mode = nav_data.get("scope_mode", scope_mode)
        scope_val  = nav_data.get("scope_val",  scope_val)
        material   = nav_data.get("material",   material)
    elif triggered_id == "t1-nav-store" and not nav_data:
        raise PreventUpdate
    else:
        # Direct scope-mode / selection-value / quoted-today change (NOT via ribbon).
        # A scope or state change always means "show ALL materials". A specific
        # material is only ever applied through the ribbon, which routes via
        # nav-store (handled above). This overrides the stale material State value
        # that may still hold a previously-clicked material like "10002".
        if isinstance(triggered_id, dict) and triggered_id.get("role") in ("scope-mode", "selection-value"):
            material = ALL_OPT
        elif triggered_id == "t1-quoted-today":
            material = ALL_OPT
    if not material:
        material = ALL_OPT
    try:
        quoted_only = bool(quoted_3m) and "yes" in (quoted_3m or [])
        plants_for_scope = get_plants_in_scope(scope_mode, scope_val)
        _today = pd.Timestamp.today().normalize()
        _as_of = pd.to_datetime(as_of).normalize() if as_of else _today
        _default_coeffs = (not coeff_yield or coeff_yield == 0.72) and \
                          (not coeff_bran  or coeff_bran  == 0.28) and \
                          (not coeff_proc  or coeff_proc  == 1.00)
        _use_cache = _default_coeffs and (_as_of == _today) and not quoted_only

        def _call_helper(sm, sv, mc, aof, td):
            key = (sv if sm == "plant" else "__scope__", str(mc).strip(), str(_today.date()))
            if _use_cache and key in _T1_CACHE:
                return _T1_CACHE[key]
            return build_purchase_helper(sm, sv, mc, aof, td or 30,
                                         quoted_only_3m=quoted_only,
                                         coeff_yield=coeff_yield or 0.72,
                                         coeff_bran=coeff_bran or 0.28,
                                         coeff_proc=coeff_proc or 1.00)

        # When ALL materials, run for each material in scope and merge rows
        if material == ALL_OPT:
            mat_codes = sorted(
                base_sheet[base_sheet["Plant"].astype(str).isin(plants_for_scope)]
                ["Material"].astype(str).str.strip().unique().tolist()
            )
            if not mat_codes:
                return (None, html.Div("No material data for this scope.", className="empty-state"),
                        "⚠️ No materials found.", None, None)
            all_rows, meta = [], {}
            for mc in mat_codes:
                r = _call_helper(scope_mode, scope_val, mc, as_of, trend_days)
                all_rows.extend(r["leaderboard"])
                meta = r["meta"]  # last one is fine for date/meta
            # Global re-sort by SC and re-rank across all materials
            all_rows.sort(key=lambda r: (r.get("Today_SC") is None, r.get("Today_SC") or 0))
            for i, rr in enumerate(all_rows, 1):
                rr["Rank"] = i
            rows = all_rows
        else:
            result = _call_helper(scope_mode, scope_val, material, as_of, trend_days)
            rows = result["leaderboard"]
            meta = result["meta"]
    except Exception as e:
        import traceback; traceback.print_exc()
        return (None, html.Div(f"Error: {e}", className="empty-state"),
                f"❌ {e}", None, None)

    # Filter: only vendors who submitted an RFQ on the as_of date
    today_only = bool(quoted_today) and "yes" in (quoted_today or [])
    if today_only:
        rows = [r for r in rows if r.get("Today_RFQ_Price") is not None]
        for i, r in enumerate(rows, 1):
            r["Rank"] = i
    if not rows:
        return (None,
                html.Div("No vendors with valid data for this scope + material.",
                         className="empty-state"),
                f"⚠️ No vendors evaluated. As of {meta.get('as_of', '—')}.",
                None, None)

    hero      = _build_hero(rows[0], meta)
    s_col = (sort_data or {}).get("col", "Today_SC")
    s_asc = (sort_data or {}).get("asc", True)
    table     = _build_leaderboard_table(rows, meta, selected_vendor=None, sort_col=s_col, sort_asc=s_asc)
    inspector = _build_inspector_panel(rows)
    quoted_only = bool(quoted_3m) and "yes" in (quoted_3m or [])
    today_only  = bool(quoted_today) and "yes" in (quoted_today or [])
    filter_note = ("  ·  filtered to vendors who quoted in last 90d" if quoted_only else "") + \
                  ("  ·  quoted today only" if today_only else "")
    status = (f"✅ {len(rows)} vendors shown  ·  "
              f"as of {meta['as_of']}  ·  "
              f"{meta['plants_count']} plant(s) in scope  ·  "
              f"latest wheat {meta['wheat_latest']}, "
              f"latest bran {meta['bran_latest']}"
              f"{filter_note}")
    plants_in_scope = get_plants_in_scope(scope_mode, scope_val)
    return (hero, table, status,
            {"rows": rows, "meta": meta, "material": material,
             "plants": plants_in_scope, "scope_mode": scope_mode, "scope_val": scope_val},
            inspector)

@app.callback(
    Output("t1-trend-card", "children"),
    Input ({"tab": "t1", "role": "scope-mode"},      "value"),
    Input ({"tab": "t1", "role": "selection-value"}, "value"),
    Input ({"tab": "t1", "role": "material"},        "value"),
    Input ({"tab": "t1", "role": "as-of-date"},      "date"),
    Input ("t1-nav-store", "data"),
    prevent_initial_call=True,
)
def _t1_trend_card(scope_mode, scope_val, material, as_of, nav_data):
    # If nav-store fired, use its fresh values
    if ctx.triggered_id == "t1-nav-store" and nav_data:
        scope_mode = nav_data.get("scope_mode", scope_mode)
        scope_val  = nav_data.get("scope_val",  scope_val)
        material   = nav_data.get("material",   material)

    if scope_mode != "plant" or not scope_val or not material or not as_of:
        return None

    as_of_dt = pd.to_datetime(as_of).normalize()
    start_dt = as_of_dt - pd.Timedelta(days=30)

    sap = sap_dump_df.copy()
    if "Plant" not in sap.columns or "Material" not in sap.columns:
        return None
    sap["Plant"]    = sap["Plant"].astype(str).str.strip()
    sap["Material"] = sap["Material"].astype(str).str.replace(r"\.0$","",regex=True).str.strip()

    df = sap[
        (sap["Plant"]    == str(scope_val).strip()) &
        (sap["Material"] == str(material).strip()) &
        (sap["_Date_norm"] >= start_dt) &
        (sap["_Date_norm"] <= as_of_dt) &
        (sap["Order Quantity"].notna()) & (sap["Order Quantity"] > 0) &
        (sap["Net Price"].notna())      & (sap["Net Price"] > 0)
    ].copy()

    if df.empty:
        return html.Div([
            html.Div("TREND", style={"fontSize":"10px","fontWeight":"700","letterSpacing":"1.5px",
                                      "color":"var(--text-muted)","textAlign":"center","padding":"10px 0"}),
            html.Div(f"No purchases in last 30 days for plant {scope_val} · {material}",
                     style={"fontSize":"12px","color":"var(--text-muted)","textAlign":"center",
                            "padding":"20px"}),
        ], className="card", style={"padding":"12px","marginBottom":"14px","maxWidth":"320px"})

    # Daily weighted avg price
    daily = df.groupby("_Date_norm").apply(
        lambda g: (g["Net Price"] * g["Order Quantity"]).sum() / g["Order Quantity"].sum()
    ).reset_index()
    daily.columns = ["Date", "Avg_Price"]
    daily = daily.sort_values("Date")
    daily["Days_Ago"] = (as_of_dt - daily["Date"]).dt.days

    prices      = daily["Avg_Price"].tolist()
    dates       = daily["Date"].tolist()
    last_price  = prices[-1]
    last_days   = int(daily["Days_Ago"].iloc[-1])
    n_purchases = len(prices)
    avg_30d     = sum(prices) / len(prices)
    last_days_str = "today" if last_days == 0 else f"{last_days}d ago"

    # Plotly sparkline
    spark_fig = go.Figure()
    spark_fig.add_trace(go.Scatter(
        x=dates, y=prices, mode="lines+markers",
        line=dict(color="#6366f1", width=1.8, shape="spline"),
        marker=dict(size=4, color="#6366f1"),
        hovertemplate="%{x|%d %b}<br>₹%{y:,.2f}<extra></extra>",
        showlegend=False,
    ))
    # Highlight last point
    spark_fig.add_trace(go.Scatter(
        x=[dates[-1]], y=[prices[-1]], mode="markers",
        marker=dict(size=7, color="#6366f1", line=dict(color="#fff", width=1.5)),
        hovertemplate="%{x|%d %b}<br>₹%{y:,.2f}<extra></extra>",
        showlegend=False,
    ))
    spark_fig.update_layout(
        height=60, margin=dict(l=4, r=4, t=4, b=4),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(visible=False), yaxis=dict(visible=False),
        hovermode="x unified",
    )

    spark = dcc.Graph(figure=spark_fig, config={"displayModeBar": False},
                      style={"height": "60px"})

    return html.Div([
        html.Div("TREND",
                 style={"fontSize":"10px","fontWeight":"700","letterSpacing":"1.5px",
                        "color":"var(--text-muted)","textAlign":"center",
                        "padding":"10px 0 4px"}),
        html.Div(spark, style={"padding":"0 8px"}),
        html.Div([
            html.Div([
                html.Div(f"₹{last_price:,.2f}",
                         style={"fontSize":"15px","fontWeight":"700","color":"var(--text)"}),
                html.Div(f"last buy · {last_days_str}",
                         style={"fontSize":"10px","color":"var(--text-muted)"}),
            ]),
            html.Div([
                html.Div(f"₹{avg_30d:,.2f}",
                         style={"fontSize":"13px","fontWeight":"600",
                                "color":"var(--text-muted)","textAlign":"right"}),
                html.Div(f"{n_purchases} buys · 30d avg",
                         style={"fontSize":"10px","color":"var(--text-muted)","textAlign":"right"}),
            ]),
        ], style={"display":"flex","justifyContent":"space-between",
                  "padding":"6px 12px 10px","alignItems":"flex-end"}),
    ], className="card",
       style={"padding":"4px","marginBottom":"14px","maxWidth":"320px",
              "background":"var(--glass)","border":"1px solid var(--border)",
              "borderRadius":"14px"})


# --- Quick Nav: Next/Prev Quotes ---
@app.callback(
    Output({"tab": "t1", "role": "scope-mode"},      "value", allow_duplicate=True),
    Output({"tab": "t1", "role": "selection-value"},  "value", allow_duplicate=True),
    Output({"tab": "t1", "role": "material"},         "value", allow_duplicate=True),
    Output("t1-nav-store", "data"),
    Input("t1-btn-prev", "n_clicks"),
    Input("t1-btn-next", "n_clicks"),
    State({"tab": "t1", "role": "selection-value"}, "value"),
    State({"tab": "t1", "role": "material"},        "value"),
    State({"tab": "t1", "role": "as-of-date"},      "date"),
    prevent_initial_call=True
)
def _t1_quick_nav(prev_clicks, next_clicks, cur_plant, cur_mat, as_of):
    import dash
    ctx = dash.callback_context
    if not ctx.triggered:
        raise PreventUpdate
    trig = ctx.triggered[0]["prop_id"]

    as_of_dt = pd.to_datetime(as_of)
    rfq = rfq_dump_df[rfq_dump_df["Submitted Date"].dt.normalize() == as_of_dt.normalize()].copy()
    if rfq.empty:
        raise PreventUpdate

    rfq["Plant Code"] = rfq["Plant Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    rfq["Material Code"] = rfq["Material Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

    pairs = rfq[["Plant Code", "Material Code"]].drop_duplicates().dropna()
    valid_combos = sorted(list(zip(pairs["Plant Code"], pairs["Material Code"])))
    if not valid_combos:
        raise PreventUpdate

    cur_tuple = (str(cur_plant).strip(), str(cur_mat).strip())
    try:
        idx = valid_combos.index(cur_tuple)
    except ValueError:
        idx = -1

    if "t1-btn-next" in trig:
        new_idx = (idx + 1) % len(valid_combos)
    else:
        new_idx = (idx - 1) % len(valid_combos) if idx != -1 else len(valid_combos) - 1

    new_plant, new_mat = valid_combos[new_idx]
    # Store carries the resolved values so _run_tool1 uses them, not stale States
    return "plant", new_plant, new_mat, {"scope_mode": "plant", "scope_val": new_plant, "material": new_mat}


# --- Floating Ribbon ---
@app.callback(
    Output("t1-floating-ribbon", "children"),
    Output("t1-floating-ribbon", "style"),
    Input({"tab": "t1", "role": "run-btn"}, "n_clicks"),
    Input("t1-nav-store", "data"),
    State({"tab": "t1", "role": "scope-mode"}, "value"),
    State({"tab": "t1", "role": "selection-value"}, "value"),
    State({"tab": "t1", "role": "material"}, "value"),
    prevent_initial_call=True
)
def _t1_ribbon(_n, nav_data, scope, val, mat):
    # Override with fresh nav values to avoid stale-State race condition
    if ctx.triggered_id == "t1-nav-store":
        if not nav_data:
            raise PreventUpdate
        scope = nav_data.get("scope_mode", scope)
        val   = nav_data.get("scope_val",  val)
        mat   = nav_data.get("material",   mat)
    # Only show the ribbon if evaluating a specific Plant
    if scope != "plant" or not val or not mat:
        return no_update, {"display": "none"}
        
    # Extract the State from plant_master
    state_series = plant_master.loc[plant_master["Plant_ID"].astype(str) == str(val), "Plant_State"]
    state_str = state_series.iloc[0] if not state_series.empty else "Unknown State"
    
    # Content of the floating pill
    children = [
        html.Span("📍", style={"fontSize": "14px"}),
        html.Span(f"{val}", style={"color": "var(--accent)", "fontWeight": "700"}),
        html.Span(f"({state_str})", style={"color": "var(--text-muted)", "fontSize": "11px"}),
        html.Span("·", style={"color": "var(--border-strong)", "margin": "0 6px"}),
        html.Span(f"📦 {mat}", style={"fontWeight": "600"})
    ]
    
    # Stylized Floating Glass Ribbon
    style = {
        "position": "fixed", "bottom": "24px", "right": "24px", "zIndex": 9999,
        "background": "var(--glass-strong)", "backdropFilter": "var(--blur)",
        "border": "1px solid var(--border-strong)", "borderRadius": "50px",
        "padding": "8px 18px", "boxShadow": "var(--shadow-glow)",
        "display": "flex", "alignItems": "center", "gap": "6px",
        "fontSize": "13px", "color": "var(--text)"
    }
    return children, style


# --- State Plant Ribbon ---
@app.callback(
    Output("t1-state-plant-ribbon", "children"),
    Output("t1-state-plant-ribbon", "style"),
    Output("t1-last-state-store",   "data"),
    Input({"tab": "t1", "role": "scope-mode"},      "value"),
    Input({"tab": "t1", "role": "selection-value"}, "value"),
    State({"tab": "t1", "role": "material"},        "value"),
    State("t1-last-state-store",                    "data"),
    prevent_initial_call=True
)
def _t1_state_plant_ribbon(scope, sel_val, mat, last_state):
    # Determine which state to show
    if scope == "state" and sel_val:
        show_state = sel_val
    elif scope == "plant" and last_state:
        show_state = last_state  # keep ribbon from last state selection
    else:
        return [], {"display": "none"}, last_state

    plants = sorted(
        plant_master[plant_master["Plant_State"] == show_state]["Plant_ID"]
        .astype(str).str.strip().unique().tolist()
    )
    if not plants:
        return [], {"display": "none"}, last_state

    # Highlight active plant if in plant scope
    active = str(sel_val).strip() if scope == "plant" else None

    def plant_btn(pid):
        is_active = pid == active
        return html.Button(pid,
            id={"role": "state-plant-btn", "plant": pid},
            n_clicks=0,
            style={
                "padding": "0px 5px", "borderRadius": "6px", "fontSize": "9px",
                "fontWeight": "700" if is_active else "400",
                "cursor": "pointer",
                "border": f"1px solid {'var(--accent)' if is_active else 'var(--border)'}",
                "background": "var(--accent)" if is_active else "var(--glass)",
                "color": "#fff" if is_active else "var(--text)",
                "lineHeight": "1.6", "height": "16px",
            })

    select_all_plant_btn = html.Button("All ✓",
        id={"role": "state-plant-btn", "plant": "__ALL_PLANTS__"},
        n_clicks=0,
        style={
            "padding": "0px 5px", "borderRadius": "6px", "fontSize": "9px",
            "fontWeight": "500", "cursor": "pointer",
            "border": "1px dashed var(--border-strong)",
            "background": "var(--surface-2)", "color": "var(--text-muted)",
            "lineHeight": "1.6", "height": "16px",
        })

    ribbon = html.Div([
        html.Span(f"{show_state}:",
                  style={"fontSize": "9px", "color": "var(--text-muted)",
                         "fontWeight": "600", "marginRight": "4px", "whiteSpace": "nowrap",
                         "alignSelf": "center"}),
        html.Div([select_all_plant_btn] + [plant_btn(p) for p in plants],
                 style={"display": "flex", "flexWrap": "wrap", "gap": "3px"}),
    ], style={"display": "flex", "alignItems": "center", "flexWrap": "wrap", "gap": "4px"})

    style = {
        "padding": "3px 8px", "background": "var(--glass)",
        "border": "1px solid var(--border)", "borderRadius": "6px",
        "margin": "0 0 5px 0", "display": "flex",
    }
    new_last_state = show_state if scope == "state" else last_state
    return ribbon, style, new_last_state


@app.callback(
    Output({"tab": "t1", "role": "scope-mode"},       "value", allow_duplicate=True),
    Output({"tab": "t1", "role": "selection-value"},  "value", allow_duplicate=True),
    Output({"tab": "t1", "role": "material"},         "value", allow_duplicate=True),
    Output("t1-nav-store", "data", allow_duplicate=True),
    Input({"role": "state-plant-btn", "plant": ALL}, "n_clicks"),
    State({"tab": "t1", "role": "scope-mode"}, "value"),
    State({"tab": "t1", "role": "material"}, "value"),
    State("t1-last-state-store", "data"),
    prevent_initial_call=True
)
def _t1_plant_btn_click(n_clicks_list, cur_scope, mat, last_state):
    if not any(n for n in (n_clicks_list or []) if n):
        raise PreventUpdate
    triggered = ctx.triggered_id
    if not triggered or triggered.get("role") != "state-plant-btn":
        raise PreventUpdate
    plant = triggered["plant"]
    # "All" button → restore the FULL initial state view: state scope,
    # last state selected, and ALL materials (reset material to ALL_OPT).
    if plant == "__ALL_PLANTS__":
        return ("state", last_state or no_update, ALL_OPT,
                {"scope_mode": "state", "scope_val": last_state, "material": ALL_OPT}
                if last_state else None)
    # Specific plant clicked: switch to plant scope, keep current material
    scope_out = "plant" if cur_scope != "plant" else no_update
    return scope_out, plant, no_update, {"scope_mode": "plant", "scope_val": plant, "material": mat}


# --- Material Ribbon (quoted today for selected plant) ---
@app.callback(
    Output("t1-material-ribbon", "children"),
    Output("t1-material-ribbon", "style"),
    Input({"tab": "t1", "role": "scope-mode"},      "value"),
    Input({"tab": "t1", "role": "selection-value"}, "value"),
    Input({"tab": "t1", "role": "as-of-date"},      "date"),
    State({"tab": "t1", "role": "material"},        "value"),
    prevent_initial_call=True
)
def _t1_material_ribbon(scope, plant_val, as_of, cur_mat):
    if scope != "plant" or not plant_val or not as_of:
        return [], {"display": "none"}

    as_of_dt = pd.to_datetime(as_of).normalize()
    plant_str = str(plant_val).strip()

    rfq = rfq_dump_df.copy()
    rfq["Plant Code"]    = rfq["Plant Code"].astype(str).str.replace(r"\.0$","",regex=True).str.strip()
    rfq["Material Code"] = rfq["Material Code"].astype(str).str.replace(r"\.0$","",regex=True).str.strip()
    rfq["_Date_norm"]    = pd.to_datetime(rfq["Submitted Date"], errors="coerce", dayfirst=True).dt.normalize()

    mats = sorted(
        rfq[
            (rfq["Plant Code"] == plant_str) &
            (rfq["_Date_norm"] == as_of_dt)
        ]["Material Code"].dropna().unique().tolist()
    )

    if not mats:
        return [html.Span(f"No materials quoted today for {plant_str}",
                          style={"fontSize":"12px","color":"var(--text-muted)"})], {
            "padding":"8px 20px","background":"var(--glass)",
            "border":"1px solid var(--border)","borderRadius":"12px",
            "margin":"0 0 12px 0","display":"flex"
        }

    def mat_btn(m):
        is_active = str(cur_mat).strip() == m
        return html.Button(m,
            id={"role": "material-ribbon-btn", "mat": m},
            n_clicks=0,
            style={
                "padding": "2px 8px", "borderRadius": "12px", "fontSize": "10px",
                "fontWeight": "700" if is_active else "500",
                "cursor": "pointer",
                "border": f"1px solid {'var(--accent)' if is_active else 'var(--border)'}",
                "background": "var(--accent)" if is_active else "var(--glass)",
                "color": "#fff" if is_active else "var(--text)",
                "lineHeight": "1.4",
            })

    select_all_mat_btn = html.Button("All ✓",
        id={"role": "material-ribbon-btn", "mat": "__ALL_MATS__"},
        n_clicks=0,
        style={
            "padding": "2px 8px", "borderRadius": "12px", "fontSize": "10px",
            "fontWeight": "600", "cursor": "pointer",
            "border": "1px dashed var(--border-strong)",
            "background": "var(--surface-2)", "color": "var(--text-muted)",
            "lineHeight": "1.4",
        })

    ribbon = html.Div([
        html.Span("📦 Quoted today:",
                  style={"fontSize":"11px","color":"var(--text-muted)",
                         "fontWeight":"600","marginRight":"6px",
                         "whiteSpace":"nowrap","alignSelf":"center"}),
        html.Div([select_all_mat_btn] + [mat_btn(m) for m in mats],
                 style={"display":"flex","flexWrap":"wrap","gap":"4px"}),
    ], style={"display":"flex","alignItems":"center","flexWrap":"wrap","gap":"6px"})

    return ribbon, {
        "padding":"6px 14px","background":"var(--glass)",
        "border":"1px solid var(--border)","borderRadius":"10px",
        "margin":"0 0 8px 0","display":"flex",
    }


@app.callback(
    Output({"tab": "t1", "role": "material"}, "value", allow_duplicate=True),
    Output("t1-nav-store", "data", allow_duplicate=True),
    Input({"role": "material-ribbon-btn", "mat": ALL}, "n_clicks"),
    State({"tab": "t1", "role": "selection-value"}, "value"),
    prevent_initial_call=True
)
def _t1_material_btn_click(n_clicks_list, plant_val):
    if not any(n for n in (n_clicks_list or []) if n):
        raise PreventUpdate
    triggered = ctx.triggered_id
    if not triggered or triggered.get("role") != "material-ribbon-btn":
        raise PreventUpdate
    mat = triggered["mat"]
    # "All" clears material filter — fall back to ALL_OPT and re-run with all mats
    if mat == "__ALL_MATS__":
        return ALL_OPT, {"scope_mode": "plant", "scope_val": plant_val, "material": ALL_OPT}
    return mat, {"scope_mode": "plant", "scope_val": plant_val, "material": mat}

def _t1_plant_minimal_interactive(_n, scope_mode, scope_val, material, as_of):
    # Only show this chart if a specific Plant is selected
    if scope_mode != "plant" or not scope_val or not material:
        return no_update

    as_of_dt = pd.to_datetime(as_of)
    start_dt_curr = as_of_dt - pd.Timedelta(days=30)
    start_dt_prev = start_dt_curr - pd.Timedelta(days=30)

    # Helper to get avg price and the daily series dataframe
    def get_avg_price(df, s_dt, e_dt, p_val, mat):
        mask = (
            (df["Plant"].astype(str).str.strip() == str(p_val)) &
            (df["Material"].astype(str).str.strip() == str(mat).strip()) &
            (df["_Date_norm"] >= s_dt) &
            (df["_Date_norm"] <= e_dt) &
            (df["Order Quantity"].notna()) & (df["Order Quantity"] > 0) &
            (df["Net Price"].notna()) & (df["Net Price"] > 0)
        )
        subset = df[mask].copy()
        if subset.empty:
            return None, pd.DataFrame()
        
        # Aggregate daily for the interactive trend
        daily = subset.groupby("_Date_norm").agg(
            Qty=("Order Quantity", "sum"),
            Spend=("Order Quantity", lambda x: (x * df.loc[x.index, "Net Price"]).sum())
        ).reset_index()
        daily["Avg_Price"] = daily["Spend"] / daily["Qty"]
        
        # Overall avg for the period
        total_qty = subset["Order Quantity"].sum()
        total_spend = (subset["Order Quantity"] * subset["Net Price"]).sum()
        period_avg = total_spend / total_qty
        
        return period_avg, daily

    curr_avg, curr_daily = get_avg_price(sap_dump_df, start_dt_curr, as_of_dt, scope_val, material)
    prev_avg, _ = get_avg_price(sap_dump_df, start_dt_prev, start_dt_curr, scope_val, material)

    if curr_avg is None:
        return html.Div(f"No purchase data in last 30 days for {scope_val}", 
                        className="empty-state card", style={"padding": "16px", "marginBottom": "14px"})

    # Calculate Percentage Change
    if prev_avg and prev_avg > 0:
        pct_change = ((curr_avg - prev_avg) / prev_avg) * 100
        change_text = f"{pct_change:+.1f}%"
        arrow = "↑" if pct_change > 0 else "↓"
        change_color = "#E53E3E" if pct_change > 0 else "#48BB78" 
    else:
        change_text = "new"
        arrow = ""
        change_color = "var(--text-muted)"

    # --- NEW: Calculate "Days Ago" logic ---
    curr_daily["Days_Ago"] = (as_of_dt - curr_daily["_Date_norm"]).dt.days
    curr_daily["Days_Ago_Str"] = curr_daily["Days_Ago"].apply(
        lambda d: "Today" if d == 0 else ("Yesterday" if d == 1 else f"{d}d ago")
    )

    # Build the Micro Plotly Chart
    fig = go.Figure()
    
    if not curr_daily.empty:
        fig.add_trace(go.Scatter(
            x=curr_daily["_Date_norm"], 
            y=curr_daily["Avg_Price"],
            mode="lines+markers",
            line=dict(color="#4299E1", width=2, shape="spline", smoothing=0.8),
            marker=dict(size=4, color="#4299E1"), 
            customdata=curr_daily["Days_Ago_Str"],  # Pass the new 'Days Ago' string
            hovertemplate=(
                "<b>%{customdata}</b> (%{x|%d %b})<br>"
                "Rate: ₹%{y:.2f}/kg<extra></extra>"
            )
        ))

    # Strip away EVERYTHING so it looks exactly like an SVG sparkline
    fig.update_layout(
        margin=dict(l=0, r=0, t=5, b=5),
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        showlegend=False,
        xaxis=dict(visible=False, fixedrange=True),
        yaxis=dict(visible=False, fixedrange=True),
        hovermode="x unified",
        # Style the popup tooltip to look sleek
        hoverlabel=dict(
            bgcolor="rgba(15, 23, 42, 0.95)",
            bordercolor="rgba(255,255,255,0.1)",
            font_size=11, font_family="system-ui", font_color="#f8fafc"
        )
    )

    return html.Div([
        
        # Left side: Interactive Micro Chart
        html.Div(
            dcc.Graph(figure=fig, config={"displayModeBar": False}, style={"width": "100%", "height": "100%"}), 
            style={"width": "140px", "height": "40px", "flexShrink": "0", "marginRight": "16px"}
        ),
        
        # Right side: The static metrics
        html.Div([
            html.Div(f"₹{curr_avg:.2f}", style={"fontSize": "16px", "fontWeight": "700", "color": "var(--text)"}),
            html.Div([
                html.Span(f"{arrow} {change_text}", style={"color": change_color, "fontSize": "13px", "fontWeight": "700"}),
            ], style={"display": "flex", "alignItems": "center", "justifyContent": "flex-end"}),
        ], style={"textAlign": "right"})
        
    ], className="card", style={
        "padding": "12px 20px", 
        "marginBottom": "14px", 
        "display": "flex", 
        "alignItems": "center", 
        "justifyContent": "space-between",
        "maxWidth": "320px" 
    })

@app.callback(
    Output("t1-selected-vendor", "data"),
    Input ({"role":"t1-vendor-select","vendor":ALL}, "n_clicks"),
    State ("t1-selected-vendor", "data"),
    prevent_initial_call=True,
)
def _t1_select_vendor(_, current):
    tid = ctx.triggered_id
    if not tid: raise PreventUpdate
    v = tid["vendor"]
    return None if current == v else v


@app.callback(
    Output("t1-leaderboard",   "children", allow_duplicate=True),
    Output("t1-vendor-panel",  "children"),
    Output("t1-vendor-panel",  "style"),
    Input ("t1-selected-vendor", "data"),
    Input ("t1-data-store",      "data"),
    prevent_initial_call=True,
)
def _t1_vendor_panel(vendor_id, store):
    if not store:
        raise PreventUpdate
    rows = store.get("rows", [])
    meta = store.get("meta", {})
    material = store.get("material")
    plants = store.get("plants") or []
    table = _build_leaderboard_table(rows, meta, selected_vendor=vendor_id)

    # Hide ribbon only if no plants in scope or no material
    if not plants or not material:
        return table, None, {"display":"none"}
    sap = sap_dump_df[
        (sap_dump_df["Plant"].astype(str).str.strip().isin([str(p).strip() for p in plants])) &
        (sap_dump_df["Still to be delivered (qty)"].fillna(0) > 0)
    ] if plants else sap_dump_df.iloc[0:0]
    if material and material != "ALL" and not sap.empty:
        sap = sap[sap["Material"].astype(str).str.strip() == str(material).strip()]
    if not sap.empty:
        qty   = sap["Still to be delivered (qty)"]
        price = pd.to_numeric(sap["Net Price"], errors="coerce")
        valid = price.notna() & (qty > 0)
        total_pending_mt = float(qty.sum() / 1000)
        n_vendors = sap["Vendor_ID"].astype(str).str.strip().nunique()
        pending_qty_str = f"{total_pending_mt:,.1f} MT"
        pending_qty_sub = f"{n_vendors} vendor(s) · {len(plants)} plant(s)"
        if valid.any():
            wtd   = float((price[valid] * qty[valid]).sum() / qty[valid].sum())
            open_mt = float(qty[valid].sum() / 1000)
            po_str  = f"₹{wtd:.2f}/kg"
            mt_str  = f"{open_mt:,.1f} MT open · {len(plants)} plant(s)"
        else:
            po_str, mt_str = "—", "—"
    else:
        po_str, mt_str = "—", "—"
        pending_qty_str, pending_qty_sub = "—", "—"

    # Header line: show vendor info if selected, else plant + material scope
    if vendor_id:
        vname = next((r.get("Vendor_Name","") for r in rows if r["Vendor_ID"]==vendor_id), "")
        sc    = next((r.get("Today_SC") for r in rows if r["Vendor_ID"]==vendor_id), None)
    else:
        vname, sc = "", None

    return table, None, {"display":"none"}


@app.callback(
    Output("t1-sort-store", "data"),
    Input({"role": "t1-sort-col", "col": ALL}, "n_clicks"),
    State("t1-sort-store", "data"),
    prevent_initial_call=True,
)
def _t1_sort_click(n_list, cur_sort):
    triggered = ctx.triggered_id
    if not triggered or triggered.get("role") != "t1-sort-col":
        raise PreventUpdate
    if not any(n for n in (n_list or []) if n):
        raise PreventUpdate
    col = triggered["col"]
    cur = cur_sort or {"col": "Today_SC", "asc": True}
    if cur["col"] == col:
        return {"col": col, "asc": not cur["asc"]}
    return {"col": col, "asc": True}


@app.callback(
    Output("t1-leaderboard", "children", allow_duplicate=True),
    Input("t1-sort-store", "data"),
    State("t1-data-store",  "data"),
    State("t1-selected-vendor", "data"),
    prevent_initial_call=True,
)
def _t1_apply_sort(sort_data, store, sel_vendor):
    if not store:
        raise PreventUpdate
    rows = store.get("rows", [])
    meta = store.get("meta", {})
    if not rows:
        raise PreventUpdate
    s_col = (sort_data or {}).get("col", "Today_SC")
    s_asc = (sort_data or {}).get("asc", True)
    return _build_leaderboard_table(rows, meta, selected_vendor=sel_vendor,
                                    sort_col=s_col, sort_asc=s_asc)


@app.callback(
    Output("t1-wi-result", "children"),
    Input ("t1-wi-wheat",    "value"),
    Input ("t1-wi-bran",     "value"),
    Input ("t1-wi-freight",  "value"),
    Input ("t1-coeff-yield", "value"),
    Input ("t1-coeff-bran",  "value"),
    Input ("t1-coeff-proc",  "value"),
)
def _t1_whatif(w, b, f, cy, cb, cp):
    try:
        if any(v is None for v in [w, b, f]):
            return "—"
        cy = cy or 0.72; cb = cb or 0.28; cp = cp or 1.00
        sc = (float(w) - cb * float(b) + cp) / cy + float(f)
        return f"₹ {sc:.2f}/kg"
    except Exception:
        return "—"


# ── 🛒 Buying Cart callbacks ────────────────────────────────────────────────

@app.callback(
    Output("t1-cart-store",  "data"),
    Output("t1-cart-status", "children"),
    Input ({"role": "t1-cart-add-row", "vendor": ALL}, "n_clicks"),
    Input ("t1-cart-clear-btn", "n_clicks"),
    Input ({"role": "t1-cart-remove", "idx": ALL}, "n_clicks"),
    State ({"role": "t1-cart-qty-input", "vendor": ALL}, "value"),
    State ({"role": "t1-cart-qty-input", "vendor": ALL}, "id"),
    State ("t1-cart-store",  "data"),
    State ("t1-data-store",  "data"),
    State ({"tab": "t1", "role": "scope-mode"},      "value"),
    State ({"tab": "t1", "role": "selection-value"}, "value"),
    State ({"tab": "t1", "role": "material"},        "value"),
    prevent_initial_call=True,
)
def _t1_cart_mutate(add_clicks, clr_clicks, rm_clicks,
                    qty_vals, qty_ids, cart, store,
                    scope_mode, scope_val, material):
    trig = ctx.triggered_id
    cart = list(cart or [])

    # Clear
    if trig == "t1-cart-clear-btn":
        if not clr_clicks:
            raise PreventUpdate
        return [], "🗑️ Cart cleared."

    # Remove pattern
    if isinstance(trig, dict) and trig.get("role") == "t1-cart-remove":
        if not any(rm_clicks or []):
            raise PreventUpdate
        idx = trig.get("idx")
        if idx is None or idx >= len(cart):
            raise PreventUpdate
        cart.pop(idx)
        return cart, f"➖ Removed line {idx+1}."

    # Add-from-row pattern
    if isinstance(trig, dict) and trig.get("role") == "t1-cart-add-row":
        if not any(add_clicks or []):
            raise PreventUpdate
        vendor = trig.get("vendor")
        qty = next((qv for qid, qv in zip(qty_ids or [], qty_vals or [])
                    if qid.get("vendor") == vendor and qv), None)
        if not qty or qty <= 0:
            return cart, f"⚠️ Enter qty > 0 for {vendor}."
        vrow = next((r for r in (store or {}).get("rows", [])
                     if r["Vendor_ID"] == vendor), None)
        if not vrow:
            raise PreventUpdate
        plants = get_plants_in_scope(scope_mode, scope_val)
        plant = (scope_val if scope_mode == "plant"
                 else (f"{len(plants)} plants in scope" if len(plants) > 1
                       else (plants[0] if plants else "—")))
        cart.append({
            "Vendor_ID":      vendor,
            "Vendor_Name":    vrow.get("Vendor_Name") or "",
            "Vendor_Cluster": vrow.get("Vendor_Cluster") or "",
            "Plant":          plant,
            "Material":       material or "",
            "Qty_MT":         float(qty),
            "SC":             vrow.get("Today_SC"),
            "RFQ_Price":      vrow.get("Today_RFQ_Price"),
        })
        return cart, f"✅ {qty} MT × {vendor} added."

    raise PreventUpdate


@app.callback(
    Output("t1-cart-bar", "children"),
    Input ("t1-cart-store", "data"),
)
def _t1_cart_bar(cart):
    n = len(cart or [])
    if n == 0:
        return "🛒 Cart  ·  empty"
    qty = sum(r.get("Qty_MT", 0) for r in cart)
    return f"🛒 Cart  ·  {n} item{'s' if n != 1 else ''}  ·  {qty:,.1f} MT"


@app.callback(
    Output("t1-cart-summary", "children"),
    Input ("t1-cart-store",   "data"),
)
def _t1_cart_render(cart):
    if not cart:
        return html.Div("Cart is empty — add vendor × plant items above.",
                        className="empty-state",
                        style={"padding": "16px", "fontSize": "12px"})
    total_qty = sum(r["Qty_MT"] for r in cart)
    total_spend = sum(r["Qty_MT"] * 1000 * (r.get("RFQ_Price") or r.get("SC") or 0)
                      for r in cart)
    n_vendors = len({r["Vendor_ID"] for r in cart})
    n_plants  = len({r["Plant"]     for r in cart})

    summary_tiles = html.Div([
        html.Div([
            html.Div("Total Qty", className="kpi-label"),
            html.Div(f"{total_qty:,.1f} MT", className="kpi-value",
                     style={"color": "var(--accent)", "fontSize": "20px"}),
        ], className="kpi"),
        html.Div([
            html.Div("Est. Spend", className="kpi-label"),
            html.Div(f"₹ {total_spend/1e5:,.2f} L", className="kpi-value",
                     style={"color": "#fbbf24", "fontSize": "20px"}),
            html.Div("(RFQ price if quoted, else SC)", className="kpi-sub"),
        ], className="kpi"),
        html.Div([
            html.Div("Vendors × Plants", className="kpi-label"),
            html.Div(f"{n_vendors} × {n_plants}", className="kpi-value",
                     style={"fontSize": "20px"}),
            html.Div(f"{len(cart)} line items", className="kpi-sub"),
        ], className="kpi"),
    ], className="kpi-grid",
       style={"gridTemplateColumns": "repeat(3, 1fr)", "marginBottom": "12px"})

    _th = lambda t, align="left": html.Th(t, style={
        "padding": "8px 10px", "textAlign": align,
        "color": "var(--text-muted)", "fontSize": "11px", "fontWeight": "700",
        "textTransform": "uppercase",
        "borderBottom": "2px solid var(--border)"})
    head = html.Thead(html.Tr([
        _th("#"), _th("Vendor"), _th("Name"), _th("Cluster"),
        _th("Plant"), _th("Material"),
        _th("Qty (MT)", "right"), _th("SC ₹/kg", "right"),
        _th("RFQ ₹/kg", "right"), _th("Line Value (₹)", "right"),
        _th("", "center"),
    ]))
    _td = {"padding": "6px 10px", "borderBottom": "1px solid var(--border)",
           "fontSize": "12px"}
    body = []
    for i, r in enumerate(cart):
        unit_price = r.get("RFQ_Price") if r.get("RFQ_Price") else r.get("SC")
        line_val = (r["Qty_MT"] * 1000 * unit_price) if unit_price else None
        body.append(html.Tr([
            html.Td(str(i + 1), style=_td),
            html.Td(html.Strong(r["Vendor_ID"]), style=_td),
            html.Td(r.get("Vendor_Name") or "—",
                    style={**_td, "color": "var(--text-muted)"}),
            html.Td(r.get("Vendor_Cluster") or "—",
                    style={**_td, "color": "var(--text-muted)"}),
            html.Td(r["Plant"], style=_td),
            html.Td(r.get("Material") or "—", style=_td),
            html.Td(f"{r['Qty_MT']:.1f}",
                    style={**_td, "textAlign": "right", "fontWeight": "600",
                           "color": "var(--accent)",
                           "fontFeatureSettings": "'tnum'"}),
            html.Td(f"₹{r['SC']:.2f}" if r.get("SC") else "—",
                    style={**_td, "textAlign": "right",
                           "fontFeatureSettings": "'tnum'"}),
            html.Td(f"₹{r['RFQ_Price']:.2f}" if r.get("RFQ_Price") else "—",
                    style={**_td, "textAlign": "right",
                           "color": "var(--accent)" if r.get("RFQ_Price")
                                    else "var(--text-muted)",
                           "fontFeatureSettings": "'tnum'"}),
            html.Td(f"₹{line_val:,.0f}" if line_val else "—",
                    style={**_td, "textAlign": "right", "fontWeight": "600",
                           "fontFeatureSettings": "'tnum'"}),
            html.Td(html.Button(
                "✕", id={"role": "t1-cart-remove", "idx": i}, n_clicks=0,
                style={"background": "none", "border": "none",
                       "color": "var(--danger)", "cursor": "pointer",
                       "fontSize": "14px", "fontWeight": "700",
                       "padding": "2px 6px"},
                title="Remove this row"),
                style={**_td, "textAlign": "center"}),
        ]))

    table = html.Table([head, html.Tbody(body)],
                       style={"width": "100%", "borderCollapse": "collapse",
                              "fontFamily": "system-ui"})
    return html.Div([summary_tiles, table])


@app.callback(
    Output("t1-cart-download", "data"),
    Input ("t1-cart-download-btn", "n_clicks"),
    State ("t1-cart-store",        "data"),
    prevent_initial_call=True,
)
def _t1_cart_download(_n, cart):
    if not cart:
        raise PreventUpdate
    df = pd.DataFrame([{
        "Vendor Code":    r["Vendor_ID"],
        "Vendor Name":    r.get("Vendor_Name") or "",
        "Vendor Cluster": r.get("Vendor_Cluster") or "",
        "Plant":          r["Plant"],
        "Material":       r.get("Material") or "",
        "Qty (MT)":       r["Qty_MT"],
        "SC (₹/kg)":      r.get("SC"),
        "RFQ Price (₹/kg)": r.get("RFQ_Price"),
        "Unit Price (₹/kg)": r.get("RFQ_Price") or r.get("SC"),
        "Line Value (₹)": (r["Qty_MT"] * 1000 *
                           (r.get("RFQ_Price") or r.get("SC") or 0))
                          if (r.get("RFQ_Price") or r.get("SC")) else None,
    } for r in cart])
    fname = f"buying_cart_{pd.Timestamp.now():%Y%m%d_%H%M%S}.csv"
    return dcc.send_data_frame(df.to_csv, fname, index=False)


@app.callback(
    Output("t1-inspect-body", "children"),
    Input ("t1-inspect-vendor", "value"),
    State ("t1-data-store",     "data"),
    prevent_initial_call=True,
)
def _t1_inspect(vendor_id, store):
    if not vendor_id or not store:
        raise PreventUpdate
    rows = store.get("rows", [])
    meta = store.get("meta", {})
    match = [r for r in rows if r["Vendor_ID"] == vendor_id]
    if not match:
        return html.Div("Vendor not found.", className="empty-state")
    r = match[0]

    # Formula breakdown
    w, b, f = r["Wheat_Today"], r["Bran_Today"], r["Avg_Freight"]
    bran_credit = round(0.28 * b, 4)
    numerator   = round(w - bran_credit + 1.00, 4)
    after_extr  = round(numerator / 0.72, 4)
    sc_calc     = round(after_extr + f, 4)

    def kv(label, value, bold=False):
        return html.Tr([
            html.Td(label, style={"padding": "5px 14px 5px 0",
                                  "color": "var(--text-muted)",
                                  "whiteSpace": "nowrap"}),
            html.Td(value, style={"padding": "5px 0",
                                  "fontWeight": 700 if bold else 400,
                                  "fontFamily": "monospace",
                                  "fontSize": "13px"}),
        ])

    # Build trend chart
    dates = pd.to_datetime(r["Trend_Dates"])
    series = r["Trend_Series"]
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=dates, y=series, mode="lines",
        line=dict(color="#2563eb", width=2.2, shape="spline", smoothing=0.6),
        fill="tozeroy", fillcolor="rgba(37,99,235,0.10)",
        hovertemplate="<b>%{x|%d %b %Y}</b><br>SC: ₹%{y:.2f}/kg<extra></extra>",
        name="Should-Cost",
    ))
    fig.add_hline(y=r["Today_SC"], line_dash="dash", line_color="#dc2626",
                  line_width=1, annotation_text=f"Today  ₹{r['Today_SC']:.2f}",
                  annotation_position="top right",
                  annotation_font=dict(color="#dc2626", size=10))
    fig.update_layout(
        height=260, margin=dict(l=50, r=20, t=24, b=40),
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        hovermode="x unified",
        font=dict(family="system-ui", size=11),
        showlegend=False,
        title=dict(text=f"Should-Cost trend · last {meta.get('trend_days', 30)}d",
                   x=0, xanchor="left", font=dict(size=12)),
    )
    fig.update_xaxes(showgrid=True, gridcolor="rgba(128,128,128,0.15)",
                     tickformat="%d %b", showline=False)
    fig.update_yaxes(showgrid=True, gridcolor="rgba(128,128,128,0.15)",
                     tickprefix="₹", showline=False, zeroline=False,
                     title_text="₹ / kg", title_font=dict(size=10))

    # Last RFQ / PO summary cards
    rfq_card = html.Div([
        html.Div("Last RFQ", className="kpi-label"),
        html.Div(_fmt_money(r["Last_RFQ_Price"]),
                 className="kpi-value",
                 style={"fontSize": "22px",
                        "color": "var(--accent)" if r["Last_RFQ_Price"]
                                 else "var(--text-muted)"}),
        html.Div(f"submitted {_fmt_days(r['Last_RFQ_Days_Ago'])}"
                 if r["Last_RFQ_Price"] else "no submission found",
                 className="kpi-sub"),
    ], className="kpi")
    po_card = html.Div([
        html.Div("Last PO", className="kpi-label"),
        html.Div(_fmt_money(r["Last_PO_Price"]),
                 className="kpi-value",
                 style={"fontSize": "22px",
                        "color": "var(--accent)" if r["Last_PO_Price"]
                                 else "var(--text-muted)"}),
        html.Div(f"booked {_fmt_days(r['Last_PO_Days_Ago'])}"
                 if r["Last_PO_Price"] else "no PO found",
                 className="kpi-sub"),
    ], className="kpi")

    return html.Div([
        html.Div([
            html.Div([
                html.Div([
                    html.P("Inputs (latest)",
                           style={"fontWeight": 600, "marginBottom": "8px",
                                  "color": "var(--text-muted)", "fontSize": "11px",
                                  "textTransform": "uppercase",
                                  "letterSpacing": ".05em"}),
                    html.Table([
                        kv("Avg Wheat (W)",   f"₹ {w:.4f} / kg"),
                        kv("Avg Bran  (B)",   f"₹ {b:.4f} / kg"),
                        kv("Avg Freight (F)", f"₹ {f:.4f} / kg"),
                    ], style={"borderCollapse": "collapse"}),
                ], style={"flex": "1 1 240px",
                          "padding": "14px",
                          "background": "var(--surface-2)",
                          "borderRadius": "8px",
                          "border": "1px solid var(--border)",
                          "marginRight": "12px"}),

                html.Div([
                    html.P("Formula steps",
                           style={"fontWeight": 600, "marginBottom": "8px",
                                  "color": "var(--text-muted)", "fontSize": "11px",
                                  "textTransform": "uppercase",
                                  "letterSpacing": ".05em"}),
                    html.Table([
                        kv("① Bran credit  = 0.28 × B",
                           f"0.28 × {b:.4f} = {bran_credit:.4f}"),
                        kv("② Numerator    = W − credit + 1.00",
                           f"{w:.4f} − {bran_credit:.4f} + 1.00 = {numerator:.4f}"),
                        kv("③ After extract = num ÷ 0.72",
                           f"{numerator:.4f} ÷ 0.72 = {after_extr:.4f}"),
                        kv("④ + Freight",
                           f"{after_extr:.4f} + {f:.4f} = {sc_calc:.4f}"),
                        html.Tr([html.Td(html.Hr(style={"margin": "4px 0"}),
                                         colSpan=2)]),
                        kv("Today's Should-Cost",
                           f"₹ {r['Today_SC']:.4f} / kg", bold=True),
                    ], style={"borderCollapse": "collapse"}),
                ], style={"flex": "2 1 360px",
                          "padding": "14px",
                          "background": "var(--surface-2)",
                          "borderRadius": "8px",
                          "border": "1px solid var(--border)"}),
            ], style={"display": "flex", "flexWrap": "wrap",
                      "marginBottom": "16px"}),

            html.Div([rfq_card, po_card],
                     className="kpi-grid",
                     style={"gridTemplateColumns": "repeat(2, 1fr)",
                            "marginBottom": "12px"}),

            dcc.Graph(figure=fig, config={"displayModeBar": False}),
        ]),
    ])


# ─────────────────────────────────────────────────────────────────────────────
# 💰 TOOL 2 — Savings Review callbacks
# ─────────────────────────────────────────────────────────────────────────────

def _build_kpi_tiles(kpis):
    if not kpis:
        return html.Div()
    return html.Div([
        html.Div([
            html.Div("Total Money Spent", className="kpi-label"),
            html.Div(_fmt_money_lakh(kpis.get("total_spend", 0)),
                     className="kpi-value",
                     style={"color": "var(--accent)"}),
            html.Div(f"across {kpis.get('n_combos', 0)} (vendor × material) combos", className="kpi-sub"),
        ], className="kpi"),
        html.Div([
            html.Div("Average Buy Price", className="kpi-label"),
            html.Div(_fmt_money(kpis.get("overall_avg_buy", 0)),
                     className="kpi-value",
                     style={"color": "var(--success)"}),
            html.Div("qty-weighted average", className="kpi-sub"),
        ], className="kpi"),
        html.Div([
            html.Div("Tonnage Bought", className="kpi-label"),
            html.Div(f"{kpis.get('tonnage_mt', 0):,.1f} MT",
                     className="kpi-value"),
            html.Div(f"across {kpis.get('n_pos', 0)} POs",
                     className="kpi-sub"),
        ], className="kpi"),
    ], className="kpi-grid")

@app.callback(
    Output("t2-kpis",       "children"),
    Output("t2-scorecard",  "children"),
    Output("t2-status",     "children"),
    Output("t2-data-store", "data"),
    Input ({"tab": "t2", "role": "run-btn"}, "n_clicks"),
    Input ("t2-search",  "value"),
    State ({"tab": "t2", "role": "scope-mode"},      "value"),
    State ({"tab": "t2", "role": "selection-value"}, "value"),
    State ({"tab": "t2", "role": "material"},        "value"),
    State ({"tab": "t2", "role": "start-date"},      "date"),
    State ({"tab": "t2", "role": "end-date"},        "date"),
    prevent_initial_call=True,
)
def _run_tool2(_n, search_q, scope_mode, scope_val, material, start, end):
    search_q = (search_q or "").strip().lower()
    try:
        result = build_savings_analysis(scope_mode, scope_val, material, start, end)
    except Exception as e:
        import traceback; traceback.print_exc()
        return (html.Div(),
                html.Div(f"❌ Error: {e}", className="empty-state"),
                f"❌ {e}", None)

    kpis      = result["kpis"]
    scorecard = result["scorecard"]
    if not scorecard:
        return (html.Div(),
                html.Div("No purchase orders found in this window for the "
                         "selected scope. Try widening the date range or scope.",
                         className="empty-state"),
                "⚠️ No purchases found.", None)

    # Build dash_table for scorecard
    df = pd.DataFrame(scorecard)
    # Apply search filter
    if search_q:
        mask = (
            df["Vendor_ID"].astype(str).str.lower().str.contains(search_q, na=False) |
            df["Material"].astype(str).str.lower().str.contains(search_q, na=False) |
            df.get("Plants", pd.Series([""] * len(df))).astype(str).str.lower().str.contains(search_q, na=False)
        )
        df = df[mask].reset_index(drop=True)
    df["Saved/Missed"] = df.apply(
        lambda r: ("Saved" if r["Verdict"] == "saved"
                   else "Missed" if r["Verdict"] == "missed"
                   else "No data"), axis=1)
    df["Saved (₹)"]  = df["Saved_Rs"]
    df["Δ ₹/kg"]     = df["Saved_Per_Kg"]
    df["Avg Buy"]    = df["Avg_Buying"]
    df["Avg SC"]     = df["Avg_SC_Window"]
    df["Spend"]      = df["Total_Spend"]
    df["Qty (MT)"]   = df["Qty_MT"]
    df["POs"]        = df["N_POs"]

    cols_show = [
        ("Vendor_ID",   "Vendor"),
        ("Material",    "Material"),
        ("Plants",      "Plants"),
        ("POs",         "POs"),
        ("Qty (MT)",    "Qty (MT)"),
        ("Spend",       "Spend"),
        ("Avg Buy",     "Avg Buy"),
        ("Avg SC",      "Avg SC"),
        ("Δ ₹/kg",      "Δ ₹/kg"),
        ("Saved (₹)",   "Saved (₹)"),
        ("Saved/Missed","Verdict"),
    ]
    cols = []
    for src, disp in cols_show:
        if pd.api.types.is_numeric_dtype(df[src]):
            cols.append({"name": disp, "id": src, "type": "numeric",
                         "format": Format(precision=2, scheme=Scheme.fixed,
                                          group=",")})
        else:
            cols.append({"name": disp, "id": src})

    style_cond = [
        {"if": {"row_index": "odd"}, "backgroundColor": "var(--surface-2)"},
        {"if": {"filter_query": "{Saved (₹)} > 0", "column_id": "Saved (₹)"},
         "backgroundColor": "var(--success-bg)", "color": "var(--success)",
         "fontWeight": "600"},
        {"if": {"filter_query": "{Saved (₹)} < 0", "column_id": "Saved (₹)"},
         "backgroundColor": "var(--danger-bg)",  "color": "var(--danger)",
         "fontWeight": "600"},
        {"if": {"filter_query": "{Δ ₹/kg} > 0", "column_id": "Δ ₹/kg"},
         "color": "var(--success)", "fontWeight": "600"},
        {"if": {"filter_query": "{Δ ₹/kg} < 0", "column_id": "Δ ₹/kg"},
         "color": "var(--danger)",  "fontWeight": "600"},
    ]

    table = dash_table.DataTable(
        id="t2-scorecard-table",
        data=df[[c[0] for c in cols_show]].to_dict("records"),
        columns=cols,
        page_size=15, sort_action="native", filter_action="native",
        cell_selectable=True,
        style_table={"overflowX": "auto"},
        style_cell={"fontFamily": "system-ui", "fontSize": "13px",
                    "padding": "10px 12px", "textAlign": "right",
                    "fontFeatureSettings": "'tnum'"},
        style_cell_conditional=[
            {"if": {"column_id": "Vendor_ID"},  "textAlign": "left"},
            {"if": {"column_id": "Material"},   "textAlign": "left"},
            {"if": {"column_id": "Plants"},     "textAlign": "left"},
            {"if": {"column_id": "Saved/Missed"}, "textAlign": "center"},
        ],
        style_data_conditional=style_cond,
        style_header={"backgroundColor": "var(--surface-2)",
                      "color": "var(--text-muted)", "fontWeight": "600",
                      "border": "none",
                      "borderBottom": "1px solid var(--border-strong)"},
    )

    n_saved  = sum(1 for r in scorecard if r["Verdict"] == "saved")
    n_missed = sum(1 for r in scorecard if r["Verdict"] == "missed")
    status = (f"✅ {kpis['n_combos']} (vendor × material) combos  ·  "
              f"{kpis['n_pos']} POs  ·  "
              f"{n_saved} saved · {n_missed} missed  ·  "
              f"window {start} → {end}")

    return (_build_kpi_tiles(kpis),
            html.Div([table,
                      html.Div("💡  Click any row to see the individual POs "
                               "behind these numbers.",
                               className="status-line",
                               style={"marginTop": "10px",
                                      "fontStyle": "italic"})]),
            status,
            {"scorecard": scorecard, "po_detail": result["po_detail"]})


# Tool 2: row click → populate modal with PO breakdown
_T2_MODAL_HIDDEN = {"display": "none"}
_T2_MODAL_VISIBLE = {
    "display": "flex", "position": "fixed", "top": 0, "left": 0,
    "width": "100vw", "height": "100vh",
    "background": "rgba(15,23,42,.55)", "zIndex": 9999,
    "alignItems": "center", "justifyContent": "center", "padding": "20px",
}


@app.callback(
    Output("t2-modal",       "style"),
    Output("t2-modal-title", "children"),
    Output("t2-modal-body",  "children"),
    Output("t2-scorecard-table", "active_cell"),
    Input ("t2-scorecard-table", "active_cell"),
    Input ("t2-modal-close",     "n_clicks"),
    State ("t2-data-store",      "data"),
    State ("t2-scorecard-table", "data"),
    prevent_initial_call=True,
)
def _t2_modal(active_cell, _close_clicks, store, table_data):
    trigger = ctx.triggered_id

    if trigger == "t2-modal-close":
        return _T2_MODAL_HIDDEN, "", "", None

    if not active_cell or not store or not table_data:
        raise PreventUpdate

    row = table_data[active_cell["row"]]
    vendor   = row["Vendor_ID"]
    material = row["Material"]

    po_detail = pd.DataFrame(store.get("po_detail", []))
    if po_detail.empty:
        raise PreventUpdate
    pos = po_detail[(po_detail["Vendor_ID"] == vendor) &
                    (po_detail["Material"]  == material)].copy()
    if pos.empty:
        raise PreventUpdate
    pos = pos.sort_values("Date")

    sc_row = next((r for r in store["scorecard"]
                   if r["Vendor_ID"] == vendor and r["Material"] == material), None)

    summary_kpis = html.Div([
        html.Div([
            html.Div("Avg Buying (qty-wt)", className="kpi-label"),
            html.Div(_fmt_money(sc_row["Avg_Buying"]) if sc_row else "—",
                     className="kpi-value", style={"fontSize": "20px"}),
        ], className="kpi"),
        html.Div([
            html.Div("Avg Should-Cost", className="kpi-label"),
            html.Div(_fmt_money(sc_row["Avg_SC_Window"]) if sc_row else "—",
                     className="kpi-value", style={"fontSize": "20px"}),
        ], className="kpi"),
        html.Div([
            html.Div("Saved", className="kpi-label"),
            html.Div(_fmt_money_lakh(sc_row["Saved_Rs"]) if sc_row else "—",
                     className="kpi-value",
                     style={"fontSize": "20px",
                            "color": ("var(--success)"
                                      if sc_row and sc_row["Saved_Rs"]
                                      and sc_row["Saved_Rs"] > 0
                                      else "var(--danger)")}),
        ], className="kpi"),
        html.Div([
            html.Div("Tonnage", className="kpi-label"),
            html.Div(f"{sc_row['Qty_MT']:,.2f} MT" if sc_row else "—",
                     className="kpi-value", style={"fontSize": "20px"}),
        ], className="kpi"),
    ], className="kpi-grid",
       style={"gridTemplateColumns": "repeat(4, 1fr)", "marginBottom": "18px"})

    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=pd.to_datetime(pos["Date"]), y=pos["SC_On_Day"],
        mode="lines+markers", name="Should-Cost (on day)",
        line=dict(color="#2563eb", width=1.5, dash="dot"),
        marker=dict(size=5),
        hovertemplate="<b>%{x|%d %b %Y}</b><br>SC: ₹%{y:.2f}/kg<extra></extra>",
    ))
    fig.add_trace(go.Scatter(
        x=pd.to_datetime(pos["Date"]), y=pos["Buying_Price"],
        mode="markers", name="Buying Price (PO)",
        marker=dict(size=10, color=[
            "#059669" if (sp is not None and sp >= 0) else "#dc2626"
            for sp in pos["Saved_Per_Kg"]
        ], symbol="circle", line=dict(color="#fff", width=1.2)),
        hovertemplate="<b>%{x|%d %b %Y}</b><br>Buy: ₹%{y:.2f}/kg<extra></extra>",
    ))
    fig.update_layout(
        height=280, margin=dict(l=50, r=20, t=30, b=40),
        plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
        hovermode="x unified", legend=dict(orientation="h", y=-0.2),
        font=dict(family="system-ui", size=11),
        title=dict(text="Buying price vs Should-Cost  ·  green = saved, red = overpaid",
                   x=0, xanchor="left", font=dict(size=12)),
    )
    fig.update_xaxes(showgrid=True, gridcolor="rgba(128,128,128,0.15)",
                     tickformat="%d %b")
    fig.update_yaxes(showgrid=True, gridcolor="rgba(128,128,128,0.15)",
                     tickprefix="₹", title_text="₹ / kg",
                     title_font=dict(size=10))

    detail_cols = [
        {"name": "Date",      "id": "Date"},
        {"name": "Plant",     "id": "Plant"},
        {"name": "Qty (MT)",  "id": "Qty_MT",        "type": "numeric",
         "format": Format(precision=2, scheme=Scheme.fixed)},
        {"name": "Buy ₹/kg",  "id": "Buying_Price",  "type": "numeric",
         "format": Format(precision=2, scheme=Scheme.fixed)},
        {"name": "SC ₹/kg",   "id": "SC_On_Day",     "type": "numeric",
         "format": Format(precision=2, scheme=Scheme.fixed)},
        {"name": "Δ ₹/kg",    "id": "Saved_Per_Kg",  "type": "numeric",
         "format": Format(precision=2, scheme=Scheme.fixed)},
        {"name": "Spend ₹",   "id": "Spend_Rs",      "type": "numeric",
         "format": Format(precision=0, scheme=Scheme.fixed, group=",")},
        {"name": "Saved ₹",   "id": "Saved_Rs",      "type": "numeric",
         "format": Format(precision=0, scheme=Scheme.fixed, group=",")},
    ]
    detail_table = dash_table.DataTable(
        data=pos.to_dict("records"),
        columns=detail_cols,
        page_size=10, sort_action="native",
        style_cell={"fontFamily": "system-ui", "fontSize": "12px",
                    "padding": "8px 10px", "textAlign": "right"},
        style_cell_conditional=[
            {"if": {"column_id": "Date"},  "textAlign": "left"},
            {"if": {"column_id": "Plant"}, "textAlign": "left"},
        ],
        style_data_conditional=[
            {"if": {"row_index": "odd"}, "backgroundColor": "var(--surface-2)"},
            {"if": {"filter_query": "{Saved_Per_Kg} > 0", "column_id": "Saved_Per_Kg"},
             "color": "var(--success)", "fontWeight": "600"},
            {"if": {"filter_query": "{Saved_Per_Kg} < 0", "column_id": "Saved_Per_Kg"},
             "color": "var(--danger)",  "fontWeight": "600"},
            {"if": {"filter_query": "{Saved_Rs} > 0", "column_id": "Saved_Rs"},
             "color": "var(--success)", "fontWeight": "600"},
            {"if": {"filter_query": "{Saved_Rs} < 0", "column_id": "Saved_Rs"},
             "color": "var(--danger)",  "fontWeight": "600"},
        ],
        style_header={"backgroundColor": "var(--surface-2)",
                      "color": "var(--text-muted)", "fontWeight": "600",
                      "border": "none",
                      "borderBottom": "1px solid var(--border-strong)"},
    )

    body = html.Div([
        summary_kpis,
        dcc.Graph(figure=fig, config={"displayModeBar": False}),
        html.H4("📋  PO-by-PO breakdown",
                style={"fontSize": "13px", "margin": "20px 0 10px",
                       "color": "var(--text-muted)",
                       "textTransform": "uppercase",
                       "letterSpacing": ".05em"}),
        detail_table,
    ])

    title = html.Span([
        html.Span(f"Vendor {vendor}",
                  style={"color": "var(--accent)", "fontWeight": 700}),
        html.Span("  ›  ", style={"color": "var(--text-faint)"}),
        html.Span(f"Material {material}", style={"color": "var(--text)"}),
        html.Span(f"  ·  {len(pos)} POs",
                  style={"color": "var(--text-muted)", "fontSize": "13px",
                         "fontWeight": 400, "marginLeft": "8px"}),
    ])

    return _T2_MODAL_VISIBLE, title, body, no_update


# Tool 2: CSV download
@app.callback(
    Output("t2-download", "data"),
    Input ("t2-download-btn", "n_clicks"),
    State ("t2-data-store", "data"),
    prevent_initial_call=True,
)
def _t2_download(_n, store):
    if not store or not store.get("scorecard"):
        raise PreventUpdate
    df = pd.DataFrame(store["scorecard"])
    fname = f"savings_review_{pd.Timestamp.now():%Y%m%d_%H%M%S}.csv"
    return dcc.send_data_frame(df.to_csv, fname, index=False)


# ─────────────────────────────────────────────────────────────────────────────
# Launch
# ─────────────────────────────────────────────────────────────────────────────


import webbrowser, threading


def _free_port(start=8050, end=8100):
    for _p in range(start, end):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", _p)); return _p
            except OSError:
                continue
    return start


def _open_browser_after_delay(url, delay=1.5):
    threading.Timer(delay, lambda: webbrowser.open(url)).start()



# ═════════════════════════════════════════════════════════════════════════════
# POST PURCHASE REVIEW  (Tab PPR)
# Drill-down: State → Plant → Vendor → Material → PO rows
# ═════════════════════════════════════════════════════════════════════════════

VERDICT_TOL = 0.5   # ₹/kg  ±0.5 = At SC (🟡), else Above (🔴) / Below (🟢)

PPR_CSS = """
/* ── PPR drill-down table ── */
.ppr-table-wrap { overflow-x: auto; font-size: 13px; }
.ppr-table {
  width: 100%; border-collapse: collapse;
  background: var(--surface); border-radius: 10px; overflow: hidden;
}
.ppr-table thead th {
  position: relative;
  padding: 10px 12px; background: var(--surface-2);
  color: var(--text-muted); font-size: 11px; font-weight: 700;
  text-transform: uppercase; letter-spacing: .04em;
  border-bottom: 2px solid var(--border); white-space: nowrap;
  cursor: pointer; user-select: none;
}
.ppr-table thead th:hover { background: var(--border); }
.ppr-table thead th .ppr-filter-icon {
  margin-left: 4px; opacity: .5; font-size: 10px;
}
.ppr-table thead th.ppr-active-filter .ppr-filter-icon { opacity: 1; color: var(--accent); }
.ppr-table tbody td {
  padding: 9px 12px; border-bottom: 1px solid var(--border);
  color: var(--text); vertical-align: middle; white-space: nowrap;
}
.ppr-table tbody tr:last-child td { border-bottom: none; }
.ppr-table tbody tr:hover td { background: var(--surface-2); }

/* indent levels */
.ppr-l1 td:first-child { padding-left: 10px; font-weight: 700; }
.ppr-l2 td:first-child { padding-left: 26px; font-weight: 600; }
.ppr-l3 td:first-child { padding-left: 44px; }
.ppr-l4 td:first-child { padding-left: 62px; }
.ppr-l5 td:first-child { padding-left: 80px; font-weight: 400; color: var(--text-muted); }

/* summary rows have subtle bg */
.ppr-l1 td { background: var(--surface-2); }
.ppr-l2 td { background: color-mix(in srgb, var(--surface-2) 60%, var(--surface)); }

/* verdicts */
.ppr-saved  { color: var(--success, #16a34a); font-weight: 700; }
.ppr-missed { color: var(--danger,  #dc2626); font-weight: 700; }
.ppr-atsc   { color: #d97706; font-weight: 700; }
.ppr-nd     { color: var(--text-muted); }

/* expand toggle */
.ppr-toggle { cursor: pointer; margin-right: 6px; font-size: 10px;
              display: inline-block; width: 14px; text-align: center; }

/* filter dropdown popup */
.ppr-filter-popup {
  position: absolute; top: 100%; left: 0; z-index: 999;
  background: var(--surface); border: 1px solid var(--border-strong);
  border-radius: 6px; padding: 6px 0; min-width: 180px;
  max-height: 280px; overflow-y: auto; box-shadow: 0 4px 16px rgba(0,0,0,.15);
}
.ppr-filter-popup label {
  display: flex; align-items: center; gap: 8px;
  padding: 5px 12px; cursor: pointer; font-size: 12px;
  color: var(--text); white-space: nowrap;
}
.ppr-filter-popup label:hover { background: var(--surface-2); }
.ppr-filter-popup input[type=checkbox] { accent-color: var(--accent); }
.ppr-filter-search {
  width: calc(100% - 16px); margin: 6px 8px; padding: 4px 8px;
  border: 1px solid var(--border); border-radius: 4px;
  background: var(--surface); color: var(--text); font-size: 12px;
}
.ppr-filter-actions {
  display: flex; gap: 6px; padding: 6px 12px;
  border-top: 1px solid var(--border); margin-top: 4px;
}
.ppr-filter-actions button {
  flex: 1; padding: 3px 0; font-size: 11px; cursor: pointer;
  border: 1px solid var(--border); border-radius: 4px;
  background: var(--surface-2); color: var(--text);
}
.ppr-filter-actions button:hover { background: var(--border); }
"""

# ── PPR columns definition ────────────────────────────────────────────────────
PPR_COLS = [
    ("Label",        "Name",             "text"),
    ("N_POs",        "# POs",            "num"),
    ("N_Vendors",    "# Vendors",        "num"),
    ("N_Plants",     "# Plants",         "num"),
    ("Qty_MT",       "Qty (MT)",         "num"),
    ("Spend_Rs",     "Spend (₹)",        "num"),
    ("Avg_Buy",      "Avg Buy (₹/kg)",   "num"),
    ("Avg_SC",       "Avg SC (₹/kg)",    "num"),
    ("Delta_KG",     "Δ ₹/kg",           "num"),
    ("Saved_Rs",     "Saved (₹)",        "num"),
    ("Verdict",      "Verdict",          "text"),
]
# columns that don't apply at certain levels → shown as "—"
_HIDE = {
    "ppr-l1": {"N_Plants"},
    "ppr-l2": {"N_Plants"},
    "ppr-l3": set(),
    "ppr-l4": {"N_Vendors", "N_Plants"},
    "ppr-l5": {"N_POs", "N_Vendors", "N_Plants"},
}

def _fmt_num(v, decimals=2, prefix=""):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "—"
    if abs(v) >= 1e7:
        return f"{prefix}{v/1e7:.2f} Cr"
    if abs(v) >= 1e5:
        return f"{prefix}{v/1e5:.1f} L"
    return f"{prefix}{v:,.{decimals}f}"

def _verdict(delta_kg):
    if delta_kg is None or (isinstance(delta_kg, float) and pd.isna(delta_kg)):
        return ("—", "ppr-nd")
    if delta_kg < -VERDICT_TOL:
        return ("🔴 Above SC", "ppr-missed")
    if delta_kg > VERDICT_TOL:
        return ("🟢 Below SC", "ppr-saved")
    return ("🟡 At SC", "ppr-atsc")

def _wtd_avg(vals, wts):
    """Quantity-weighted average; returns None if no valid pairs."""
    pairs = [(v, w) for v, w in zip(vals, wts)
             if v is not None and w is not None
             and not (isinstance(v, float) and pd.isna(v))
             and w > 0]
    if not pairs:
        return None
    sv, sw = zip(*pairs)
    return sum(a * b for a, b in zip(sv, sw)) / sum(sw)

# ── Build PPR hierarchy from po_detail list ──────────────────────────────────

def build_ppr_tree(po_detail, scorecard, start_date, end_date):
    """
    Returns a list of row-dicts with keys:
      level (1-5), row_class, Label, N_POs, N_Vendors, N_Plants,
      Qty_MT, Spend_Rs, Avg_Buy, Avg_SC, Delta_KG, Saved_Rs, Verdict,
      _id (unique path key for expand/collapse)
    """
    if not po_detail:
        return []

    df = pd.DataFrame(po_detail)
    df["Qty_KG"] = df["Qty_KG"].astype(float)
    df["Spend_Rs"] = df["Spend_Rs"].astype(float)
    df["Buying_Price"] = df["Buying_Price"].astype(float)

    # ── PPR-specific SC logic ────────────────────────────────────────────
    # Avg SC at every aggregation level is the QUANTITY-WEIGHTED AVERAGE of
    # SC_On_Day across the actual PO days only — the same weighting basis
    # as Avg Buy. This gives an apples-to-apples Δ ₹/kg, instead of comparing
    # qty-weighted Avg Buy against a flat mean of SC over the full window
    # (which was including non-purchase days and skewing the comparison).
    df["Avg_SC"] = df["SC_On_Day"]   # per-PO SC, used as the leaf value

    # Attach state from plant_master
    pm = plant_master[["Plant_ID", "Plant_State"]].copy()
    pm["Plant_ID"] = pm["Plant_ID"].astype(str)
    df["Plant"] = df["Plant"].astype(str)
    df = df.merge(pm, left_on="Plant", right_on="Plant_ID", how="left")
    df["Plant_State"] = df["Plant_State"].fillna("Unknown")

    # Vendor display name
    vm_disp = vendor_master[["Vendor_ID", "Vendor_Cluster"]].drop_duplicates()
    vm_disp["Vendor_ID"] = vm_disp["Vendor_ID"].astype(str)
    df = df.merge(vm_disp, on="Vendor_ID", how="left")
    df["Vendor_Label"] = df.apply(
        lambda r: f"{r['Vendor_ID']} – {r['Vendor_Cluster']}"
        if pd.notna(r.get("Vendor_Cluster")) else r["Vendor_ID"], axis=1)

    rows = []

    def _agg_block(sub, level_class, label, uid, hide_set):
        qty_kg   = sub["Qty_KG"].sum()
        qty_mt   = qty_kg / 1000
        spend    = sub["Spend_Rs"].sum()
        avg_buy  = spend / qty_kg if qty_kg > 0 else None
        avg_sc   = _wtd_avg(sub["Avg_SC"].tolist(), sub["Qty_KG"].tolist())
        delta    = (avg_sc - avg_buy) if (avg_sc is not None and avg_buy is not None) else None
        saved    = delta * qty_kg if delta is not None else None
        vtext, vcls = _verdict(delta)
        n_pos    = len(sub)
        n_vend   = sub["Vendor_ID"].nunique() if "Vendor_ID" in sub.columns else None
        n_plants = sub["Plant"].nunique() if "Plant" in sub.columns else None
        return {
            "level":     int(level_class[-1]),
            "row_class": level_class,
            "Label":     label,
            "_id":       uid,
            "N_POs":     n_pos    if "N_POs"    not in hide_set else None,
            "N_Vendors": n_vend   if "N_Vendors" not in hide_set else None,
            "N_Plants":  n_plants if "N_Plants"  not in hide_set else None,
            "Qty_MT":    round(qty_mt, 3),
            "Spend_Rs":  round(spend, 2),
            "Avg_Buy":   round(avg_buy, 2) if avg_buy is not None else None,
            "Avg_SC":    round(avg_sc, 2)  if avg_sc  is not None else None,
            "Delta_KG":  round(delta, 2)   if delta   is not None else None,
            "Saved_Rs":  round(saved, 2)   if saved   is not None else None,
            "Verdict":   vtext,
            "_vcls":     vcls,
        }

# columns that don't apply at certain levels → shown as "—"
_HIDE = {
    "ppr-l1": set(),
    "ppr-l2": {"N_Plants"},
    "ppr-l3": {"N_Plants"},
    "ppr-l4": {"N_Plants"},
    "ppr-l5": {"N_Vendors", "N_Plants"},
    "ppr-l6": {"N_Vendors", "N_Plants"},
    "ppr-l7": {"N_POs", "N_Vendors", "N_Plants"},
}

def build_ppr_tree(po_detail, scorecard, start_date, end_date):
    if not po_detail:
        return []

    df = pd.DataFrame(po_detail)
    df["Qty_KG"]       = df["Qty_KG"].astype(float)
    df["Spend_Rs"]     = df["Spend_Rs"].astype(float)
    df["Buying_Price"] = df["Buying_Price"].astype(float)
    df["Avg_SC"]       = df["SC_On_Day"]
    df["Plant"]        = df["Plant"].astype(str)
    df["Material"]     = df["Material"].astype(str)

    # join on Plant + Material so each PO gets exactly ONE cluster
    bs_map = base_sheet[["Plant", "Material", "Maida Cluster"]].drop_duplicates().copy()
    bs_map["Plant"]    = bs_map["Plant"].astype(str).str.strip()
    bs_map["Material"] = bs_map["Material"].astype(str).str.strip()
    bs_map = bs_map.rename(columns={"Maida Cluster": "Plant_Cluster"})
    df = df.merge(bs_map, on=["Plant", "Material"], how="left")
    df["Plant_Cluster"] = df["Plant_Cluster"].fillna("Unknown")

    pm = plant_master[["Plant_ID", "Plant_State"]].drop_duplicates().copy()
    pm["Plant_ID"] = pm["Plant_ID"].astype(str)
    df = df.merge(pm, left_on="Plant", right_on="Plant_ID", how="left")
    df["Plant_State"] = df["Plant_State"].fillna("Unknown")

    _vname_col = next((c for c in vendor_master.columns if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
    _vm_cols = ["Vendor_ID","Vendor_Cluster"] + ([_vname_col] if _vname_col else [])
    vm_disp = vendor_master[_vm_cols].drop_duplicates()
    vm_disp["Vendor_ID"] = vm_disp["Vendor_ID"].astype(str)
    df = df.merge(vm_disp, on="Vendor_ID", how="left")
    def _vlabel(r):
        parts = [r["Vendor_ID"]]
        if _vname_col and pd.notna(r.get(_vname_col)) and str(r[_vname_col]).strip():
            parts.append(str(r[_vname_col]).strip())
        if pd.notna(r.get("Vendor_Cluster")):
            parts.append(str(r["Vendor_Cluster"]))
        return " – ".join(parts)
    df["Vendor_Label"] = df.apply(_vlabel, axis=1)

    pm_r = plant_master[["Plant_ID","Plant_Region"]].drop_duplicates().copy()
    pm_r["Plant_ID"] = pm_r["Plant_ID"].astype(str)
    df = df.merge(pm_r, left_on="Plant", right_on="Plant_ID", how="left")
    df["Plant_Region"] = df["Plant_Region"].fillna("Other")

    rows = []
    def _agg(sub, lc, label, uid, hide_set):
        qty_kg = sub["Qty_KG"].sum(); qty_mt = qty_kg/1000
        spend  = sub["Spend_Rs"].sum()
        avg_buy = spend/qty_kg if qty_kg > 0 else None
        avg_sc  = _wtd_avg(sub["Avg_SC"].tolist(), sub["Qty_KG"].tolist())
        delta   = (avg_sc - avg_buy) if (avg_sc and avg_buy) else None
        saved   = delta * qty_kg if delta else None
        vtext, vcls = _verdict(delta)
        return {"level":int(lc[-1]),"row_class":lc,"Label":label,"_id":uid,
                "N_POs":    len(sub)                    if "N_POs"     not in hide_set else None,
                "N_Vendors":sub["Vendor_ID"].nunique()  if "N_Vendors" not in hide_set else None,
                "N_Plants": sub["Plant"].nunique()       if "N_Plants"  not in hide_set else None,
                "Qty_MT":round(qty_mt,3),"Spend_Rs":round(spend,2),
                "Avg_Buy":round(avg_buy,2) if avg_buy else None,
                "Avg_SC":round(avg_sc,2)   if avg_sc  else None,
                "Delta_KG":round(delta,2)  if delta   else None,
                "Saved_Rs":round(saved,2)  if saved   else None,
                "Verdict":vtext,"_vcls":vcls}

    # Level 1 — Global
    global_uid = "global"
    rows.append(_agg(df, "ppr-l1", "🌐 Global", global_uid, _HIDE["ppr-l1"]))

    for state, state_grp in df.groupby("Plant_State", sort=True):
        state_uid = f"{global_uid}::s::{state}"
        rows.append(_agg(state_grp, "ppr-l2", f"📍 {state}", state_uid, _HIDE["ppr-l2"]))
        for cluster, cluster_grp in state_grp.groupby("Plant_Cluster", sort=True):
            cluster_uid = f"{state_uid}::c::{cluster}"
            rows.append(_agg(cluster_grp, "ppr-l3", f"🗂 {cluster}", cluster_uid, _HIDE["ppr-l3"]))
            for plant, plant_grp in cluster_grp.groupby("Plant", sort=True):
                plant_uid = f"{cluster_uid}::p::{plant}"
                rows.append(_agg(plant_grp, "ppr-l4", f"🏭 {plant}", plant_uid, _HIDE["ppr-l4"]))
                for vendor, vendor_grp in plant_grp.groupby("Vendor_ID", sort=True):
                    vlabel     = vendor_grp["Vendor_Label"].iloc[0]
                    vendor_uid = f"{plant_uid}::v::{vendor}"
                    rows.append(_agg(vendor_grp, "ppr-l5", f"🏢 {vlabel}", vendor_uid, _HIDE["ppr-l5"]))
                    for mat, mat_grp in vendor_grp.groupby("Material", sort=True):
                        mat_uid = f"{vendor_uid}::m::{mat}"
                        rows.append(_agg(mat_grp, "ppr-l6", f"📦 {mat}", mat_uid, _HIDE["ppr-l6"]))
                        for _, po_row in mat_grp.iterrows():
                            sc_v  = po_row["Avg_SC"]
                            buy_v = po_row["Buying_Price"]
                            sc_ok = sc_v is not None and not (isinstance(sc_v, float) and pd.isna(sc_v))
                            delta = (sc_v - buy_v) if sc_ok else None
                            saved = delta * po_row["Qty_KG"] if delta is not None else None
                            vtext, vcls = _verdict(delta)
                            rows.append({
                                "level": 7, "row_class": "ppr-l7",
                                "Label": f"📄 {po_row['PO_Document']}  ({po_row['Date']})",
                                "_id":   f"{mat_uid}::po::{po_row['PO_Document']}::{po_row['Date']}",
                                "N_POs": None, "N_Vendors": None, "N_Plants": None,
                                "Qty_MT":   round(po_row["Qty_KG"] / 1000, 3),
                                "Spend_Rs": round(po_row["Spend_Rs"], 2),
                                "Avg_Buy":  round(buy_v, 2),
                                "Avg_SC":   round(sc_v, 2) if sc_ok else None,
                                "Delta_KG": round(delta, 2) if delta is not None else None,
                                "Saved_Rs": round(saved, 2) if saved is not None else None,
                                "Verdict": vtext, "_vcls": vcls,
                            })
    return rows

def build_ppr_region_tree(po_detail, scorecard, start_date, end_date):
    """Global → Region → State → Plant → Vendor → Material → PO"""
    if not po_detail: return []
    df = pd.DataFrame(po_detail)
    df["Qty_KG"]       = df["Qty_KG"].astype(float)
    df["Spend_Rs"]     = df["Spend_Rs"].astype(float)
    df["Buying_Price"] = df["Buying_Price"].astype(float)
    df["Avg_SC"]       = df["SC_On_Day"]
    df["Plant"]        = df["Plant"].astype(str).str.strip()
    df["Material"]     = df["Material"].astype(str).str.strip()
    pm = plant_master[["Plant_ID","Plant_State","Plant_Region"]].drop_duplicates().copy()
    pm["Plant_ID"] = pm["Plant_ID"].astype(str)
    df = df.merge(pm, left_on="Plant", right_on="Plant_ID", how="left")
    df["Plant_State"]  = df["Plant_State"].fillna("Unknown")
    df["Plant_Region"] = df["Plant_Region"].fillna("Other")
    _vname_col = next((c for c in vendor_master.columns if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
    _vm_cols = ["Vendor_ID","Vendor_Cluster"] + ([_vname_col] if _vname_col else [])
    vm_disp = vendor_master[_vm_cols].drop_duplicates()
    vm_disp["Vendor_ID"] = vm_disp["Vendor_ID"].astype(str)
    df = df.merge(vm_disp, on="Vendor_ID", how="left")
    def _vlabel(r):
        parts = [r["Vendor_ID"]]
        if _vname_col and pd.notna(r.get(_vname_col)) and str(r[_vname_col]).strip():
            parts.append(str(r[_vname_col]).strip())
        if pd.notna(r.get("Vendor_Cluster")):
            parts.append(str(r["Vendor_Cluster"]))
        return " – ".join(parts)
    df["Vendor_Label"] = df.apply(_vlabel, axis=1)

    rows = []
    def _agg(sub, lc, label, uid, hide_set):
        qty_kg = sub["Qty_KG"].sum(); qty_mt = qty_kg/1000
        spend  = sub["Spend_Rs"].sum()
        avg_buy = spend/qty_kg if qty_kg > 0 else None
        avg_sc  = _wtd_avg(sub["Avg_SC"].tolist(), sub["Qty_KG"].tolist())
        delta   = (avg_sc - avg_buy) if (avg_sc and avg_buy) else None
        saved   = delta * qty_kg if delta else None
        vtext, vcls = _verdict(delta)
        return {"level":int(lc[-1]),"row_class":lc,"Label":label,"_id":uid,
                "N_POs":    len(sub)                    if "N_POs"     not in hide_set else None,
                "N_Vendors":sub["Vendor_ID"].nunique()  if "N_Vendors" not in hide_set else None,
                "N_Plants": sub["Plant"].nunique()       if "N_Plants"  not in hide_set else None,
                "Qty_MT":round(qty_mt,3),"Spend_Rs":round(spend,2),
                "Avg_Buy":round(avg_buy,2) if avg_buy else None,
                "Avg_SC":round(avg_sc,2)   if avg_sc  else None,
                "Delta_KG":round(delta,2)  if delta   else None,
                "Saved_Rs":round(saved,2)  if saved   else None,
                "Verdict":vtext,"_vcls":vcls}

    # Level 1: Corporate
    global_uid = "region-global"
    rows.append(_agg(df, "ppr-l1", "🌐 Global", global_uid, _HIDE["ppr-l1"]))

    for region, rg in df.groupby("Plant_Region", sort=True):
        r_uid = f"{global_uid}::r::{region}"
        rows.append(_agg(rg,"ppr-l2",f"🧭 {region}",r_uid,_HIDE["ppr-l2"]))
        for state, sg in rg.groupby("Plant_State", sort=True):
            s_uid = f"{r_uid}::s::{state}"
            rows.append(_agg(sg,"ppr-l3",f"📍 {state}",s_uid,{}))
            for plant, pg in sg.groupby("Plant", sort=True):
                p_uid = f"{s_uid}::p::{plant}"
                rows.append(_agg(pg,"ppr-l4",f"🏭 {plant}",p_uid,{}))
                for vendor, vg in pg.groupby("Vendor_ID", sort=True):
                    vlabel = vg["Vendor_Label"].iloc[0]
                    v_uid  = f"{p_uid}::v::{vendor}"
                    rows.append(_agg(vg,"ppr-l5",f"🏢 {vlabel}",v_uid,_HIDE["ppr-l5"]))
                    for mat, mg in vg.groupby("Material", sort=True):
                        m_uid = f"{v_uid}::m::{mat}"
                        rows.append(_agg(mg,"ppr-l6",f"📦 {mat}",m_uid,_HIDE["ppr-l6"]))
                        for _, po_row in mg.iterrows():
                            sc_v  = po_row["Avg_SC"]
                            buy_v = po_row["Buying_Price"]
                            sc_ok = sc_v is not None and not (isinstance(sc_v, float) and pd.isna(sc_v))
                            delta = (sc_v - buy_v) if sc_ok else None
                            saved = delta * po_row["Qty_KG"] if delta is not None else None
                            vtext, vcls = _verdict(delta)
                            rows.append({
                                "level": 7, "row_class": "ppr-l7",
                                "Label": f"📄 {po_row['PO_Document']}  ({po_row['Date']})",
                                "_id":   f"{m_uid}::po::{po_row['PO_Document']}::{po_row['Date']}",
                                "N_POs": None, "N_Vendors": None, "N_Plants": None,
                                "Qty_MT":   round(po_row["Qty_KG"] / 1000, 3),
                                "Spend_Rs": round(po_row["Spend_Rs"], 2),
                                "Avg_Buy":  round(buy_v, 2),
                                "Avg_SC":   round(sc_v, 2) if sc_ok else None,
                                "Delta_KG": round(delta, 2) if delta is not None else None,
                                "Saved_Rs": round(saved, 2) if saved is not None else None,
                                "Verdict": vtext, "_vcls": vcls,
                            })
    return rows

def build_ppr_vendor_tree(po_detail, scorecard, start_date, end_date):
    """Vendor-centric tree: Global → Vendor → Plant → Material → PO"""
    if not po_detail: return []
    df = pd.DataFrame(po_detail)
    df["Qty_KG"]   = df["Qty_KG"].astype(float)
    df["Spend_Rs"] = df["Spend_Rs"].astype(float)
    df["Avg_SC"]   = df["SC_On_Day"]
    df["Plant"]    = df["Plant"].astype(str)
    df["Material"] = df["Material"].astype(str)
    _vname_col = next((c for c in vendor_master.columns if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
    _vm_cols = ["Vendor_ID","Vendor_Cluster"] + ([_vname_col] if _vname_col else [])
    vm_disp = vendor_master[_vm_cols].drop_duplicates()
    vm_disp["Vendor_ID"] = vm_disp["Vendor_ID"].astype(str)
    df = df.merge(vm_disp, on="Vendor_ID", how="left")
    def _vlabel(r):
        parts = [r["Vendor_ID"]]
        if _vname_col and pd.notna(r.get(_vname_col)) and str(r[_vname_col]).strip():
            parts.append(str(r[_vname_col]).strip())
        if pd.notna(r.get("Vendor_Cluster")):
            parts.append(str(r["Vendor_Cluster"]))
        return " – ".join(parts)
    df["Vendor_Label"] = df.apply(_vlabel, axis=1)

    rows = []
    def _agg(sub, level_class, label, uid, hide_set):
        qty_kg = sub["Qty_KG"].sum()
        spend  = sub["Spend_Rs"].sum()
        avg_buy = spend / qty_kg if qty_kg > 0 else None
        avg_sc  = _wtd_avg(sub["Avg_SC"].tolist(), sub["Qty_KG"].tolist())
        delta   = (avg_sc - avg_buy) if (avg_sc is not None and avg_buy is not None) else None
        saved   = delta * qty_kg if delta is not None else None
        vtext, vcls = _verdict(delta)
        return {
            "level": int(level_class[-1]), "row_class": level_class,
            "Label": label, "_id": uid,
            "N_POs":     len(sub)                  if "N_POs"     not in hide_set else None,
            "N_Vendors": sub["Vendor_ID"].nunique() if "N_Vendors" not in hide_set else None,
            "N_Plants":  sub["Plant"].nunique()     if "N_Plants"  not in hide_set else None,
            "Qty_MT":    round(qty_kg/1000, 3),
            "Spend_Rs":  round(spend, 2),
            "Avg_Buy":   round(avg_buy, 2) if avg_buy is not None else None,
            "Avg_SC":    round(avg_sc, 2)  if avg_sc  is not None else None,
            "Delta_KG":  round(delta, 2)   if delta   is not None else None,
            "Saved_Rs":  round(saved, 2)   if saved   is not None else None,
            "Verdict": vtext, "_vcls": vcls,
        }

    global_uid = "vv-global"
    rows.append(_agg(df, "ppr-l1", "🌐 Global", global_uid, set()))

    for vendor, v_grp in df.groupby("Vendor_ID", sort=True):
        vlabel     = v_grp["Vendor_Label"].iloc[0]
        vendor_uid = f"{global_uid}::v::{vendor}"
        rows.append(_agg(v_grp, "ppr-l2", f"🏢 {vlabel}", vendor_uid, {"N_Vendors"}))
        for plant, p_grp in v_grp.groupby("Plant", sort=True):
            plant_uid = f"{vendor_uid}::p::{plant}"
            rows.append(_agg(p_grp, "ppr-l3", f"🏭 {plant}", plant_uid, {"N_Vendors","N_Plants"}))
            for mat, m_grp in p_grp.groupby("Material", sort=True):
                mat_uid = f"{plant_uid}::m::{mat}"
                rows.append(_agg(m_grp, "ppr-l4", f"📦 {mat}", mat_uid, {"N_Vendors","N_Plants"}))
                for _, po_row in m_grp.iterrows():
                    sc_v  = po_row["Avg_SC"]
                    buy_v = po_row["Buying_Price"]
                    sc_ok = sc_v is not None and not (isinstance(sc_v, float) and pd.isna(sc_v))
                    delta = (sc_v - buy_v) if sc_ok else None
                    saved = delta * po_row["Qty_KG"] if delta is not None else None
                    vtext, vcls = _verdict(delta)
                    rows.append({
                        "level": 5, "row_class": "ppr-l5",
                        "Label": f"📄 {po_row['PO_Document']}  ({po_row['Date']})",
                        "_id":   f"{mat_uid}::po::{po_row['PO_Document']}::{po_row['Date']}",
                        "N_POs": None, "N_Vendors": None, "N_Plants": None,
                        "Qty_MT":   round(po_row["Qty_KG"]/1000, 3),
                        "Spend_Rs": round(po_row["Spend_Rs"], 2),
                        "Avg_Buy":  round(buy_v, 2),
                        "Avg_SC":   round(sc_v, 2) if sc_ok else None,
                        "Delta_KG": round(delta, 2) if delta is not None else None,
                        "Saved_Rs": round(saved, 2) if saved is not None else None,
                        "Verdict": vtext, "_vcls": vcls,
                    })
    return rows



def tab_ppr_layout():  # noqa: F811 — redefine with full signals
    all_states    = sorted(plant_master["Plant_State"].dropna().unique())
    all_materials = sorted(base_sheet["Material"].astype(str).unique())
    return html.Div([
        html.Div([
            html.H3("📋 Post Purchase Review",
                    style={"margin": 0, "fontSize": "16px"}),
            html.P("Drill-down: State → Plant → Vendor → Material → PO  |  "
                   "Click ▶ to expand  |  Click column header ▼ to filter",
                   style={"color": "var(--text-muted)", "marginTop": "6px",
                          "marginBottom": 0, "fontSize": "13px"}),
        ], className="card"),

        # Filters
        html.Div([
            html.Div([
                html.Label("Start Date", className="label"),
                dcc.DatePickerSingle(id="ppr-start-date",
                                     date=ANALYSIS["start_date"],
                                     display_format="YYYY-MM-DD"),
            ], className="filter-cell", style={"flex": "0 0 auto", "position":"relative", "zIndex": 200}),
            html.Div([
                html.Label("End Date", className="label"),
                dcc.DatePickerSingle(id="ppr-end-date",
                                     date=ANALYSIS["end_date"],
                                     display_format="YYYY-MM-DD"),
            ], className="filter-cell", style={"flex": "0 0 auto", "position":"relative", "zIndex": 200}),
            html.Div([
                html.Label("State", className="label"),
                dcc.Dropdown(id="ppr-state-filter",
                             options=[{"label": s, "value": s} for s in all_states],
                             value=[], multi=True, placeholder="All states…"),
            ], className="filter-cell", style={"flex": "2 1 180px"}),
            html.Div([
                html.Label("Material", className="label"),
                dcc.Dropdown(id="ppr-material-filter",
                             options=[{"label": m, "value": m} for m in all_materials],
                             value=[], multi=True, placeholder="All materials…"),
            ], className="filter-cell", style={"flex": "2 1 180px"}),
            html.Div([
                html.Label("View", className="label"),
                dcc.RadioItems(id="ppr-view-mode",
                               options=[{"label": " Plant View",        "value": "plant"},
                                        {"label": " Vendor View",       "value": "vendor"},
                                        {"label": " Region View",       "value": "region"},
                                        {"label": " State→Vendor View", "value": "state_vendor"}],
                               value="plant", inline=True,
                               inputStyle={"marginRight": "4px", "marginLeft": "10px"}),
            ], className="filter-cell", style={"flex": "1 1 200px"}),
            html.Button("▶ Run", id="ppr-run-btn", n_clicks=0,
                        className="btn btn-primary"),
            html.Button("⬇ Export CSV", id="ppr-export-btn", n_clicks=0,
                        className="btn btn-secondary",
                        style={"marginLeft": "8px"}),
            dcc.Download(id="ppr-download"),
        ], className="filter-row card", style={"overflow":"visible","position":"relative","zIndex":100}),

        # Vendor search
        html.Div([
            dcc.Input(id="ppr-vendor-search", type="text", debounce=True, value="",
                      placeholder="🔍 Search vendor, plant, material, state…",
                      style={"width": "100%", "maxWidth": "420px", "padding": "8px 12px",
                             "borderRadius": "8px", "border": "1px solid var(--border-strong)",
                             "background": "var(--surface)", "color": "var(--text)",
                             "fontSize": "13px"}),
        ], className="card"),

        # Status
        html.Div(id="ppr-status", className="status-line"),

        # Hidden signal inputs for JS→Dash toggle and filter bridges
        dcc.Input(id="ppr-toggle-signal",      type="hidden", value=""),
        dcc.Input(id="ppr-col-filters-signal", type="hidden", value=""),

        # Stores
        dcc.Store(id="ppr-tree-store",       data=[]),
        dcc.Store(id="ppr-open-store",       data=[]),
        dcc.Store(id="ppr-col-filters",      data={}),
        dcc.Store(id="ppr-raw-store",        data=[]),
        dcc.Store(id="ppr-scorecard-store",  data=None),
        dcc.Store(id="ppr-sv-store",         data=[]),
        dcc.Store(id="ppr-sv-open-store",    data=[]),
        dcc.Store(id="ppr-sort-store",       data={"col":None,"asc":True}),

        # Table
        dcc.Loading(
            html.Div(id="ppr-table-area",
                     className="card ppr-table-wrap",
                     style={"minHeight": "120px"}),
            type="circle",
        ),
    ])


# ── PPR Scorecard renderer (replaces vendor tree view) ───────────────────────


# ── PPR sort helpers ──────────────────────────────────────────────────────────

def _sort_tree_groups(tree, col, asc):
    """Re-order L2 groups (and full sub-trees) by a column value."""
    if not tree or not col:
        return tree
    l1 = [r for r in tree if r.get("level") == 1]
    l2 = [r for r in tree if r.get("level") == 2]
    if not l2:
        return tree
    def _key(r):
        v = r.get(col)
        if v is None: return (1, 0, "")
        try:
            fv = float(v)
            return (0, fv if asc else -fv, "")
        except (TypeError, ValueError):
            s = str(v).lower()
            return (0, 0, s if asc else s[::-1])
    l2_sorted = sorted(l2, key=_key)
    result = list(l1)
    for node in l2_sorted:
        result.append(node)
        result.extend(r for r in tree
                      if r.get("level",0) > 2
                      and r.get("_id","").startswith(node["_id"] + "::"))
    return result


def _sort_scorecard(scorecard, col, asc):
    """Sort vendor×material scorecard rows."""
    if not scorecard or not col:
        return scorecard
    _MAP = {
        "Vendor":   "Vendor_ID",
        "Material": "Material",
        "Qty MT":   "Qty_MT",
        "Spend":    "Total_Spend",
        "Avg Buy":  "Avg_Buying",
        "Avg SC":   "Avg_SC_Window",
        "Delta":    "Saved_Per_Kg",
        "Saved":    "Saved_Rs",
        "Verdict":  "Verdict",
        "POs":      "N_POs",
    }
    key = _MAP.get(col, col)
    def _k(r):
        v = r.get(key)
        if v is None: return (1, 0, "")
        try: return (0, float(v) if asc else -float(v), "")
        except (TypeError, ValueError): s=str(v).lower(); return (0,0,s if asc else s[::-1])
    return sorted(scorecard, key=_k)


def _sort_sv_data(sv_data, col, asc):
    """Sort states (and vendors within each state) in State→Vendor view data."""
    if not sv_data or not col:
        return sv_data
    _MAP = {
        "Name":    "label",
        "Qty MT":  "qty_mt",
        "Spend":   "spend",
        "Avg Buy": "avg_buy",
        "Avg SC":  "avg_sc",
        "Delta":   "delta",
        "Saved":   "saved",
        "# POs":   "n_pos",
    }
    key = _MAP.get(col, col)
    def _k(r):
        v = r.get(key)
        if v is None: return (1, 0, "")
        try: return (0, float(v) if asc else -float(v), "")
        except (TypeError, ValueError): s=str(v).lower(); return (0,0,s if asc else s[::-1])
    states   = sorted([r for r in sv_data if r["type"]=="state"],   key=_k)
    result   = []
    for st in states:
        result.append(st)
        vendors = sorted([r for r in sv_data if r["type"]=="vendor" and r["parent"]==st["_id"]], key=_k)
        for v in vendors:
            result.append(v)
            result.extend(r for r in sv_data if r["type"]=="po" and r["parent"]==v["_id"])
    return result


_TREE_SORT_COLS = [
    ("Name",    "Label"),
    ("Qty MT",  "Qty_MT"),
    ("Spend",   "Spend_Rs"),
    ("Avg Buy", "Avg_Buy"),
    ("Avg SC",  "Avg_SC"),
    ("Δ ₹/kg",  "Delta_KG"),
    ("Saved",   "Saved_Rs"),
    ("# POs",   "N_POs"),
]
_SC_SORT_COLS = [
    ("Vendor",   "Vendor"),
    ("Material", "Material"),
    ("POs",      "POs"),
    ("Qty MT",   "Qty MT"),
    ("Spend",    "Spend"),
    ("Avg Buy",  "Avg Buy"),
    ("Avg SC",   "Avg SC"),
    ("Δ ₹/kg",   "Delta"),
    ("Saved",    "Saved"),
    ("Verdict",  "Verdict"),
]
_SV_SORT_COLS = [
    ("Name",    "Name"),
    ("# POs",   "# POs"),
    ("Qty MT",  "Qty MT"),
    ("Spend",   "Spend"),
    ("Avg Buy", "Avg Buy"),
    ("Avg SC",  "Avg SC"),
    ("Δ ₹/kg",  "Delta"),
    ("Saved",   "Saved"),
]


def _sort_bar(sort_col, sort_asc, cols, label="Sort by:"):
    """Renders a compact horizontal sort-button strip."""
    _btn_base = {"cursor":"pointer","userSelect":"none","padding":"3px 9px",
                 "borderRadius":"4px","fontSize":"11px","fontWeight":"500",
                 "border":"1px solid transparent","display":"inline-block"}
    btns = []
    for disp, col_key in cols:
        active = (sort_col == col_key)
        arrow  = (" ↑" if sort_asc else " ↓") if active else ""
        btns.append(html.Span(
            f"{disp}{arrow}",
            id={"role":"ppr-sort-btn","col":col_key},
            n_clicks=0,
            style={**_btn_base,
                   "fontWeight":"700" if active else "500",
                   "color":"var(--accent)" if active else "var(--text-muted)",
                   "background":"rgba(99,102,241,0.10)" if active else "transparent",
                   "border":"1px solid " + ("var(--accent)" if active else "transparent")},
        ))
    return html.Div([
        html.Span(label, style={"fontSize":"11px","color":"var(--text-muted)",
                                 "fontWeight":"600","marginRight":"4px","flexShrink":"0"}),
        *btns,
    ], style={"display":"flex","flexWrap":"wrap","gap":"3px","alignItems":"center",
               "padding":"6px 12px","background":"var(--surface-2)",
               "borderBottom":"1px solid var(--border)"})

def _build_ppr_scorecard_table(scorecard, sort_col=None, sort_asc=True):
    """Render vendor×material scorecard with sortable column headers."""
    if not scorecard:
        return html.Div("No scorecard data.", style={"padding":"20px","color":"var(--text-muted)"})

    scorecard = _sort_scorecard(scorecard, sort_col, sort_asc)
    df = pd.DataFrame(scorecard)
    df["Avg Buy"]   = df["Avg_Buying"]
    df["Avg SC"]    = df["Avg_SC_Window"]
    df["Δ ₹/kg"]    = df["Saved_Per_Kg"]
    df["Saved (₹)"] = df["Saved_Rs"]
    df["Qty (MT)"]  = df["Qty_MT"]
    df["POs"]       = df["N_POs"]
    df["Spend"]     = df.get("Total_Spend", df["Qty_MT"] * 1000 * df["Avg_Buying"].fillna(0))

    def _fmt(v, col):
        if v is None or (isinstance(v, float) and pd.isna(v)): return "—"
        if col in ("Avg Buy","Avg SC","Δ ₹/kg"): return f"₹{float(v):.2f}"
        if col in ("Saved (₹)","Spend"):
            av = abs(float(v))
            if av >= 1e5: return f"₹{av/1e5:.1f}L"
            return f"₹{float(v):,.0f}"
        if col == "Qty (MT)": return f"{float(v):,.1f}"
        return str(int(v)) if isinstance(v, (int, float)) else str(v)

    def _verdict_cell(row):
        v = row.get("Verdict","")
        if v == "saved":  return html.Span("🟢 Below SC", style={"color":"#4ade80","fontWeight":"600"})
        if v == "missed": return html.Span("🔴 Above SC", style={"color":"#f87171","fontWeight":"600"})
        return html.Span("🟡 At SC", style={"color":"#fbbf24"})

    _th_base = {"padding":"8px 10px","fontSize":"10px","fontWeight":"700",
                "textTransform":"uppercase","letterSpacing":".04em",
                "borderBottom":"2px solid var(--border)","whiteSpace":"nowrap",
                "background":"var(--surface-2)","position":"sticky","top":"0","zIndex":"5",
                "cursor":"pointer","userSelect":"none"}

    def _sc_th(label, col_key, align="right"):
        active = (sort_col == col_key)
        arrow  = (" ↑" if sort_asc else " ↓") if active else ""
        return html.Th(
            html.Span(
                [label, html.Span(arrow or " ↕",
                                  style={"fontSize":"9px","opacity":".5" if not active else "1",
                                         "marginLeft":"3px"})],
                id={"role":"ppr-sort-btn","col":col_key}, n_clicks=0,
                style={"display":"inline-flex","alignItems":"center",
                       "color":"var(--accent)" if active else "var(--text-muted)"},
            ),
            style={**_th_base,"textAlign":align},
        )

    header = html.Thead(html.Tr([
        _sc_th("Vendor",   "Vendor",   "left"),
        html.Th("Name",    style={**_th_base,"textAlign":"left","color":"var(--text-muted)","cursor":"default"}),
        _sc_th("Material", "Material", "left"),
        html.Th("Plants",  style={**_th_base,"textAlign":"left","color":"var(--text-muted)","cursor":"default"}),
        _sc_th("POs",      "POs"),
        _sc_th("Qty MT",   "Qty MT"),
        _sc_th("Spend",    "Spend"),
        _sc_th("Avg Buy",  "Avg Buy"),
        _sc_th("Avg SC",   "Avg SC"),
        _sc_th("Δ ₹/kg",   "Delta"),
        _sc_th("Saved",    "Saved"),
        _sc_th("Verdict",  "Verdict",  "center"),
    ]))

    rows = []
    for _, row in df.iterrows():
        delta = row.get("Saved_Per_Kg")
        bg = ("rgba(74,222,128,0.04)" if (delta and delta>0)
              else "rgba(248,113,113,0.04)" if (delta and delta<0) else "transparent")
        _td_s = {"padding":"7px 12px","borderBottom":"1px solid var(--border)","fontSize":"12px","background":bg}
        vname_val = str(row.get("Vendor_Name") or "—")
        rows.append(html.Tr([
            html.Td(row["Vendor_ID"], style={**_td_s,"textAlign":"left","fontWeight":"700"}),
            html.Td(vname_val, style={**_td_s,"textAlign":"left","color":"var(--text-muted)",
                                      "fontSize":"11px","maxWidth":"160px","overflow":"hidden",
                                      "textOverflow":"ellipsis","whiteSpace":"nowrap"}, title=vname_val),
            html.Td(row["Material"],          style={**_td_s,"textAlign":"left"}),
            html.Td(row.get("Plants","—"),    style={**_td_s,"textAlign":"left","fontSize":"11px","color":"var(--text-muted)"}),
            html.Td(_fmt(row["POs"],"POs"),            style={**_td_s,"textAlign":"right"}),
            html.Td(_fmt(row["Qty (MT)"],"Qty (MT)"),  style={**_td_s,"textAlign":"right"}),
            html.Td(_fmt(row["Spend"],"Spend"),        style={**_td_s,"textAlign":"right","color":"var(--text-muted)"}),
            html.Td(_fmt(row["Avg Buy"],"Avg Buy"),    style={**_td_s,"textAlign":"right","fontWeight":"600"}),
            html.Td(_fmt(row["Avg SC"],"Avg SC"),      style={**_td_s,"textAlign":"right","color":"#22d3ee"}),
            html.Td(_fmt(row["Δ ₹/kg"],"Δ ₹/kg"),     style={**_td_s,"textAlign":"right","fontWeight":"600",
                "color":"#4ade80" if (delta and delta>0) else "#f87171" if (delta and delta<0) else "var(--text-muted)"}),
            html.Td(_fmt(row["Saved (₹)"],"Saved (₹)"),style={**_td_s,"textAlign":"right","fontWeight":"600",
                "color":"#4ade80" if (row.get("Saved_Rs") or 0)>0 else "#f87171" if (row.get("Saved_Rs") or 0)<0 else "var(--text-muted)"}),
            html.Td(_verdict_cell(row), style={**_td_s,"textAlign":"center"}),
        ]))
    return html.Div(
        html.Table([header, html.Tbody(rows)],
                   style={"width":"100%","borderCollapse":"collapse","background":"var(--glass)"}),
        style={"overflowX":"auto","overflowY":"auto","maxHeight":"70vh",
               "borderRadius":"12px","border":"1px solid var(--border)"})



# ═════════════════════════════════════════════════════════════════════════════
# PPR — State → Vendor → PO view  (4th pill, with full cost breakdown)
# ═════════════════════════════════════════════════════════════════════════════

def _build_ppr_sv_view(po_detail):
    """Groups po_detail → State → Vendor → PO rows with cost components."""
    if not po_detail:
        return []
    df = pd.DataFrame(po_detail)
    df["Qty_KG"]       = df["Qty_KG"].astype(float)
    df["Spend_Rs"]     = df["Spend_Rs"].astype(float)
    df["Buying_Price"] = df["Buying_Price"].astype(float)
    df["Avg_SC"]       = df["SC_On_Day"]
    df["Plant"]        = df["Plant"].astype(str)
    df["Material"]     = df["Material"].astype(str)
    df["Vendor_ID"]    = df["Vendor_ID"].astype(str)

    pm = plant_master[["Plant_ID","Plant_State"]].drop_duplicates().copy()
    pm["Plant_ID"] = pm["Plant_ID"].astype(str)
    df = df.merge(pm, left_on="Plant", right_on="Plant_ID", how="left")
    df["Plant_State"] = df["Plant_State"].fillna("Unknown")

    _vname_col = next((c for c in vendor_master.columns
                       if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
    _vm_cols   = ["Vendor_ID","Vendor_Cluster"] + ([_vname_col] if _vname_col else [])
    vm_disp    = vendor_master[_vm_cols].drop_duplicates()
    vm_disp["Vendor_ID"] = vm_disp["Vendor_ID"].astype(str)
    df = df.merge(vm_disp, on="Vendor_ID", how="left")

    def _vlabel(r):
        parts = [r["Vendor_ID"]]
        if _vname_col and pd.notna(r.get(_vname_col)) and str(r[_vname_col]).strip():
            parts.append(str(r[_vname_col]).strip())
        if pd.notna(r.get("Vendor_Cluster")):
            parts.append(str(r["Vendor_Cluster"]))
        return " – ".join(parts)
    df["Vendor_Label"] = df.apply(_vlabel, axis=1)

    def _wtd(series, weights):
        s = pd.to_numeric(series, errors="coerce")
        w = pd.to_numeric(weights, errors="coerce")
        mask = s.notna() & w.notna() & (w > 0)
        return float((s[mask] * w[mask]).sum() / w[mask].sum()) if mask.any() else None

    def _agg(sub):
        qty_kg  = sub["Qty_KG"].sum()
        qty_mt  = qty_kg / 1000
        spend   = sub["Spend_Rs"].sum()
        avg_buy = spend / qty_kg if qty_kg > 0 else None
        avg_sc  = _wtd_avg(sub["Avg_SC"].tolist(), sub["Qty_KG"].tolist())
        delta   = (avg_sc - avg_buy) if (avg_sc is not None and avg_buy is not None) else None
        saved   = delta * qty_kg if delta is not None else None
        vtext, vcls = _verdict(delta)
        w_price = _wtd(sub.get("W_Price", pd.Series(dtype=float)), sub["Qty_KG"])
        b_price = _wtd(sub.get("B_Price", pd.Series(dtype=float)), sub["Qty_KG"])
        freight = _wtd(sub.get("Freight", pd.Series(dtype=float)), sub["Qty_KG"])
        return {
            "qty_mt": round(qty_mt, 2), "spend": round(spend, 2),
            "avg_buy": round(avg_buy, 2) if avg_buy is not None else None,
            "avg_sc":  round(avg_sc,  2) if avg_sc  is not None else None,
            "delta":   round(delta, 2)   if delta   is not None else None,
            "saved":   round(saved, 2)   if saved   is not None else None,
            "verdict": vtext, "vcls": vcls, "n_pos": len(sub),
            "W_Price": round(w_price, 2) if w_price is not None else None,
            "B_Price": round(b_price, 2) if b_price is not None else None,
            "Freight": round(freight, 2) if freight is not None else None,
        }

    rows = []
    for state, sg in df.groupby("Plant_State", sort=True):
        st_id = f"sv::S::{state}"
        rows.append({"type":"state","_id":st_id,"label":f"📍 {state}",
                     "n_vendors":sg["Vendor_ID"].nunique(),
                     "n_plants": sg["Plant"].nunique(), **_agg(sg)})
        for vendor, vg in sg.groupby("Vendor_ID", sort=True):
            vlabel  = vg["Vendor_Label"].iloc[0]
            vend_id = f"{st_id}::V::{vendor}"
            rows.append({"type":"vendor","_id":vend_id,"parent":st_id,
                         "label":f"🏢 {vlabel}", **_agg(vg)})
            for _, po in vg.sort_values("Date", ascending=False).iterrows():
                sc_v  = po.get("SC_On_Day")
                buy_v = po["Buying_Price"]
                sc_ok = sc_v is not None and not (isinstance(sc_v, float) and pd.isna(sc_v))
                delta = (sc_v - buy_v) if sc_ok else None
                saved = delta * float(po["Qty_KG"]) if delta is not None else None
                vtext, vcls = _verdict(delta)
                def _f(v):
                    if v is None or (isinstance(v, float) and pd.isna(v)): return None
                    return round(float(v), 2)
                rows.append({
                    "type":"po",
                    "_id":f"{vend_id}::PO::{po['PO_Document']}::{po['Date']}",
                    "parent":vend_id,
                    "Date":po["Date"], "PO_Document":po["PO_Document"],
                    "Plant":po["Plant"], "Material":po["Material"],
                    "qty_mt":round(float(po["Qty_KG"])/1000, 3),
                    "avg_buy":_f(buy_v), "avg_sc":_f(sc_v) if sc_ok else None,
                    "delta":_f(delta), "spend":_f(po["Spend_Rs"]), "saved":_f(saved),
                    "verdict":vtext, "vcls":vcls,
                    "W_Price":_f(po.get("W_Price")),
                    "B_Price":_f(po.get("B_Price")),
                    "Freight":_f(po.get("Freight")),
                })
    return rows


def _render_ppr_sv(sv_data, open_ids, sort_col=None, sort_asc=True):
    """Build Dash HTML for State → Vendor → PO cost-breakdown table."""
    if not sv_data:
        return html.P("No data.", style={"color":"var(--text-muted)","padding":"20px"})

    sv_data  = _sort_sv_data(sv_data, sort_col, sort_asc)
    open_set = set(open_ids or [])

    def _th(t, align="right"):
        return html.Th(t, style={
            "padding":"7px 10px","fontSize":"10px","color":"var(--text-muted)",
            "fontWeight":"700","textTransform":"uppercase","letterSpacing":".04em",
            "whiteSpace":"nowrap","borderBottom":"1px solid var(--border)",
            "textAlign":align,"background":"var(--surface-2)"})

    _td_r = {"padding":"7px 10px","borderBottom":"1px solid var(--border)",
             "textAlign":"right","fontSize":"12px","whiteSpace":"nowrap",
             "fontVariantNumeric":"tabular-nums"}
    _td_l = {**_td_r, "textAlign":"left"}

    def _fmtv(v):
        if v is None: return "—"
        a = abs(v)
        if a >= 1e7: return f"₹{a/1e7:.2f} Cr"
        if a >= 1e5: return f"₹{a/1e5:.1f} L"
        return f"₹{a:,.2f}"

    def _vspan(vtext, vcls):
        c = {"ppr-saved":"var(--green,#4ade80)","ppr-missed":"var(--red,#f87171)",
             "ppr-atsc":"#f59e0b"}.get(vcls,"var(--text-muted)")
        return html.Span(vtext, style={"color":c,"fontWeight":"700","fontSize":"11px"})

    def _delta_str(d):
        if d is None: return "—"
        return ("+" if d >= 0 else "") + f"₹{abs(d):.2f}"

    def _delta_clr(d):
        if d is None: return "var(--text-muted)"
        return "var(--green,#4ade80)" if d > 0.5 else "var(--red,#f87171)" if d < -0.5 else "#f59e0b"

    # ── Shared style tokens ──────────────────────────────────────────────────
    _BG_ST = "rgba(99,102,241,0.07)"
    _BG_V  = "rgba(99,102,241,0.025)"
    _BD    = "1px solid var(--border)"
    _PAD_R = {"padding":"9px 14px","borderBottom":_BD,"textAlign":"right",
              "fontSize":"12px","whiteSpace":"nowrap","fontVariantNumeric":"tabular-nums"}
    _PAD_L = {**_PAD_R,"textAlign":"left"}

    # ── Reusable render helpers ───────────────────────────────────────────────
    def _verdict_pill(vcls):
        cfg = {
            "ppr-saved":  ("Below SC", "rgba(22,163,74,0.14)",   "#16a34a"),
            "ppr-missed": ("Above SC", "rgba(220,38,38,0.14)",   "#dc2626"),
            "ppr-atsc":   ("At SC",    "rgba(217,119,6,0.14)",   "#d97706"),
        }.get(vcls, ("—", "transparent", "var(--text-muted)"))
        return html.Span(cfg[0], style={
            "background":cfg[1],"color":cfg[2],"padding":"3px 11px",
            "borderRadius":"999px","fontSize":"11px","fontWeight":"700","whiteSpace":"nowrap"})

    def _delta_pill(d):
        if d is None: return html.Span("—", style={"color":"var(--text-muted)","fontSize":"12px"})
        text = ("+" if d >= 0 else "") + f"₹{abs(d):.2f}"
        if   d >  0.5: bg, clr = "rgba(22,163,74,0.12)",   "#16a34a"
        elif d < -0.5: bg, clr = "rgba(220,38,38,0.12)",   "#dc2626"
        else:          bg, clr = "rgba(217,119,6,0.12)",    "#d97706"
        return html.Span(text, style={
            "background":bg,"color":clr,"padding":"3px 9px",
            "borderRadius":"999px","fontSize":"11px","fontWeight":"700","whiteSpace":"nowrap"})

    def _saved_span(v):
        if v is None: return html.Span("—", style={"color":"var(--text-muted)"})
        a = abs(v)
        s = ("+" if v >= 0 else "−") + ("₹" + (f"{a/1e7:.2f} Cr" if a>=1e7 else f"{a/1e5:.1f} L" if a>=1e5 else f"{a:,.0f}"))
        clr = "#16a34a" if v > 0 else "#dc2626" if v < 0 else "var(--text-muted)"
        return html.Span(s, style={"color":clr,"fontWeight":"700","fontSize":"12px"})

    def _badge(text, bg, clr):
        return html.Span(text, style={
            "background":bg,"color":clr,"padding":"3px 9px",
            "borderRadius":"4px","fontSize":"11px","fontWeight":"600","whiteSpace":"nowrap"})

    def _info_chip(text, clr="#6366f1", bg_alpha=0.12):
        return html.Span(text, style={
            "background":f"rgba(99,102,241,{bg_alpha})" if clr=="#6366f1" else
                         f"rgba(8,145,178,{bg_alpha})"  if clr=="cyan"   else
                         f"rgba(5,150,105,{bg_alpha})"  if clr=="green"  else
                         f"rgba(124,58,237,{bg_alpha})",
            "color": ("var(--accent)" if clr=="#6366f1" else
                      "#0e7490" if clr=="cyan" else
                      "#065f46" if clr=="green" else "#5b21b6"),
            "padding":"2px 9px","borderRadius":"999px",
            "fontSize":"11px","fontWeight":"600","whiteSpace":"nowrap"})

    # PO sub-header row (shown after a vendor is expanded)
    _PO_TH_STYLE = {"padding":"7px 14px","fontSize":"10px","fontWeight":"700",
                    "textTransform":"uppercase","letterSpacing":".04em",
                    "color":"var(--text-muted)","borderBottom":"1px solid var(--border)",
                    "whiteSpace":"nowrap","background":"rgba(30,58,138,0.06)"}
    PO_TH = html.Tr([
        html.Th("Date",           style={**_PO_TH_STYLE,"textAlign":"left"}),
        html.Th("PO No.",         style={**_PO_TH_STYLE,"textAlign":"left"}),
        html.Th("Plant",          style={**_PO_TH_STYLE,"textAlign":"left"}),
        html.Th("Material",       style={**_PO_TH_STYLE,"textAlign":"left"}),
        html.Th("Qty MT",         style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("Buy ₹/kg",       style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("🌾 Wheat",       style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("🟤 Bran",        style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("🚛 Freight",     style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("SC ₹/kg",        style={**_PO_TH_STYLE,"textAlign":"right","color":"var(--accent)"}),
        html.Th("Δ ₹/kg",         style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("Spend",          style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("Saved",          style={**_PO_TH_STYLE,"textAlign":"right"}),
        html.Th("Verdict",        style={**_PO_TH_STYLE,"textAlign":"center"}),
    ])

    # ── Row builder loop ──────────────────────────────────────────────────────
    body = []
    i = 0
    while i < len(sv_data):
        row = sv_data[i]

        # ── STATE ROW ─────────────────────────────────────────────────────────
        if row["type"] == "state":
            sid     = row["_id"]
            is_open = sid in open_set
            icon    = "▼" if is_open else "▶"

            # Summary chips: vendor count · plant count · MT · avg buy
            chips = [
                _info_chip(f"{row['n_vendors']} vendors", "#6366f1"),
                _info_chip(f"{row['n_plants']} plants",   "cyan"),
                _info_chip(f"{row['qty_mt']:,.0f} MT",    "green"),
            ]
            if row.get("avg_buy"):
                chips.append(html.Span(
                    f"avg ₹{row['avg_buy']:.2f}/kg",
                    style={"fontSize":"11px","color":"var(--text-muted)",
                           "marginLeft":"4px","fontWeight":"500"}))

            body.append(html.Tr([html.Td(
                html.Div([
                    html.Span(icon, id={"role":"ppr-sv-toggle","uid":sid}, n_clicks=0,
                              style={"cursor":"pointer","fontSize":"12px","userSelect":"none",
                                     "color":"var(--accent)","marginRight":"10px","flexShrink":"0"}),
                    html.Span(row["label"],
                              style={"fontWeight":"700","fontSize":"13px","marginRight":"10px"}),
                    html.Div(chips, style={"display":"flex","flexWrap":"wrap","gap":"6px","alignItems":"center"}),
                ], style={"display":"flex","alignItems":"center","flexWrap":"wrap","gap":"4px"}),
                colSpan=14,
                style={"padding":"12px 16px","background":_BG_ST,"borderBottom":_BD,
                       "borderLeft":"3px solid var(--accent)"})]))
            i += 1; continue

        # ── VENDOR ROW ────────────────────────────────────────────────────────
        if row["type"] == "vendor":
            if row["parent"] not in open_set: i += 1; continue
            vid       = row["_id"]
            is_open_v = vid in open_set
            icon_v    = "▼" if is_open_v else "▶"

            def _vc(bold=False, color=None, align="right"):
                s = {"padding":"9px 14px","borderBottom":_BD,"background":_BG_V,
                     "textAlign":align,"fontSize":"12px","whiteSpace":"nowrap",
                     "fontVariantNumeric":"tabular-nums"}
                if bold:  s["fontWeight"] = "600"
                if color: s["color"] = color
                return s

            body.append(html.Tr([
                html.Td(
                    html.Div([
                        html.Span(icon_v, id={"role":"ppr-sv-toggle","uid":vid}, n_clicks=0,
                                  style={"cursor":"pointer","fontSize":"10px","userSelect":"none",
                                         "color":"var(--accent)","marginRight":"8px","flexShrink":"0"}),
                        html.Span(row["label"],
                                  style={"fontWeight":"600","fontSize":"12px","color":"var(--text)"}),
                    ], style={"display":"flex","alignItems":"center"}),
                    style={"padding":"10px 14px 10px 44px","background":_BG_V,
                           "borderBottom":_BD,"borderLeft":"3px solid rgba(99,102,241,0.25)"}),
                html.Td(
                    html.Span(f"{row['n_pos']} POs",
                              style={"background":"rgba(99,102,241,0.08)","color":"var(--accent)",
                                     "padding":"2px 8px","borderRadius":"999px","fontSize":"11px",
                                     "fontWeight":"600"}),
                    style={"padding":"10px 14px","background":_BG_V,"borderBottom":_BD,
                           "textAlign":"left","whiteSpace":"nowrap"}),
                # Plant and Material – blank at vendor level
                html.Td("", style={"background":_BG_V,"borderBottom":_BD}),
                html.Td("", style={"background":_BG_V,"borderBottom":_BD}),
                html.Td(f"{row['qty_mt']:,.1f}" if row.get("qty_mt") else "—",
                        style=_vc(bold=True)),
                html.Td(_fmtv(row.get("avg_buy")), style=_vc(bold=True)),
                # Vol-weighted Wheat/Bran/Freight at vendor level
                html.Td(_badge(_fmtv(row.get("W_Price")),"rgba(251,191,36,0.15)","#b45309") if row.get("W_Price") else html.Span("—",style={"color":"var(--text-muted)"}), style=_vc()),
                html.Td(_badge(_fmtv(row.get("B_Price")),"rgba(34,197,94,0.13)","#15803d")  if row.get("B_Price") else html.Span("—",style={"color":"var(--text-muted)"}), style=_vc()),
                html.Td(_badge(_fmtv(row.get("Freight")),"rgba(99,102,241,0.12)","var(--accent)") if row.get("Freight") else html.Span("—",style={"color":"var(--text-muted)"}), style=_vc()),
                html.Td(_fmtv(row.get("avg_sc")),
                        style=_vc(bold=True, color="var(--accent)")),
                html.Td(_delta_pill(row.get("delta")),
                        style={"padding":"9px 14px","background":_BG_V,"borderBottom":_BD,"textAlign":"right"}),
                html.Td(_fmtv(row.get("spend")),
                        style=_vc(color="var(--text-muted)")),
                html.Td(_saved_span(row.get("saved")),
                        style={"padding":"9px 14px","background":_BG_V,"borderBottom":_BD,"textAlign":"right"}),
                html.Td(_verdict_pill(row.get("vcls","")),
                        style={"padding":"9px 14px","background":_BG_V,"borderBottom":_BD,"textAlign":"center"}),
            ]))
            if is_open_v:
                body.append(PO_TH)
            i += 1; continue

        # ── PO ROW ─────────────────────────────────────────────────────────────
        if row["type"] == "po":
            pvid = row["parent"]
            psid = "::".join(pvid.split("::")[:3])
            if pvid not in open_set or psid not in open_set: i += 1; continue

            stripe = "var(--surface)" if (i % 2 == 0) else "var(--glass)"

            def _pc(bold=False, color=None, align="right"):
                s = {"padding":"8px 14px","borderBottom":_BD,"background":stripe,
                     "textAlign":align,"fontSize":"12px","whiteSpace":"nowrap",
                     "fontVariantNumeric":"tabular-nums"}
                if bold:  s["fontWeight"] = "600"
                if color: s["color"] = color
                return s

            d = row.get("delta")

            # Format date nicely: "2026-03-28" → "28 Mar 2026"
            raw_date = row.get("Date","—")
            try:
                import datetime
                dt = datetime.datetime.strptime(raw_date, "%Y-%m-%d")
                nice_date = dt.strftime("%-d %b %Y") if hasattr(dt, 'strftime') else raw_date
            except Exception:
                nice_date = raw_date

            body.append(html.Tr([
                html.Td(nice_date,
                        style={**_pc(align="left"),"paddingLeft":"56px",
                               "color":"var(--text-muted)","fontFamily":"monospace","fontSize":"11px"}),
                html.Td(
                    html.Span(row.get("PO_Document","—"),
                              style={"color":"var(--accent)","fontWeight":"700","fontSize":"11px",
                                     "fontFamily":"monospace","letterSpacing":".02em"}),
                    style=_pc(align="left")),
                html.Td(
                    html.Span(row.get("Plant","—"),
                              style={"background":"rgba(99,102,241,0.07)","padding":"2px 7px",
                                     "borderRadius":"4px","fontSize":"11px","fontWeight":"600"}),
                    style=_pc(align="left")),
                html.Td(row.get("Material","—"),
                        style={**_pc(align="left"),"fontSize":"11px","color":"var(--text-muted)"}),
                html.Td(f"{row['qty_mt']:.3f}" if row.get("qty_mt") else "—",
                        style=_pc(bold=True)),
                html.Td(_fmtv(row.get("avg_buy")),
                        style=_pc(bold=True)),
                # Cost components – coloured pill badges
                html.Td(_badge(_fmtv(row.get("W_Price")),
                               "rgba(251,191,36,0.15)", "#b45309"),
                        style=_pc()),
                html.Td(_badge(_fmtv(row.get("B_Price")),
                               "rgba(34,197,94,0.13)", "#15803d"),
                        style=_pc()),
                html.Td(_badge(_fmtv(row.get("Freight")),
                               "rgba(99,102,241,0.12)", "var(--accent)"),
                        style=_pc()),
                html.Td(_fmtv(row.get("avg_sc")),
                        style=_pc(bold=True, color="var(--accent)")),
                html.Td(_delta_pill(d),
                        style={"padding":"8px 14px","background":stripe,
                               "borderBottom":_BD,"textAlign":"right"}),
                html.Td(_fmtv(row.get("spend")),
                        style=_pc(color="var(--text-muted)")),
                html.Td(_saved_span(row.get("saved")),
                        style={"padding":"8px 14px","background":stripe,
                               "borderBottom":_BD,"textAlign":"right"}),
                html.Td(_verdict_pill(row.get("vcls","")),
                        style={"padding":"8px 14px","background":stripe,
                               "borderBottom":_BD,"textAlign":"center"}),
            ]))
            i += 1; continue
        i += 1

    # ── Legend ────────────────────────────────────────────────────────────────
    legend = html.Div([
        html.Span("Legend:", style={"fontSize":"11px","color":"var(--text-muted)",
                                     "fontWeight":"700","marginRight":"8px"}),
        _badge("Wheat","rgba(251,191,36,0.18)","#b45309"),
        _badge("Bran","rgba(34,197,94,0.14)","#15803d"),
        _badge("Freight","rgba(99,102,241,0.12)","var(--accent)"),
        html.Span("·", style={"color":"var(--border-strong)","margin":"0 4px"}),
        _verdict_pill("ppr-saved"),
        _verdict_pill("ppr-atsc"),
        _verdict_pill("ppr-missed"),
        html.Span("·", style={"color":"var(--border-strong)","margin":"0 4px"}),
        html.Span("Δ = SC − Buy  ·  positive = bought below SC",
                  style={"fontSize":"10px","color":"var(--text-muted)","fontStyle":"italic"}),
    ], style={"padding":"10px 16px","background":"var(--surface-2)","borderTop":"1px solid var(--border)",
              "display":"flex","flexWrap":"wrap","gap":"6px","alignItems":"center"})

    # ── Sortable column headers ───────────────────────────────────────────────
    def _sv_th(label, col_key, align="right"):
        active = (sort_col == col_key)
        arrow  = (" ↑" if sort_asc else " ↓") if active else ""
        return html.Th(
            html.Span(
                [label, html.Span(arrow or " ↕",
                                  style={"fontSize":"9px","opacity":".5" if not active else "1",
                                         "marginLeft":"3px"})],
                id={"role":"ppr-sort-btn","col":col_key}, n_clicks=0,
                style={"display":"inline-flex","alignItems":"center","cursor":"pointer",
                       "userSelect":"none",
                       "color":"var(--accent)" if active else "var(--text-muted)"},
            ),
            style={"padding":"10px 14px","fontSize":"10px","fontWeight":"700",
                   "textTransform":"uppercase","letterSpacing":".05em","whiteSpace":"nowrap",
                   "borderBottom":"2px solid var(--border)","textAlign":align,
                   "background":"var(--surface-2)","cursor":"pointer","userSelect":"none"},
        )

    def _sv_th_plain(label, align="right"):
        return html.Th(label, style={
            "padding":"10px 14px","fontSize":"10px","fontWeight":"700",
            "textTransform":"uppercase","letterSpacing":".05em","whiteSpace":"nowrap",
            "borderBottom":"2px solid var(--border)","textAlign":align,
            "background":"var(--surface-2)","color":"var(--text-muted)"})

    thead = html.Thead(html.Tr([
        _sv_th("State / Vendor / PO", "Name",    "left"),
        _sv_th("# POs",               "# POs",   "left"),
        _sv_th_plain("Plant",  "left"),
        _sv_th_plain("Material","left"),
        _sv_th("Qty MT",  "Qty MT"),
        _sv_th("Buy ₹/kg","Avg Buy"),
        _sv_th_plain("Wheat ₹/kg"),
        _sv_th_plain("Bran ₹/kg"),
        _sv_th_plain("Freight ₹/kg"),
        _sv_th("SC ₹/kg",  "Avg SC"),
        _sv_th("Δ ₹/kg",   "Delta"),
        _sv_th("Spend",    "Spend"),
        _sv_th("Saved",    "Saved"),
        _sv_th("Verdict",  "Verdict", "center"),
    ]))
    table = html.Table([thead, html.Tbody(body)],
                       style={"width":"100%","borderCollapse":"collapse"})
    return html.Div([
        html.Div(table, style={"overflowX":"auto","overflowY":"auto","maxHeight":"74vh"}),
        legend,
    ], style={"borderRadius":"12px","border":"1px solid var(--border)","overflow":"hidden",
              "background":"var(--glass)"})


# ── PPR Callbacks ─────────────────────────────────────────────────────────────

@app.callback(
    Output("ppr-tree-store",       "data"),
    Output("ppr-status",           "children"),
    Output("ppr-raw-store",        "data"),
    Output("ppr-scorecard-store",  "data"),
    Output("ppr-sv-store",         "data"),
    Input ("ppr-run-btn",     "n_clicks"),
    State ("ppr-start-date",  "date"),
    State ("ppr-end-date",    "date"),
    State ("ppr-state-filter",    "value"),
    State ("ppr-material-filter", "value"),
    State ("ppr-view-mode",       "value"),
    State ("ppr-vendor-search",   "value"),
    prevent_initial_call=True,
)
def _ppr_run(_n, start, end, state_filter, mat_filter, view_mode, vendor_q):
    mat_arg = None if not mat_filter else (mat_filter[0] if len(mat_filter) == 1 else None)
    result  = build_savings_analysis("global", "ALL", mat_arg, start, end)
    po_detail  = result.get("po_detail",  [])
    scorecard  = result.get("scorecard",  [])

    if not po_detail:
        return [], "⚠️ No PO data found for the selected period.", [], None, []

    if state_filter:
        allowed_plants = set(
            plant_master[plant_master["Plant_State"].isin(state_filter)]["Plant_ID"].astype(str)
        )
        po_detail = [r for r in po_detail if r["Plant"] in allowed_plants]
    if mat_filter:
        po_detail = [r for r in po_detail if r["Material"] in mat_filter]

    if not po_detail:
        return [], "⚠️ No data after applying filters.", [], None, []

    # Vendor search filter on po_detail
    q = (vendor_q or "").strip().lower()
    if q:
        _vname_col = next((c for c in vendor_master.columns if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
        vm_lookup = {str(r["Vendor_ID"]): (
            str(r.get(_vname_col, "") or "").lower() + " " +
            str(r.get("Vendor_Cluster", "") or "").lower()
        ) for _, r in vendor_master.iterrows()}
        po_detail = [r for r in po_detail
                     if q in str(r["Vendor_ID"]).lower()
                     or q in vm_lookup.get(str(r["Vendor_ID"]), "")]

    if not po_detail:
        return [], "⚠️ No vendors match that search.", [], None, []

    sc_store = None
    if view_mode == "vendor":
        sc_df = pd.DataFrame(scorecard) if scorecard else pd.DataFrame()
        sc_store = scorecard
        n_vendors = sc_df["Vendor_ID"].nunique() if not sc_df.empty else 0
        n_mats    = len(sc_df) if not sc_df.empty else 0
        status = f"✅ {n_vendors} vendor(s) · {n_mats} vendor×material rows — Vendor Scorecard"
        return [], status, po_detail, sc_store, []
    elif view_mode == "state_vendor":
        sv_data  = _build_ppr_sv_view(po_detail)
        n_states = len([r for r in sv_data if r["type"] == "state"])
        n_pos    = len([r for r in sv_data if r["type"] == "po"])
        status   = (f"✅ {n_states} state(s) · {n_pos} PO rows — "
                    f"State→Vendor View  ·  click ▶ to expand")
        return [], status, po_detail, None, sv_data
    elif view_mode == "region":
        tree = build_ppr_region_tree(po_detail, scorecard, start, end)
        n_regions = len([r for r in tree if r["level"] == 1])
        status = f"✅ {n_regions} region(s) — Region View"
    else:
        tree = build_ppr_tree(po_detail, scorecard, start, end)
        n_states = len([r for r in tree if r["level"] == 2])
        n_pos    = len([r for r in tree if r["level"] == 7])
        status   = f"✅ {n_states} state(s) · {n_pos} PO rows  — click ▶ to drill down"
    return tree, status, po_detail, sc_store, []


@app.callback(
    Output("ppr-tree-store",      "data", allow_duplicate=True),
    Output("ppr-status",          "children", allow_duplicate=True),
    Output("ppr-scorecard-store", "data", allow_duplicate=True),
    Output("ppr-sv-store",        "data", allow_duplicate=True),
    Input ("ppr-vendor-search", "value"),
    Input ("ppr-view-mode",     "value"),
    State ("ppr-raw-store",     "data"),
    State ("ppr-start-date",    "date"),
    State ("ppr-end-date",      "date"),
    prevent_initial_call=True,
)
def _ppr_live_search(vendor_q, view_mode, po_detail, start, end):
    if not po_detail:
        raise PreventUpdate
    q = (vendor_q or "").strip().lower()
    if q:
        _vname_col = next((c for c in vendor_master.columns if c in ("Vendor_Name","Vendor Name","Name","VendorName")), None)
        vm_lookup = {str(r["Vendor_ID"]): (
            str(r.get(_vname_col, "") or "").lower() + " " +
            str(r.get("Vendor_Cluster", "") or "").lower()
        ) for _, r in vendor_master.iterrows()}
        pm_lookup = {str(r["Plant_ID"]): str(r.get("Plant_State","") or "").lower()
                     for _, r in plant_master.iterrows()}
        po_detail = [r for r in po_detail
                     if q in str(r.get("Vendor_ID","")).lower()
                     or q in vm_lookup.get(str(r.get("Vendor_ID","")), "")
                     or q in str(r.get("Plant","")).lower()
                     or q in str(r.get("Material","")).lower()
                     or q in pm_lookup.get(str(r.get("Plant","")), "")]
    if not po_detail:
        return [], "⚠️ No results match that search.", None, []
    if view_mode == "vendor":
        from dash import no_update
        result = build_savings_analysis("global", "ALL", None, start, end)
        sc = result.get("scorecard", [])
        if q:
            sc = [r for r in sc if q in str(r.get("Vendor_ID","")).lower()
                  or q in str(r.get("Material","")).lower()]
        n = len(set(r["Vendor_ID"] for r in sc))
        return [], f"✅ {n} vendor(s) — Vendor Scorecard", sc, []
    elif view_mode == "state_vendor":
        sv_data  = _build_ppr_sv_view(po_detail)
        n_states = len([r for r in sv_data if r["type"] == "state"])
        n_pos    = len([r for r in sv_data if r["type"] == "po"])
        return [], f"✅ {n_states} state(s) · {n_pos} PO rows — State→Vendor View", None, sv_data
    elif view_mode == "region":
        tree = build_ppr_region_tree(po_detail, [], start, end)
        n = len([r for r in tree if r["level"] == 1])
        return tree, f"✅ {n} region(s) — Region View", None, []
    else:
        tree = build_ppr_tree(po_detail, [], start, end)
        n = len([r for r in tree if r["level"] == 7])
        return tree, f"✅ {n} PO rows — Plant View", None, []




@app.callback(
    Output("ppr-sv-open-store", "data"),
    Input ({"role": "ppr-sv-toggle", "uid": ALL}, "n_clicks"),
    State ("ppr-sv-open-store", "data"),
    prevent_initial_call=True,
)
def _ppr_sv_toggle(clicks, open_ids):
    triggered = ctx.triggered_id
    if not triggered or triggered.get("role") != "ppr-sv-toggle":
        raise PreventUpdate
    if not any(n for n in (clicks or []) if n):
        raise PreventUpdate
    uid = triggered["uid"]
    open_set = set(open_ids or [])
    open_set.discard(uid) if uid in open_set else open_set.add(uid)
    return list(open_set)

# Toggle expand/collapse via hidden signal input
@app.callback(
    Output("ppr-open-store", "data"),
    Input ("ppr-toggle-signal", "value"),
    State ("ppr-open-store",    "data"),
    prevent_initial_call=True,
)
def _ppr_toggle(sig_id, open_ids):
    if not sig_id:
        return open_ids or []
    open_set = set(open_ids or [])
    if sig_id in open_set:
        open_set.discard(sig_id)
    else:
        open_set.add(sig_id)
    return list(open_set)


# Apply column filter from JS signal
@app.callback(
    Output("ppr-col-filters", "data"),
    Input ("ppr-col-filters-signal", "value"),
    State ("ppr-col-filters",        "data"),
    prevent_initial_call=True,
)
def _ppr_col_filter(sig_json, current_filters):
    import json as _j
    if not sig_json:
        return current_filters or {}
    try:
        payload = _j.loads(sig_json)
        col     = payload.get("col")
        vals    = payload.get("values", [])
        out = dict(current_filters or {})
        if not vals:
            out.pop(col, None)   # empty = no filter
        else:
            out[col] = vals
        return out
    except Exception:
        return current_filters or {}



_PPR_CLIENTSIDE = """
function(treeData, openIds, colFilters) {
    if (!treeData || treeData.length === 0) {
        var el0 = document.getElementById('ppr-table-area');
        if (el0) el0.innerHTML = '<p style=\"color:var(--text-muted);padding:20px\">Run the analysis to see data.</p>';
        return window.dash_clientside.no_update;
    }
    const openSet = new Set(openIds || []);
    const filters = colFilters || {};
    const COLS = [
        {key:"Label",     label:"Name"},
        {key:"N_POs",     label:"# POs"},
        {key:"N_Vendors", label:"# Vendors"},
        {key:"N_Plants",  label:"# Plants"},
        {key:"Qty_MT",    label:"Qty (MT)"},
        {key:"Spend_Rs",  label:"Spend (₹)"},
        {key:"Avg_Buy",   label:"Avg Buy (₹/kg)"},
        {key:"Avg_SC",    label:"Avg SC (₹/kg)"},
        {key:"Delta_KG",  label:"Δ ₹/kg"},
        {key:"Saved_Rs",  label:"Saved (₹)"},
        {key:"Verdict",   label:"Verdict"},
    ];
    const HIDE_FOR = {
        "ppr-l1": new Set(["N_Plants"]),
        "ppr-l2": new Set(["N_Plants"]),
        "ppr-l3": new Set(),
        "ppr-l4": new Set(["N_Vendors","N_Plants"]),
        "ppr-l5": new Set(["N_POs","N_Vendors","N_Plants"]),
    };
    function fmtNum(v, dec, prefix) {
        dec = dec || 2; prefix = prefix || "";
        if (v === null || v === undefined) return "—";
        var abs = Math.abs(v);
        if (abs >= 1e7) return prefix + (v/1e7).toFixed(2) + " Cr";
        if (abs >= 1e5) return prefix + (v/1e5).toFixed(1) + " L";
        return prefix + Number(v).toLocaleString("en-IN",{minimumFractionDigits:dec,maximumFractionDigits:dec});
    }
    function fmtCell(key, row) {
        var v = row[key];
        if (v === null || v === undefined) return "—";
        if (key === "Label" || key === "Verdict") return v;
        if (key === "Spend_Rs")  return fmtNum(v, 0, "₹");
        if (key === "Saved_Rs")  return (v >= 0 ? "+" : "") + fmtNum(v, 0, "₹");
        if (key === "Delta_KG")  return (v >= 0 ? "+" : "") + fmtNum(v, 2);
        if (key === "Qty_MT")    return fmtNum(v, 3);
        return fmtNum(v, 2);
    }
    function passesFilter(row) {
        for (var col in filters) {
            var allowed = filters[col];
            if (!allowed || allowed.length === 0) continue;
            var cv = String(row[col] === null || row[col] === undefined ? "—" : row[col]);
            if (allowed.indexOf(cv) === -1) return false;
        }
        return true;
    }
    function parentId(id) {
        var parts = id.split("::");
        return parts.length > 2 ? parts.slice(0,-2).join("::") : null;
    }
    function isVisible(row) {
        if (row.level === 1) return passesFilter(row);
        var pid = parentId(row._id);
        while (pid) { if (!openSet.has(pid)) return false; pid = parentId(pid); }
        return passesFilter(row);
    }
    function hasChildren(row) {
        return treeData.some(function(r){ return parentId(r._id) === row._id; });
    }
    var html = '<table class="ppr-table"><thead><tr>';
    COLS.forEach(function(col) {
        var ac = (filters[col.key] && filters[col.key].length > 0) ? " ppr-active-filter" : "";
        html += '<th class="' + ac + '" onclick="window._pprToggleFilter(\'' + col.key + '\',event)">'
              + col.label + '<span class="ppr-filter-icon">▼</span></th>';
    });
    html += '</tr></thead><tbody>';
    treeData.forEach(function(row) {
        if (!isVisible(row)) return;
        var hideSet = HIDE_FOR[row.row_class] || new Set();
        var isOpen  = openSet.has(row._id);
        var canExp  = hasChildren(row);
        html += '<tr class="' + row.row_class + '">';
        COLS.forEach(function(col, i) {
            if (hideSet.has(col.key)) { html += '<td>—</td>'; return; }
            var cell = fmtCell(col.key, row);
            if (i === 0 && canExp) {
                var icon = isOpen ? "▼" : "▶";
                var esc  = encodeURIComponent(row._id);
                cell = '<span class="ppr-toggle" onclick="window._pprToggle(\'' + esc + '\',event)">' + icon + '</span>' + cell;
            } else if (i === 0) {
                cell = '<span class="ppr-toggle"> </span>' + cell;
            }
            if (col.key === "Verdict") cell = '<span class="' + (row._vcls||"") + '">' + cell + '</span>';
            if (col.key === "Delta_KG" && row.Delta_KG !== null && row.Delta_KG !== undefined) {
                var dc = row.Delta_KG > 0.5 ? "ppr-saved" : row.Delta_KG < -0.5 ? "ppr-missed" : "ppr-atsc";
                cell = '<span class="' + dc + '">' + cell + '</span>';
            }
            if (col.key === "Saved_Rs" && row.Saved_Rs !== null && row.Saved_Rs !== undefined) {
                var sc2 = row.Saved_Rs >= 0 ? "ppr-saved" : "ppr-missed";
                cell = '<span class="' + sc2 + '">' + cell + '</span>';
            }
            html += '<td>' + cell + '</td>';
        });
        html += '</tr>';
    });
    html += '</tbody></table>';
    var el = document.getElementById('ppr-table-area');
    if (el) el.innerHTML = html;
    return window.dash_clientside.no_update;
}
"""

_PPR_TOGGLE_JS = """
function(_) {
    window._pprToggle = function(encId, evt) {
        evt.stopPropagation();
        var id = decodeURIComponent(encId);
        var el = document.getElementById('ppr-toggle-signal');
        if (el) { el.value = id; el.dispatchEvent(new Event('input',{bubbles:true})); }
    };
    window._pprFilterState = {};
    window._pprToggleFilter = function(colKey, evt) {
        evt.stopPropagation();
        document.querySelectorAll('.ppr-filter-popup').forEach(function(p){p.remove();});
        var th = evt.currentTarget;
        var storeEl = document.getElementById('ppr-col-filters');
        var currentFilters = {};
        try { currentFilters = JSON.parse(storeEl ? storeEl.value : '{}') || {}; } catch(e) {}
        var checked = new Set(currentFilters[colKey] || []);
        var colIdx = ['Label','N_POs','N_Vendors','N_Plants','Qty_MT','Spend_Rs',
                      'Avg_Buy','Avg_SC','Delta_KG','Saved_Rs','Verdict'].indexOf(colKey);
        var vals = new Set();
        document.querySelectorAll('.ppr-table tbody tr').forEach(function(tr){
            var td = tr.querySelectorAll('td')[colIdx];
            if (td) { var txt = td.innerText.trim().replace(/[▼▶ ]/g,'').trim(); if(txt) vals.add(txt); }
        });
        var popup = document.createElement('div');
        popup.className = 'ppr-filter-popup';
        popup.style.top = th.offsetHeight + 'px';
        var inner = '<input type="text" class="ppr-filter-search" placeholder="Search…" oninput="this.nextSibling.querySelectorAll(\'label\').forEach(function(l){l.style.display=l.textContent.toLowerCase().includes(this.value.toLowerCase())?\'flex\':\'none\'},this)"><div class="ppr-filter-items">';
        Array.from(vals).sort().forEach(function(v){
            var ck = checked.has(v) ? 'checked' : '';
            inner += '<label><input type="checkbox" value="' + v + '" ' + ck + '> ' + v + '</label>';
        });
        inner += '</div><div class="ppr-filter-actions"><button onclick="this.closest(\'.ppr-filter-popup\').querySelectorAll(\'input[type=checkbox]\').forEach(function(c){c.checked=true})">All</button><button onclick="this.closest(\'.ppr-filter-popup\').querySelectorAll(\'input[type=checkbox]\').forEach(function(c){c.checked=false})">None</button><button onclick="window._pprApplyFilter(\'' + colKey + '\',this.closest(\'.ppr-filter-popup\'))">Apply</button></div>';
        popup.innerHTML = inner;
        th.style.position = 'relative';
        th.appendChild(popup);
        setTimeout(function(){
            document.addEventListener('click', function handler(e){
                if(!popup.contains(e.target)){popup.remove();document.removeEventListener('click',handler);}
            });
        },0);
    };
    window._pprApplyFilter = function(colKey, popup) {
        var checked = Array.from(popup.querySelectorAll('input[type=checkbox]:checked')).map(function(c){return c.value;});
        var storeEl = document.getElementById('ppr-col-filters-signal');
        if (storeEl) {
            storeEl.value = JSON.stringify({col: colKey, values: checked});
            storeEl.dispatchEvent(new Event('input',{bubbles:true}));
        }
        popup.remove();
    };
    return window.dash_clientside.no_update;
}
"""

# Render table HTML (pure clientside for speed)
@app.callback(
    Output("ppr-table-area", "children"),
    Input ("ppr-tree-store",       "data"),
    Input ("ppr-open-store",       "data"),
    Input ("ppr-col-filters",      "data"),
    Input ("ppr-scorecard-store",  "data"),
    Input ("ppr-sv-store",         "data"),
    Input ("ppr-sv-open-store",    "data"),
    Input ("ppr-sort-store",       "data"),
    prevent_initial_call=False,
)
def _ppr_render(tree, open_ids, col_filters, scorecard, sv_data, sv_open_ids, sort_store):
    sort_col = (sort_store or {}).get("col")
    sort_asc = (sort_store or {}).get("asc", True)
    # ── State→Vendor view ─────────────────────────────────────────────────────
    if sv_data:
        return _render_ppr_sv(sv_data, sv_open_ids or [], sort_col=sort_col, sort_asc=sort_asc)
    # ── Vendor scorecard mode ─────────────────────────────────────────────────
    if scorecard is not None and not tree:
        return _build_ppr_scorecard_table(scorecard, sort_col=sort_col, sort_asc=sort_asc)
    if not tree:
        return html.P("Run the analysis to see data.",
                      style={"color": "var(--text-muted)", "padding": "20px"})
    open_set = set(open_ids or [])
    filters  = col_filters or {}

    def parent_id(uid):
        parts = uid.split("::")
        return "::".join(parts[:-2]) if len(parts) > 2 else None

    id_set = set(r["_id"] for r in tree)
    has_children = set()
    for r in tree:
        pid = parent_id(r["_id"])
        if pid:
            has_children.add(pid)

    def passes_filter(row):
        for col_key, allowed in filters.items():
            if not allowed:
                continue
            v = str(row.get(col_key, "—") or "—")
            if v not in allowed:
                return False
        return True

    def is_visible(row):
        if row["level"] == 1:
            return passes_filter(row)
        pid = parent_id(row["_id"])
        while pid:
            if pid not in open_set:
                return False
            pid = parent_id(pid)
        return passes_filter(row)

    HIDE = {
        "ppr-l1": {"N_Plants"},
        "ppr-l2": {"N_Plants"},
        "ppr-l3": set(),
        "ppr-l4": {"N_Vendors", "N_Plants"},
        "ppr-l5": {"N_POs", "N_Vendors", "N_Plants"},
    }
    COLS = [
        ("Label",     "Name"),
        ("N_POs",     "# POs"),
        ("N_Vendors", "# Vendors"),
        ("N_Plants",  "# Plants"),
        ("Qty_MT",    "Qty (MT)"),
        ("Spend_Rs",  "Spend (₹)"),
        ("Avg_Buy",   "Avg Buy (₹/kg)"),
        ("Avg_SC",    "Avg SC (₹/kg)"),
        ("Delta_KG",  "Δ ₹/kg"),
        ("Saved_Rs",  "Saved (₹)"),
        ("Verdict",   "Verdict"),
    ]

    def fmt_num(v, dec=2, prefix=""):
        if v is None:
            return "—"
        try:
            v = float(v)
        except Exception:
            return str(v)
        if pd.isna(v):
            return "—"
        a = abs(v)
        if a >= 1e7:
            return f"{prefix}{v/1e7:.2f} Cr"
        if a >= 1e5:
            return f"{prefix}{v/1e5:.1f} L"
        return f"{prefix}{v:,.{dec}f}"

    def fmt_cell(key, row):
        v = row.get(key)
        if v is None:
            return "—"
        if key == "Label" or key == "Verdict":
            return str(v)
        if key == "Spend_Rs":
            return fmt_num(v, 0, "₹")
        if key == "Saved_Rs":
            try:
                fv = float(v)
                sign = "+" if fv >= 0 else ""
                return sign + fmt_num(v, 0, "₹")
            except Exception:
                return fmt_num(v, 0, "₹")
        if key == "Delta_KG":
            try:
                fv = float(v)
                sign = "+" if fv >= 0 else ""
                return sign + fmt_num(v, 2)
            except Exception:
                return fmt_num(v, 2)
        if key == "Qty_MT":
            return fmt_num(v, 3)
        return fmt_num(v, 2)

    # header — filter icon (▼) triggers popup; sort arrow shows active sort col
    header_cells = []
    for col_key, col_label in COLS:
        filter_active = "ppr-active-filter" if filters.get(col_key) else ""
        sort_active   = (sort_col == col_key)
        sort_arrow    = (" ↑" if sort_asc else " ↓") if sort_active else ""
        header_cells.append(
            html.Th(
                [html.Span(col_label,
                           style={"color":"var(--accent)" if sort_active else "inherit",
                                  "fontWeight":"700" if sort_active else "inherit"}),
                 html.Span(sort_arrow, style={"fontSize":"9px","color":"var(--accent)","marginLeft":"2px"}),
                 html.Span(" ▼", className="ppr-filter-icon")],
                className=filter_active,
                id={"role": "ppr-header", "col": col_key},
                n_clicks=0,
                style={"cursor": "pointer"},
            )
        )
    thead = html.Thead(html.Tr(header_cells))

    # ── Sort L2 groups (states / regions) by selected column ────────────────
    tree = _sort_tree_groups(tree, sort_col, sort_asc)

    # Rebuild body_rows after sort
    body_rows = []
    for row in tree:
        if not is_visible(row):
            continue
        hide_set = HIDE.get(row["row_class"], set())
        is_open = row["_id"] in open_set
        can_expand = row["_id"] in has_children

        cells = []
        for i, (col_key, _) in enumerate(COLS):
            if col_key in hide_set:
                cells.append(html.Td("—"))
                continue
            text = fmt_cell(col_key, row)
            content = []
            if i == 0:
                if can_expand:
                    icon = "▼" if is_open else "▶"
                    content.append(html.Span(icon, className="ppr-toggle",
                                             id={"role":"ppr-toggle","uid":row["_id"]}, n_clicks=0))
                else:
                    content.append(html.Span(" ", className="ppr-toggle"))
            cls = ""
            if col_key == "Verdict":
                cls = row.get("_vcls","")
            elif col_key == "Delta_KG" and row.get("Delta_KG") is not None:
                d = row["Delta_KG"]
                cls = "ppr-saved" if d > 0.5 else "ppr-missed" if d < -0.5 else "ppr-atsc"
            elif col_key == "Saved_Rs" and row.get("Saved_Rs") is not None:
                cls = "ppr-saved" if row["Saved_Rs"] >= 0 else "ppr-missed"
            content.append(html.Span(text, className=cls) if cls else text)
            cells.append(html.Td(content))
        body_rows.append(html.Tr(cells, className=row["row_class"]))

    table   = html.Table([thead, html.Tbody(body_rows)], className="ppr-table")
    sort_ui = _sort_bar(sort_col, sort_asc, _TREE_SORT_COLS, label="Sort groups by:")
    return html.Div([sort_ui, table])



@app.callback(
    Output("ppr-sort-store", "data"),
    Input ({"role": "ppr-sort-btn", "col": ALL}, "n_clicks"),
    Input ("ppr-view-mode", "value"),
    State ("ppr-sort-store", "data"),
    prevent_initial_call=True,
)
def _ppr_sort_click(n_list, view_mode, cur):
    triggered = ctx.triggered_id
    # Reset sort when view mode changes
    if triggered == "ppr-view-mode":
        return {"col": None, "asc": True}
    if not triggered or triggered.get("role") != "ppr-sort-btn":
        raise PreventUpdate
    if not any(n for n in (n_list or []) if n):
        raise PreventUpdate
    col = triggered["col"]
    cur = cur or {"col": None, "asc": True}
    # Same col → toggle direction; new col → default asc (except Delta/Saved → desc first)
    if cur["col"] == col:
        return {"col": col, "asc": not cur["asc"]}
    default_asc = col not in ("Delta", "Saved", "Spend", "Saved_Rs", "Delta_KG", "Saved_Rs")
    return {"col": col, "asc": default_asc}

# Click handler for expand/collapse via pattern-matching IDs
@app.callback(
    Output("ppr-open-store", "data", allow_duplicate=True),
    Input ({"role": "ppr-toggle", "uid": ALL}, "n_clicks"),
    State ("ppr-open-store", "data"),
    State ({"role": "ppr-toggle", "uid": ALL}, "id"),
    prevent_initial_call=True,
)
def _ppr_click_toggle(clicks_list, open_ids, ids_list):
    import dash
    ctx = dash.callback_context
    if not ctx.triggered or not any(clicks_list):
        return open_ids or []
    trig = ctx.triggered[0]["prop_id"]
    if not trig or trig == ".":
        return open_ids or []
    import json as _j
    try:
        comp_id = _j.loads(trig.split(".")[0])
        uid = comp_id.get("uid")
    except Exception:
        return open_ids or []
    if not uid:
        return open_ids or []
    open_set = set(open_ids or [])
    if uid in open_set:
        open_set.discard(uid)
    else:
        open_set.add(uid)
    return list(open_set)


# Register JS helpers once on page load
app.clientside_callback(
    _PPR_TOGGLE_JS,
    Output("ppr-status", "data-js-init"),
    Input ("ppr-tree-store", "id"),
)


# CSV Export — flatten visible tree rows to a CSV
@app.callback(
    Output("ppr-download",   "data"),
    Input ("ppr-export-btn", "n_clicks"),
    State ("ppr-tree-store", "data"),
    State ("ppr-open-store", "data"),
    State ("ppr-col-filters","data"),
    prevent_initial_call=True,
)
def _ppr_export(_n, tree, open_ids, col_filters):
    if not tree:
        return dash.no_update
    open_set = set(open_ids or [])
    filters  = col_filters or {}

    def parent_id(uid):
        parts = uid.split("::")
        return "::".join(parts[:-2]) if len(parts) > 2 else None

    def is_visible(row):
        if row["level"] == 1:
            return True
        pid = parent_id(row["_id"])
        while pid:
            if pid not in open_set:
                return False
            pid = parent_id(pid)
        return True

    def passes_filter(row):
        for col_key, allowed in filters.items():
            if not allowed:
                continue
            v = str(row.get(col_key, "") or "—")
            if v not in allowed:
                return False
        return True

    import re
    def _clean(text):
        """Remove emoji and strip whitespace for clean CSV output."""
        if text is None:
            return ""
        # Remove emoji / non-BMP unicode, then strip leading symbols/spaces
        text = re.sub(r"[^\x00-\x7F\u0900-\u097F\u20B9]+", "", str(text))
        return text.strip(" –-·")

    def _int(v):
        try: return int(v) if v is not None else ""
        except: return ""

    def _float(v):
        try: return round(float(v), 2) if v is not None else ""
        except: return ""

    level_names = {1: "Global", 2: "State", 3: "Cluster", 4: "Plant", 5: "Vendor", 6: "Material", 7: "PO"}
    export_rows = []
    for row in tree:
        if is_visible(row) and passes_filter(row):
            export_rows.append({
                "Level":      level_names.get(row["level"], str(row["level"])),
                "Name":       _clean(row["Label"]),
                "N_POs":      _int(row.get("N_POs")),
                "N_Vendors":  _int(row.get("N_Vendors")),
                "N_Plants":   _int(row.get("N_Plants")),
                "Qty_MT":     _float(row.get("Qty_MT")),
                "Spend_Rs":   _float(row.get("Spend_Rs")),
                "Avg_Buy":    _float(row.get("Avg_Buy")),
                "Avg_SC":     _float(row.get("Avg_SC")),
                "Delta_per_kg": _float(row.get("Delta_KG")),
                "Saved_Rs":   _float(row.get("Saved_Rs")),
                "Verdict":    _clean(row.get("Verdict")),
            })

    if not export_rows:
        return dash.no_update
    out_df = pd.DataFrame(export_rows)
    return dcc.send_data_frame(out_df.to_csv, "post_purchase_review.csv", index=False)


# ── Inject PPR CSS into the app ───────────────────────────────────────────────
# We append it to the existing inline <style> block by patching app.index_string.
# This is safe because it fires at import time, before app.run().
if PPR_CSS not in app.index_string:
    app.index_string = app.index_string.replace(
        "</style>",
        PPR_CSS + "\n</style>",
        1,
    )



@app.callback(
    Output("ppr-lazy-mount", "children"),
    Input("ppr-lazy-mount",  "id"),
)
def _ppr_mount(_):
    return tab_ppr_layout()

# ─────────────────────────────────────────────────────────────────────────────
# COVERAGE TRACKER — callbacks
# ─────────────────────────────────────────────────────────────────────────────

@app.callback(
    Output("cov-tree-store",      "data"),
    Output("cov-status",          "children"),
    Output("cov-open-store",      "data"),
    Output("cov-threshold-store", "data"),
    Output("cov-alert-banner",    "children"),
    Input ("cov-run-btn",    "n_clicks"),
    State ("cov-sort-radio", "value"),
    State ("cov-threshold",  "value"),
    State ("cov-hide-zero",  "value"),
    State ("cov-view-toggle","value"),
    prevent_initial_call=True,
)
def _cov_run(_n, sort_by, threshold, hide_zero, view_mode):
    df = _build_cov_base_fixed()
    if df.empty:
        return [], "⚠️ No consumption data found for Nov 25 – Apr 26.", [], threshold or 7, None
    if hide_zero and "hide" in hide_zero:
        df = df[df["Per Day Cons"].notna() & (df["Per Day Cons"] > 0)]
    if df.empty:
        return [], "⚠️ All rows filtered out (zero Per Day Cons).", [], threshold or 7, None
    tree = _build_cov_region_tree(df) if view_mode == "region" else _build_cov_tree(df, sort_by or "cov_asc")
    all_plant_ids = [r["_id"] for r in tree if r["level"] == 1]
    thr = threshold or 7

    # Build alert banner: plants with ANY material below threshold
    alert_rows = df[df["Coverage Days"] < thr].copy()
    if not alert_rows.empty:
        plant_groups = alert_rows.groupby("Plant").apply(
            lambda g: [(row["Material"], round(row["Coverage Days"], 1))
                       for _, row in g.iterrows()]
        ).to_dict()
        chips = []
        for plant, mats in sorted(plant_groups.items(),
                                  key=lambda x: min(m[1] for m in x[1])):
            worst = min(m[1] for m in mats)
            chips.append(html.Div([
                html.Span(f"🏭 {plant}", style={
                    "fontWeight": "700", "fontSize": "13px",
                    "color": "var(--danger)", "marginRight": "6px"}),
                html.Span(
                    " · ".join(f"{m}: {d}d" for m, d in sorted(mats, key=lambda x: x[1])),
                    style={"fontSize": "12px", "color": "var(--text-muted)"}),
            ], style={
                "padding": "8px 14px",
                "background": "var(--danger-bg)",
                "border": "1px solid var(--danger)",
                "borderRadius": "10px",
                "marginBottom": "6px",
            }))
        banner = html.Div([
            html.Div([
                html.Span("🚨", style={"fontSize": "16px", "marginRight": "8px"}),
                html.Span(
                    f"{len(plant_groups)} plant(s) have coverage below {thr} days — "
                    "send RFQs today",
                    style={"fontWeight": "700", "fontSize": "13px",
                           "color": "var(--danger)"}),
            ], style={"marginBottom": "10px"}),
            html.Div(chips, style={"display": "flex", "flexWrap": "wrap", "gap": "8px"}),
        ], style={
            "padding": "14px 18px",
            "background": "var(--danger-bg)",
            "border": "2px solid var(--danger)",
            "borderRadius": "var(--radius)",
            "marginBottom": "12px",
        })
    else:
        banner = html.Div([
            html.Span("✅ ", style={"fontSize": "16px"}),
            html.Span(f"All plants above {thr}-day coverage threshold.",
                      style={"fontSize": "13px", "color": "var(--success)",
                             "fontWeight": "600"}),
        ], style={
            "padding": "10px 16px",
            "background": "var(--success-bg)",
            "border": "1px solid var(--success)",
            "borderRadius": "var(--radius-sm)",
            "marginBottom": "10px",
        })

    return (tree,
            f"✅ Avg Demand ({_6M_RANGE_LABEL}) — {len(df)} material rows across {df['Plant'].nunique()} plants.",
            all_plant_ids, thr, banner)


@app.callback(
    Output("t1-cov-plants", "children"),
    Input ("cov-selected-plants", "data"),
)
def _t1_cov_panel(plants):
    if not plants:
        return None
    pills = [html.Span(p, style={
        "background":"rgba(96,148,255,0.13)","border":"1px solid rgba(96,148,255,0.32)",
        "borderRadius":"20px","padding":"4px 12px","fontSize":"12px",
        "color":"var(--accent)","fontWeight":"600","letterSpacing":"0.3px"
    }) for p in plants]
    return html.Div([
        html.Span("📦 From Coverage Tracker: ", style={"fontSize":"12px","color":"var(--text-muted)","marginRight":"6px","flexShrink":"0"}),
        html.Div(pills, style={"display":"flex","flexWrap":"wrap","gap":"6px"}),
    ], className="card", style={
        "display":"flex","alignItems":"center","padding":"10px 16px","flexWrap":"wrap","gap":"6px",
        "borderColor":"rgba(96,148,255,0.25)","background":"rgba(96,148,255,0.04)"
    })


@app.callback(
    Output("cov-selected-plants", "data"),
    Input ({"role":"cov-plant-row","plant": ALL}, "n_clicks"),
    State ("cov-selected-plants", "data"),
    prevent_initial_call=True,
)
def _cov_plant_row_click(_, selected):
    triggered = ctx.triggered_id
    if not triggered: raise PreventUpdate
    plant = triggered["plant"]
    selected = list(selected or [])
    if plant in selected: selected.remove(plant)
    else: selected.append(plant)
    return selected


@app.callback(
    Output("cov-table-area", "children"),
    Input ("cov-tree-store", "data"),
    Input ("cov-open-store", "data"),
    Input ("cov-view-toggle","value"),
    Input ("cov-selected-plants", "data"),
    Input ("cov-search",    "value"),
)
def _cov_render(tree, open_ids, view_mode, selected_plants, search_q):
    search_q = (search_q or "").strip().lower()
    # ── Vendor SOB view ──────────────────────────────────────────────────────
    if view_mode == "vendor":
        sob_df = _build_vendor_sob_table()
        # Hide vendors with 0 pending PO
        if not sob_df.empty:
            sob_df = sob_df[sob_df["Pending_PO_MT"] > 0].reset_index(drop=True)
        # Apply search filter
        if search_q and not sob_df.empty:
            mask = (
                sob_df["Vendor_ID"].astype(str).str.lower().str.contains(search_q, na=False) |
                sob_df["Vendor_Name"].astype(str).str.lower().str.contains(search_q, na=False)
            )
            sob_df = sob_df[mask].reset_index(drop=True)
        if sob_df.empty:
            return html.Div("No vendors with pending POs.",
                            style={"padding": "24px", "color": "var(--text-muted)"})
        def _cov_color_v(days):
            if days >= 45: return "#22c55e"
            if days >= 20: return "#f59e0b"
            return "#ef4444"
        _th = lambda txt: html.Th(txt, style={
            "padding":"8px 10px","textAlign":"right" if txt != "Vendor ID" and txt != "Vendor Name" else "left",
            "color":"var(--text-muted)","fontSize":"11px","fontWeight":"700",
            "textTransform":"uppercase","borderBottom":"2px solid var(--border)",
            "whiteSpace":"nowrap"})
        thead_v = html.Thead(html.Tr([
            _th("Vendor ID"), _th("Vendor Name"),
            _th("Avg Monthly GRN (MT)"), _th("Pending PO (MT)"), _th("Coverage Days"),
        ]))
        body_rows_v = []
        _td = {"padding":"7px 10px","borderBottom":"1px solid var(--border)"}
        for _, row in sob_df.iterrows():
            cdays = row["Coverage_Days"]
            col   = _cov_color_v(cdays)
            body_rows_v.append(html.Tr([
                html.Td(html.Strong(str(row["Vendor_ID"])), style=_td),
                html.Td(str(row["Vendor_Name"] or "—"), style={**_td,"color":"var(--text-muted)","fontSize":"12px"}),
                html.Td(f"{row['Avg_Monthly_MT']:.1f}" if row["Avg_Monthly_MT"] else "—",
                        style={**_td,"textAlign":"right","fontFeatureSettings":"'tnum'"}),
                html.Td(f"{row['Pending_PO_MT']:.1f}" if row["Pending_PO_MT"] else "—",
                        style={**_td,"textAlign":"right",
                               "color":"#d97706" if row["Pending_PO_MT"] > 0 else "var(--text-muted)",
                               "fontWeight":"600","fontFeatureSettings":"'tnum'"}),
                html.Td(
                    html.Span(f"{cdays}d", style={"background":col,"color":"#fff",
                              "padding":"2px 10px","borderRadius":"10px","fontWeight":"700","fontSize":"12px"}),
                    style={**_td,"textAlign":"right"}),
            ]))
        return html.Div([
            html.Div([
                html.Span("🏢 Vendor-wise SOB Coverage  ·  ",
                          style={"fontWeight":"700","fontSize":"13px","color":"var(--text)"}),
                html.Span(f"Pending PO ÷ (Avg Monthly GRN {_SOB_RANGE_LABEL} / 25 days)  ·  Green ≥45d  Amber ≥20d  Red <20d",
                          style={"fontSize":"12px","color":"var(--text-muted)"}),
            ], style={"marginBottom":"10px"}),
            html.Div(
                html.Table([thead_v, html.Tbody(body_rows_v)], className="cov-table"),
                style={"overflowY":"auto","overflowX":"auto","maxHeight":"75vh"},
            ),
        ])

    # ── Material view (original) ─────────────────────────────────────────────
    if not tree:
        return html.Div("Click ▶ Load / Refresh to build the tracker.",
                        style={"padding": "24px", "color": "var(--text-muted)"})

    open_set = set(open_ids or [])

    # ── Apply search: mark matching IDs and auto-expand parents ──────────────
    if search_q:
        matching_ids = set()
        for row in tree:
            label_str = str(row.get("Label","")).lower()
            if search_q in label_str:
                matching_ids.add(row["_id"])
                # auto-expand ancestors
                parts = row["_id"].split("::")
                for i in range(1, len(parts)):
                    matching_ids.add("::".join(parts[:i]))
        # expand ancestors of matches
        open_set = open_set | matching_ids
    else:
        matching_ids = None

    def parent_id(uid):
        parts = uid.split("::")
        return "::".join(parts[:-1]) if len(parts) > 1 else None

    def is_visible(row):
        if row["level"] == 1:
            if matching_ids is not None:
                return row["_id"] in matching_ids or any(
                    m.startswith(row["_id"]) for m in matching_ids
                )
            return True
        pid = parent_id(row["_id"])
        while pid:
            if pid not in open_set: return False
            pid = parent_id(pid)
        if matching_ids is not None:
            return row["_id"] in matching_ids or any(
                m.startswith(row["_id"]) for m in matching_ids
            )
        return True

    level_cls = {1: "cov-l1", 2: "cov-l2", 3: "cov-l3", 4: "cov-l4", 5: "cov-l5", 6: "cov-l6"}
    thead = html.Thead(html.Tr([html.Th(label) for _, label in COV_COLUMNS]))
    body_rows = []

    for row in tree:
        if not is_visible(row): continue
        lvl   = row["level"]
        uid   = row["_id"]
        is_plant = lvl == 1 and not row["_id"].startswith("CORP")
        has_children = row.get("has_children") or any(
            r["_id"].startswith(uid + "::") and r["level"] == lvl + 1
            for r in tree
        )
        is_open = uid in open_set
        sel_set = set(selected_plants or [])
        is_sel = is_plant and uid in sel_set
        cells = []
        for i, (col_key, _) in enumerate(COV_COLUMNS):
            val = row.get(col_key, "")
            if is_plant and i > 0:
                cells.append(html.Td(""))
                continue
            if i == 0:
                parts = []
                indent = {"paddingLeft": f"{(lvl-1)*18}px"} if lvl > 1 else {}
                if is_plant:
                    parts.append(html.Span(
                        "✓" if is_sel else "○",
                        style={
                            "display":"inline-flex","alignItems":"center","justifyContent":"center",
                            "width":"18px","height":"18px","borderRadius":"4px","marginRight":"8px",
                            "fontSize":"11px","fontWeight":"700","flexShrink":"0",
                            "background":"var(--accent)" if is_sel else "transparent",
                            "border":"2px solid " + ("var(--accent)" if is_sel else "rgba(96,148,255,0.4)"),
                            "color":"#fff" if is_sel else "rgba(96,148,255,0.5)",
                        }
                    ))
                if has_children:
                    parts.append(html.Span(
                        "▼" if is_open else "▶",
                        className="cov-toggle",
                        id={"role": "cov-toggle", "uid": uid},
                        n_clicks=0,
                    ))
                else:
                    parts.append(html.Span("  ", className="cov-toggle"))
                parts.append(str(val) if val else "")
                cells.append(html.Td(parts, style={"display":"flex","alignItems":"center",**indent}))
            elif col_key == "Covered Till" and val != "" and val is not None:
                if lvl == 2:
                    badge = html.Span(val, className="cov-badge",
                                      style={"background": row.get("_color","#6b7280")})
                    cells.append(html.Td(badge))
                else:
                    cells.append(html.Td(str(val), style={"fontSize":"12px","color":"var(--text-muted)"}))
            elif col_key == "Balance To Buy" and val != "" and val is not None:
                color = "#ef4444" if float(val) > 0 else "#22c55e"
                cells.append(html.Td(
                    html.Span(f"{val:,.0f}", style={"color": color, "fontWeight": 600})
                ))
            else:
                cells.append(html.Td(f"{val:,.1f}" if isinstance(val, float) else (str(val) if val else "")))

        body_rows.append(html.Tr(
            cells,
            className=level_cls.get(lvl, "cov-l3"),
            id={"role":"cov-plant-row","plant":uid} if is_plant else {},
            n_clicks=0 if is_plant else None,
            style={
                "cursor":"pointer",
                "background":"rgba(96,148,255,0.10)" if is_sel else "",
            } if is_plant else {},
        ))

    return html.Div(
        html.Table([thead, html.Tbody(body_rows)], className="cov-table"),
        style={"overflowY": "auto", "overflowX": "auto", "maxHeight": "75vh"},
    )


@app.callback(
    Output("cov-open-store", "data"),
    Input ({"role": "cov-toggle", "uid": ALL}, "n_clicks"),
    State ("cov-open-store", "data"),
    State ({"role": "cov-toggle", "uid": ALL}, "id"),
    prevent_initial_call=True,
)
def _cov_toggle(clicks, open_ids, ids_list):
    import dash as _dash, json as _j
    ctx = _dash.callback_context
    if not ctx.triggered or not any(clicks): return open_ids or []
    trig = ctx.triggered[0]["prop_id"]
    try:
        uid = _j.loads(trig.split(".")[0]).get("uid")
    except Exception:
        return open_ids or []
    open_set = set(open_ids or [])
    open_set.discard(uid) if uid in open_set else open_set.add(uid)
    return list(open_set)


@app.callback(
    Output("cov-download", "data"),
    Input ("cov-export-btn", "n_clicks"),
    State ("cov-tree-store", "data"),
    State ("cov-open-store", "data"),
    prevent_initial_call=True,
)
def _cov_export(_n, tree, open_ids):
    if not tree: return dash.no_update
    open_set = set(open_ids or [])

    def parent_id(uid):
        parts = uid.split("::")
        return "::".join(parts[:-1]) if len(parts) > 1 else None

    def is_visible(row):
        if row["level"] == 1: return True
        pid = parent_id(row["_id"])
        while pid:
            if pid not in open_set: return False
            pid = parent_id(pid)
        return True

    level_names = {1: "Plant", 2: "Material"}
    out = []
    for row in tree:
        if is_visible(row):
            out.append({
                "Level":            level_names.get(row["level"], ""),
                "Name":             row["Label"],
                "State":            row.get("State", ""),
                "Plant":            row.get("Plant", ""),
                "Material":         row.get("Material", ""),
                "Category":         row.get("Material Category", ""),
                "Avg Cons (Kg/MT)": row.get("Monthly Avg Cons", ""),
                "Open PO (Kg)":     row.get("Open PO", ""),
                "Per Day (Kg)":     row.get("Per Day Cons", ""),
                "Coverage Days":    row.get("Avg Coverage Days", ""),
                "Balance To Buy":   row.get("Balance To Buy", ""),
            })
    return dcc.send_data_frame(pd.DataFrame(out).to_csv, "coverage_tracker.csv", index=False)


# Inject coverage CSS
if COV_CSS not in app.index_string:
    app.index_string = app.index_string.replace("</style>", COV_CSS + "\n</style>", 1)

# Inject planner CSS
if PLANNER_CSS not in app.index_string:
    app.index_string = app.index_string.replace("</style>", PLANNER_CSS + "\n</style>", 1)



def _build_sc_volume_data(scope_mode, scope_val, material, start, end, gran, agg_by="total"):
    plants = get_plants_in_scope(scope_mode, scope_val)
    if not plants:
        return pd.DataFrame(), None
    start_dt, end_dt = pd.to_datetime(start), pd.to_datetime(end)
    sap = sap_dump_df.copy()
    sap["Plant"]    = sap["Plant"].astype(str).str.strip()
    sap["Material"] = sap["Material"].astype(str).str.strip()
    sap["Vendor_ID"]= sap["Vendor_ID"].astype(str).str.strip()
    sap["Date"]     = sap["_Date_norm"]
    sap = sap[
        sap["Plant"].isin(plants) &
        (sap["Date"] >= start_dt) & (sap["Date"] <= end_dt) &
        sap["Order Quantity"].notna() & (sap["Order Quantity"] > 0) &
        sap["Net Price"].notna()      & (sap["Net Price"] > 0)
    ]
    if material and material != ALL_OPT:
        sap = sap[sap["Material"] == str(material).strip()]
    if sap.empty:
        return pd.DataFrame(), None
    vm = vendor_master[["Vendor_ID","Vendor_Cluster_Key","Bran_Key"]].copy()
    vm["Vendor_ID"] = vm["Vendor_ID"].astype(str)
    vm = vm.rename(columns={"Vendor_Cluster_Key":"V_Wheat_Key","Bran_Key":"V_Bran_Key"})
    sap = sap.merge(vm, on="Vendor_ID", how="left")
    fd = freight_data.copy()
    fd["Plant_ID"]  = fd["Plant_ID"].astype(str)
    fd["Vendor_ID"] = fd["Vendor_ID"].astype(str)
    fd = fd[fd["Freight_Rate_Per_KG"] > 0]
    sap = sap.merge(fd[["Plant_ID","Vendor_ID","Freight_Rate_Per_KG"]],
                    left_on=["Plant","Vendor_ID"], right_on=["Plant_ID","Vendor_ID"], how="left")
    sap["Freight_Rate_Per_KG"] = sap["Freight_Rate_Per_KG"].fillna(0)
    w = wheat_df[(wheat_df["Date"] >= start_dt) & (wheat_df["Date"] <= end_dt) & (wheat_df["Price"] > 0)]
    b = bran_df [(bran_df ["Date"] >= start_dt) & (bran_df ["Date"] <= end_dt) & (bran_df ["Price"] > 0)]
    w_k = w[["Date","Cluster_Key","Price"]].rename(columns={"Cluster_Key":"V_Wheat_Key","Price":"W_Price"})
    b_k = b[["Date","Cluster_Key","Price"]].rename(columns={"Cluster_Key":"V_Bran_Key", "Price":"B_Price"})
    sap = sap.merge(w_k, on=["Date","V_Wheat_Key"], how="left")
    sap = sap.merge(b_k, on=["Date","V_Bran_Key"],  how="left")
    sap["SC"]     = ((sap["W_Price"] - 0.28*sap["B_Price"] + 1.00) / 0.72 + sap["Freight_Rate_Per_KG"])
    sap["Qty_MT"] = sap["Order Quantity"] / 1000
    sap["Spend"]  = sap["Net Price"] * sap["Order Quantity"]
    if gran == "daily":
        sap["Period_dt"] = sap["Date"]
        sap["Period"]    = sap["Date"].dt.strftime("%d %b %y")
    elif gran == "weekly":
        sap["Period_dt"] = sap["Date"].dt.to_period("W-SUN").dt.start_time
        sap["Period"]    = sap["Period_dt"].dt.strftime("W/E %d %b")
    else:
        sap["Period_dt"] = sap["Date"].dt.to_period("M").dt.start_time
        sap["Period"]    = sap["Date"].dt.strftime("%b-%y")
    grp = sap.groupby(["Period","Period_dt"], as_index=False).agg(
        Vol_MT  =("Qty_MT","sum"),
        Spend   =("Spend","sum"),
        SC_Num  =("SC",   lambda x: (x * sap.loc[x.index,"Qty_MT"]).sum()),
        SC_Denom=("Qty_MT",lambda x: x[sap.loc[x.index,"SC"].notna()].sum()),
        N_POs   =("Net Price","count"),
    ).sort_values("Period_dt").reset_index(drop=True)
    grp["Avg_Buy"]   = grp["Spend"] / (grp["Vol_MT"] * 1000)
    grp["Avg_SC"]    = grp["SC_Num"] / grp["SC_Denom"].replace(0, float("nan"))
    grp["SC_Smooth"] = grp["Avg_SC"].rolling(3, min_periods=1, center=True).mean()

    # ── Average Maida CMP per period ─────────────────────────────────────────
    # Get maida clusters for the plants + material in scope
    _bs_filt = base_sheet[base_sheet["Plant"].astype(str).isin(plants)]
    if material and material != ALL_OPT:
        _bs_filt = _bs_filt[_bs_filt["Material"].astype(str) == str(material).strip()]
    _m_keys = _bs_filt["Maida_Cluster_Key"].dropna().unique().tolist()
    _deltas  = _bs_filt[["Maida_Cluster_Key","Delta"]].dropna().copy()
    _m_df   = maida_df[
        (maida_df["Date"] >= start_dt) & (maida_df["Date"] <= end_dt) &
        (maida_df["Cluster_Key"].isin(_m_keys)) & (maida_df["Price"] > 0)
    ].copy()
    if not _m_df.empty and not _deltas.empty:
        _m_df = _m_df.merge(_deltas.rename(columns={"Maida_Cluster_Key":"Cluster_Key"}),
                             on="Cluster_Key", how="left")
        _m_df["Delta"] = _m_df["Delta"].fillna(0)
        _m_df["CMP"]   = _m_df["Price"] + _m_df["Delta"]
        if gran == "daily":
            _m_df["Period_dt"] = _m_df["Date"]
            _m_df["Period"]    = _m_df["Date"].dt.strftime("%d %b %y")
        elif gran == "weekly":
            _m_df["Period_dt"] = _m_df["Date"].dt.to_period("W-SUN").dt.start_time
            _m_df["Period"]    = _m_df["Period_dt"].dt.strftime("W/E %d %b")
        else:
            _m_df["Period_dt"] = _m_df["Date"].dt.to_period("M").dt.start_time
            _m_df["Period"]    = _m_df["Date"].dt.strftime("%b-%y")
        cmp_grp = _m_df.groupby(["Period","Period_dt"], as_index=False)["CMP"].mean()
        grp = grp.merge(cmp_grp, on=["Period","Period_dt"], how="left")
    else:
        grp["CMP"] = float("nan")

    return grp, None


@app.callback(
    Output({"tab":"scvol","role":"material"},"options"),
    Output({"tab":"scvol","role":"material"},"value"),
    Input ({"tab":"scvol","role":"scope-mode"},      "value"),
    Input ({"tab":"scvol","role":"selection-value"}, "value"),
    State ({"tab":"scvol","role":"material"}, "value"),
    prevent_initial_call=False,
)
def _scvol_materials(scope_mode, scope_value, cur_m):
    plants    = get_plants_in_scope(scope_mode, scope_value)
    materials = materials_for_plants(plants)
    if not materials:
        return [], None
    opts = [{"label":m,"value":m} for m in materials]
    return opts, (cur_m if cur_m in materials else materials[0])


@app.callback(
    Output("scvol-chart",  "figure"),
    Output("scvol-kpis",   "children"),
    Output("scvol-status", "children"),
    Output("scvol-region", "children"),
    Input ("scvol-run",    "n_clicks"),
    Input ("scvol-init",   "n_intervals"),
    Input ("theme-store",  "data"),
    State ({"tab":"scvol","role":"scope-mode"},      "value"),
    State ({"tab":"scvol","role":"selection-value"}, "value"),
    State ({"tab":"scvol","role":"material"},        "value"),
    State ("scvol-start",  "date"),
    State ("scvol-end",    "date"),
    State ("scvol-gran",   "value"),
    State ("scvol-agg",    "value"),
    State ("scvol-sort-by","value"),
    prevent_initial_call=False,
)
def _run_scvol(_n, _init, theme, scope_mode, scope_val, material, start, end, gran, agg_by, sort_by):
    theme = theme or "dark"
    is_dark = (theme == "dark")
    t_text = "#f9fafb" if is_dark else "#0f172a"
    t_muted = "#9ca3af" if is_dark else "#64748b"
    t_grid = "rgba(255,255,255,0.06)" if is_dark else "rgba(0,0,0,0.06)"
    
    agg_by = agg_by or "total"
    sort_by = sort_by or "chron"
    df, detail_df = _build_sc_volume_data(scope_mode, scope_val, material, start, end, gran, agg_by)
    empty_fig = go.Figure()
    empty_fig.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=t_muted), height=520,
        annotations=[dict(text="No data — check filters", showarrow=False,
                         font=dict(size=14, color=t_muted), xref="paper", yref="paper", x=0.5, y=0.5)])
    # ── Region badge ──────────────────────────────────────────────────────────
    _scope_icons = {"plant":"🏭","state":"🗺️","cluster":"🔷","global":"🌐"}
    _scope_label = {"plant":"Plant","state":"State","cluster":"Cluster","global":"All India"}
    region_label = scope_val if scope_mode != "global" else "All India"
    region_badge = html.Div([
        html.Span(_scope_icons.get(scope_mode,"📍") + " " + _scope_label.get(scope_mode,""),
                  style={"fontSize":"11px","color":"var(--text-muted)","marginRight":"6px"}),
        html.Span(str(region_label or "—"),
                  style={"fontSize":"13px","fontWeight":"600","color":"var(--accent)","letterSpacing":"0.4px"}),
        html.Span(f" · {material or 'All materials'}" if material else "",
                  style={"fontSize":"12px","color":"var(--text-muted)","marginLeft":"4px"}),
    ], style={
        "background":"rgba(96,148,255,0.08)","border":"1px solid rgba(96,148,255,0.18)",
        "borderRadius":"8px","padding":"7px 14px","display":"inline-flex",
        "alignItems":"center","marginBottom":"4px"
    })
    if df.empty:
        return empty_fig, html.Div(), "⚠️ No purchase data found.", region_badge
    # ── Apply bar sort ────────────────────────────────────────────────────────
    _sort_map = {
        "vol_asc":  ("Vol_MT",   True),
        "vol_desc": ("Vol_MT",   False),
        "buy_asc":  ("Avg_Buy",  True),
        "buy_desc": ("Avg_Buy",  False),
        "sc_asc":   ("Avg_SC",   True),
        "sc_desc":  ("Avg_SC",   False),
    }
    if sort_by in _sort_map:
        _scol, _sasc = _sort_map[sort_by]
        df = df.sort_values(_scol, ascending=_sasc, na_position="last").reset_index(drop=True)
    # else "chron" → keep existing Period_dt order (already sorted)
    total_mt   = df["Vol_MT"].sum()
    overall_sc = (df["Avg_SC"] * df["Vol_MT"]).sum() / df["Vol_MT"].sum()
    overall_bp = (df["Avg_Buy"]* df["Vol_MT"]).sum() / df["Vol_MT"].sum()
    delta      = overall_sc - overall_bp
    best_sc    = df.loc[df["Avg_SC"].idxmin(), "Period"] if df["Avg_SC"].notna().any() else "—"

    # ── Buying efficiency vs CMP ──────────────────────────────────────────────
    cmp_valid = df["CMP"].dropna() if "CMP" in df.columns else pd.Series(dtype=float)
    if not cmp_valid.empty and total_mt > 0:
        overall_cmp = float((df["CMP"].fillna(cmp_valid.mean()) * df["Vol_MT"]).sum() / total_mt)
        buy_vs_cmp  = overall_bp - overall_cmp          # negative = bought below CMP (good)
        buy_pct     = (overall_cmp - overall_bp) / overall_cmp * 100 if overall_cmp else 0
        buy_eff_good = buy_vs_cmp < 0
        cmp_kpi_vals = (overall_cmp, buy_vs_cmp, buy_pct, buy_eff_good)
    else:
        overall_cmp = None
        cmp_kpi_vals = None

    VAL  = t_text      # always matches theme — dark text on light, light on dark
    GOOD = "#16a34a"   # deeper green — visible on both themes
    BAD  = "#dc2626"   # deeper red — visible on both themes

    def _k(label, val, sub="", color=VAL):
        return html.Div([
            html.Div(label, style={"fontSize":"10px","color": t_muted,
                                   "textTransform":"uppercase","letterSpacing":".06em",
                                   "fontWeight":"700","marginBottom":"4px"}),
            html.Div(val,   style={"fontSize":"16px","fontWeight":"700","color":color,
                                   "fontFeatureSettings":"'tnum'","lineHeight":"1.2"}),
            html.Div(sub,   style={"fontSize":"10px","color": t_muted,"marginTop":"3px"}) if sub else None,
        ], style={"background":"var(--glass)","border":"1px solid var(--border)",
                  "borderRadius":"10px","padding":"10px 14px","flex":"1","minWidth":"120px"})

    kpi_items = [
        _k("Total Volume",    f"{total_mt:,.1f} MT"),
        _k("Avg Should-Cost", f"₹{overall_sc:.2f}/kg", f"Best: {best_sc}"),
        _k("Avg Buying Price",f"₹{overall_bp:.2f}/kg"),
        _k("SC vs Buying",
           f"{'▲' if delta>0 else '▼'} ₹{abs(delta):.2f}/kg",
           "SC above buy = saved" if delta>0 else "Overpaid vs SC",
           color=GOOD if delta>0 else BAD),
    ]
    if cmp_kpi_vals:
        overall_cmp, buy_vs_cmp, buy_pct, buy_eff_good = cmp_kpi_vals
        kpi_items += [
            _k("Maida CMP", f"₹{overall_cmp:.2f}/kg"),
            _k("Buying vs CMP",
               f"{buy_vs_cmp:+.2f}/kg",
               f"{abs(buy_pct):.1f}% {'below' if buy_eff_good else 'above'} CMP",
               color=GOOD if buy_eff_good else BAD),
        ]
    kpis = html.Div(kpi_items, style={"display":"flex","flexWrap":"wrap","gap":"8px","marginBottom":"12px"})
    fig = make_subplots(specs=[[{"secondary_y":True}]])
    # ── Bar trace (always aggregated) ──────────────────────────────────────────
    fig.add_trace(go.Bar(x=df["Period"], y=df["Vol_MT"], name="Volume (MT)",
        marker=dict(color="rgba(34,120,40,0.85)" if is_dark else "rgba(22,90,28,0.80)",
                    line=dict(color="rgba(10,60,14,1.0)", width=1)),
        hovertemplate="<b>%{x}</b><br>Volume: %{y:,.1f} MT<extra></extra>"),
        secondary_y=False)
    # ── SC + Buying lines ─────────────────────────────────────────────────────
    fig.add_trace(go.Scatter(x=df["Period"], y=df["SC_Smooth"], name="Should-Cost",
        mode="lines", line=dict(color="#000000", width=3.0, shape="spline", smoothing=0.8),
        hovertemplate="<b>%{x}</b><br>SC: ₹%{y:.2f}/kg<extra></extra>"),
        secondary_y=True)
    fig.add_trace(go.Scatter(x=df["Period"], y=df["Avg_Buy"], name="Buying Price",
        mode="lines",
        line=dict(color="#E11B22", width=3.0, shape="spline", smoothing=0.8),
        hovertemplate="<b>%{x}</b><br>Buy: ₹%{y:.2f}/kg<extra></extra>"),
        secondary_y=True)
    # ── Maida CMP line ────────────────────────────────────────────────────────
    if "CMP" in df.columns and df["CMP"].notna().any():
        fig.add_trace(go.Scatter(x=df["Period"], y=df["CMP"], name="Maida CMP",
            mode="lines",
            line=dict(color="#F9B000", width=3.0, shape="spline", smoothing=0.8, dash="dot"),
            hovertemplate="<b>%{x}</b><br>CMP: ₹%{y:.2f}/kg<extra></extra>"),
            secondary_y=True)
    # ── SC-Buying fill ────────────────────────────────────────────────────────
    fig.add_trace(go.Scatter(
        x=pd.concat([df["Period"], df["Period"].iloc[::-1]]).tolist(),
        y=pd.concat([df["SC_Smooth"], df["Avg_Buy"].iloc[::-1]]).tolist(),
        fill="toself", fillcolor="rgba(74,140,42,0.08)",
        line=dict(color="rgba(0,0,0,0)"), showlegend=False, hoverinfo="skip"),
        secondary_y=True)
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=60, r=60, t=20, b=60), height=520,
        font=dict(family="Inter, system-ui", size=12, color=t_text),
        hovermode="x unified",
        hoverlabel=dict(bgcolor="rgba(15,22,48,0.92)" if is_dark else "rgba(255,255,255,0.92)",
                        bordercolor="rgba(99,102,241,0.3)",
                        font=dict(color=t_text, size=12)),
        legend=dict(orientation="h", y=-0.14, xanchor="center", x=0.5,
                    bgcolor="rgba(0,0,0,0)", font=dict(size=12, color=t_muted)),
        bargap=0.25,
        xaxis=dict(showgrid=False, zeroline=False, tickfont=dict(size=11, color=t_muted),
                   tickangle=-35 if len(df) > 12 else 0),
        yaxis=dict(title="Volume (MT)", title_font=dict(size=11, color=t_muted),
                   showgrid=True, gridcolor=t_grid,
                   zeroline=False, tickfont=dict(size=11, color=t_muted)),
        yaxis2=dict(title="₹ / kg", title_font=dict(size=11, color=t_muted),
                    showgrid=False, zeroline=False, tickprefix="₹",
                    tickfont=dict(size=11, color=t_muted), overlaying="y", side="right"),
    )
    return fig, kpis, (f"✅ {len(df)} {gran} buckets · {df['N_POs'].sum()} POs · "
                       f"{total_mt:,.1f} MT · {start} → {end}"), region_badge



# ─────────────────────────────────────────────────────────────────────────────
# Buying Intelligence — computation + callback
# ─────────────────────────────────────────────────────────────────────────────

def _run_bi_compute(material, start, end):
    mats = [str(m).strip() for m in (material if isinstance(material, list) else [material])]
    sd  = pd.to_datetime(start).normalize()
    ed  = pd.to_datetime(end).normalize()

    # ── SAP: base filter ─────────────────────────────────────────────────────
    sap = sap_dump_df.copy()
    sap["Plant"]      = sap["Plant"].astype(str).str.strip()
    sap["Material"]   = sap["Material"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    sap["Created By"] = sap["Created By"].astype(str).str.strip() if "Created By" in sap.columns else ""
    sap = sap[
        (sap["Material"].isin(mats)) &
        (sap["_Date_norm"] >= sd) &
        (sap["_Date_norm"] <= ed) &
        (sap["Order Quantity"].notna()) & (sap["Order Quantity"] > 0) &
        (sap["Net Price"].notna()) & (sap["Net Price"] > 0)
    ].copy()

    if sap.empty:
        return pd.DataFrame()

    # ── RFQ: base filter ─────────────────────────────────────────────────────
    rfq = rfq_dump_df.copy()
    rfq["Plant Code"]    = rfq["Plant Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    rfq["Material Code"] = rfq["Material Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    rfq["Vendor"]        = rfq["Vendor"].astype(str).str.strip()
    rfq["_Date_norm"]    = pd.to_datetime(rfq["Submitted Date"], errors="coerce", dayfirst=True).dt.normalize()
    rfq["BID TYPE DESCRIPTION"] = rfq["BID TYPE DESCRIPTION"].astype(str).str.strip().str.upper() if "BID TYPE DESCRIPTION" in rfq.columns else ""
    rfq["RFQ Stats Desc"]       = rfq["RFQ Stats Desc"].astype(str).str.strip().str.upper()       if "RFQ Stats Desc"       in rfq.columns else ""
    rfq = rfq[
        (rfq["Material Code"].isin(mats)) &
        (rfq["_Date_norm"] >= sd) &
        (rfq["_Date_norm"] <= ed)
    ].copy()

    results = []
    for plant, sap_plant in sap.groupby("Plant"):

        # COL 1: count of distinct PO line items (each PO_Document+PO_Item = 1 line)
        col1 = len(sap_plant)

        # COL 2: count of line items where Created By == S4UI5USR (RFQ-routed POs)
        col2 = int((sap_plant["Created By"] == "S4UI5USR").sum())

        # COL 3: Total Purchase Qty in MT (converted from kg)
        col3 = round(sap_plant["Order Quantity"].sum() / 1000, 2)

        # COL 4: penetration % = RFQ lines / total lines
        col4 = round(col2 / col1 * 100, 1) if col1 else 0

        # ── RFQ for this plant ───────────────────────────────────────────────
        rfq_p = rfq[rfq["Plant Code"] == plant].copy()

        # COL 6: total buying instances = count of non-REJECTED RFQ rows
        col6 = int((rfq_p["RFQ Stats Desc"] != "REJECTED").sum()) if not rfq_p.empty and "RFQ Stats Desc" in rfq_p.columns else 0

        # Per-material: buying days (non-REJECTED) + quotes (price>0), then sum
        col_days = col_quotes = 0
        for m in mats:
            rfq_m = rfq_p[rfq_p["Material Code"] == m] if not rfq_p.empty else rfq_p
            if rfq_m.empty or "RFQ Stats Desc" not in rfq_m.columns:
                continue
            bd_m = set(rfq_m.loc[rfq_m["RFQ Stats Desc"] != "REJECTED", "_Date_norm"].dropna().unique())
            if not bd_m:
                continue
            col_days += len(bd_m)
            if "Landed price(INR / Kgs)" in rfq_m.columns:
                col_quotes += len(rfq_m[rfq_m["_Date_norm"].isin(bd_m) &
                                        rfq_m["Landed price(INR / Kgs)"].notna() &
                                        (rfq_m["Landed price(INR / Kgs)"] > 0)])
        # fallback: if per-material loop found nothing, use combined rfq_p
        if col_days == 0 and not rfq_p.empty and "RFQ Stats Desc" in rfq_p.columns:
            buying_days_fb = set(rfq_p.loc[rfq_p["RFQ Stats Desc"] != "REJECTED", "_Date_norm"].dropna().unique())
            if buying_days_fb and "Landed price(INR / Kgs)" in rfq_p.columns:
                priced_fb = rfq_p[rfq_p["_Date_norm"].isin(buying_days_fb) &
                                  rfq_p["Landed price(INR / Kgs)"].notna() &
                                  (rfq_p["Landed price(INR / Kgs)"] > 0)]
                col_quotes = len(priced_fb)
                col_days   = len(buying_days_fb)
        col5 = round(col_quotes / col_days, 2) if col_days else 0

        # rebuild buying_days for col10 (non-REJECTED across all materials)
        if not rfq_p.empty and "RFQ Stats Desc" in rfq_p.columns:
            buying_days = set(rfq_p.loc[rfq_p["RFQ Stats Desc"] != "REJECTED", "_Date_norm"].dropna().unique())
        else:
            buying_days = set()

        # COL 7: rebid instances bought = non-REJECTED AND BID TYPE = REBID
        col7 = int(len(rfq_p[
            (rfq_p["RFQ Stats Desc"] != "REJECTED") &
            (rfq_p["BID TYPE DESCRIPTION"] == "REBID")
        ])) if not rfq_p.empty else 0

        # COL 8: total rebid instances = BID TYPE = REBID (any status)
        col8 = int((rfq_p["BID TYPE DESCRIPTION"] == "REBID").sum()) if not rfq_p.empty else 0

        # COL 9: rebid % bought = col7 / col6
        col9 = round(col7 / col6 * 100, 1) if col6 else 0

        # COL 10: buying days where unique vendors < 3
        col10 = 0
        for d in buying_days:
            day_rfq = rfq_p[rfq_p["_Date_norm"] == d]
            if day_rfq["Vendor"].nunique() < 3:
                col10 += 1

        # COL 11 & 11b: Non-L1 instances + Impact (RFQ-only)
        # Per day per material: L1 = min Landed price among all quoting vendors
        # Bought rows = RFQ Stats Desc != REJECTED (and price > 0)
        # Non-L1 = bought rows where price > L1; Impact = Σ (Ln - L1) × RFQ Quantity
        col11  = 0
        col11b = 0.0
        if not rfq_p.empty and "Landed price(INR / Kgs)" in rfq_p.columns and "RFQ Quantity" in rfq_p.columns:
            priced_all = rfq_p[rfq_p["Landed price(INR / Kgs)"].notna() & (rfq_p["Landed price(INR / Kgs)"] > 0)]
            for (d, m), grp in priced_all.groupby(["_Date_norm","Material Code"]):
                if grp.empty:
                    continue
                l1 = grp["Landed price(INR / Kgs)"].min()
                bought = grp[grp["RFQ Stats Desc"] != "REJECTED"]
                non_l1 = bought[bought["Landed price(INR / Kgs)"] > l1]
                col11  += len(non_l1)
                if "Bag Qty(MT)" in non_l1.columns and "Tanker Qty(MT)" in non_l1.columns:
                    actual_qty_mt = (pd.to_numeric(non_l1["Bag Qty(MT)"], errors="coerce").fillna(0)
                                   + pd.to_numeric(non_l1["Tanker Qty(MT)"], errors="coerce").fillna(0))
                else:
                    actual_qty_mt = pd.to_numeric(non_l1["RFQ Quantity"], errors="coerce").fillna(0)
                col11b += float(((non_l1["Landed price(INR / Kgs)"] - l1) * actual_qty_mt).sum()) * 1000

        # COL 12: <3 Quotes % = <3 Quotes Instances / Days of Buying
        col12 = round(col10 / col_days * 100, 1) if col_days else 0

        results.append({
            "Plant":                    plant,
            "PO Qty (Unique POs)":      col1,
            "RFQ Qty (S4UI5USR POs)":   col2,
            "Total Purchase Qty":        col3,
            "Penetration %":             col4,
            "_quotes_sum":               len(rfq_p[rfq_p["_Date_norm"].isin(buying_days)]) if buying_days else 0,
            "_buying_days":              len(buying_days),
            "Days of Buying":            col_days,
            "Total Quotes":              col_quotes,
            "Avg Quotes (Buy Days)":     col5,
            "Total Buying Instances":    col6,
            "Rebid Instances Bought":    col7,
            "Total Rebid Instances":     col8,
            "Rebid % (Bought)":          col9,
            "<3 Quotes Instances":       col10,
            "<3 Quotes %":               col12,
            "Non-L1 Instances":          col11,
            "Impact due to L2 Buying":   round(col11b, 2),
        })

    df = pd.DataFrame(results)
    if df.empty:
        return df

    # Join plant hierarchy (deduplicated)
    pm = plant_master[["Plant_ID", "Plant_State", "Plant_Region"]].copy()
    pm["Plant_ID"] = pm["Plant_ID"].astype(str).str.strip()
    pm = pm.drop_duplicates("Plant_ID")
    df = df.merge(pm, left_on="Plant", right_on="Plant_ID", how="left")
    return df




def _run_bi_mom(material, start, end):
    """Compute corporate MoM table: rows=metrics, cols=months + % change."""
    mats = [str(m).strip() for m in (material if isinstance(material, list) else [material])]
    sd  = pd.to_datetime(start).normalize()
    ed  = pd.to_datetime(end).normalize()

    sap = sap_dump_df.copy()
    sap["Plant"]      = sap["Plant"].astype(str).str.strip()
    sap["Material"]   = sap["Material"].astype(str).str.replace(r"\.0$","",regex=True).str.strip()
    sap["Created By"] = sap["Created By"].astype(str).str.strip() if "Created By" in sap.columns else ""
    sap = sap[
        (sap["Material"].isin(mats))&(sap["_Date_norm"]>=sd)&(sap["_Date_norm"]<=ed)&
        (sap["Order Quantity"].notna())&(sap["Order Quantity"]>0)&
        (sap["Net Price"].notna())&(sap["Net Price"]>0)
    ].copy()
    if sap.empty:
        return pd.DataFrame()

    rfq = rfq_dump_df.copy()
    rfq["Plant Code"]    = rfq["Plant Code"].astype(str).str.replace(r"\.0$","",regex=True).str.strip()
    rfq["Material Code"] = rfq["Material Code"].astype(str).str.replace(r"\.0$","",regex=True).str.strip()
    rfq["Vendor"]        = rfq["Vendor"].astype(str).str.strip()
    rfq["_Date_norm"]    = pd.to_datetime(rfq["Submitted Date"],errors="coerce",dayfirst=True).dt.normalize()
    rfq["BID TYPE DESCRIPTION"] = rfq["BID TYPE DESCRIPTION"].astype(str).str.strip().str.upper() if "BID TYPE DESCRIPTION" in rfq.columns else ""
    rfq["RFQ Stats Desc"]       = rfq["RFQ Stats Desc"].astype(str).str.strip().str.upper()       if "RFQ Stats Desc"       in rfq.columns else ""
    rfq = rfq[(rfq["Material Code"].isin(mats))&(rfq["_Date_norm"]>=sd)&(rfq["_Date_norm"]<=ed)].copy()

    sap["_Month"] = sap["_Date_norm"].dt.to_period("M")
    rfq["_Month"] = rfq["_Date_norm"].dt.to_period("M")

    months = sorted(sap["_Month"].dropna().unique())
    rows = []

    for month in months:
        sap_m = sap[sap["_Month"]==month]
        rfq_m = rfq[rfq["_Month"]==month]

        # Qty-based PO/RFQ totals
        col1 = sap_m["Order Quantity"].sum()
        col2 = sap_m.loc[sap_m["Created By"]=="S4UI5USR", "Order Quantity"].sum()

        # col6 = non-REJECTED RFQ rows (corporate, this month)
        col6 = int((rfq_m["RFQ Stats Desc"] != "REJECTED").sum()) if not rfq_m.empty else 0

        col_days = 0   # Σ per-plant per-material Days of Buying
        qs       = 0   # Σ per-plant per-material Total Quotes
        col7 = col8 = col10 = col11 = 0
        col11b = 0.0

        for plant, rfq_p in rfq_m.groupby("Plant Code"):
            if rfq_p.empty:
                continue
            col7 += len(rfq_p[(rfq_p["RFQ Stats Desc"]!="REJECTED")&(rfq_p["BID TYPE DESCRIPTION"]=="REBID")])
            col8 += int((rfq_p["BID TYPE DESCRIPTION"]=="REBID").sum())

            # per-material days + quotes
            for m, rfq_pm in rfq_p.groupby("Material Code"):
                bd_pm = set(rfq_pm.loc[rfq_pm["RFQ Stats Desc"]!="REJECTED","_Date_norm"].dropna().unique())
                if not bd_pm:
                    continue
                col_days += len(bd_pm)
                if "Landed price(INR / Kgs)" in rfq_pm.columns:
                    qs += len(rfq_pm[rfq_pm["_Date_norm"].isin(bd_pm) &
                                     rfq_pm["Landed price(INR / Kgs)"].notna() &
                                     (rfq_pm["Landed price(INR / Kgs)"] > 0)])
                # <3 quotes per buying day (per plant+material)
                for d in bd_pm:
                    day_rfq = rfq_pm[rfq_pm["_Date_norm"]==d]
                    if day_rfq["Vendor"].nunique() < 3:
                        col10 += 1

            # Non-L1 + Impact: per (date, material), RFQ-only
            if "Landed price(INR / Kgs)" in rfq_p.columns and "RFQ Quantity" in rfq_p.columns:
                priced = rfq_p[rfq_p["Landed price(INR / Kgs)"].notna() & (rfq_p["Landed price(INR / Kgs)"] > 0)]
                for (d, mat), grp in priced.groupby(["_Date_norm","Material Code"]):
                    if grp.empty:
                        continue
                    l1 = grp["Landed price(INR / Kgs)"].min()
                    bought = grp[grp["RFQ Stats Desc"] != "REJECTED"]
                    non_l1 = bought[bought["Landed price(INR / Kgs)"] > l1]
                    col11  += len(non_l1)
                    # Use Bag Qty(MT) + Tanker Qty(MT) if available, else fall back to RFQ Quantity
                    if "Bag Qty(MT)" in non_l1.columns and "Tanker Qty(MT)" in non_l1.columns:
                        actual_qty_mt = (pd.to_numeric(non_l1["Bag Qty(MT)"], errors="coerce").fillna(0)
                                       + pd.to_numeric(non_l1["Tanker Qty(MT)"], errors="coerce").fillna(0))
                    else:
                        actual_qty_mt = pd.to_numeric(non_l1["RFQ Quantity"], errors="coerce").fillna(0)
                    col11b += float(((non_l1["Landed price(INR / Kgs)"] - l1) * actual_qty_mt).sum()) * 1000

        rows.append({
            "_month":    month,
            "col1":      col1,
            "col2":      col2,
            "col6":      col6,
            "qs":        qs,
            "bd":        col_days,
            "col7":      col7,
            "col8":      col8,
            "col10":     col10,
            "col11":     col11,
            "col11b":    round(col11b,2),
        })

    if not rows:
        return pd.DataFrame()

    d = pd.DataFrame(rows)
    nan = float("nan")
    d["Penetration %"]            = (d["col2"]/d["col1"].replace(0,nan)*100).fillna(0).round(1)
    d["Avg Quotes (Buy Days)"]    = (d["qs"]/d["bd"].replace(0,nan)).fillna(0).round(2)
    d["Rebid % (Bought)"]         = (d["col7"]/d["col6"].replace(0,nan)*100).fillna(0).round(1)
    d["<3 Quotes %"]              = (d["col10"]/d["bd"].replace(0,nan)*100).fillna(0).round(1)
    d["Non-L1 Instances"]         = d["col11"]
    d["Impact due to L2 Buying"]  = d["col11b"]
    d["Total Buying Instances"]   = d["col6"]
    d["_month_str"] = d["_month"].apply(lambda p: p.strftime("%b'%y"))

    metrics = ["Penetration %","Avg Quotes (Buy Days)","Rebid % (Bought)",
               "<3 Quotes %","Total Buying Instances","Non-L1 Instances","Impact due to L2 Buying"]
    pct_metrics   = {"Penetration %","Rebid % (Bought)","<3 Quotes %"}
    money_metrics = {"Impact due to L2 Buying"}

    month_cols = d["_month_str"].tolist()
    result = {"Particulars": metrics}
    for _, row in d.iterrows():
        col_name = row["_month_str"]
        result[col_name] = [row[m] for m in metrics]

    out = pd.DataFrame(result)

    # % change: last vs second-to-last month
    if len(month_cols) >= 2:
        prev, last = month_cols[-2], month_cols[-1]
        changes = []
        for i, m in enumerate(metrics):
            v_prev = d.iloc[-2][m]
            v_last = d.iloc[-1][m]
            if m in pct_metrics or m == "Avg Quotes (Buy Days)":
                changes.append(round(v_last - v_prev, 2))   # absolute diff
            else:
                if v_prev and v_prev != 0:
                    changes.append(round((v_last - v_prev) / abs(v_prev) * 100, 1))
                else:
                    changes.append(0)
        out["% change"] = changes
    return out, d, metrics, pct_metrics, money_metrics


def _build_bi_table(df, sort_col=None, sort_asc=True):
    HIGHLIGHT = {"Penetration %","Avg Quotes (Buy Days)","Rebid % (Bought)",
                 "<3 Quotes %","Non-L1 Instances","Impact due to L2 Buying"}
    if sort_col and sort_col in df.columns:
        try:
            df = df.copy()
            df["_sk"] = pd.to_numeric(df[sort_col], errors="coerce")
            df = df.sort_values("_sk", ascending=sort_asc, na_position="last").drop(columns="_sk")
        except Exception:
            pass
    cols = df.columns.tolist()

    def fmt(val, col):
        if pd.isna(val): return "—"
        if col == "Impact due to L2 Buying": return f"₹{float(val):,.0f}"
        if "%" in col:   return f"{float(val):.1f}%"
        if col == "Total Purchase Qty": return f"{float(val):,.1f} MT"
        if col == "Avg Quotes (Buy Days)": return f"{float(val):.2f}"
        try: return str(int(val))
        except: return str(val)

    def _th(c, i):
        active = c == sort_col
        arrow = (" ↑" if sort_asc else " ↓") if active else ""
        frozen = i == 0
        return html.Th(
            html.Span(f"{c}{arrow}", id={"role":"bi-sort-col","col":c}, n_clicks=0,
                      style={"cursor":"pointer","userSelect":"none",
                             "color":"var(--accent)" if (active or c in HIGHLIGHT) else "var(--text-muted)",
                             "fontWeight":"700" if (active or c in HIGHLIGHT) else "600"}),
            style={"padding":"8px 12px","textAlign":"right" if i>0 else "left",
                   "fontSize":"11px",
                   "borderBottom":"2px solid var(--accent)" if c in HIGHLIGHT else "1px solid var(--border)",
                   "whiteSpace":"nowrap",
                   "background":"var(--surface-2)" if frozen else ("rgba(99,102,241,0.07)" if c in HIGHLIGHT else "var(--surface-2)"),
                   "position":"sticky","top":"0","left":"0" if frozen else "auto",
                   "zIndex":"20" if frozen else "10",
                   "boxShadow":"2px 0 4px rgba(0,0,0,0.15)" if frozen else "none"})

    header = html.Thead(html.Tr([_th(c,i) for i,c in enumerate(cols)]))

    def _cc(c, val):
        try: v = float(val) if val is not None and val != "" else 0.0
        except (ValueError, TypeError): return "var(--text)"
        if c=="Penetration %":         return "#4ade80" if v>=80 else "#fbbf24" if v>=50 else "#f87171"
        if c=="Avg Quotes (Buy Days)": return "#4ade80" if v>=3  else "#fbbf24" if v>=2  else "#f87171"
        if c=="Rebid % (Bought)":      return "#f87171" if v>20  else "#fbbf24" if v>10  else "#4ade80"
        if c=="<3 Quotes %":           return "#f87171" if v>30  else "#fbbf24" if v>15  else "#4ade80"
        if c in ("Non-L1 Instances","Impact due to L2 Buying"): return "#f87171" if v>0 else "var(--text-muted)"
        if c=="<3 Quotes Instances":   return "#fbbf24" if v>0   else "var(--text-muted)"
        return "var(--text)"

    body = html.Tbody([
        html.Tr([html.Td(fmt(row[c],c), style={
            "padding":"7px 12px","textAlign":"right" if i>0 else "left","fontSize":"12px",
            "borderBottom":"1px solid var(--border)",
            "background":"var(--surface-2)" if i==0 else ("rgba(99,102,241,0.04)" if c in HIGHLIGHT else "transparent"),
            "fontWeight":"700" if i==0 else ("600" if c in HIGHLIGHT else "400"),
            "color":_cc(c,row[c]),
            "position":"sticky" if i==0 else "static","left":"0" if i==0 else "auto",
            "zIndex":"5" if i==0 else "auto",
            "boxShadow":"2px 0 4px rgba(0,0,0,0.15)" if i==0 else "none",
            "whiteSpace":"nowrap" if i==0 else "normal"})
            for i,c in enumerate(cols)])
        for _,row in df.iterrows()])

    return html.Div(
        html.Table([header,body],style={"width":"100%","borderCollapse":"collapse",
                                        "background":"var(--glass)","tableLayout":"auto"}),
        style={"overflowX":"auto","overflowY":"auto","maxHeight":"65vh",
               "borderRadius":"12px","border":"1px solid var(--border)",
               "position":"relative"})


def _bi_rollup(df, view):
    group_col = {"plant": "Plant", "state": "Plant_State", "region": "Plant_Region"}.get(view, "Plant")

    # Plant view: full columns, weighted aggregation (sums + recomputed ratios)
    if view == "plant":
        g = df.groupby(group_col, dropna=False)
        agg = g.agg(
            po_qty   =("PO Qty (Unique POs)",    "sum"),
            rfq_qty  =("RFQ Qty (S4UI5USR POs)", "sum"),
            total_qty=("Total Purchase Qty",      "sum"),
            qs       =("_quotes_sum",             "sum"),
            bd       =("_buying_days",            "sum"),
            dob      =("Days of Buying",          "sum"),
            tq       =("Total Quotes",            "sum"),
            tbi      =("Total Buying Instances",  "sum"),
            rib      =("Rebid Instances Bought",  "sum"),
            tri      =("Total Rebid Instances",   "sum"),
            lt3      =("<3 Quotes Instances",     "sum"),
            nl1      =("Non-L1 Instances",        "sum"),
            impact   =("Impact due to L2 Buying", "sum"),
        ).reset_index().rename(columns={group_col: "Group"})
        nan = float("nan")
        agg["Penetration %"]         = (agg["rfq_qty"] / agg["po_qty"].replace(0,nan) * 100).fillna(0).round(1)
        agg["Avg Quotes (Buy Days)"] = (agg["qs"]      / agg["bd"].replace(0,nan)).fillna(0).round(2)
        agg["Rebid % (Bought)"]      = (agg["rib"]     / agg["tbi"].replace(0,nan) * 100).fillna(0).round(1)
        agg["<3 Quotes %"]           = (agg["lt3"]     / agg["dob"].replace(0,nan) * 100).fillna(0).round(1)
        return agg.rename(columns={
            "po_qty":"PO Qty (Unique POs)","rfq_qty":"RFQ Qty (S4UI5USR POs)",
            "total_qty":"Total Purchase Qty","tbi":"Total Buying Instances",
            "rib":"Rebid Instances Bought","tri":"Total Rebid Instances",
            "lt3":"<3 Quotes Instances","nl1":"Non-L1 Instances","impact":"Impact due to L2 Buying",
            "dob":"Days of Buying","tq":"Total Quotes",
        })[["Group","PO Qty (Unique POs)","RFQ Qty (S4UI5USR POs)","Total Purchase Qty",
            "Penetration %","Days of Buying","Total Quotes","Avg Quotes (Buy Days)","Total Buying Instances",
            "Rebid Instances Bought","Total Rebid Instances","Rebid % (Bought)",
            "<3 Quotes Instances","<3 Quotes %","Non-L1 Instances","Impact due to L2 Buying"]]

    # State / Region view: same full columns as plant view
    g = df.groupby(group_col, dropna=False)
    agg = g.agg(
        po_qty   =("PO Qty (Unique POs)",    "sum"),
        rfq_qty  =("RFQ Qty (S4UI5USR POs)", "sum"),
        total_qty=("Total Purchase Qty",      "sum"),
        qs       =("_quotes_sum",             "sum"),
        bd       =("_buying_days",            "sum"),
        dob      =("Days of Buying",          "sum"),
        tq       =("Total Quotes",            "sum"),
        tbi      =("Total Buying Instances",  "sum"),
        rib      =("Rebid Instances Bought",  "sum"),
        tri      =("Total Rebid Instances",   "sum"),
        lt3      =("<3 Quotes Instances",     "sum"),
        nl1      =("Non-L1 Instances",        "sum"),
        impact   =("Impact due to L2 Buying", "sum"),
    ).reset_index().rename(columns={group_col: "Group"})
    nan = float("nan")
    agg["Penetration %"]         = (agg["rfq_qty"] / agg["po_qty"].replace(0,nan) * 100).fillna(0).round(1)
    agg["Avg Quotes (Buy Days)"] = (agg["qs"]      / agg["bd"].replace(0,nan)).fillna(0).round(2)
    agg["Rebid % (Bought)"]      = (agg["rib"]     / agg["tbi"].replace(0,nan) * 100).fillna(0).round(1)
    agg["<3 Quotes %"]           = (agg["lt3"]     / agg["dob"].replace(0,nan) * 100).fillna(0).round(1)
    return agg.rename(columns={
        "po_qty":"PO Qty (Unique POs)","rfq_qty":"RFQ Qty (S4UI5USR POs)",
        "total_qty":"Total Purchase Qty","tbi":"Total Buying Instances",
        "rib":"Rebid Instances Bought","tri":"Total Rebid Instances",
        "lt3":"<3 Quotes Instances","nl1":"Non-L1 Instances","impact":"Impact due to L2 Buying",
        "dob":"Days of Buying","tq":"Total Quotes",
    })[["Group","PO Qty (Unique POs)","RFQ Qty (S4UI5USR POs)","Total Purchase Qty",
        "Penetration %","Days of Buying","Total Quotes","Avg Quotes (Buy Days)","Total Buying Instances",
        "Rebid Instances Bought","Total Rebid Instances","Rebid % (Bought)",
        "<3 Quotes Instances","<3 Quotes %","Non-L1 Instances","Impact due to L2 Buying"]]


@app.callback(
    Output("bi-material", "value"),
    Input("bi-mat-all-btn", "n_clicks"),
    State("bi-material", "options"),
    prevent_initial_call=True,
)
def _bi_select_all(_, opts):
    return [o["value"] for o in opts]

@app.callback(
    Output("bi-kpi-strip", "children"),
    Output("bi-table",     "children"),
    Output("bi-data-store","data"),
    Input("bi-run-btn",   "n_clicks"),
    Input("bi-view",      "value"),
    Input("bi-search",    "value"),
    State("bi-material",  "value"),
    State("bi-daterange", "start_date"),
    State("bi-daterange", "end_date"),
    prevent_initial_call=True,
)
def _run_bi(_n, view, search_q, material, start, end):
    search_q = (search_q or "").strip().lower()
    if not material or (isinstance(material, list) and len(material)==0) or not start or not end:
        msg = html.Div("Select material and date range, then click Run.",
                       style={"color": "var(--text-muted)", "padding": "24px"})
        return msg, None, None

    # ── MoM Corporate view ───────────────────────────────────────────────────
    if view == "mom":
        result = _run_bi_mom(material, start, end)
        if isinstance(result, pd.DataFrame) and result.empty:
            return html.Div("No data found.", style={"color":"var(--text-muted)","padding":"24px"}), None, None
        out, d, metrics, pct_metrics, money_metrics = result

        month_cols = [c for c in out.columns if c not in ("Particulars","% change")]

        # Header
        th_style = {"padding":"8px 10px","fontSize":"11px","color":"var(--text-muted)",
                    "borderBottom":"1px solid var(--border)","whiteSpace":"nowrap",
                    "textAlign":"right"}
        header = html.Thead(html.Tr(
            [html.Th("Particulars", style={**th_style,"textAlign":"left","minWidth":"200px"})] +
            [html.Th(c, style=th_style) for c in month_cols] +
            [html.Th("% Change", style={**th_style,"color":"var(--accent)"})]
        ))

        def fmt_cell(val, metric):
            if pd.isna(val): return "—"
            if metric in pct_metrics:    return f"{float(val):.1f}%"
            if metric == "Avg Quotes (Buy Days)": return f"{float(val):.2f}"
            if metric in money_metrics:  return f"₹{float(val):,.0f}"
            try: return str(int(val))
            except: return str(val)

        def fmt_change(val, metric):
            if pd.isna(val): return "—"
            v = float(val)
            if metric in pct_metrics:             s = f"{v:+.1f}%"
            elif metric == "Avg Quotes (Buy Days)":s = f"{v:+.2f}"
            elif metric == "Non-L1 Instances":     s = f"{v:+.0f}%"
            else:                                  s = f"{v:+.1f}%"
            color = "var(--green)" if v >= 0 else "var(--red,#f87171)"
            # For cost metrics lower is better
            if metric in (money_metrics | {"Non-L1 Instances","<3 Quotes %","Rebid % (Bought)"}):
                color = "var(--red,#f87171)" if v > 0 else "var(--green)"
            return html.Span(s, style={"color": color, "fontWeight":"600"})

        td_style = {"padding":"7px 10px","fontSize":"12px",
                    "borderBottom":"1px solid var(--border)","textAlign":"right"}
        body = html.Tbody([
            html.Tr([
                html.Td(row["Particulars"], style={**td_style,"textAlign":"left","fontWeight":"500","color":"var(--text)"}),
            ] + [
                html.Td(fmt_cell(row[c], row["Particulars"]), style=td_style)
                for c in month_cols
            ] + [
                html.Td(fmt_change(row.get("% change"), row["Particulars"]), style=td_style)
            ])
            for _, row in out.iterrows()
        ])

        table = html.Div(
            html.Table([header, body], style={"width":"100%","borderCollapse":"collapse","background":"var(--glass)"}),
            style={"overflowX":"auto","borderRadius":"12px","border":"1px solid var(--border)"}
        )
        return html.Div(), table, out.to_dict("records")

    plant_df = _run_bi_compute(material, start, end)
    if plant_df.empty:
        msg = html.Div("No data found for the selected filters.",
                       style={"color": "var(--text-muted)", "padding": "24px"})
        return msg, None, None

    df = _bi_rollup(plant_df, view)
    group_label = {"plant": "Plant", "state": "State", "region": "Region"}.get(view, "Plant")
    df = df.rename(columns={"Group": group_label})

    # ── Apply search filter ───────────────────────────────────────────────────
    if search_q and group_label in df.columns:
        df = df[df[group_label].astype(str).str.lower().str.contains(search_q, na=False)].reset_index(drop=True)

    # ── KPI Strip (totals across all plants) ─────────────────────────────────
    t_po   = int(plant_df["PO Qty (Unique POs)"].sum())
    t_rfq  = int(plant_df["RFQ Qty (S4UI5USR POs)"].sum())
    t_qty  = plant_df["Total Purchase Qty"].sum()   # already in MT now
    t_pen  = round(t_rfq / t_po * 100, 1) if t_po else 0
    t_dob  = plant_df["Days of Buying"].sum()
    t_tq   = plant_df["Total Quotes"].sum()
    t_avg  = round(t_tq / t_dob, 2) if t_dob else 0
    t_tbi  = int(plant_df["Total Buying Instances"].sum())
    t_nl1  = int(plant_df["Non-L1 Instances"].sum())
    t_lt3  = int(plant_df["<3 Quotes Instances"].sum())
    t_imp  = plant_df["Impact due to L2 Buying"].sum()

    def kpi(label, value, color="var(--accent)"):
        return html.Div([
            html.Div(str(value), style={"fontSize": "22px", "fontWeight": "700", "color": color}),
            html.Div(label,      style={"fontSize": "11px", "color": "var(--text-muted)", "marginTop": "2px"}),
        ], style={"background": "var(--glass)", "border": "1px solid var(--border)",
                  "borderRadius": "12px", "padding": "14px 20px", "minWidth": "140px", "textAlign": "center"})

    kpi_strip = html.Div([
        kpi("PO Lines",               f"{t_po:,}"),
        kpi("RFQ PO Lines",           f"{t_rfq:,}",        "var(--accent)"),
        kpi("Total Purchase Qty",     f"{t_qty:,.1f} MT"),
        kpi("Penetration %",          f"{t_pen}%",         "var(--green,#4ade80)"),
        kpi("Total Buying Instances", f"{t_tbi:,}",        "var(--accent)"),
        kpi("Total Quotes",           f"{int(t_tq):,}"),
        kpi("Avg Quotes / Buy Day",   f"{t_avg:.2f}"),
        kpi("Non-L1 Instances",       f"{t_nl1:,}",        "var(--red,#f87171)"),
        kpi("L2 Buying Impact",       f"₹{t_imp:,.0f}",    "var(--red,#f87171)"),
        kpi("<3 Quotes Instances",    f"{t_lt3:,}",        "var(--yellow,#fbbf24)"),
    ], style={"display": "flex", "flexWrap": "wrap", "gap": "12px"})

    return kpi_strip, _build_bi_table(df), df.to_dict("records")


@app.callback(
    Output("bi-sort-store", "data"),
    Input({"role": "bi-sort-col", "col": ALL}, "n_clicks"),
    State("bi-sort-store", "data"),
    prevent_initial_call=True,
)
def _bi_sort_click(n_list, cur):
    triggered = ctx.triggered_id
    if not triggered or triggered.get("role") != "bi-sort-col":
        raise PreventUpdate
    if not any(n for n in (n_list or []) if n):
        raise PreventUpdate
    col = triggered["col"]
    cur = cur or {"col": None, "asc": True}
    return {"col": col, "asc": not cur["asc"] if cur["col"] == col else True}


@app.callback(
    Output("bi-table", "children", allow_duplicate=True),
    Input("bi-sort-store", "data"),
    State("bi-data-store", "data"),
    State("bi-view", "value"),
    State("bi-search", "value"),
    prevent_initial_call=True,
)
def _bi_apply_sort(sort_data, store, view, search_q):
    if not store or view == "mom":
        raise PreventUpdate
    df = pd.DataFrame(store)
    if df.empty:
        raise PreventUpdate
    search_q = (search_q or "").strip().lower()
    # Determine the group column name from the current view
    group_label = {"plant": "Plant", "state": "State", "region": "Region"}.get(view, "Plant")
    if search_q and group_label in df.columns:
        df = df[df[group_label].astype(str).str.lower().str.contains(search_q, na=False)].reset_index(drop=True)
    return _build_bi_table(df, sort_col=(sort_data or {}).get("col"),
                           sort_asc=(sort_data or {}).get("asc", True))


@app.callback(
    Output("bi-download", "data"),
    Input("bi-download-btn", "n_clicks"),
    State("bi-data-store",   "data"),
    State("bi-view",         "value"),
    State("bi-material",     "value"),
    prevent_initial_call=True,
)
def _bi_download(_n, data, view, material):
    if not data:
        raise PreventUpdate
    df = pd.DataFrame(data)
    fname = f"buying_intel_{view}_{material}_{pd.Timestamp.now():%Y%m%d_%H%M%S}.csv"
    return dcc.send_data_frame(df.to_csv, fname, index=False)


PORT = _free_port()
URL  = f"http://localhost:{PORT}"

# ─── Banner ───────────────────────────────────────────────────────────────
import os, sys, time, random

# Enable ANSI colors on Windows terminals
if os.name == "nt":
    os.system("")

# Color codes
_RED    = "\033[91m"
_GREEN  = "\033[92m"
_YELLOW = "\033[93m"
_BLUE   = "\033[94m"
_CYAN   = "\033[96m"
_BOLD   = "\033[1m"
_DIM    = "\033[2m"
_RST    = "\033[0m"

# Cleaner BRITANNIA block — bigger, bolder
_SHOPHUT_BANNER = r"""
  +--------------------------------------------------+
  |                                                  |
  |    BRITANNIA  x  ShopHut                         |
  |    Procurement Intelligence Platform             |
  |                                                  |
  +--------------------------------------------------+
"""

_TAGLINE = "         ShopHut  ·  Procurement Intelligence"

print()
for line in _SHOPHUT_BANNER.strip("\n").split("\n"):
    print(f"{_BOLD}{_RED}{line}{_RST}")
    time.sleep(0.04)
print(f"{_DIM}{_TAGLINE}{_RST}")
print()
print(f"{_CYAN}{'─' * 70}{_RST}")
print(f"  {_GREEN}●{_RST} {_BOLD}Server ready{_RST} ")
print(f"  {_BOLD}{_BLUE}🚀  {URL}{_RST}")
print(f"{_CYAN}{'─' * 70}{_RST}")
print(f"  {_YELLOW}Tab 0{_RST} · 📦 Coverage Tracker              — Monthly plant coverage with alert threshold")
print(f"  {_YELLOW}Tab 1{_RST} · 🛒 Purchase Helper Visualiser    — pre-RFQ vendor leaderboard + SC vs RFQ")
print(f"  {_YELLOW}Tab 2{_RST} · 📋 Post Purchase Review          — Drill-down State→Plant→Vendor→Material→PO")
print(f"  {_YELLOW}Tab 3{_RST} · Purchase Review                  — Avg Buying vs Avg Should-Cost")
print(f"  {_YELLOW}Tab 4{_RST} · 📈 Cost Efficiency Graph          — Volume vs Should-Cost trend")
print(f"{_CYAN}{'─' * 70}{_RST}")
print(f"  {_DIM}Theme toggle persists across reloads · Close window to stop server{_RST}")
print(f"{_CYAN}{'─' * 70}{_RST}")
print(f"\n  {_GREEN}↻{_RST}  Opening browser…\n")

if __name__ == "__main__":
    _open_browser_after_delay(URL)
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", PORT)), debug=False)
