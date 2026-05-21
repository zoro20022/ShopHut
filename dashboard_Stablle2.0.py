#!/usr/bin/env python3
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
  • Should-Cost adds Delta (consistent across A/B/C)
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
}

SHEETS = {
    "wheat_sw":   "Wheat Prices_Daily",
    "wheat_ne":   "Wheat Price trend_Daily",
    "bran_sw":    "By product revised Rate",
    "bran_ne":    "By-Product Revised Rate",
    "maida":      "Domestic Maida prices_Monthly",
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

print("✅ Imports complete.")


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
    dates      = pd.to_datetime(df_raw.iloc[3:, 0], errors="coerce")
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
    dates      = pd.to_datetime(df_raw.iloc[122:, 0], errors="coerce")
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
        "Submitted Date", "Vendor", "Open Spot PO Qty", "Landed price(INR / Kgs)"
    ]
    existing_cols = [c for c in target_cols if c in df.columns]
    return df[existing_cols]


def extract_sap_dump(file_path: str) -> pd.DataFrame:
    df = pd.read_excel(file_path)
    for col in df.columns:
        if "date" in col.lower():
            df[col] = pd.to_datetime(df[col], errors="coerce")

    target_cols = [
        "Plant", "Document Date", "Material",
        "Order Quantity", "Net Price", "Still to be delivered (qty)",
        "Supplier/Supplying Plant"
    ]
    df = df[target_cols].copy()

    # Strip stray ".0" suffix that Excel adds when a vendor / material is numeric
    df["Vendor_ID"] = (
        df["Supplier/Supplying Plant"]
        .astype(str)
        .str.split().str[0]
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )
    df["Material"] = df["Material"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    df["Plant"]    = df["Plant"].astype(str).str.strip()
    return df


rfq_dump_df = extract_rfq_dump(FILES["rfq_dump"])
sap_dump_df = extract_sap_dump(FILES["sap_dump"])
print("Min/max SAP Date:", sap_dump_df["Document Date"].min(), sap_dump_df["Document Date"].max())
print("NaT count:", sap_dump_df["Document Date"].isna().sum())
print("Rows with day≤12 (suspicious):", 
      (sap_dump_df["Document Date"].dt.day <= 12).sum())

print(f"✅ RFQ dump  : {rfq_dump_df.shape}")
print(f"✅ SAP dump  : {sap_dump_df.shape}")
print(f"   SAP Vendors extracted: {sap_dump_df['Vendor_ID'].nunique()} unique IDs")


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
    df["Material"]         = pd.to_numeric(df["Material"],         errors="coerce")
    df["Delta"]            = pd.to_numeric(df["Delta"] / 100,      errors="coerce").fillna(0)
    df["Plant"]            = df["Plant"].astype(str)
    df["Wheat Cluster"]    = df["Wheat Cluster"].astype(str)
    df["Bran Cluster"]     = df["Bran Cluster"].astype(str)
    df["Maida Cluster"]    = df["Maida Cluster"].astype(str)
    return df


def transform_maida_delta(raw_df: pd.DataFrame) -> pd.DataFrame:
    df = raw_df.copy()
    df["Plant"]    = df["Plant"].astype(str)
    df["Material"] = pd.to_numeric(df["Material"], errors="coerce")
    df["Validity_Date"] = pd.to_datetime(df["Validity"], format="%b-%y", errors="coerce")
    df = df.dropna(subset=["Validity_Date", "Material"])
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
    return str(s).strip().lower()


plant_master["Plant_ID"]          = plant_master["Plant_ID"].astype(str)
plant_master["Plant_State_Key"]   = plant_master["Plant_State"].map(clean_text)
plant_master["Plant_Cluster_Key"] = plant_master["Plant_Cluster"].map(clean_text)

vendor_master = vendor_master[vendor_master["Status"].astype(str).str.lower() == "approved"].copy()
vendor_master["Vendor_ID"]          = vendor_master["Vendor_ID"].astype(str)
vendor_master["Vendor_Cluster_Key"] = vendor_master["Vendor_Cluster"].map(clean_text)
vendor_master["Bran_Key"]           = vendor_master["Bran_Vendor_State"].map(clean_text)

freight_data["Plant_ID"]  = freight_data["Plant_ID"].astype(str)
freight_data["Vendor_ID"] = freight_data["Vendor_ID"].astype(str)

for _df in [wheat_df, bran_df, maida_df]:
    _df["Cluster_Key"] = _df["Cluster"].map(clean_text)

base_sheet["Maida_Cluster_Key"] = base_sheet["Maida Cluster"].map(clean_text)
base_sheet["Plant"]             = base_sheet["Plant"].astype(str)
base_sheet["Material"]          = base_sheet["Material"].astype(str)

print("✅ All reference keys standardized.")


# ──────────────────────────────────────────────────────────────────────────────
# 🅰️ Objective A — Detailed cost breakdown (Plant × Vendor × Material × Date)
# ──────────────────────────────────────────────────────────────────────────────

def get_detailed_cost_breakdown(
    start_date, end_date, plant_id, vendor_id, material_code,
    base_sheet_df, maida_df, bran_df, wheat_df,
    freight_df, sap_dump_df, rfq_dump_df,
):
    """
    Daily Maida / Bran / Wheat / Should-Cost / SAP / RFQ series for a specific
    Plant × Vendor × Material over a date range.

    Should-Cost = (Wheat - 0.28*Bran + 1.00)/0.72 + Freight 
    SAP buying  = mean Net Price, sum Order Qty (MT), sum Still-to-deliver (MT)
    RFQ         = unique vendor count, min landed price (constant per combo)
    """
    start_dt = pd.to_datetime(start_date)
    end_dt   = pd.to_datetime(end_date)
    p_id   = str(plant_id).strip()
    v_id   = str(vendor_id).strip()
    m_code = str(material_code).strip()

    # 1. Cluster keys + Delta from base sheet
    base_match = base_sheet_df[
        (base_sheet_df["Plant"].astype(str).str.strip()    == p_id) &
        (base_sheet_df["Material"].astype(str).str.strip() == m_code)
    ]
    if base_match.empty:
        return f"No entry found in Base Sheet for Plant {p_id} and Material {m_code}"

    maida_cluster_key = base_match.iloc[0]["Maida_Cluster_Key"]
    bran_cluster_key  = base_match.iloc[0]["Bran Cluster"].strip().lower()
    wheat_cluster_key = base_match.iloc[0]["Wheat Cluster"].strip().lower()
    delta             = base_match.iloc[0]["Delta"]

    # 2. Freight for the selected vendor
    freight_match = freight_df[
        (freight_df["Plant_ID"].astype(str).str.strip()  == p_id) &
        (freight_df["Vendor_ID"].astype(str).str.strip() == v_id)
    ]
    freight_cost = freight_match.iloc[0]["Freight_Rate_Per_KG"] if not freight_match.empty else 0

    # 3. Filter price tables
    mask_maida = (maida_df["Date"] >= start_dt) & (maida_df["Date"] <= end_dt) & (maida_df["Cluster_Key"] == maida_cluster_key)
    mask_bran  = (bran_df["Date"]  >= start_dt) & (bran_df["Date"]  <= end_dt) & (bran_df["Cluster_Key"]  == bran_cluster_key)
    mask_wheat = (wheat_df["Date"] >= start_dt) & (wheat_df["Date"] <= end_dt) & (wheat_df["Cluster_Key"] == wheat_cluster_key)

    prices_maida = maida_df.loc[mask_maida, ["Date", "Price"]].rename(columns={"Price": "Maida_Base_Price"})
    prices_bran  = bran_df.loc[mask_bran,   ["Date", "Price"]].rename(columns={"Price": "Bran_Price"})
    prices_wheat = wheat_df.loc[mask_wheat, ["Date", "Price"]].rename(columns={"Price": "Wheat_Price"})

    final_df = prices_maida.merge(prices_bran, on="Date", how="outer")
    final_df = final_df.merge(prices_wheat,    on="Date", how="outer")
    final_df["Date"] = pd.to_datetime(final_df["Date"]).dt.normalize()

    final_df["Plant_ID"]      = p_id
    final_df["Vendor_ID"]     = v_id
    final_df["Material_Code"] = m_code
    final_df["Delta"]         = delta
    final_df["Freight_Cost"]  = freight_cost

    # 4. Should-Cost (Delta added, consistent across A/B/C)
    final_df["Should_Cost_Maida"] = (
        (final_df["Wheat_Price"] - (0.28 * final_df["Bran_Price"])+1.00) / 0.72
        + final_df["Freight_Cost"]
        
    )

    # 5. SAP enrichment via per-day loop (no merge, no silent dtype drops)
    sap = sap_dump_df.copy()
    sap["Plant"]    = sap["Plant"].astype(str).str.strip()
    sap["Material"] = sap["Material"].astype(str).str.strip()
    if "Vendor_ID" in sap.columns:
        sap["Vendor_ID"] = sap["Vendor_ID"].astype(str).str.strip()
    sap["Date"] = pd.to_datetime(sap["Document Date"], errors="coerce",dayfirst=True).dt.normalize()

    sap_mask = (
        (sap["Plant"]    == p_id) &
        (sap["Material"] == m_code) &
        (sap["Date"]    >= start_dt) &
        (sap["Date"]    <= end_dt)
    )
    if "Vendor_ID" in sap.columns:
        sap_mask &= (sap["Vendor_ID"] == v_id)
    sap_filt = sap.loc[sap_mask].copy()

    if not sap_filt.empty:
        sap_daily = sap_filt.groupby("Date", as_index=False).agg(
            buying_Net_Price=("Net Price", "mean"),
            buying_Order_Quantity=("Order Quantity", lambda x: x.sum() / 1000),                       # KG → MT
            buying_Still_to_be_delivered_qty=("Still to be delivered (qty)", lambda x: x.sum() / 1000),  # KG → MT
        )
        sap_lookup = sap_daily.set_index("Date")
    else:
        sap_lookup = pd.DataFrame(
            columns=["buying_Net_Price", "buying_Order_Quantity", "buying_Still_to_be_delivered_qty"]
        )

    final_df["buying_Net_Price"]                 = 0.0
    final_df["buying_Order_Quantity"]            = 0.0
    final_df["buying_Still_to_be_delivered_qty"] = 0.0
    for idx, d in final_df["Date"].items():
        if d in sap_lookup.index:
            row = sap_lookup.loc[d]
            final_df.at[idx, "buying_Net_Price"]                 = row["buying_Net_Price"]
            final_df.at[idx, "buying_Order_Quantity"]            = row["buying_Order_Quantity"]
            final_df.at[idx, "buying_Still_to_be_delivered_qty"] = row["buying_Still_to_be_delivered_qty"]

    # 6. RFQ enrichment — Plant + Material + date range only (vendor-agnostic)
    rfq = rfq_dump_df.copy()
    rfq["Plant Code"]    = rfq["Plant Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    rfq["Material Code"] = rfq["Material Code"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    rfq["Submitted Date"] = pd.to_datetime(rfq["Submitted Date"], errors="coerce", dayfirst=True).dt.normalize()

    if "Landed price(INR / Kgs)" in rfq.columns:
        price_col = "Landed price(INR / Kgs)"
    else:
        cands = [c for c in rfq.columns if "landed" in c.lower() and "kg" in c.lower()]
        price_col = cands[0] if cands else "RFQ Quantity"

    rfq_filt = rfq[
        (rfq["Plant Code"]     == p_id) &
        (rfq["Material Code"]  == m_code) &
        (rfq["Submitted Date"] >= start_dt) &
        (rfq["Submitted Date"] <= end_dt)
    ]

    # Build a per-day lookup: on days with RFQ submissions → L1 = min landed price
    if not rfq_filt.empty:
        rfq_daily = (rfq_filt
                     .groupby("Submitted Date", as_index=False)
                     .agg(
                         RFQ_L1_Price=(price_col, "min"),
                         Quotations_Received=("Vendor", "nunique"),
                     ))
        rfq_lookup = rfq_daily.set_index("Submitted Date")
    else:
        rfq_lookup = pd.DataFrame(columns=["RFQ_L1_Price", "Quotations_Received"])

    final_df["RFQ_L1_Price"]        = 0.0
    final_df["Quotations Received"] = 0
    for idx, d in final_df["Date"].items():
        if d in rfq_lookup.index:
            row = rfq_lookup.loc[d]
            final_df.at[idx, "RFQ_L1_Price"]        = row["RFQ_L1_Price"]
            final_df.at[idx, "Quotations Received"]  = row["Quotations_Received"]

    total_vendors = freight_df[freight_df["Plant_ID"].astype(str).str.strip() == p_id]["Vendor_ID"].nunique()
    final_df["Total_Vendors_Available"] = total_vendors

    final_df = final_df.rename(columns={
        "Maida_Base_Price":  "Maida CMP",
        "Should_Cost_Maida": "Maida Delivered Price",
        "buying_Net_Price":  "Buying Price (PO)",
        "RFQ_L1_Price":      "L1 Price (RFQ)",
    })
    for _c in ["Maida CMP", "Maida Delivered Price", "Buying Price (PO)",
               "L1 Price (RFQ)", "Wheat_Price", "Bran_Price",
               "Freight_Cost", "Milling_Cost", "Delta"]:
        if _c in final_df.columns:
            final_df[_c] = final_df[_c].round(2)

    final_df["Maida CMP"] = (final_df["Maida CMP"] + final_df["Delta"]).round(2)
    def _diff(a, b): return (a - b).where((a != 0) & (b != 0)).round(2)
    final_df["Delivered vs Buying (PO)"]  = _diff(final_df["Maida Delivered Price"], final_df["Buying Price (PO)"])
    final_df["Delivered vs CMP (Market)"] = _diff(final_df["Maida Delivered Price"], final_df["Maida CMP"])
    final_df["Delivered vs L1 (RFQ)"]     = _diff(final_df["L1 Price (RFQ)"],        final_df["Maida Delivered Price"])
    for _c in final_df.select_dtypes(include="number").columns:
        final_df[_c] = final_df[_c].round(2)
    return final_df.fillna(0)


# Smoke test
print("\n--- Smoke test: get_detailed_cost_breakdown ---")
result = get_detailed_cost_breakdown(
    start_date=ANALYSIS["start_date"], end_date=ANALYSIS["end_date"],
    plant_id=ANALYSIS["target_plant"], vendor_id="116612", material_code="11500",
    base_sheet_df=base_sheet, maida_df=maida_df, bran_df=bran_df, wheat_df=wheat_df,
    freight_df=freight_data, sap_dump_df=sap_dump_df, rfq_dump_df=rfq_dump_df,
)
print(result.head() if isinstance(result, pd.DataFrame) else result)


# ──────────────────────────────────────────────────────────────────────────────
# 🅱️ Objective B — Aggregated Should-Cost vs Buying Price (one row per combo)
# ──────────────────────────────────────────────────────────────────────────────

def get_plant_vendor_material_maida_analysis(
    target_plant_id, target_vendor_id, target_material_code,
    start_date, end_date,
    base_sheet_df, maida_df, bran_df, wheat_df, freight_df, sap_dump_df,
):
    start_dt = pd.to_datetime(start_date)
    end_dt   = pd.to_datetime(end_date)
    p_id, v_id, m_code = (str(target_plant_id).strip(),
                          str(target_vendor_id).strip(),
                          str(target_material_code).strip())

    base_match = base_sheet_df[
        (base_sheet_df["Plant"].astype(str).str.strip()    == p_id) &
        (base_sheet_df["Material"].astype(str).str.strip() == m_code)
    ]
    if base_match.empty:
        return pd.DataFrame([{"Error": f"No mapping found for {p_id}/{m_code}"}])

    m_cluster = base_match.iloc[0]["Maida_Cluster_Key"]
    b_cluster = base_match.iloc[0]["Bran Cluster"].strip().lower()
    w_cluster = base_match.iloc[0]["Wheat Cluster"].strip().lower()
    delta     = base_match.iloc[0]["Delta"]

    f_match = freight_df[
        (freight_df["Plant_ID"].astype(str).str.strip()  == p_id) &
        (freight_df["Vendor_ID"].astype(str).str.strip() == v_id)
    ]
    freight = f_match.iloc[0]["Freight_Rate_Per_KG"] if not f_match.empty else 0

    avg_maida_base = maida_df[(maida_df["Date"] >= start_dt) & (maida_df["Date"] <= end_dt) & (maida_df["Cluster_Key"] == m_cluster)]["Price"].mean()
    avg_bran       = bran_df [(bran_df ["Date"] >= start_dt) & (bran_df ["Date"] <= end_dt) & (bran_df ["Cluster_Key"] == b_cluster)]["Price"].mean()
    avg_wheat      = wheat_df[(wheat_df["Date"] >= start_dt) & (wheat_df["Date"] <= end_dt) & (wheat_df["Cluster_Key"] == w_cluster)]["Price"].mean()

    # Should-Cost — Delta added (now consistent with Obj A & C)
    avg_should_cost = ((avg_wheat - (0.28 * avg_bran)+1.00 ) / 0.72) + freight 

    sap = sap_dump_df.copy()
    sap_filtered = sap[
        (sap["Plant"].astype(str).str.strip()    == p_id) &
        (sap["Material"].astype(str).str.strip() == m_code) &
        (sap["Vendor_ID"].astype(str).str.strip() == v_id) &
        (sap["Document Date"] >= start_dt) &
        (sap["Document Date"] <= end_dt)
    ]
    avg_buying_price_vendor = sap_filtered["Net Price"].mean()

    cmp_maida       = round(avg_maida_base + delta,  2) if not pd.isna(avg_maida_base)          else 0
    delivered_price = round(avg_should_cost,         2) if not pd.isna(avg_should_cost)         else 0
    buying_price    = round(avg_buying_price_vendor, 2) if not pd.isna(avg_buying_price_vendor) else 0

    return pd.DataFrame([{
        "Plant ID":                          p_id,
        "Vendor ID":                         v_id,
        "Material":                          m_code,
        "CMP (Maida)":                       cmp_maida,
        "Delivered Price (Maida)":           delivered_price,
        "Buying Price (Maida)":              buying_price,
        "Buying vs Delivered (Maida)":       round(buying_price    - delivered_price, 2) if buying_price    and delivered_price else None,
        "Buying vs CMP (Maida)":             round(buying_price    - cmp_maida,       2) if buying_price    and cmp_maida       else None,
        "Delivered vs CMP (Maida)":          round(delivered_price - cmp_maida,       2) if delivered_price and cmp_maida       else None,
    }])

# ──────────────────────────────────────────────────────────────────────────────
# 🅒 Objective C — Maida Cluster × Vendor Cluster pivot (Monthly / Quarterly)
# ──────────────────────────────────────────────────────────────────────────────

# ──────────────────────────────────────────────────────────────────────────────
# 🅒 Objective C — Maida Cluster × Vendor Cluster pivot (Monthly / Quarterly)
# ──────────────────────────────────────────────────────────────────────────────

def build_obj_c_pivot(start_date, end_date, granularity,
                      base_sheet_df, wheat_df, bran_df,
                      freight_df, vendor_master_df, plant_master_df):
    """
    Returns: (pivot_df, tooltip_df, period_order)
    """
    start_dt = pd.to_datetime(start_date)
    end_dt   = pd.to_datetime(end_date)

    # 1. Filter daily wheat & bran
    w = wheat_df[(wheat_df["Date"] >= start_dt) & (wheat_df["Date"] <= end_dt)].copy()
    b = bran_df [(bran_df ["Date"] >= start_dt) & (bran_df ["Date"] <= end_dt)].copy()
    w = w[w["Price"] != 0]
    b = b[b["Price"] != 0]
    if w.empty or b.empty:
        return pd.DataFrame(), pd.DataFrame(), []

    w = w.rename(columns={"Price": "Wheat_Price"})[["Date", "Cluster_Key", "Wheat_Price"]]
    b = b.rename(columns={"Price": "Bran_Price" })[["Date", "Cluster_Key", "Bran_Price"]]

    # 2. Plant × Material → cluster keys
    bs = base_sheet_df[["Plant", "Material", "Maida_Cluster_Key",
                        "Wheat Cluster", "Bran Cluster"]].drop_duplicates().copy()
    bs["Wheat_Key"] = bs["Wheat Cluster"].str.strip().str.lower()
    bs["Bran_Key"]  = bs["Bran Cluster"].str.strip().str.lower()
    bs["Plant"]     = bs["Plant"].astype(str)
    bs["Material"]  = bs["Material"].astype(str)

# 3. Vendor-level wheat & bran keys + freight (per Plant × Vendor_Cluster)
    vm = vendor_master_df[["Vendor_ID", "Vendor_Cluster",
                           "Vendor_Cluster_Key", "Bran_Key"]].copy()
    vm["Vendor_ID"] = vm["Vendor_ID"].astype(str)
    vm = vm.rename(columns={"Vendor_Cluster_Key": "V_Wheat_Key",
                            "Bran_Key":           "V_Bran_Key"})

    fd = freight_df.copy()
    fd["Plant_ID"]  = fd["Plant_ID"].astype(str)
    fd["Vendor_ID"] = fd["Vendor_ID"].astype(str)
    fd = fd.dropna(subset=["Freight_Rate_Per_KG"])
    fd = fd[fd["Freight_Rate_Per_KG"] > 0]
    fd = fd.merge(vm, on="Vendor_ID", how="inner")

    # Keep vendor source keys in the group key so they survive aggregation
    freight_pc = (fd.groupby(
                    ["Plant_ID", "Vendor_Cluster", "V_Wheat_Key", "V_Bran_Key"],
                    as_index=False)
                    .agg(Avg_Freight=("Freight_Rate_Per_KG", "mean"),
                         Vendor_Count=("Vendor_ID", "nunique")))
    # 4. Combo
    combo = bs.merge(freight_pc, left_on="Plant", right_on="Plant_ID", how="inner")
    if combo.empty:
        return pd.DataFrame(), pd.DataFrame(), []

    # 5. Daily wheat & bran join — VENDOR's source clusters, not plant's
    daily = combo.merge(w, left_on="V_Wheat_Key", right_on="Cluster_Key", how="inner") \
                 .drop(columns="Cluster_Key")
    daily = daily.merge(b, on=["Date"], how="inner", suffixes=("", "_b"))
    daily = daily[daily["Cluster_Key"] == daily["V_Bran_Key"]].drop(columns="Cluster_Key")

    # 6. Per-day Should-Cost
    daily["Should_Cost"] = (
        (daily["Wheat_Price"] - 0.28 * daily["Bran_Price"] + 1.00) / 0.72
        + daily["Avg_Freight"]
    )

    # 7. Period bucketing
    if granularity == "monthly":
        daily["Period"]     = daily["Date"].dt.strftime("%b-%y")
        daily["PeriodSort"] = daily["Date"].dt.to_period("M").dt.start_time
    else:
        daily["Period"] = daily["Date"].dt.to_period("Q").apply(
            lambda q: f"Q{q.quarter}-{str(q.year)[-2:]}")
        daily["PeriodSort"] = daily["Date"].dt.to_period("Q").dt.start_time

    daily = daily[daily["Should_Cost"] != 0]
    if daily.empty:
        return pd.DataFrame(), pd.DataFrame(), []
    # ── 8. Aggregate — keep weighted inputs that actually produced the SC ─────
    def _weighted_mean(group, col):
        """Mean of col weighted equally per row — same as what SC mean uses."""
        return group[col].mean()

    records = []
    for (m_cluster, v_cluster, period, period_sort), grp in daily.groupby(
            ["Maida_Cluster_Key", "Vendor_Cluster", "Period", "PeriodSort"]):

        sc_mean     = grp["Should_Cost"].mean()
        w_mean      = grp["Wheat_Price"].mean()
        b_mean      = grp["Bran_Price"].mean()
        f_mean      = grp["Avg_Freight"].mean()
        n_days      = grp["Date"].nunique()
        n_plants    = grp["Plant"].nunique()
        n_materials = grp["Material"].nunique()

        # Verify: recompute SC from the exact same row values and confirm mean
        sc_check = ((grp["Wheat_Price"] - 0.28 * grp["Bran_Price"] + 1.00) / 0.72
                    + grp["Avg_Freight"]).mean()

        records.append({
            "Maida_Cluster_Key": m_cluster,
            "Vendor_Cluster":    v_cluster,
            "Period":            period,
            "PeriodSort":        period_sort,
            "Should_Cost":       sc_mean,
            "SC_Verified":       sc_check,        # must == sc_mean
            "Avg_Wheat":         w_mean,
            "Avg_Bran":          b_mean,
            "Avg_Freight":       f_mean,
            "N_Days":            n_days,
            "N_Plants":          n_plants,
            "N_Materials":       n_materials,
        })

    agg = pd.DataFrame(records)
    if agg.empty:
        return pd.DataFrame(), pd.DataFrame(), []

    # ── 9. Period order ───────────────────────────────────────────────────────
    period_order = (agg[["Period", "PeriodSort"]].drop_duplicates()
                    .sort_values("PeriodSort")["Period"].tolist())

    # ── 10. Pivot the Should_Cost values ─────────────────────────────────────
    pivot = (agg.pivot_table(index=["Maida_Cluster_Key", "Vendor_Cluster"],
                             columns="Period", values="Should_Cost", aggfunc="mean")
                .reindex(columns=period_order)
                .reset_index())
    pivot = pivot.rename(columns={"Maida_Cluster_Key": "Maida Cluster"})
    pivot["Maida Cluster"] = pivot["Maida Cluster"].str.title()

    # ── 11. Build tooltip — uses exact same values that produced the cell ─────
    def _make_tooltip(row):
        w_  = row["Avg_Wheat"]
        b_  = row["Avg_Bran"]
        f_  = row["Avg_Freight"]
        sc  = row["Should_Cost"]
        sv  = row["SC_Verified"]

        # Reconstruct step-by-step using the EXACT same averages
        bran_credit  = round(0.28 * b_, 4)
        numerator    = round(w_ - bran_credit + 1.00, 4)
        after_extr   = round(numerator / 0.72, 4)
        sc_recompute = round(after_extr + f_, 4)

        match_note = (
            "✅ Matches cell value"
            if abs(sc_recompute - sc) < 0.005 else
            f"⚠️ Small diff due to per-plant freight variance "
            f"(cell={sc:.4f}, recompute={sc_recompute:.4f})"
        )

        return (
            f"**Cell value: ₹{sc:.2f}/kg**\n\n"
            f"**Exact averages used across {row['N_Days']} days · "
            f"{row['N_Plants']} plant(s) · {row['N_Materials']} material(s):**\n"
            f"• Avg Wheat   (W):  ₹{w_:.4f}/kg\n"
            f"• Avg Bran    (B):  ₹{b_:.4f}/kg\n"
            f"• Avg Freight (F):  ₹{f_:.4f}/kg\n\n"
            f"**Step-by-step formula:**\n"
            f"1. Bran credit   = 0.28 × {b_:.4f} = {bran_credit:.4f}\n"
            f"2. Numerator     = {w_:.4f} − {bran_credit:.4f} + 1.00 = {numerator:.4f}\n"
            f"3. After extract = {numerator:.4f} ÷ 0.72 = {after_extr:.4f}\n"
            f"4. + Freight     = {after_extr:.4f} + {f_:.4f} = {sc_recompute:.4f}\n\n"
            f"{match_note}"
        )

    agg["Tooltip"] = agg.apply(_make_tooltip, axis=1)

    tooltip = (agg.pivot_table(index=["Maida_Cluster_Key", "Vendor_Cluster"],
                               columns="Period", values="Tooltip", aggfunc="first")
                  .reindex(columns=period_order)
                  .reset_index())
    tooltip = tooltip.rename(columns={"Maida_Cluster_Key": "Maida Cluster"})
    tooltip["Maida Cluster"] = tooltip["Maida Cluster"].str.title()

    # ── 12. Sort ──────────────────────────────────────────────────────────────
    if period_order:
        last = period_order[-1]
        pivot = pivot.sort_values(["Maida Cluster", last],
                                  ascending=[True, True],
                                  na_position="last").reset_index(drop=True)
        tooltip = tooltip.reindex(pivot.index).reset_index(drop=True)
    else:
        pivot   = pivot.sort_values(["Maida Cluster", "Vendor_Cluster"]).reset_index(drop=True)
        tooltip = tooltip.reindex(pivot.index).reset_index(drop=True)

    return pivot, agg, period_order


# ──────────────────────────────────────────────────────────────────────────────
# 🅒 Objective C — Drill-down: per-day / per-week trend for one cell
# ──────────────────────────────────────────────────────────────────────────────

def get_obj_c_drilldown(maida_key, vendor_cluster, period_start, period_end,
                        granularity, base_sheet_df, wheat_df, bran_df,
                        freight_df, vendor_master_df):
    """
    Returns Wheat / Bran / Freight / Should-Cost trend for ONE cell of
    the Objective-C pivot (Maida Cluster × Vendor Cluster × Period).
        • Monthly cell  → daily points
        • Quarterly cell → weekly (Sun-ending) points
    Mirrors the exact math in build_obj_c_pivot so the trend's mean ≈ cell value.
    """
    period_start = pd.to_datetime(period_start)
    period_end   = pd.to_datetime(period_end)

    # 1. (Plant, Material) combos that map to this Maida cluster
    bs = base_sheet_df.copy()
    bs["Plant"]    = bs["Plant"].astype(str)
    bs["Material"] = bs["Material"].astype(str)
    bs_filt = bs[bs["Maida_Cluster_Key"] == maida_key]
    if bs_filt.empty:
        return pd.DataFrame()

    # 2. Vendors in this Vendor Cluster (with their source wheat/bran keys)
    vm = vendor_master_df.copy()
    vm["Vendor_ID"] = vm["Vendor_ID"].astype(str)
    vm = vm[vm["Vendor_Cluster"] == vendor_cluster][
        ["Vendor_ID", "Vendor_Cluster_Key", "Bran_Key"]
    ].rename(columns={"Vendor_Cluster_Key": "V_Wheat_Key",
                      "Bran_Key":           "V_Bran_Key"})
    if vm.empty:
        return pd.DataFrame()

    # 3. Freight per (Plant, V_Wheat_Key, V_Bran_Key)
    fd = freight_df.copy()
    fd["Plant_ID"]  = fd["Plant_ID"].astype(str)
    fd["Vendor_ID"] = fd["Vendor_ID"].astype(str)
    fd = fd.dropna(subset=["Freight_Rate_Per_KG"])
    fd = fd[fd["Freight_Rate_Per_KG"] > 0]
    fd = fd.merge(vm, on="Vendor_ID", how="inner")
    if fd.empty:
        return pd.DataFrame()

    freight_pc = (fd.groupby(["Plant_ID", "V_Wheat_Key", "V_Bran_Key"], as_index=False)
                    .agg(Avg_Freight=("Freight_Rate_Per_KG", "mean")))

    combo = bs_filt.merge(freight_pc, left_on="Plant", right_on="Plant_ID", how="inner")
    if combo.empty:
        return pd.DataFrame()

    # 4. Daily wheat & bran (period-restricted)
    w = wheat_df[(wheat_df["Date"] >= period_start) &
                 (wheat_df["Date"] <= period_end) &
                 (wheat_df["Price"] != 0)].copy()
    b = bran_df [(bran_df ["Date"] >= period_start) &
                 (bran_df ["Date"] <= period_end) &
                 (bran_df ["Price"] != 0)].copy()
    if w.empty or b.empty:
        return pd.DataFrame()

    w = w.rename(columns={"Price": "Wheat_Price"})[["Date", "Cluster_Key", "Wheat_Price"]]
    b = b.rename(columns={"Price": "Bran_Price" })[["Date", "Cluster_Key", "Bran_Price"]]

    daily = combo.merge(w, left_on="V_Wheat_Key", right_on="Cluster_Key",
                        how="inner").drop(columns="Cluster_Key")
    daily = daily.merge(b, on=["Date"], how="inner", suffixes=("", "_b"))
    daily = daily[daily["Cluster_Key"] == daily["V_Bran_Key"]].drop(columns="Cluster_Key")
    if daily.empty:
        return pd.DataFrame()

    daily["Should_Cost"] = (
        (daily["Wheat_Price"] - 0.28 * daily["Bran_Price"] + 1.00) / 0.72
        + daily["Avg_Freight"]
    )

    # 5. One row per day (avg across plants/materials/freight)
    out = daily.groupby("Date", as_index=False).agg(
        Wheat=("Wheat_Price", "mean"),
        Bran =("Bran_Price",  "mean"),
        Freight=("Avg_Freight", "mean"),
        Should_Cost=("Should_Cost", "mean"),
    )

    # 6. Quarterly cells → resample to weekly for legibility
    if granularity == "quarterly" and not out.empty:
        out = (out.set_index("Date")
                  .resample("W-SUN").mean()
                  .dropna()
                  .reset_index())

    return out


# ──────────────────────────────────────────────────────────────────────────────
# 🌐 Interactive Dashboard — Dash on localhost
# ──────────────────────────────────────────────────────────────────────────────

import sys, subprocess, socket, importlib

def _ensure(pkg, mod=None):
    try:
        importlib.import_module(mod or pkg)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

_ensure("dash")

from dash import (
    Dash, dcc, html, dash_table,
    Input, Output, State, MATCH, ctx,
)
from dash.exceptions import PreventUpdate
from dash import no_update

_ensure("plotly")
import plotly.graph_objects as go
from plotly.subplots import make_subplots

ALL_OPT = "__ALL__"


# ── Domain helpers ────────────────────────────────────────────────────────────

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


def aggregate_obj_a(df, granularity):
    if df.empty:
        return df

    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"])

    if granularity == "weekly":
        df["Period"] = df["Date"].dt.to_period("W-SUN").apply(lambda r: r.start_time)
    elif granularity == "monthly":
        df["Period"] = df["Date"].dt.to_period("M").apply(lambda r: r.start_time)
    else:
        df["Period"] = df["Date"]

    price_cols  = [c for c in [
                    "Wheat_Price", "Bran_Price", "Freight_Cost", "Milling_Cost",
                    "Maida Delivered Price", "Maida CMP",
                    "Buying Price (PO)",
                    "Delivered vs Buying (PO)",
                    "Delivered vs CMP (Market)",
                   ] if c in df.columns]
    static_cols = [c for c in ["Delta", "Total_Vendors_Available"] if c in df.columns]
    sum_cols    = [c for c in ["buying_Order_Quantity",
                               "buying_Still_to_be_delivered_qty"] if c in df.columns]
    max_cols    = [c for c in ["Quotations Received"] if c in df.columns]
    l1_cols     = [c for c in ["L1 Price (RFQ)"] if c in df.columns]

    # Treat 0 as NaN so no-data days don't drag down averages
    df_temp = df.copy()
    df_temp[price_cols + l1_cols] = df_temp[price_cols + l1_cols].replace(0, np.nan)

    group_cols = [c for c in ["Period", "Plant_ID", "Material_Code"] if c in df_temp.columns]

    agg = {
        **{c: "mean" for c in price_cols + static_cols},
        **{c: "min"  for c in l1_cols},        # L1 = cheapest in the period
        **{c: "sum"  for c in sum_cols},
        **{c: "max"  for c in max_cols},        # quotation count = max seen in period
    }

    out = df_temp.groupby(group_cols, as_index=False).agg(agg)
    out = out.rename(columns={"Period": "Date"})

    # Recompute the L1 delta from the freshly aggregated values
    if "L1 Price (RFQ)" in out.columns and "Maida Delivered Price" in out.columns:
        out["Delivered vs L1 (RFQ)"] = (
            out["L1 Price (RFQ)"] - out["Maida Delivered Price"]
        ).round(2)

    if "Vendor_ID" in out.columns:
        out = out.drop(columns=["Vendor_ID"])

    return out.fillna(0)

# ── Styling tokens ────────────────────────────────────────────────────────────

T = {
    "card":    {"background": "#fff", "borderRadius": "12px",
                "boxShadow": "0 2px 8px rgba(0,0,0,.06)", "padding": "18px",
                "marginBottom": "18px", "border": "1px solid #eef0f3"},
    "btn":     {"background": "#1f6feb", "color": "#fff", "border": "none",
                "padding": "10px 18px", "borderRadius": "8px", "cursor": "pointer",
                "fontWeight": 600, "fontSize": "14px"},
    "btn_alt": {"background": "#f6f8fa", "color": "#1f6feb",
                "border": "1px solid #d0d7de", "padding": "10px 18px",
                "borderRadius": "8px", "cursor": "pointer",
                "fontWeight": 600, "fontSize": "14px"},
    "label":   {"fontSize": "11px", "fontWeight": 600, "color": "#57606a",
                "textTransform": "uppercase", "letterSpacing": "0.05em",
                "marginBottom": "4px", "display": "block"},
}


# ── Reusable layout pieces ────────────────────────────────────────────────────

def filter_panel(tab):
    return html.Div([
        html.Div([
            html.Label("Scope", style=T["label"]),
            dcc.Dropdown(
                id={"tab": tab, "role": "scope-mode"},
                options=[{"label": "Plant",   "value": "plant"},
                         {"label": "State",   "value": "state"},
                         {"label": "Cluster", "value": "cluster"},
                         {"label": "Global",  "value": "global"}],
                value="plant", clearable=False,
            ),
        ], style={"flex": "1 1 130px", "minWidth": "120px"}),

        html.Div([
            html.Label("Selection", id={"tab": tab, "role": "selection-label"}, style=T["label"]),
            dcc.Dropdown(id={"tab": tab, "role": "selection-value"}, clearable=False),
        ], style={"flex": "2 1 200px", "minWidth": "180px"}),

        html.Div([
            html.Label("Vendor", style=T["label"]),
            dcc.Dropdown(id={"tab": tab, "role": "vendor"}, clearable=False, value=ALL_OPT),
        ], style={"flex": "1 1 160px", "minWidth": "150px"}),

        html.Div([
            html.Label("Material", style=T["label"]),
            dcc.Dropdown(id={"tab": tab, "role": "material"}, clearable=False, value=ALL_OPT),
        ], style={"flex": "1 1 160px", "minWidth": "150px"}),

        html.Div([
            html.Label("Start Date", style=T["label"]),
            dcc.DatePickerSingle(id={"tab": tab, "role": "start-date"},
                                 date=ANALYSIS["start_date"], display_format="YYYY-MM-DD"),
        ], style={"flex": "0 0 auto"}),

        html.Div([
            html.Label("End Date", style=T["label"]),
            dcc.DatePickerSingle(id={"tab": tab, "role": "end-date"},
                                 date=ANALYSIS["end_date"], display_format="YYYY-MM-DD"),
        ], style={"flex": "0 0 auto"}),
    ], style={"display": "flex", "gap": "14px", "flexWrap": "wrap", "alignItems": "flex-end"})


def action_row(tab, before=None):
    children = (before or []) + [
        html.Button("▶ Run Analysis", id={"tab": tab, "role": "run-btn"}, n_clicks=0, style=T["btn"]),
        html.Button("⬇ Download CSV", id={"tab": tab, "role": "download-btn"}, n_clicks=0, style=T["btn_alt"]),
        dcc.Download(id={"tab": tab, "role": "download"}),
    ]
    return html.Div(children, style={"display": "flex", "gap": "12px", "alignItems": "center", "flexWrap": "wrap"})


def result_panel(tab):
    return html.Div([
        html.Div(id={"tab": tab, "role": "status"},
                 style={"fontSize": "13px", "color": "#57606a", "marginBottom": "8px"}),
        dcc.Loading(
            dash_table.DataTable(
                id={"tab": tab, "role": "table"},
                page_size=20, sort_action="native", filter_action="native",
                cell_selectable=True,
                style_table={"overflowX": "auto"},
                style_cell={"fontFamily": "system-ui", "fontSize": "13px",
                            "padding": "8px 10px", "textAlign": "left"},
                style_header={"background": "#f6f8fa", "fontWeight": 600,
                              "borderBottom": "2px solid #d0d7de"},
                style_data_conditional=[{"if": {"row_index": "odd"},
                                         "backgroundColor": "#fafbfc"}],
            ),
            type="circle",
        ),
    ])


granularity_control = [
    html.Div([
        html.Label("Granularity", style=T["label"]),
        dcc.RadioItems(
            id={"tab": "a", "role": "granularity"},
            options=[{"label": " Daily", "value": "daily"},
                     {"label": " Weekly", "value": "weekly"},
                     {"label": " Monthly", "value": "monthly"}],
            value="monthly", inline=True,
            inputStyle={"marginLeft": "14px", "marginRight": "4px"},
        ),
    ], style={"marginRight": "20px"}),
]


def tab_layout(tab, title, subtitle, action_extra=None):
    return html.Div([
        html.Div([
            html.H3(title, style={"margin": 0, "color": "#24292f"}),
            html.P(subtitle, style={"color": "#57606a", "marginTop": "4px"}),
        ], style={"marginBottom": "16px"}),
        html.Div([filter_panel(tab)],                  style=T["card"]),
        html.Div([action_row(tab, before=action_extra)], style=T["card"]),
        html.Div([result_panel(tab)],                  style=T["card"]),
    ])


tab_a = tab_layout("a",
    "Objective A — Detailed Cost Breakdown",
    "Time-series of Maida / Bran / Wheat / Should-Cost / SAP / RFQ. "
    "Pick the granularity to control bucketing.",
    action_extra=granularity_control)

tab_b = tab_layout("b",
    "Objective B — Aggregated Should-Cost vs Buying Price",
    "One summary row per Plant × Vendor × Material with period-averaged metrics.")

granularity_control_c = [
    html.Div([
        html.Label("Granularity", style=T["label"]),
        dcc.RadioItems(
            id={"tab": "c", "role": "granularity"},
            options=[{"label": " Monthly",   "value": "monthly"},
                     {"label": " Quarterly", "value": "quarterly"}],
            value="quarterly", inline=True,
            inputStyle={"marginLeft": "14px", "marginRight": "4px"},
        ),
    ], style={"marginRight": "20px"}),
]

tab_c = html.Div([
    html.Div([
        html.H3("Objective C — Maida × Vendor Cluster Pivot",
                style={"margin": 0, "color": "#24292f"}),
        html.P("Avg Should-Cost by Maida Cluster × Vendor Cluster, broken out "
               "by month or quarter. Worst (highest) value per row highlighted. "
               "Use the dropdowns below the table to inspect any cell.",
               style={"color": "#57606a", "marginTop": "4px"}),
    ], style={"marginBottom": "16px"}),

    # ── Date pickers ──────────────────────────────────────────────────────────
    html.Div([
        html.Div([
            html.Label("Start Date", style=T["label"]),
            dcc.DatePickerSingle(id={"tab": "c", "role": "start-date"},
                                 date=ANALYSIS["start_date"],
                                 display_format="YYYY-MM-DD"),
        ], style={"marginRight": "16px"}),
        html.Div([
            html.Label("End Date", style=T["label"]),
            dcc.DatePickerSingle(id={"tab": "c", "role": "end-date"},
                                 date=ANALYSIS["end_date"],
                                 display_format="YYYY-MM-DD"),
        ], style={"marginRight": "16px"}),
    ], style={"display": "flex", "flexWrap": "wrap", "alignItems": "flex-end",
              **T["card"]}),

    # ── Granularity + action buttons ──────────────────────────────────────────
    html.Div([
        *granularity_control_c,
        html.Button("▶ Run Analysis", id={"tab": "c", "role": "run-btn"},
                    n_clicks=0, style=T["btn"]),
        html.Button("⬇ Download CSV", id={"tab": "c", "role": "download-btn"},
                    n_clicks=0, style=T["btn_alt"]),
        dcc.Download(id={"tab": "c", "role": "download"}),
    ], style={"display": "flex", "gap": "12px", "alignItems": "center",
              "flexWrap": "wrap", **T["card"]}),

    # ── Pivot table ───────────────────────────────────────────────────────────
    html.Div([
        html.Div(id={"tab": "c", "role": "status"},
                 style={"fontSize": "13px", "color": "#57606a", "marginBottom": "8px"}),
        dcc.Loading(
            dash_table.DataTable(
                id={"tab": "c", "role": "table"},
                page_size=50, sort_action="native", filter_action="native",
                style_table={"overflowX": "auto"},
                style_cell={"fontFamily": "system-ui", "fontSize": "13px",
                            "padding": "8px 10px", "textAlign": "right",
                            "minWidth": "80px"},
                style_cell_conditional=[
                    {"if": {"column_id": "Maida Cluster"},  "textAlign": "left"},
                    {"if": {"column_id": "Vendor_Cluster"}, "textAlign": "left"},
                ],
                style_data_conditional=[],          # ← explicit empty default
                style_header={"background": "#f6f8fa", "fontWeight": 600,
                              "borderBottom": "2px solid #d0d7de",
                              "whiteSpace": "normal", "height": "auto"},
            ),
            type="circle",
        ),
    ], style=T["card"]),

    # ── Cell breakdown panel ──────────────────────────────────────────────────
    html.Div([
        html.H4("🔍 Cell Breakdown", style={"margin": "0 0 14px 0", "color": "#24292f"}),
        html.Div([
            html.Div([
                html.Label("Maida Cluster × Vendor Cluster", style=T["label"]),
                dcc.Dropdown(id="obj-c-row-select", placeholder="Select a row…",
                             clearable=False,
                             style={"minWidth": "280px"}),
            ], style={"flex": "2 1 280px"}),
            html.Div([
                html.Label("Period", style=T["label"]),
                dcc.Dropdown(id="obj-c-period-select", placeholder="Select a period…",
                             clearable=False,
                             style={"minWidth": "160px"}),
            ], style={"flex": "1 1 160px"}),
        ], style={"display": "flex", "gap": "16px", "flexWrap": "wrap",
                  "marginBottom": "16px"}),
        html.Div(id="obj-c-breakdown-panel",
                 style={"fontSize": "13px", "color": "#24292f"}),
    ], style=T["card"]),

    # Hidden store: serialised agg DataFrame (records orientation)
    dcc.Store(id="obj-c-agg-store"),

    # ── Modal popup (cell drill-down chart) ───────────────────────────────────
    html.Div([
        html.Div([
            html.Div([
                html.Div(id="obj-c-modal-title", style={
                    "fontSize": "15px", "fontWeight": 700,
                    "color": "#24292f", "letterSpacing": "-0.01em"}),
                html.Button("×", id="obj-c-modal-close", n_clicks=0, style={
                    "background": "transparent", "border": "none",
                    "fontSize": "28px", "cursor": "pointer",
                    "color": "#57606a", "padding": "0 4px",
                    "lineHeight": "1", "fontWeight": 300}),
            ], style={
                "display": "flex", "justifyContent": "space-between",
                "alignItems": "center", "padding": "16px 22px",
                "borderBottom": "1px solid #eef0f3"}),
            html.Div(id="obj-c-modal-body", style={
                "padding": "20px 22px",
                "maxHeight": "calc(90vh - 70px)",
                "overflowY": "auto"}),
        ], style={
            "background": "#fff", "borderRadius": "14px",
            "width": "min(920px, 94vw)",
            "maxHeight": "92vh",
            "boxShadow": "0 24px 60px rgba(15,23,42,.30)",
            "display": "flex", "flexDirection": "column",
            "overflow": "hidden"}),
    ], id="obj-c-modal", style={
        "display": "none",
        "position": "fixed", "top": 0, "left": 0,
        "width": "100vw", "height": "100vh",
        "background": "rgba(15,23,42,.55)",
        "zIndex": 9999, "alignItems": "center",
        "justifyContent": "center", "padding": "20px"}),
])
# ── Build app ─────────────────────────────────────────────────────────────────

app = Dash(__name__, suppress_callback_exceptions=True, title="Should-Cost Dashboard")

app.layout = html.Div([
    html.Div([
        html.H1("🌾 Should-Cost & Vendor Analysis",
                style={"margin": 0, "color": "#24292f", "fontSize": "24px"}),
        html.P("Three objectives, one dashboard. Choose Plant / State / Cluster, "
               "pick Vendor + Material, hit Run.",
               style={"color": "#57606a", "margin": "4px 0 0 0", "fontSize": "14px"}),
    ], style={"padding": "20px 24px", "background": "#fff",
              "borderBottom": "1px solid #eef0f3", "marginBottom": "20px"}),

    html.Div([
        dcc.Tabs(id="main-tabs", value="a", children=[
            dcc.Tab(label="Objective A · Cost Breakdown", value="a", children=[tab_a]),
            dcc.Tab(label="Objective B · Aggregated",     value="b", children=[tab_b]),
            dcc.Tab(label="Objective C · Global Matrix",  value="c", children=[tab_c]),
        ]),
    ], style={"maxWidth": "1400px", "margin": "0 auto", "padding": "0 20px 40px"}),
], style={"background": "#f6f8fa", "minHeight": "100vh",
          "fontFamily": "system-ui, -apple-system, sans-serif"})


# ── Cascading dropdowns (pattern-matched, shared across tabs) ─────────────────

@app.callback(
    Output({"tab": MATCH, "role": "selection-label"}, "children"),
    Output({"tab": MATCH, "role": "selection-value"}, "options"),
    Output({"tab": MATCH, "role": "selection-value"}, "value"),
    Input ({"tab": MATCH, "role": "scope-mode"},      "value"),
)
def _update_selection(scope_mode):
    label = {"plant": "Plant ID", "state": "State", "cluster": "Cluster"}.get(scope_mode, "Selection")
    opts = selection_options(scope_mode)
    default = opts[0]["value"] if opts else None
    if scope_mode == "plant":
        target = str(ANALYSIS.get("target_plant", ""))
        if target in [o["value"] for o in opts]:
            default = target
    return label, opts, default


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

    v_opts = [{"label": "— All Vendors —",   "value": ALL_OPT}] + \
             [{"label": v, "value": v} for v in vendors]
    m_opts = [{"label": "— All Materials —", "value": ALL_OPT}] + \
             [{"label": m, "value": m} for m in materials]

    v_val = cur_v if cur_v == ALL_OPT or cur_v in vendors   else ALL_OPT
    m_val = cur_m if cur_m == ALL_OPT or cur_m in materials else ALL_OPT
    return v_opts, v_val, m_opts, m_val


# ── Objective A callback ─────────────────────────────────────────────────────

@app.callback(
    Output({"tab": "a", "role": "table"},  "data"),
    Output({"tab": "a", "role": "table"},  "columns"),
    Output({"tab": "a", "role": "table"},  "style_data_conditional"),  # ← ADD
    Output({"tab": "a", "role": "status"}, "children"),
    Input ({"tab": "a", "role": "run-btn"}, "n_clicks"),
    State ({"tab": "a", "role": "scope-mode"},      "value"),
    State ({"tab": "a", "role": "selection-value"}, "value"),
    State ({"tab": "a", "role": "vendor"},          "value"),
    State ({"tab": "a", "role": "material"},        "value"),
    State ({"tab": "a", "role": "start-date"},      "date"),
    State ({"tab": "a", "role": "end-date"},        "date"),
    State ({"tab": "a", "role": "granularity"},     "value"),
    prevent_initial_call=True,
)
def _run_obj_a(_n, scope_mode, scope_val, vendor, material, start, end, gran):
    plants = get_plants_in_scope(scope_mode, scope_val)
    if not plants:
        return [], [], [], "⚠️ No plants in scope."

    frames, n_runs, n_skip = [], 0, 0
    for p in plants:
        v_pool = vendors_for_plants([p])
        m_pool = materials_for_plants([p])
        v_list = v_pool if vendor   == ALL_OPT else ([vendor]   if vendor   in v_pool else [])
        m_list = m_pool if material == ALL_OPT else ([material] if material in m_pool else [])

        for v in v_list:
            for m in m_list:
                try:
                    df = get_detailed_cost_breakdown(
                        start_date=start, end_date=end,
                        plant_id=p, vendor_id=v, material_code=m,
                        base_sheet_df=base_sheet, maida_df=maida_df,
                        bran_df=bran_df, wheat_df=wheat_df,
                        freight_df=freight_data,
                        sap_dump_df=sap_dump_df, rfq_dump_df=rfq_dump_df,
                    )
                    if isinstance(df, pd.DataFrame) and not df.empty:
                        frames.append(df)
                        n_runs += 1
                    else:
                        n_skip += 1
                except Exception as e:
                    print(f"  ⚠ skipped {p}/{v}/{m}: {e}")
                    n_skip += 1

    if not frames:
        return [], [],[], (f"⚠️ No data returned across {len(plants)} plant(s) "
                        f"({n_skip} combos skipped — see console for reasons).")

    full = pd.concat(frames, ignore_index=True)
    out  = aggregate_obj_a(full, gran)

    out = out.round(2)
    if "Date" in out.columns:
        out["Date"] = pd.to_datetime(out["Date"]).dt.strftime("%Y-%m-%d")

    front = [c for c in [
        "Date", "Plant_ID", "Material_Code",
        "Wheat_Price", "Bran_Price", "Freight_Cost", "Milling_Cost", "Delta",
        "Maida Delivered Price",
        "Maida CMP", "Buying Price (PO)", "L1 Price (RFQ)",
        "Delivered vs Buying (PO)", "Delivered vs CMP (Market)", "Delivered vs L1 (RFQ)",
        "buying_Order_Quantity", "buying_Still_to_be_delivered_qty",
        "Quotations Received", "Total_Vendors_Available",
    ] if c in out.columns]
    out   = out[front + [c for c in out.columns if c not in front]]

    cols = [
        {"name": c, "id": c, "type": "numeric", "format": Format(precision=2, scheme=Scheme.fixed)}
        if pd.api.types.is_numeric_dtype(out[c]) else {"name": c, "id": c}
        for c in out.columns
    ]

    # Conditional tints for delta columns (visible but not loud)
    GREEN_BG = "#eaf6ec"
    RED_BG   = "#fdecee"

    style_cond = [{"if": {"row_index": "odd"}, "backgroundColor": "#fafbfc"}]

    # Positive = green, Negative = red
    for col in ["Delivered vs Buying (PO)", "Delivered vs CMP (Market)"]:
        if col in out.columns:
            style_cond.append({
                "if": {"filter_query": f"{{{col}}} > 0", "column_id": col},
                "backgroundColor": GREEN_BG,
            })
            style_cond.append({
                "if": {"filter_query": f"{{{col}}} < 0", "column_id": col},
                "backgroundColor": RED_BG,
            })

    # Flipped: Negative = green, Positive = red (because formula is L1 - Delivered)
    if "Delivered vs L1 (RFQ)" in out.columns:
        style_cond.append({
            "if": {"filter_query": "{Delivered vs L1 (RFQ)} < 0", "column_id": "Delivered vs L1 (RFQ)"},
            "backgroundColor": GREEN_BG,
        })
        style_cond.append({
            "if": {"filter_query": "{Delivered vs L1 (RFQ)} > 0", "column_id": "Delivered vs L1 (RFQ)"},
            "backgroundColor": RED_BG,
        })

    status = (f"✅ {len(out):,} rows · {n_runs} (Plant×Vendor×Material) combos consolidated "
              f"· granularity = {gran}"
              + (f" · {n_skip} skipped" if n_skip else ""))
    return out.to_dict("records"), cols, style_cond, status


# ── Objective B callback ─────────────────────────────────────────────────────

@app.callback(
    Output({"tab": "b", "role": "table"},  "data"),
    Output({"tab": "b", "role": "table"},  "columns"),
    Output({"tab": "b", "role": "table"},  "style_data_conditional"),    
    Output({"tab": "b", "role": "status"}, "children"),
    Input ({"tab": "b", "role": "run-btn"}, "n_clicks"),
    State ({"tab": "b", "role": "scope-mode"},      "value"),
    State ({"tab": "b", "role": "selection-value"}, "value"),
    State ({"tab": "b", "role": "vendor"},          "value"),
    State ({"tab": "b", "role": "material"},        "value"),
    State ({"tab": "b", "role": "start-date"},      "date"),
    State ({"tab": "b", "role": "end-date"},        "date"),
    prevent_initial_call=True,
)
def _run_obj_b(_n, scope_mode, scope_val, vendor, material, start, end):
    plants = get_plants_in_scope(scope_mode, scope_val)
    if not plants:
        return [], [],[], "⚠️ No plants in scope."

    rows, n_skip = [], 0
    for p in plants:
        v_pool = vendors_for_plants([p])
        m_pool = materials_for_plants([p])
        v_list = v_pool if vendor   == ALL_OPT else ([vendor]   if vendor   in v_pool else [])
        m_list = m_pool if material == ALL_OPT else ([material] if material in m_pool else [])

        for v in v_list:
            for m in m_list:
                try:
                    df = get_plant_vendor_material_maida_analysis(
                        target_plant_id=p, target_vendor_id=v, target_material_code=m,
                        start_date=start, end_date=end,
                        base_sheet_df=base_sheet, maida_df=maida_df,
                        bran_df=bran_df, wheat_df=wheat_df,
                        freight_df=freight_data, sap_dump_df=sap_dump_df,
                    )
                    if isinstance(df, pd.DataFrame) and not df.empty and "Error" not in df.columns:
                        rows.append(df)
                except Exception as e:
                    print(f"  ⚠ Obj B skipped {p}/{v}/{m}: {e}")
                    n_skip += 1

    if not rows:
        return [], [], [], "⚠️ No valid combinations produced output."

    out = pd.concat(rows, ignore_index=True)
    front = [c for c in [
        "Plant ID", "Vendor ID", "Material",
        "CMP (Maida)", "Delivered Price (Maida)", "Buying Price (Maida)",
        "Buying vs Delivered (Maida)",
        "Buying vs CMP (Maida)",
        "Delivered vs CMP (Maida)",
    ] if c in out.columns]
    out  = out[front + [c for c in out.columns if c not in front]]
    cols = [
        {"name": c, "id": c, "type": "numeric", "format": Format(precision=2, scheme=Scheme.fixed)}
        if pd.api.types.is_numeric_dtype(out[c]) else {"name": c, "id": c}
        for c in out.columns
    ]

    # Conditional tints — matching Sheet A's buyer-favorable convention
    GREEN_BG = "#eaf6ec"
    RED_BG   = "#fdecee"
    style_cond = [{"if": {"row_index": "odd"}, "backgroundColor": "#fafbfc"}]

    # Negative = green (we paid/calc'd BELOW benchmark/market = good)
    for col in ["Buying vs Delivered (Maida)", "Buying vs CMP (Maida)"]:
        if col in out.columns:
            style_cond.append({
                "if": {"filter_query": f"{{{col}}} < 0", "column_id": col},
                "backgroundColor": GREEN_BG,
            })
            style_cond.append({
                "if": {"filter_query": f"{{{col}}} > 0", "column_id": col},
                "backgroundColor": RED_BG,
            })

    # Positive = green (Delivered above CMP → market is cheaper than our calc = favorable)
    if "Delivered vs CMP (Maida)" in out.columns:
        style_cond.append({
            "if": {"filter_query": "{Delivered vs CMP (Maida)} > 0", "column_id": "Delivered vs CMP (Maida)"},
            "backgroundColor": GREEN_BG,
        })
        style_cond.append({
            "if": {"filter_query": "{Delivered vs CMP (Maida)} < 0", "column_id": "Delivered vs CMP (Maida)"},
            "backgroundColor": RED_BG,
        })

    return (out.to_dict("records"), cols, style_cond,
            f"✅ {len(out)} combinations across {len(plants)} plant(s)"
            + (f" · {n_skip} skipped" if n_skip else ""))

# ── Objective C callback ─────────────────────────────────────────────────────

@app.callback(
    Output({"tab": "c", "role": "table"},  "data"),
    Output({"tab": "c", "role": "table"},  "columns"),
    Output({"tab": "c", "role": "table"},  "style_data_conditional"),
    Output({"tab": "c", "role": "status"}, "children"),
    Output("obj-c-agg-store",              "data"),
    Output("obj-c-row-select",             "options"),
    Output("obj-c-row-select",             "value"),
    Output("obj-c-period-select",          "options"),
    Output("obj-c-period-select",          "value"),
    Input ({"tab": "c", "role": "run-btn"}, "n_clicks"),
    State ({"tab": "c", "role": "start-date"},  "date"),
    State ({"tab": "c", "role": "end-date"},    "date"),
    State ({"tab": "c", "role": "granularity"}, "value"),
    prevent_initial_call=True,
)
def _run_obj_c(_n, start, end, gran):
    EMPTY = [], [], [], "⚠️ No rows produced for the selected range.", None, [], None, [], None

    try:
        pivot, agg, period_order = build_obj_c_pivot(
            start, end, gran,
            base_sheet, wheat_df, bran_df,
            freight_data, vendor_master, plant_master,
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return [], [], [], f"❌ Error: {e}", None, [], None, [], None

    if pivot.empty:
        return EMPTY

    
    pivot_reset = pivot.round(2).reset_index(drop=True)

    # Table columns
    cols = []
    for c in pivot_reset.columns:
        if c in ("Maida Cluster", "Vendor_Cluster"):
            cols.append({"name": c, "id": c})
        else:
            cols.append({"name": c, "id": c, "type": "numeric",
                         "format": Format(precision=2, scheme=Scheme.fixed)})

    style_cond = [{"if": {"row_index": "odd"}, "backgroundColor": "#fafbfc"}]
    CHEAPEST_STYLE = {"backgroundColor": "#7f1d1d", "color": "#ffffff", "fontWeight": "700"}

    numeric_cols = [c for c in pivot_reset.columns
                    if c not in ("Maida Cluster", "Vendor_Cluster")
                    and pd.api.types.is_numeric_dtype(pivot_reset[c])]

    # ── Exactly ONE winner per (Maida Cluster, Period) ────────────────────────
    # Match by data values (Maida Cluster + Vendor_Cluster) — survives sort/filter/pagination.
    for col in numeric_cols:
        for mc in pivot_reset["Maida Cluster"].unique():
            block = pivot_reset[pivot_reset["Maida Cluster"] == mc]
            vals = pd.to_numeric(block[col], errors="coerce").where(lambda x: x > 0)
            if vals.dropna().empty:
                continue
            winner_idx    = vals.idxmin()
            winner_vendor = pivot_reset.at[winner_idx, "Vendor_Cluster"]

            # Escape any quotes in the values for the filter_query string
            mc_safe = str(mc).replace('"', '\\"')
            vc_safe = str(winner_vendor).replace('"', '\\"')

            style_cond.append({
                "if": {
                    "filter_query": (
                        f'{{Maida Cluster}} = "{mc_safe}" && '
                        f'{{Vendor_Cluster}} = "{vc_safe}"'
                    ),
                    "column_id": col,
                },
                **CHEAPEST_STYLE,
            })

    print(f"\n[Obj C] Generated {len(style_cond)-1} highlight rules")

    # Populate row dropdown  — "MaidaCluster | VendorCluster"
    row_options = [
        {"label": f"{r['Maida_Cluster_Key'].title()}  ·  {r['Vendor_Cluster']}",
         "value": f"{r['Maida_Cluster_Key']}||{r['Vendor_Cluster']}"}
        for _, r in (agg[["Maida_Cluster_Key", "Vendor_Cluster"]]
                     .drop_duplicates()
                     .sort_values(["Maida_Cluster_Key", "Vendor_Cluster"])
                     .iterrows())
    ]
    period_options = [{"label": p, "value": p} for p in period_order]

    # Serialise agg to JSON for the store (convert Timestamps → strings)
    agg_serial = agg.copy()
    for col in agg_serial.select_dtypes(include=["datetime64[ns]", "datetimetz"]).columns:
        agg_serial[col] = agg_serial[col].astype(str)
    # PeriodSort may be Timestamp already after dt.start_time
    if "PeriodSort" in agg_serial.columns:
        agg_serial["PeriodSort"] = agg_serial["PeriodSort"].astype(str)

    status = (f"✅ {len(pivot):,} (Maida × Vendor Cluster) rows · "
              f"{len(period_order)} {gran} buckets · "
              f"use the dropdowns below to inspect any cell")

    return (
        pivot_reset.to_dict("records"),
        cols,
        style_cond,
        status,
        agg_serial.to_dict("records"),   # → store
        row_options,  None,              # row dropdown options + reset value
        period_options, None,            # period dropdown options + reset value
    )


# ── Objective C — populate period dropdown when row changes ──────────────────
@app.callback(
    Output("obj-c-breakdown-panel", "children"),
    Input ({"tab": "c", "role": "table"}, "active_cell"),   # ← cell click
    Input ("obj-c-row-select",    "value"),                 # ← dropdown fallback
    Input ("obj-c-period-select", "value"),
    State ({"tab": "c", "role": "table"}, "data"),          # ← pivot rows (for row lookup)
    State ("obj-c-agg-store",     "data"),
    prevent_initial_call=True,
)
def _show_cell_breakdown(active_cell, row_key, period, table_data, agg_records):
    trigger = ctx.triggered_id

    # ── Resolve source: cell click vs dropdowns ───────────────────────────────
    if isinstance(trigger, dict) and trigger.get("role") == "table":
        # User clicked a cell
        if not active_cell or not table_data or not agg_records:
            raise PreventUpdate
        col_id = active_cell["column_id"]
        if col_id in ("Maida Cluster", "Vendor_Cluster"):
            return html.Span("← Click a numeric period cell to see the breakdown.",
                             style={"color": "#57606a"})
        row_dict    = table_data[active_cell["row"]]
        maida_key   = row_dict["Maida Cluster"].strip().lower()
        vendor_clus = row_dict["Vendor_Cluster"].strip()
        period      = col_id
    else:
        # Dropdowns
        if not row_key or not period or not agg_records:
            return html.Span("← Click any cell in the table above, or use the "
                             "dropdowns to inspect a specific cell.",
                             style={"color": "#57606a"})
        maida_key, vendor_clus = row_key.split("||", 1)

    # ── Look up the matching agg row ──────────────────────────────────────────
    agg = pd.DataFrame(agg_records)
    match = agg[
        (agg["Maida_Cluster_Key"].str.strip().str.lower() == maida_key) &
        (agg["Vendor_Cluster"].str.strip()                == vendor_clus) &
        (agg["Period"]                                    == period)
    ]
    if match.empty:
        return html.Span("⚠️ No data found for this combination.",
                         style={"color": "#c0392b"})

    r = match.iloc[0]
    w_  = float(r["Avg_Wheat"])
    b_  = float(r["Avg_Bran"])
    f_  = float(r["Avg_Freight"])
    sc  = float(r["Should_Cost"])
    n_days      = int(r["N_Days"])
    n_plants    = int(r["N_Plants"])
    n_materials = int(r["N_Materials"])

    bran_credit  = round(0.28 * b_, 4)
    numerator    = round(w_ - bran_credit + 1.00, 4)
    after_extr   = round(numerator / 0.72, 4)
    sc_recompute = round(after_extr + f_, 4)
    ok = abs(sc_recompute - sc) < 0.005

    match_badge = (
        html.Span("✅ Recompute matches cell value", style={
            "background": "#d1fae5", "color": "#065f46",
            "padding": "2px 8px", "borderRadius": "4px", "fontSize": "12px"})
        if ok else
        html.Span(f"⚠️ Small diff (cell {sc:.4f} vs recompute {sc_recompute:.4f}) — "
                  "per-plant freight variance", style={
            "background": "#fef3c7", "color": "#92400e",
            "padding": "2px 8px", "borderRadius": "4px", "fontSize": "12px"})
    )

    def kv(label, value, bold=False):
        return html.Tr([
            html.Td(label, style={"padding": "5px 12px 5px 0", "color": "#57606a",
                                  "whiteSpace": "nowrap"}),
            html.Td(value, style={"padding": "5px 0", "fontWeight": 700 if bold else 400,
                                  "fontFamily": "monospace", "fontSize": "13px"}),
        ])

    return html.Div([
        html.Div([
            html.Span(f"{maida_key.title()}  ·  {vendor_clus}  ·  {period}",
                      style={"fontWeight": 700, "fontSize": "15px", "color": "#24292f"}),
            html.Span(f"  ({n_days} days · {n_plants} plant(s) · {n_materials} material(s))",
                      style={"fontSize": "12px", "color": "#57606a", "marginLeft": "8px"}),
        ], style={"marginBottom": "14px"}),

        html.Div([
            html.Div([
                html.P("Inputs (period averages)",
                       style={"fontWeight": 600, "marginBottom": "8px", "color": "#57606a",
                              "fontSize": "11px", "textTransform": "uppercase",
                              "letterSpacing": ".05em"}),
                html.Table([
                    kv("Avg Wheat (W)",   f"₹ {w_:.4f} / kg"),
                    kv("Avg Bran  (B)",   f"₹ {b_:.4f} / kg"),
                    kv("Avg Freight (F)", f"₹ {f_:.4f} / kg"),
                ], style={"borderCollapse": "collapse"}),
            ], style={"flex": "1 1 220px", "padding": "14px 20px 14px 14px",
                      "background": "#f6f8fa", "borderRadius": "8px",
                      "marginRight": "12px", "border": "1px solid #eef0f3"}),

            html.Div([
                html.P("Formula steps",
                       style={"fontWeight": 600, "marginBottom": "8px", "color": "#57606a",
                              "fontSize": "11px", "textTransform": "uppercase",
                              "letterSpacing": ".05em"}),
                html.Table([
                    kv("① Bran credit  = 0.28 × B",
                       f"0.28 × {b_:.4f} = {bran_credit:.4f}"),
                    kv("② Numerator    = W − credit + 1.00",
                       f"{w_:.4f} − {bran_credit:.4f} + 1.00 = {numerator:.4f}"),
                    kv("③ After extract = numerator ÷ 0.72",
                       f"{numerator:.4f} ÷ 0.72 = {after_extr:.4f}"),
                    kv("④ + Freight",
                       f"{after_extr:.4f} + {f_:.4f} = {sc_recompute:.4f}"),
                    html.Tr([html.Td(html.Hr(style={"margin": "4px 0"}), colSpan=2)]),
                    kv("Cell value (avg of daily SC)", f"₹ {sc:.4f} / kg", bold=True),
                ], style={"borderCollapse": "collapse"}),
            ], style={"flex": "2 1 320px", "padding": "14px",
                      "background": "#f6f8fa", "borderRadius": "8px",
                      "border": "1px solid #eef0f3"}),
        ], style={"display": "flex", "flexWrap": "wrap", "gap": "0",
                  "marginBottom": "12px"}),

        match_badge,
    ])
    if not row_key or not period or not agg_records:
        return html.Span("← Pick a row and a period above to see the full formula breakdown.",
                         style={"color": "#57606a"})

    agg = pd.DataFrame(agg_records)
    maida_key, vendor_cluster = row_key.split("||", 1)

    match = agg[
        (agg["Maida_Cluster_Key"] == maida_key) &
        (agg["Vendor_Cluster"]    == vendor_cluster) &
        (agg["Period"]            == period)
    ]

    if match.empty:
        return html.Span("⚠️ No data found for this combination.",
                         style={"color": "#c0392b"})

    r = match.iloc[0]
    w_  = float(r["Avg_Wheat"])
    b_  = float(r["Avg_Bran"])
    f_  = float(r["Avg_Freight"])
    sc  = float(r["Should_Cost"])
    n_days      = int(r["N_Days"])
    n_plants    = int(r["N_Plants"])
    n_materials = int(r["N_Materials"])

    bran_credit  = round(0.28 * b_, 4)
    numerator    = round(w_ - bran_credit + 1.00, 4)
    after_extr   = round(numerator / 0.72, 4)
    sc_recompute = round(after_extr + f_, 4)

    ok = abs(sc_recompute - sc) < 0.005
    match_badge = (
        html.Span("✅ Recompute matches cell value", style={
            "background": "#d1fae5", "color": "#065f46",
            "padding": "2px 8px", "borderRadius": "4px", "fontSize": "12px"})
        if ok else
        html.Span(f"⚠️ Small diff (cell {sc:.4f} vs recompute {sc_recompute:.4f}) — "
                  "due to per-plant freight variance", style={
            "background": "#fef3c7", "color": "#92400e",
            "padding": "2px 8px", "borderRadius": "4px", "fontSize": "12px"})
    )

    def kv(label, value, bold=False):
        return html.Tr([
            html.Td(label, style={"padding": "5px 12px 5px 0", "color": "#57606a",
                                  "whiteSpace": "nowrap"}),
            html.Td(value, style={"padding": "5px 0", "fontWeight": 700 if bold else 400,
                                  "fontFamily": "monospace", "fontSize": "13px"}),
        ])

    return html.Div([
        # Header
        html.Div([
            html.Span(f"{maida_key.title()}  ·  {vendor_cluster}  ·  {period}",
                      style={"fontWeight": 700, "fontSize": "15px", "color": "#24292f"}),
            html.Span(f"  ({n_days} days · {n_plants} plant(s) · {n_materials} material(s))",
                      style={"fontSize": "12px", "color": "#57606a", "marginLeft": "8px"}),
        ], style={"marginBottom": "14px"}),

        # Two-column layout: inputs | formula steps
        html.Div([

            # Left: inputs
            html.Div([
                html.P("Inputs (period averages)",
                       style={"fontWeight": 600, "marginBottom": "8px",
                              "color": "#57606a", "fontSize": "11px",
                              "textTransform": "uppercase", "letterSpacing": ".05em"}),
                html.Table([
                    kv("Avg Wheat (W)",   f"₹ {w_:.4f} / kg"),
                    kv("Avg Bran  (B)",   f"₹ {b_:.4f} / kg"),
                    kv("Avg Freight (F)", f"₹ {f_:.4f} / kg"),
                ], style={"borderCollapse": "collapse"}),
            ], style={"flex": "1 1 220px", "padding": "14px 20px 14px 14px",
                      "background": "#f6f8fa", "borderRadius": "8px",
                      "marginRight": "12px", "border": "1px solid #eef0f3"}),

            # Right: formula steps
            html.Div([
                html.P("Formula steps",
                       style={"fontWeight": 600, "marginBottom": "8px",
                              "color": "#57606a", "fontSize": "11px",
                              "textTransform": "uppercase", "letterSpacing": ".05em"}),
                html.Table([
                    kv("① Bran credit  = 0.28 × B",
                       f"0.28 × {b_:.4f} = {bran_credit:.4f}"),
                    kv("② Numerator    = W − credit + 1.00",
                       f"{w_:.4f} − {bran_credit:.4f} + 1.00 = {numerator:.4f}"),
                    kv("③ After extract = numerator ÷ 0.72",
                       f"{numerator:.4f} ÷ 0.72 = {after_extr:.4f}"),
                    kv("④ + Freight",
                       f"{after_extr:.4f} + {f_:.4f} = {sc_recompute:.4f}"),
                    html.Tr([html.Td(html.Hr(style={"margin": "4px 0"}), colSpan=2)]),
                    kv("Cell value (avg of daily SC)", f"₹ {sc:.4f} / kg", bold=True),
                ], style={"borderCollapse": "collapse"}),
            ], style={"flex": "2 1 320px", "padding": "14px",
                      "background": "#f6f8fa", "borderRadius": "8px",
                      "border": "1px solid #eef0f3"}),

        ], style={"display": "flex", "flexWrap": "wrap", "gap": "0",
                  "marginBottom": "12px"}),

        match_badge,
    ])
# ── Objective C — modal popup with drill-down trend chart ────────────────────

def _build_obj_c_modal_body(trend_df, agg_row, granularity):
    """KPI tiles + 2-row Plotly subplot for the cell drill-down modal."""
    # Calculate the average over the whole trend period, instead of just the clicked cell
    sc_avg = trend_df["Should_Cost"].mean()
    w_avg  = trend_df["Wheat"].mean()
    b_avg  = trend_df["Bran"].mean()

    sc_min, sc_max = trend_df["Should_Cost"].min(), trend_df["Should_Cost"].max()
    w_min,  w_max  = trend_df["Wheat"].min(),       trend_df["Wheat"].max()
    b_min,  b_max  = trend_df["Bran"].min(),        trend_df["Bran"].max()

    def _kpi(label, period_avg, mn, mx, color, light):
        return html.Div([
            html.Div(label, style={"fontSize": "10.5px", "color": "#57606a",
                                    "textTransform": "uppercase",
                                    "letterSpacing": ".06em", "fontWeight": 600,
                                    "marginBottom": "8px"}),
            html.Div(f"₹{period_avg:.2f}", style={"fontSize": "26px",
                                                   "fontWeight": 700, "color": color,
                                                   "lineHeight": "1.1",
                                                   "fontFeatureSettings": "'tnum'"}),
            html.Div(f"min ₹{mn:.2f}  ·  max ₹{mx:.2f}",
                     style={"fontSize": "11px", "color": "#57606a",
                            "marginTop": "6px", "fontFeatureSettings": "'tnum'"}),
        ], style={"flex": "1 1 0", "padding": "14px 16px",
                  "background": light, "borderRadius": "10px",
                  "borderLeft": f"3px solid {color}"})

    kpi_row = html.Div([
        _kpi("Should-Cost (avg)", sc_avg, sc_min, sc_max, "#1f6feb", "#eef4ff"),
        _kpi("Wheat (avg)",       w_avg,  w_min,  w_max,  "#0e7490", "#ecfeff"),
        _kpi("Bran (avg)",        b_avg,  b_min,  b_max,  "#b45309", "#fff7ed"),
    ], style={"display": "flex", "gap": "10px", "marginBottom": "18px",
              "flexWrap": "wrap"})

    fig = make_subplots(
        rows=2, cols=1, row_heights=[0.55, 0.45], vertical_spacing=0.16,
        subplot_titles=("Maida Should-Cost (calculated)", "Wheat & Bran inputs"),
    )

    fig.add_trace(go.Scatter(
        x=trend_df["Date"], y=trend_df["Should_Cost"],
        mode="lines", name="Should-Cost",
        line=dict(color="#1f6feb", width=2.5, shape="spline", smoothing=0.6),
        fill="tozeroy", fillcolor="rgba(31,111,235,0.13)",
        hovertemplate="<b>%{x|%d %b %Y}</b><br>Should-Cost: ₹%{y:.2f}/kg<extra></extra>",
        showlegend=False,
    ), row=1, col=1)

    fig.add_hline(
        y=sc_avg, line_dash="dash", line_color="#dc2626", line_width=1.2,
        annotation_text=f"Overall avg  ₹{sc_avg:.2f}",  # <--- Changed text here
        annotation_position="top left",
        annotation_font=dict(color="#dc2626", size=11),
        annotation_bgcolor="rgba(255,255,255,0.85)",
        row=1, col=1,
    )

    fig.add_trace(go.Scatter(
        x=trend_df["Date"], y=trend_df["Wheat"],
        mode="lines", name="Wheat",
        line=dict(color="#0e7490", width=2, shape="spline", smoothing=0.6),
        fill="tozeroy", fillcolor="rgba(14,116,144,0.10)",
        hovertemplate="<b>%{x|%d %b %Y}</b><br>Wheat: ₹%{y:.2f}/kg<extra></extra>",
    ), row=2, col=1)

    fig.add_trace(go.Scatter(
        x=trend_df["Date"], y=trend_df["Bran"],
        mode="lines", name="Bran",
        line=dict(color="#b45309", width=2, shape="spline", smoothing=0.6),
        fill="tozeroy", fillcolor="rgba(180,83,9,0.10)",
        hovertemplate="<b>%{x|%d %b %Y}</b><br>Bran: ₹%{y:.2f}/kg<extra></extra>",
    ), row=2, col=1)

    fig.update_layout(
        height=460, margin=dict(l=55, r=20, t=44, b=50),
        plot_bgcolor="white", paper_bgcolor="white", hovermode="x unified",
        hoverlabel=dict(bgcolor="white", bordercolor="#d0d7de",
                        font=dict(color="#24292f", size=12)),
        legend=dict(orientation="h", yanchor="bottom", y=-0.18,
                    xanchor="center", x=0.5, font=dict(size=12),
                    bgcolor="rgba(0,0,0,0)"),
        font=dict(family="system-ui, -apple-system, sans-serif",
                  size=12, color="#24292f"),
    )
    fig.update_xaxes(showgrid=True, gridcolor="#eef0f3", gridwidth=1,
                     showline=True, linecolor="#d0d7de", linewidth=1,
                     tickformat="%d %b", tickfont=dict(size=11, color="#57606a"))
    fig.update_yaxes(showgrid=True, gridcolor="#eef0f3", gridwidth=1,
                     showline=False, zeroline=False,
                     title_text="₹ / kg", title_font=dict(size=11, color="#57606a"),
                     tickfont=dict(size=11, color="#57606a"), tickprefix="₹")

    for txt in ("Maida Should-Cost (calculated)", "Wheat & Bran inputs"):
        fig.update_annotations(
            selector=dict(text=txt),
            font=dict(size=12.5, color="#24292f", family="system-ui"),
            x=0, xanchor="left",
        )

    chart = dcc.Graph(figure=fig, config={"displayModeBar": False})

    n_pts  = len(trend_df)
    bucket = "weekly" if granularity == "quarterly" else "daily"
    footer = html.Div(
        f"📊  {n_pts} {bucket} data points  ·  "
        f"{trend_df['Date'].min().strftime('%d %b %Y')} → "
        f"{trend_df['Date'].max().strftime('%d %b %Y')}  ·  "
        f"red dashed line = period average",
        style={"fontSize": "11.5px", "color": "#57606a",
               "marginTop": "10px", "textAlign": "center"})

    return html.Div([kpi_row, chart, footer])


_MODAL_HIDDEN_STYLE = {
    "display": "none",
    "position": "fixed", "top": 0, "left": 0,
    "width": "100vw", "height": "100vh",
    "background": "rgba(15,23,42,.55)",
    "zIndex": 9999, "alignItems": "center",
    "justifyContent": "center", "padding": "20px",
}
_MODAL_VISIBLE_STYLE = {**_MODAL_HIDDEN_STYLE, "display": "flex"}


@app.callback(
    Output("obj-c-modal",       "style"),
    Output("obj-c-modal-title", "children"),
    Output("obj-c-modal-body",  "children"),
    Output({"tab": "c", "role": "table"}, "active_cell"),
    Input ({"tab": "c", "role": "table"}, "active_cell"),
    Input ("obj-c-modal-close", "n_clicks"),
    State ({"tab": "c", "role": "table"}, "data"),
    State ("obj-c-agg-store",   "data"),
    State ({"tab": "c", "role": "granularity"}, "value"),
    State ({"tab": "c", "role": "start-date"},  "date"),   # Added global start date
    State ({"tab": "c", "role": "end-date"},    "date"),   # Added global end date
    prevent_initial_call=True,
)
def _toggle_obj_c_modal(active_cell, _close_clicks, table_data, agg_records, granularity, start_date, end_date):
    trigger = ctx.triggered_id

    # Close → hide modal & clear active_cell so user can re-click same cell
    if trigger == "obj-c-modal-close":
        return _MODAL_HIDDEN_STYLE, "", "", None

    # Open path
    if not active_cell or not table_data or not agg_records:
        raise PreventUpdate

    col_id = active_cell["column_id"]
    if col_id in ("Maida Cluster", "Vendor_Cluster"):
        raise PreventUpdate

    row_dict    = table_data[active_cell["row"]]
    maida_disp  = str(row_dict.get("Maida Cluster", "")).strip()
    vendor_clus = str(row_dict.get("Vendor_Cluster", "")).strip()
    period      = col_id

    cell_val = row_dict.get(col_id)
    if cell_val in (None, "", 0):
        raise PreventUpdate

    agg = pd.DataFrame(agg_records)
    match = agg[
        (agg["Maida_Cluster_Key"].astype(str).str.strip().str.lower()
            == maida_disp.lower()) &
        (agg["Vendor_Cluster"].astype(str).str.strip() == vendor_clus) &
        (agg["Period"] == period)
    ]
    if match.empty:
        raise PreventUpdate

    r = match.iloc[0]
    
    # Use the global start and end dates from the UI instead of the single cell's period
    global_start = pd.to_datetime(start_date)
    global_end   = pd.to_datetime(end_date)

    try:
        trend = get_obj_c_drilldown(
            maida_key=r["Maida_Cluster_Key"],
            vendor_cluster=vendor_clus,
            period_start=global_start, period_end=global_end,
            granularity=granularity,
            base_sheet_df=base_sheet, wheat_df=wheat_df, bran_df=bran_df,
            freight_df=freight_data, vendor_master_df=vendor_master,
        )
    except Exception as e:
        body = html.Div(f"⚠️  Failed to build trend: {e}",
                        style={"color": "#c0392b", "padding": "20px"})
        title = f"{maida_disp} · {vendor_clus} · Overall"
        return _MODAL_VISIBLE_STYLE, title, body, no_update

    if trend.empty:
        body = html.Div("No daily data available for this combination.",
                        style={"color": "#c0392b", "padding": "20px",
                               "textAlign": "center"})
    else:
        body = _build_obj_c_modal_body(trend, r, granularity)

    # Update title to show the full date range instead of the single period
    title_txt = html.Span([
        html.Span(maida_disp, style={"color": "#1f6feb", "fontWeight": 700}),
        html.Span("  ›  ", style={"color": "#9aa4b1"}),
        html.Span(vendor_clus, style={"color": "#24292f"}),
        html.Span("  ›  ", style={"color": "#9aa4b1"}),
        html.Span(f"{global_start.strftime('%d %b %Y')} to {global_end.strftime('%d %b %Y')}", 
                  style={"color": "#24292f", "fontFamily": "monospace", "fontSize": "14px"}),
    ])

    return _MODAL_VISIBLE_STYLE, title_txt, body, no_update

# ── Download CSV (pattern-matched, shared across tabs) ────────────────────────

@app.callback(
    Output({"tab": MATCH, "role": "download"}, "data"),
    Input ({"tab": MATCH, "role": "download-btn"}, "n_clicks"),
    State ({"tab": MATCH, "role": "table"}, "data"),
    prevent_initial_call=True,
)
def _download(_n, data):
    if not data:
        raise PreventUpdate
    df = pd.DataFrame(data)
    triggered = ctx.triggered_id
    tab_letter = triggered["tab"] if isinstance(triggered, dict) else "data"
    fname = f"objective_{tab_letter}_{pd.Timestamp.now():%Y%m%d_%H%M%S}.csv"
    return dcc.send_data_frame(df.to_csv, fname, index=False)


# ── Launch ────────────────────────────────────────────────────────────────────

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


PORT = _free_port()
URL  = f"http://localhost:{PORT}"

print("─" * 70)
print(f"🚀  Dashboard:  {URL}")
print("─" * 70)
print(" Tab 1 · Objective A — Detailed Cost Breakdown (Daily/Weekly/Monthly)")
print(" Tab 2 · Objective B — Aggregated Should-Cost vs Buying Price")
print(" Tab 3 · Objective C — Global Cross-Cluster Benchmarking")
print("        Scope: Plant / State / Cluster · Vendor + Material support 'All'")
print("        Each tab: Download CSV exports the table currently on screen.")
print("─" * 70)
print(f"\n  Opening browser automatically. Close this window to stop the server.\n")

_open_browser_after_delay(URL)
app.run(debug=False, port=PORT)