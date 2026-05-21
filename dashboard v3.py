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
  • RFQ aggregation uses unique vendors (.nunique()) and L1 = min landed price
  • Should-Cost adds Delta (consistent across A/B/C)
  • Buying quantities converted KG → MT (÷ 1000)
  • Objective A logs which Plant×Vendor×Material combos got skipped + why
  • Objective A: columns renamed for display + reordered, Vendor_ID kept in row
  • Objective C: rows missing freight are dropped
  • Objective C: Period Total / Monthly / Quarterly toggle + line/bar chart
"""

import os
from pathlib import Path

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
# Extract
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

print(f"✅ RFQ dump  : {rfq_dump_df.shape}")
print(f"✅ SAP dump  : {sap_dump_df.shape}")
print(f"   SAP Vendors extracted: {sap_dump_df['Vendor_ID'].nunique()} unique IDs")


# ──────────────────────────────────────────────────────────────────────────────
# Transform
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
    start_dt = pd.to_datetime(start_date)
    end_dt   = pd.to_datetime(end_date)
    p_id   = str(plant_id).strip()
    v_id   = str(vendor_id).strip()
    m_code = str(material_code).strip()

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

    freight_match = freight_df[
        (freight_df["Plant_ID"].astype(str).str.strip()  == p_id) &
        (freight_df["Vendor_ID"].astype(str).str.strip() == v_id)
    ]
    freight_cost = freight_match.iloc[0]["Freight_Rate_Per_KG"] if not freight_match.empty else 0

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

    final_df["Should_Cost_Maida"] = (
        (final_df["Wheat_Price"] - (0.28 * final_df["Bran_Price"])) / 0.72
        + final_df["Freight_Cost"]
        + final_df["Delta"]
    )

    # SAP enrichment via per-day loop (no merge)
    sap = sap_dump_df.copy()
    sap["Plant"]    = sap["Plant"].astype(str).str.strip()
    sap["Material"] = sap["Material"].astype(str).str.strip()
    if "Vendor_ID" in sap.columns:
        sap["Vendor_ID"] = sap["Vendor_ID"].astype(str).str.strip()
    sap["Date"] = pd.to_datetime(sap["Document Date"], errors="coerce").dt.normalize()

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
            buying_Order_Quantity=("Order Quantity", lambda x: x.sum() / 1000),
            buying_Still_to_be_delivered_qty=("Still to be delivered (qty)", lambda x: x.sum() / 1000),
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

    # RFQ enrichment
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
    rfq_l1        = rfq_filt[price_col].min() if not rfq_filt.empty else 0
    quotations    = rfq_filt["Vendor"].nunique()
    total_vendors = freight_df[freight_df["Plant_ID"].astype(str).str.strip() == p_id]["Vendor_ID"].nunique()

    final_df["RFQ_L1_Price"]            = rfq_l1
    final_df["Quotations Received"]     = quotations
    final_df["Total_Vendors_Available"] = total_vendors

    return final_df.fillna(0)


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

    avg_should_cost = ((avg_wheat - (0.28 * avg_bran)) / 0.72) + freight + delta

    sap = sap_dump_df.copy()
    sap_filtered = sap[
        (sap["Plant"].astype(str).str.strip()    == p_id) &
        (sap["Material"].astype(str).str.strip() == m_code) &
        (sap["Vendor_ID"].astype(str).str.strip() == v_id) &
        (sap["Document Date"] >= start_dt) &
        (sap["Document Date"] <= end_dt)
    ]
    avg_buying_price_vendor = sap_filtered["Net Price"].mean()

    return pd.DataFrame([{
        "Plant_ID":  p_id,
        "Vendor_ID": v_id,
        "Material":  m_code,
        "Maida_Base_Price":          round(avg_maida_base, 2)          if not pd.isna(avg_maida_base)          else 0,
        "Should_Cost_Maida":         round(avg_should_cost, 2)         if not pd.isna(avg_should_cost)         else 0,
        "Maida_Buying_Price_Vendor": round(avg_buying_price_vendor, 2) if not pd.isna(avg_buying_price_vendor) else 0,
    }])


# ──────────────────────────────────────────────────────────────────────────────
# 🅒 Objective C — Global Cross-Cluster Benchmarking
# ──────────────────────────────────────────────────────────────────────────────

def calculate_global_cluster_benchmarking(ANALYSIS, base_sheet, wheat_df, bran_df, maida_df,
                                          freight_data, vendor_master, plant_master):
    start_dt, end_dt = pd.to_datetime(ANALYSIS["start_date"]), pd.to_datetime(ANALYSIS["end_date"])
    avg_wheat = wheat_df[(wheat_df["Date"] >= start_dt) & (wheat_df["Date"] <= end_dt)].groupby("Cluster_Key")["Price"].mean().rename("Avg_Wheat")
    avg_bran  = bran_df [(bran_df ["Date"] >= start_dt) & (bran_df ["Date"] <= end_dt)].groupby("Cluster_Key")["Price"].mean().rename("Avg_Bran")
    avg_maida = maida_df[(maida_df["Date"] >= start_dt) & (maida_df["Date"] <= end_dt)].groupby("Cluster_Key")["Price"].mean().rename("Avg_Maida_Base")

    plants = plant_master[["Plant_ID", "Plant_Cluster_Key"]].copy()
    plant_base = base_sheet[["Plant", "Material", "Delta", "Maida Extraction"]].copy()
    plant_base.rename(columns={"Plant": "Plant_ID"}, inplace=True)
    plant_base = plant_base.merge(plants, on="Plant_ID", how="left")
    plant_base = plant_base.merge(avg_maida, left_on="Plant_Cluster_Key", right_index=True, how="left")

    v_clusters = vendor_master[["Vendor_Cluster_Key", "Bran_Key"]].drop_duplicates()
    v_clusters = v_clusters.merge(avg_wheat, left_on="Vendor_Cluster_Key", right_index=True, how="left")
    v_clusters = v_clusters.merge(avg_bran,  left_on="Bran_Key",          right_index=True, how="left")

    freight_agg = freight_data.merge(vendor_master[["Vendor_ID", "Vendor_Cluster_Key"]], on="Vendor_ID", how="inner")
    cluster_freight = freight_agg.groupby(["Plant_ID", "Vendor_Cluster_Key"])["Freight_Rate_Per_KG"].mean().reset_index()

    plant_base["key"] = 1
    v_clusters["key"] = 1
    global_matrix = plant_base.merge(v_clusters, on="key").drop("key", axis=1)
    global_matrix = global_matrix.merge(cluster_freight, on=["Plant_ID", "Vendor_Cluster_Key"], how="left")

    global_matrix["Global_Should_Cost"] = (
        (global_matrix["Avg_Wheat"] - (0.28 * global_matrix["Avg_Bran"])) / global_matrix["Maida Extraction"]
    ) + global_matrix["Freight_Rate_Per_KG"].fillna(0) + global_matrix["Delta"]

    # Drop rows with no freight defined for the (Plant, Vendor_Cluster) pair
    global_matrix = global_matrix.dropna(subset=["Freight_Rate_Per_KG"])

    return global_matrix.sort_values(["Plant_ID", "Global_Should_Cost"])


global_benchmarking_df = calculate_global_cluster_benchmarking(
    ANALYSIS, base_sheet, wheat_df, bran_df, maida_df, freight_data, vendor_master, plant_master,
)
print(f"✅ Matrix Generated: {len(global_benchmarking_df)} combinations (freight-filtered)")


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
_ensure("plotly")

import plotly.express as px

from dash import (
    Dash, dcc, html, dash_table,
    Input, Output, State, MATCH, ctx,
)
from dash.exceptions import PreventUpdate

ALL_OPT = "__ALL__"


# ── Display column rename + order for Objective A ────────────────────────────

OBJ_A_RENAME = {
    "Maida_Base_Price":                 "Maida CMP",
    "buying_Net_Price":                 "Buying Price",
    "Should_Cost_Maida":                "Maida Delivered Price",
    "Bran_Price":                       "Bran",
    "Wheat_Price":                      "Wheat",
    "Freight_Cost":                     "Freight",
    "Delta":                            "Delta",
    "RFQ_L1_Price":                     "L1 Price",
    "buying_Order_Quantity":            "Order Quantity (MT)",
    "buying_Still_to_be_delivered_qty": "Still to Deliver (MT)",
    "Quotations Received":              "Quotations Received",
    "Total_Vendors_Available":          "Total Vendors Available",
}

OBJ_A_ORDER = [
    "Date", "Plant_ID", "Vendor_ID", "Material_Code",
    "Maida CMP", "Bran", "Wheat", "Freight", "Delta",
    "Maida Delivered Price", "L1 Price", "Buying Price",
    "Order Quantity (MT)", "Still to Deliver (MT)",
    "Quotations Received", "Total Vendors Available",
]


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
    return []


def _granularity_period_options(gran):
    s = pd.to_datetime(ANALYSIS["start_date"])
    e = pd.to_datetime(ANALYSIS["end_date"])
    if gran == "weekly":
        weeks = pd.date_range(s, e, freq="W-SUN")
        return [{"label": f"Wk {d.strftime('%d %b %y')}", "value": d.strftime("%Y-%m-%d")} for d in weeks]
    if gran == "monthly":
        months = pd.date_range(s, e, freq="MS")
        return [{"label": d.strftime("%b %y"), "value": d.strftime("%Y-%m-%d")} for d in months]
    if gran == "yearly":
        years = pd.date_range(s, e, freq="YS")
        return [{"label": str(d.year), "value": d.strftime("%Y-%m-%d")} for d in years]
    return []


@app.callback(
    Output({"tab": "a", "role": "period-select"}, "options"),
    Output({"tab": "a", "role": "period-select"}, "value"),
    Input ({"tab": "a", "role": "granularity"}, "value"),
)
def _update_period_options(gran):
    opts = _granularity_period_options(gran)
    return opts, (opts[-1]["value"] if opts else None)


def aggregate_obj_a(df, granularity):
    """
    Roll an Objective-A breakdown up to weekly/monthly buckets.
    Vendor_ID kept in grouping keys → rows are per Plant × Vendor × Material × Period.
    Then renamed and reordered to display names.
    """
    if df.empty:
        return df

    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"])

    if granularity == "weekly":
        df["Period"] = df["Date"].dt.to_period("W-SUN").apply(lambda r: r.start_time)
    elif granularity == "monthly":
        df["Period"] = df["Date"].dt.to_period("M").apply(lambda r: r.start_time)
    elif granularity == "yearly":
        df["Period"] = df["Date"].dt.to_period("Y").apply(lambda r: r.start_time)
    else:
        df["Period"] = df["Date"]

    price_cols  = [c for c in ["Maida_Base_Price", "Bran_Price", "Wheat_Price",
                               "Should_Cost_Maida", "buying_Net_Price",
                               "RFQ_L1_Price"] if c in df.columns]
    static_cols = [c for c in ["Delta", "Freight_Cost", "Total_Vendors_Available"]
                   if c in df.columns]
    sum_cols    = [c for c in ["buying_Order_Quantity",
                               "buying_Still_to_be_delivered_qty"]
                   if c in df.columns]
    max_cols    = [c for c in ["Quotations Received"] if c in df.columns]

    df_temp = df.copy()
    df_temp[price_cols] = df_temp[price_cols].replace(0, np.nan)

    group_cols = [c for c in ["Period", "Plant_ID", "Vendor_ID", "Material_Code"]
                  if c in df_temp.columns]
    agg = {**{c: "mean" for c in price_cols + static_cols},
           **{c: "sum"  for c in sum_cols},
           **{c: "max"  for c in max_cols}}

    out = df_temp.groupby(group_cols, as_index=False).agg(agg)
    out = out.rename(columns={"Period": "Date"})
    out = out.rename(columns=OBJ_A_RENAME)

    front = [c for c in OBJ_A_ORDER if c in out.columns]
    out   = out[front + [c for c in out.columns if c not in front]]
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
                         {"label": "Cluster", "value": "cluster"}],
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


granularity_control_a = [
    html.Div([
        html.Label("Granularity", style=T["label"]),
        dcc.RadioItems(
            id={"tab": "a", "role": "granularity"},
            options=[{"label": " Weekly", "value": "weekly"},
                     {"label": " Monthly", "value": "monthly"},
                     {"label": " Yearly", "value": "yearly"}],
            value="monthly", inline=True,
            inputStyle={"marginLeft": "14px", "marginRight": "4px"},
        ),
    ], style={"marginRight": "20px"}),
    html.Div([
        html.Label("Period Select", style=T["label"]),
        dcc.Dropdown(id={"tab": "a", "role": "period-select"}, clearable=False,
                     style={"minWidth": "160px"}),
    ], style={"marginRight": "20px"}),
]

granularity_control_c = [
    html.Div([
        html.Label("View", style=T["label"]),
        dcc.RadioItems(
            id={"tab": "c", "role": "granularity"},
            options=[{"label": " Period Total", "value": "total"},
                     {"label": " Monthly",      "value": "monthly"},
                     {"label": " Quarterly",    "value": "quarterly"}],
            value="total", inline=True,
            inputStyle={"marginLeft": "14px", "marginRight": "4px"},
        ),
    ], style={"marginRight": "20px"}),
]


def tab_layout(tab, title, subtitle, action_extra=None, with_chart=False):
    panels = [
        html.Div([filter_panel(tab)],                   style=T["card"]),
        html.Div([action_row(tab, before=action_extra)], style=T["card"]),
    ]
    if with_chart:
        panels.append(html.Div([
            dcc.Loading(dcc.Graph(id={"tab": tab, "role": "chart"}), type="circle"),
        ], style=T["card"]))
    panels.append(html.Div([result_panel(tab)], style=T["card"]))

    return html.Div([
        html.Div([
            html.H3(title, style={"margin": 0, "color": "#24292f"}),
            html.P(subtitle, style={"color": "#57606a", "marginTop": "4px"}),
        ], style={"marginBottom": "16px"}),
        *panels,
    ])


tab_a = tab_layout("a",
    "Objective A — Detailed Cost Breakdown",
    "Time-series of Maida CMP / Bran / Wheat / Delivered Price / Buying / RFQ. "
    "Pick the granularity to control bucketing.",
    action_extra=granularity_control_a)

tab_b = tab_layout("b",
    "Objective B — Aggregated Should-Cost vs Buying Price",
    "One summary row per Plant × Vendor × Material with period-averaged metrics.")

tab_c = tab_layout("c",
    "Objective C — Global Cross-Cluster Benchmarking",
    "Plants × Vendor-Clusters matrix. Rows missing freight are excluded. "
    "Switch to Monthly/Quarterly to see should-cost trend by plant.",
    action_extra=granularity_control_c, with_chart=True)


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
    Output({"tab": "a", "role": "status"}, "children"),
    Input ({"tab": "a", "role": "run-btn"}, "n_clicks"),
    State ({"tab": "a", "role": "scope-mode"},      "value"),
    State ({"tab": "a", "role": "selection-value"}, "value"),
    State ({"tab": "a", "role": "vendor"},          "value"),
    State ({"tab": "a", "role": "material"},        "value"),
    State ({"tab": "a", "role": "start-date"},      "date"),
    State ({"tab": "a", "role": "end-date"},        "date"),
    State ({"tab": "a", "role": "granularity"},    "value"),
    State ({"tab": "a", "role": "period-select"},  "value"),
    prevent_initial_call=True,
)
def _run_obj_a(_n, scope_mode, scope_val, vendor, material, start, end, gran, period_val):
    # Override start/end based on selected period
    if period_val:
        ps = pd.to_datetime(period_val)
        if gran == "monthly":
            start = ps.strftime("%Y-%m-%d")
            end   = (ps + pd.offsets.MonthEnd(0)).strftime("%Y-%m-%d")
        elif gran == "weekly":
            start = ps.strftime("%Y-%m-%d")
            end   = (ps + pd.Timedelta(days=6)).strftime("%Y-%m-%d")
        elif gran == "yearly":
            start = ps.strftime("%Y-%m-%d")
            end   = (ps + pd.offsets.YearEnd(0)).strftime("%Y-%m-%d")
    plants = get_plants_in_scope(scope_mode, scope_val)
    if not plants:
        return [], [], "⚠️ No plants in scope."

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
        return [], [], (f"⚠️ No data returned across {len(plants)} plant(s) "
                        f"({n_skip} combos skipped — see console for reasons).")

    full = pd.concat(frames, ignore_index=True)
    out  = aggregate_obj_a(full, gran)

    for c in out.select_dtypes(include="number").columns:
        out[c] = out[c].round(2)
    if "Date" in out.columns:
        out["Date"] = pd.to_datetime(out["Date"]).dt.strftime("%Y-%m-%d")

    cols = [{"name": c, "id": c} for c in out.columns]
    status = (f"✅ {len(out):,} rows · {n_runs} (Plant×Vendor×Material) combos "
              f"· granularity = {gran}"
              + (f" · {n_skip} skipped" if n_skip else ""))
    return out.to_dict("records"), cols, status


# ── Objective B callback ─────────────────────────────────────────────────────

@app.callback(
    Output({"tab": "b", "role": "table"},  "data"),
    Output({"tab": "b", "role": "table"},  "columns"),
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
        return [], [], "⚠️ No plants in scope."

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
        return [], [], "⚠️ No valid combinations produced output."

    out = pd.concat(rows, ignore_index=True)
    front = [c for c in ["Plant_ID", "Vendor_ID", "Material"] if c in out.columns]
    out   = out[front + [c for c in out.columns if c not in front]]
    cols  = [{"name": c, "id": c} for c in out.columns]
    return (out.to_dict("records"), cols,
            f"✅ {len(out)} combinations across {len(plants)} plant(s)"
            + (f" · {n_skip} skipped" if n_skip else ""))


# ── Objective C callback (with monthly/quarterly + chart) ────────────────────

def _period_ranges(start, end, gran):
    """Return list of (period_start, period_end, label) tuples."""
    s = pd.to_datetime(start)
    e = pd.to_datetime(end)
    if gran == "total":
        return [(s.strftime("%Y-%m-%d"), e.strftime("%Y-%m-%d"), "Period Total")]
    if gran == "monthly":
        bins = pd.date_range(s, e, freq="MS")
        ranges = []
        for d in bins:
            seg_end = d + pd.offsets.MonthEnd(0)
            if seg_end > e: seg_end = e
            ranges.append((d.strftime("%Y-%m-%d"), seg_end.strftime("%Y-%m-%d"), d.strftime("%Y-%m")))
        return ranges
    if gran == "quarterly":
        bins = pd.date_range(s, e, freq="QS")
        ranges = []
        for d in bins:
            seg_end = d + pd.offsets.QuarterEnd(0)
            if seg_end > e: seg_end = e
            ranges.append((d.strftime("%Y-%m-%d"), seg_end.strftime("%Y-%m-%d"),
                           f"{d.year}-Q{((d.month - 1) // 3) + 1}"))
        return ranges
    return []


@app.callback(
    Output({"tab": "c", "role": "table"},  "data"),
    Output({"tab": "c", "role": "table"},  "columns"),
    Output({"tab": "c", "role": "chart"},  "figure"),
    Output({"tab": "c", "role": "status"}, "children"),
    Input ({"tab": "c", "role": "run-btn"}, "n_clicks"),
    State ({"tab": "c", "role": "scope-mode"},      "value"),
    State ({"tab": "c", "role": "selection-value"}, "value"),
    State ({"tab": "c", "role": "vendor"},          "value"),
    State ({"tab": "c", "role": "material"},        "value"),
    State ({"tab": "c", "role": "start-date"},      "date"),
    State ({"tab": "c", "role": "end-date"},        "date"),
    State ({"tab": "c", "role": "granularity"},     "value"),
    prevent_initial_call=True,
)
def _run_obj_c(_n, scope_mode, scope_val, vendor, material, start, end, gran):
    plants = get_plants_in_scope(scope_mode, scope_val)
    if not plants:
        return [], [], {}, "⚠️ No plants in scope."

    periods = _period_ranges(start, end, gran)
    all_rows = []

    for s, e, label in periods:
        local = {**ANALYSIS, "start_date": s, "end_date": e}
        try:
            gm = calculate_global_cluster_benchmarking(
                local, base_sheet, wheat_df, bran_df, maida_df,
                freight_data, vendor_master, plant_master,
            )
            gm = gm[gm["Plant_ID"].astype(str).isin(plants)]

            if material != ALL_OPT and "Material" in gm.columns:
                gm = gm[gm["Material"].astype(str) == str(material)]

            if vendor != ALL_OPT:
                v_clusters = (
                    vendor_master[vendor_master["Vendor_ID"].astype(str) == str(vendor)]
                    ["Vendor_Cluster_Key"].unique()
                )
                gm = gm[gm["Vendor_Cluster_Key"].isin(v_clusters)]

            if not gm.empty:
                gm = gm.copy()
                gm["Period"] = label
                all_rows.append(gm)
        except Exception as ex:
            print(f"  ⚠ Obj C {label}: {ex}")

    if not all_rows:
        return [], [], {}, "⚠️ No rows after filtering."

    out = pd.concat(all_rows, ignore_index=True)
    for c in out.select_dtypes(include="number").columns:
        out[c] = out[c].round(2)

    # Build chart
    if gran == "total":
        chart_df = (out.groupby(["Plant_ID", "Vendor_Cluster_Key"], as_index=False)
                       ["Global_Should_Cost"].mean()
                       .sort_values("Global_Should_Cost"))
        fig = px.bar(chart_df, x="Vendor_Cluster_Key", y="Global_Should_Cost",
                     color="Plant_ID", barmode="group",
                     title="Global Should-Cost by Vendor Cluster (₹/Kg)")
    else:
        chart_df = (out.groupby(["Period", "Plant_ID"], as_index=False)
                       ["Global_Should_Cost"].mean())
        fig = px.line(chart_df, x="Period", y="Global_Should_Cost", color="Plant_ID",
                      markers=True,
                      title=f"Global Should-Cost Trend — {gran.title()} (avg across vendor clusters)")

    fig.update_layout(margin={"l": 40, "r": 20, "t": 50, "b": 40},
                      plot_bgcolor="#fff", paper_bgcolor="#fff")

    # Reorder columns for display
    front = [c for c in ["Period", "Plant_ID", "Vendor_Cluster_Key", "Material",
                         "Global_Should_Cost", "Avg_Wheat", "Avg_Bran", "Avg_Maida_Base",
                         "Freight_Rate_Per_KG", "Delta", "Maida Extraction"] if c in out.columns]
    out = out[front + [c for c in out.columns if c not in front]]

    cols = [{"name": c, "id": c} for c in out.columns]
    return (out.to_dict("records"), cols, fig,
            f"✅ {len(out):,} rows · {out['Plant_ID'].nunique()} plants × "
            f"{out['Vendor_Cluster_Key'].nunique()} vendor clusters · view = {gran}")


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
print(" Tab 3 · Objective C — Global Matrix (Total / Monthly / Quarterly + chart)")
print("        Scope: Plant / State / Cluster · Vendor + Material support 'All'")
print("        Each tab: Download CSV exports the table currently on screen.")
print("─" * 70)
print(f"\n  Opening browser automatically. Close this window to stop the server.\n")

_open_browser_after_delay(URL)
app.run(debug=False, port=PORT)
