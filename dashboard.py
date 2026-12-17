"""
dashboard.py — Maruti Genuine Parts (MGP) Price & Catalog Explorer
Theme: Maruti Auto Sport (Deep Navy, Cobalt Blue, Racing Red, Emerald & Amber)
Designed for non-technical leadership: colorful, search-first, zero Part Number
jargon in the UI, cascading Model -> Category -> Part search, Category Covered
donut chart, interactive click-row Supported Models viewer, dynamic Catalog
Completeness & Missing Parts export, and Price Hikes.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="MGP Parts & Price Explorer",
    page_icon="🐦‍⬛",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ==============================================================================
# 1. CONFIGURATION & MARUTI AUTO SPORT COLOR PALETTE
# ==============================================================================
MASTER_FILE = "mgp_master_database.xlsx"
HISTORY_FILE = "mgp_price_history.xlsx"
UNMAPPED_VEHICLE_KEY = "UN|UNKNOWN|NOT LISTED"

IGNORE_SHEETS = {
    "Vehicle_Keys",
    "Variant_Coverage",
    "DQ_Audit",
    "Model_id",
    "Cleaning_Summary",
    "Errors",
}

MONTH_COL_RE = re.compile(
    r"^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{4}$"
)

CHART_PALETTE = [
    "#1D4ED8",  # Cobalt Blue
    "#E11D48",  # Racing Red
    "#059669",  # Emerald
    "#D97706",  # Amber Gold
    "#0B1F3A",  # Deep Navy
    "#0284C7",  # Sky Blue
    "#7C3AED",  # Royal Purple
    "#0D9488",  # Teal
    "#F97316",  # Sport Orange
    "#475569",  # Slate
]


# ==============================================================================
# 2. MARUTI AUTO SPORT CSS (LIGHT & DARK BROWSER SAFE)
# ==============================================================================
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    html, body, .stApp {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
        background: linear-gradient(180deg, #F8FAFC 0%, #EEF2F7 100%) !important;
        color: #0F172A !important;
    }

    [data-testid="collapsedControl"], #MainMenu, footer {
        display: none !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
        height: 0.4rem;
    }

    .block-container {
        padding-top: 1.2rem;
        padding-bottom: 2.5rem;
        max-width: 1380px;
    }

    /* Force dark readable text on Streamlit widget labels (toggles, expanders, etc.) */
    [data-testid="stWidgetLabel"],
    [data-testid="stWidgetLabel"] p,
    [data-testid="stWidgetLabel"] span,
    [data-testid="stCheckbox"] label,
    [data-testid="stCheckbox"] p,
    .stToggle label,
    .stToggle p {
        color: #0F172A !important;
        font-weight: 600 !important;
    }

    /* Hero Header — Maruti Auto Sport Gradient */
    .hero-bar {
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 0.8rem;
        background: linear-gradient(135deg, #0B1F3A 0%, #1D4ED8 58%, #E11D48 100%);
        color: #FFFFFF !important;
        padding: 1.25rem 1.5rem;
        border-radius: 16px;
        margin-bottom: 1.1rem;
        box-shadow: 0 10px 26px rgba(11, 31, 58, 0.22);
    }
    .hero-title {
        font-size: 1.65rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        color: #FFFFFF !important;
        margin: 0;
        line-height: 1.2;
    }
    .hero-subtitle {
        font-size: 0.9rem;
        color: #E2E8F0 !important;
        margin-top: 0.25rem;
        font-weight: 500;
    }
    .hero-pill {
        font-size: 0.8rem;
        font-weight: 600;
        color: #FFFFFF !important;
        background: rgba(255, 255, 255, 0.16);
        border: 1px solid rgba(255, 255, 255, 0.32);
        padding: 0.45rem 0.9rem;
        border-radius: 999px;
        backdrop-filter: blur(6px);
    }

    /* 4 Color-Coded KPI Cards — Maruti Auto Sport */
    .kpi-grid {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 0.95rem;
        margin: 0 0 1.15rem 0;
    }
    .kpi-card {
        background: #FFFFFF;
        border-radius: 14px;
        padding: 1.05rem 1.2rem;
        border: 1px solid #E2E8F0;
        border-top: 5px solid #2563EB;
        box-shadow: 0 4px 12px rgba(11, 31, 58, 0.05);
    }
    .kpi-blue    { border-top-color: #2563EB; background: linear-gradient(180deg, #EFF6FF 0%, #FFFFFF 40%); }
    .kpi-red     { border-top-color: #E11D48; background: linear-gradient(180deg, #FFF1F2 0%, #FFFFFF 40%); }
    .kpi-emerald { border-top-color: #059669; background: linear-gradient(180deg, #ECFDF5 0%, #FFFFFF 40%); }
    .kpi-amber   { border-top-color: #D97706; background: linear-gradient(180deg, #FFFBEB 0%, #FFFFFF 40%); }

    .kpi-label {
        font-size: 0.82rem;
        font-weight: 700;
        color: #475569 !important;
        text-transform: uppercase;
        letter-spacing: 0.03em;
        margin-bottom: 0.35rem;
    }
    .kpi-value {
        font-size: 1.75rem;
        font-weight: 800;
        color: #0B1F3A !important;
        letter-spacing: -0.02em;
        line-height: 1.15;
    }
    .kpi-sub {
        font-size: 0.8rem;
        color: #64748B !important;
        margin-top: 0.35rem;
        font-weight: 500;
    }
    .kpi-badge {
        display: inline-block;
        font-size: 0.75rem;
        font-weight: 700;
        color: #BE123C !important;
        background: #FFE4E6;
        padding: 0.1rem 0.45rem;
        border-radius: 999px;
        margin-right: 0.3rem;
    }

    /* Section Headings */
    .section-title {
        font-size: 1.05rem;
        font-weight: 700;
        color: #0B1F3A !important;
        margin: 0 0 0.15rem 0;
    }
    .section-desc {
        font-size: 0.84rem;
        color: #64748B !important;
        margin-bottom: 0.7rem;
    }

    /* Plain-English Insight Pill */
    .insight-pill {
        display: inline-block;
        font-size: 0.85rem;
        font-weight: 600;
        color: #1E40AF !important;
        background: #DBEAFE;
        border: 1px solid #BFDBFE;
        padding: 0.35rem 0.8rem;
        border-radius: 999px;
        margin-bottom: 0.5rem;
    }
    .insight-pill-green {
        color: #065F46 !important;
        background: #D1FAE5;
        border-color: #A7F3D0;
    }
    .insight-pill-red {
        color: #9F1239 !important;
        background: #FFE4E6;
        border-color: #FECDD3;
    }

    /* Supported Models Banner */
    .models-banner {
        background: linear-gradient(90deg, #EFF6FF 0%, #FFF1F2 100%);
        border: 1px solid #BFDBFE;
        border-left: 5px solid #E11D48;
        border-radius: 10px;
        padding: 0.75rem 1rem;
        margin-top: 0.75rem;
        margin-bottom: 0.6rem;
    }
    .models-banner-title {
        font-size: 0.98rem;
        font-weight: 700;
        color: #0B1F3A !important;
        margin: 0;
    }
    .models-banner-sub {
        font-size: 0.82rem;
        color: #475569 !important;
        margin-top: 0.15rem;
    }

    /* Search Panel & Cards */
    [data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 14px !important;
        padding: 1rem 1.15rem !important;
        box-shadow: 0 3px 10px rgba(11, 31, 58, 0.04);
    }

    /* Selectboxes & Inputs */
    div[data-baseweb="select"] > div,
    div[data-baseweb="input"] > div {
        background-color: #F8FAFC !important;
        border: 1.5px solid #CBD5E1 !important;
        border-radius: 10px !important;
        color: #0F172A !important;
        font-size: 0.9rem !important;
    }
    div[data-baseweb="select"] > div:focus-within,
    div[data-baseweb="input"] > div:focus-within {
        border-color: #1D4ED8 !important;
        box-shadow: 0 0 0 2px rgba(29, 78, 216, 0.18) !important;
        background-color: #FFFFFF !important;
    }
    div[data-baseweb="select"] span,
    div[data-baseweb="select"] div,
    div[data-baseweb="input"] input {
        color: #0F172A !important;
    }

    /* Buttons — Maruti Auto Sport */
    button[kind="primary"] {
        background: linear-gradient(135deg, #0B1F3A 0%, #1D4ED8 100%) !important;
        border: none !important;
        border-radius: 10px !important;
        font-size: 0.88rem !important;
        font-weight: 700 !important;
        padding: 0.5rem 1rem !important;
    }
    button[kind="primary"], button[kind="primary"] * {
        color: #FFFFFF !important;
    }
    button[kind="primary"]:hover {
        background: linear-gradient(135deg, #1D4ED8 0%, #E11D48 100%) !important;
    }
    button[kind="secondary"] {
        background-color: #FFFFFF !important;
        border: 1.5px solid #CBD5E1 !important;
        border-radius: 10px !important;
        font-size: 0.88rem !important;
        font-weight: 600 !important;
        padding: 0.5rem 1rem !important;
    }
    button[kind="secondary"], button[kind="secondary"] * {
        color: #0B1F3A !important;
    }
    button[kind="secondary"]:hover {
        border-color: #1D4ED8 !important;
        background-color: #EFF6FF !important;
    }

    [data-testid="stDataFrame"] {
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        overflow: hidden;
    }

    @media (max-width: 900px) {
        .kpi-grid { grid-template-columns: repeat(2, 1fr); }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 3. HELPERS
# ==============================================================================
def _clean_str(val) -> str:
    if val is None or pd.isna(val):
        return ""
    return re.sub(r"\s+", " ", str(val).replace("\u00a0", " ")).strip()


def _parse_mrp(series: pd.Series) -> pd.Series:
    cleaned = (
        series.fillna("")
        .astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace("Rs.", "", regex=False, case=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def _sort_month_cols(cols: list[str]) -> list[str]:
    return sorted(set(cols), key=lambda m: datetime.strptime(m, "%b %Y"))


def _extract_sub_category(cat_val: str, fallback_sys: str) -> str:
    parts = [p.strip() for p in str(cat_val or "").split(">") if p.strip()]
    if len(parts) >= 2:
        return parts[1]
    return parts[0] if parts else fallback_sys


def _style_plotly(fig: go.Figure, height: int = 330) -> go.Figure:
    fig.update_layout(
        height=height,
        font=dict(family="Plus Jakarta Sans, sans-serif", size=12, color="#0F172A"),
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        margin=dict(l=14, r=14, t=14, b=14),
        hoverlabel=dict(
            bgcolor="#0B1F3A",
            bordercolor="#0B1F3A",
            font=dict(size=12, color="#FFFFFF"),
        ),
        xaxis=dict(
            showgrid=False,
            linecolor="#CBD5E1",
            tickfont=dict(color="#475569", size=11),
        ),
        yaxis=dict(
            gridcolor="#F1F5F9",
            zeroline=False,
            linecolor="#CBD5E1",
            tickfont=dict(color="#475569", size=11),
        ),
    )
    return fig


def _format_price_range(lo: float, hi: float) -> str:
    if pd.isna(lo) or pd.isna(hi):
        return "—"
    lo_i, hi_i = int(round(lo)), int(round(hi))
    if lo_i == hi_i:
        return f"₹{lo_i:,}"
    return f"₹{lo_i:,} – ₹{hi_i:,}"


# ==============================================================================
# 4. DATA LOADER (SAFE MERGES + FALLBACKS)
# ==============================================================================
@st.cache_data(show_spinner="Loading Maruti Genuine Parts catalog...")
def load_all_data(master_path: str = MASTER_FILE, history_path: str = HISTORY_FILE) -> dict:
    if not Path(master_path).exists():
        raise FileNotFoundError(f"Master database '{master_path}' not found in the project folder.")
    if not Path(history_path).exists():
        raise FileNotFoundError(f"Price history '{history_path}' not found. Please run price_history.py first.")

    xls_m = pd.ExcelFile(master_path)

    vehicle_keys_df = (
        pd.read_excel(xls_m, sheet_name="Vehicle_Keys")
        if "Vehicle_Keys" in xls_m.sheet_names
        else pd.DataFrame()
    )
    variant_cov_df = (
        pd.read_excel(xls_m, sheet_name="Variant_Coverage")
        if "Variant_Coverage" in xls_m.sheet_names
        else pd.DataFrame()
    )

    frames: list[pd.DataFrame] = []
    for sheet in xls_m.sheet_names:
        if sheet in IGNORE_SHEETS:
            continue
        df = pd.read_excel(xls_m, sheet_name=sheet)
        df.columns = [re.sub(r"\s+", " ", str(c).replace("\ufeff", "")).strip() for c in df.columns]
        if "Part Number" not in df.columns:
            continue

        df["Part Number"] = df["Part Number"].map(_clean_str)
        df = df[df["Part Number"] != ""].copy()
        if df.empty:
            continue

        df["Part Category"] = sheet
        if "Standard Part Name" not in df.columns:
            df["Standard Part Name"] = df["Part Name"].map(_clean_str) if "Part Name" in df.columns else "General Part"
        else:
            df["Standard Part Name"] = df["Standard Part Name"].map(_clean_str).replace("", "General Part")

        if "Part_Role" not in df.columns:
            df["Part_Role"] = "Core Part"
        else:
            df["Part_Role"] = df["Part_Role"].map(_clean_str).replace("", "Sub-Assembly / Trim")

        if "MRP (₹)" in df.columns:
            df["MRP (₹)"] = _parse_mrp(df["MRP (₹)"])
        else:
            df["MRP (₹)"] = pd.NA

        if "Category" in df.columns:
            df["Sub Category"] = [
                _extract_sub_category(c, sheet) for c in df["Category"]
            ]
        else:
            df["Sub Category"] = sheet

        if "Vehicle_Key" not in df.columns:
            cm = df["Car Model"].fillna("UNMAPPED").astype(str) if "Car Model" in df.columns else "UNMAPPED"
            my = df["Model Years"].fillna("UNKNOWN").astype(str) if "Model Years" in df.columns else "UNKNOWN"
            av = df["Applicable Variant"].fillna("NOT LISTED").astype(str) if "Applicable Variant" in df.columns else "NOT LISTED"
            df["Vehicle_Key"] = cm + "|" + my + "|" + av
        else:
            df["Vehicle_Key"] = df["Vehicle_Key"].map(_clean_str).replace("", UNMAPPED_VEHICLE_KEY)

        if "Model_Filter_Label" not in df.columns:
            df["Model_Filter_Label"] = df["Vehicle_Key"].str.replace("|", " | ", regex=False)
        else:
            df["Model_Filter_Label"] = df["Model_Filter_Label"].map(_clean_str)

        if "Part Page" in df.columns:
            urls = df["Part Page"].map(_clean_str)
            df["Part Page"] = urls.where(urls.str.startswith("http"), None)
        else:
            df["Part Page"] = None

        frames.append(df)

    if not frames:
        raise ValueError("No valid part sheets found inside mgp_master_database.xlsx.")

    master_df = pd.concat(frames, ignore_index=True)

    if not vehicle_keys_df.empty and {"Vehicle_Key", "Model_Filter_Label"}.issubset(vehicle_keys_df.columns):
        vehicle_keys_df = vehicle_keys_df.copy()
        vehicle_keys_df["Vehicle_Key"] = vehicle_keys_df["Vehicle_Key"].map(_clean_str)
        vehicle_keys_df["Model_Filter_Label"] = vehicle_keys_df["Model_Filter_Label"].map(_clean_str)
        vehicle_keys_df = vehicle_keys_df.drop_duplicates(subset=["Vehicle_Key"], keep="first")
    else:
        vehicle_keys_df = (
            master_df[["Vehicle_Key", "Model_Filter_Label"]]
            .drop_duplicates(subset=["Vehicle_Key"])
            .sort_values("Model_Filter_Label")
            .reset_index(drop=True)
        )

    xls_h = pd.ExcelFile(history_path)
    hist_df = pd.read_excel(xls_h, sheet_name="Price_History")
    hist_df.columns = [re.sub(r"\s+", " ", str(c).replace("\ufeff", "")).strip() for c in hist_df.columns]
    hist_df["Part Number"] = hist_df["Part Number"].map(_clean_str)
    hist_df = hist_df[hist_df["Part Number"] != ""].drop_duplicates(subset=["Part Number"], keep="last")

    month_cols = _sort_month_cols([c for c in hist_df.columns if MONTH_COL_RE.match(str(c))])
    for m in month_cols:
        hist_df[m] = pd.to_numeric(hist_df[m], errors="coerce")

    for kpi_col in ("Latest_Diff (₹)", "Latest_MoM_%", "3M_Change_%"):
        if kpi_col in hist_df.columns:
            hist_df[kpi_col] = pd.to_numeric(hist_df[kpi_col], errors="coerce").fillna(0.0)
        else:
            hist_df[kpi_col] = 0.0

    if "Price_Trend" not in hist_df.columns:
        hist_df["Price_Trend"] = hist_df["3M_Change_%"].map(lambda x: "Increased" if x > 0 else "Stable")
    else:
        hist_df["Price_Trend"] = hist_df["Price_Trend"].map(
            lambda x: "Increased" if str(x).strip() == "Increased" else "Stable"
        )

    sku_dim = (
        master_df.groupby("Part Number", as_index=False)
        .agg({
            "Part Category": "first",
            "Sub Category": "first",
            "Standard Part Name": "first",
            "Part_Role": "first",
            "MRP (₹)": "max",
            "Part Page": "first",
        })
    )

    hist_join_cols = ["Part Number"] + month_cols + ["Latest_Diff (₹)", "Latest_MoM_%", "3M_Change_%", "Price_Trend"]
    merged_sku = sku_dim.merge(hist_df[hist_join_cols], on="Part Number", how="left")

    if month_cols:
        latest_m = month_cols[-1]
        merged_sku[latest_m] = merged_sku[latest_m].fillna(merged_sku["MRP (₹)"])
    for kpi_col in ("Latest_Diff (₹)", "Latest_MoM_%", "3M_Change_%"):
        merged_sku[kpi_col] = merged_sku[kpi_col].fillna(0.0)
    merged_sku["Price_Trend"] = merged_sku["Price_Trend"].fillna("Stable")

    return {
        "master_df": master_df,
        "merged_sku": merged_sku,
        "vehicle_keys_df": vehicle_keys_df,
        "variant_cov_df": variant_cov_df,
        "month_cols": month_cols,
    }


# ==============================================================================
# 5. ANALYTICS & CHART BUILDERS
# ==============================================================================
def compute_missing_parts_for_vehicle(
    master_df: pd.DataFrame,
    vehicle_keys_df: pd.DataFrame,
    selected_vkey: str,
    include_fasteners: bool,
) -> tuple[pd.DataFrame, dict]:
    """Computes missing Standard Part Names for a selected Vehicle_Key vs. its Model+Year pool."""
    if not selected_vkey or selected_vkey == UNMAPPED_VEHICLE_KEY:
        return pd.DataFrame(), {}

    base = master_df[master_df["Vehicle_Key"] != UNMAPPED_VEHICLE_KEY]
    if not include_fasteners and "Part_Role" in base.columns:
        base = base[base["Part_Role"] != "Hardware & Fasteners"]

    vk_row = vehicle_keys_df[vehicle_keys_df["Vehicle_Key"] == selected_vkey]
    if not vk_row.empty and {"Car_Model_Clean", "Model_Years_Clean"}.issubset(vk_row.columns):
        gen_model = vk_row["Car_Model_Clean"].iloc[0]
        gen_years = vk_row["Model_Years_Clean"].iloc[0]
        sibling_keys = set(
            vehicle_keys_df[
                (vehicle_keys_df["Car_Model_Clean"] == gen_model)
                & (vehicle_keys_df["Model_Years_Clean"] == gen_years)
            ]["Vehicle_Key"]
        )
        gen_label = f"{gen_model} ({gen_years})"
    else:
        parts = selected_vkey.split("|")
        prefix = "|".join(parts[:2]) + "|" if len(parts) >= 2 else selected_vkey
        sibling_keys = set(base[base["Vehicle_Key"].str.startswith(prefix)]["Vehicle_Key"].unique())
        gen_label = prefix.rstrip("|").replace("|", " ")

    gen_df = base[base["Vehicle_Key"].isin(sibling_keys)]
    var_df = base[base["Vehicle_Key"] == selected_vkey]

    pooled_parts = set(gen_df["Standard Part Name"].dropna().unique())
    present_parts = set(var_df["Standard Part Name"].dropna().unique())
    missing_set = pooled_parts - present_parts

    total_pool = len(pooled_parts)
    covered_cnt = len(present_parts)
    missing_cnt = len(missing_set)
    cov_pct = round((covered_cnt / total_pool) * 100.0, 1) if total_pool else 0.0

    if missing_set:
        miss_df = (
            gen_df[gen_df["Standard Part Name"].isin(missing_set)]
            .groupby(["Standard Part Name", "Part Category", "Part_Role"], as_index=False)
            .agg(
                Avg_Price=("MRP (₹)", "mean"),
                Sibling_Variants=("Vehicle_Key", "nunique"),
            )
            .sort_values(["Part Category", "Standard Part Name"])
            .reset_index(drop=True)
        )
        miss_df["Avg_Price"] = miss_df["Avg_Price"].round(0)
        miss_df.rename(
            columns={
                "Standard Part Name": "Missing Part",
                "Part Category": "Category",
                "Part_Role": "Part Group",
                "Avg_Price": "Est. Avg Price (₹)",
                "Sibling_Variants": "Found in Other Trims",
            },
            inplace=True,
        )
    else:
        miss_df = pd.DataFrame(
            columns=["Missing Part", "Category", "Part Group", "Est. Avg Price (₹)", "Found in Other Trims"]
        )

    summary = {
        "generation": gen_label,
        "pool_total": total_pool,
        "covered": covered_cnt,
        "missing": missing_cnt,
        "coverage_pct": cov_pct,
        "missing_pct": round(100.0 - cov_pct, 1),
    }
    return miss_df, summary


def get_supported_models_for_part(
    f_master: pd.DataFrame,
    f_sku: pd.DataFrame,
    vehicle_keys_df: pd.DataFrame,
    part_name: str,
    category: str,
    sub_category: str,
    latest_month: str,
) -> pd.DataFrame:
    """Returns clean list of supported Car Models, Years, Variants & Price for a clicked part."""
    sub = f_master[
        (f_master["Standard Part Name"] == part_name)
        & (f_master["Part Category"] == category)
        & (f_master["Sub Category"] == sub_category)
    ].copy()
    if sub.empty:
        return pd.DataFrame()

    price_col = latest_month if latest_month in f_sku.columns else "MRP (₹)"
    price_map = (
        f_sku[["Part Number", price_col]]
        .drop_duplicates(subset=["Part Number"])
        .set_index("Part Number")[price_col]
    )
    sub["_price"] = sub["Part Number"].map(price_map).fillna(sub["MRP (₹)"])

    vk_cols = [
        c
        for c in ("Vehicle_Key", "Model_Filter_Label", "Car_Model_Clean", "Model_Years_Clean", "Variant_Clean")
        if c in vehicle_keys_df.columns
    ]
    if not vehicle_keys_df.empty and "Vehicle_Key" in vk_cols:
        vk_lu = vehicle_keys_df[vk_cols].drop_duplicates(subset=["Vehicle_Key"])
        sub = sub.drop(columns=[c for c in ("Car_Model_Clean", "Model_Years_Clean", "Variant_Clean") if c in sub.columns])
        sub = sub.merge(vk_lu, on="Vehicle_Key", how="left", suffixes=("", "_vk"))

    if "Car_Model_Clean" not in sub.columns:
        sub["Car_Model_Clean"] = sub["Model_Filter_Label"].astype(str).str.split("|").str[0].str.strip()
    if "Model_Years_Clean" not in sub.columns:
        sub["Model_Years_Clean"] = sub["Model_Filter_Label"].astype(str).str.split("|").str[1].fillna("").str.strip()
    if "Variant_Clean" not in sub.columns:
        sub["Variant_Clean"] = sub["Model_Filter_Label"].astype(str).str.split("|").str[2].fillna("").str.strip()

    models_df = (
        sub.groupby(["Vehicle_Key", "Car_Model_Clean", "Model_Years_Clean", "Variant_Clean"], as_index=False)
        .agg(
            Avg_Price=("_price", "mean"),
            Min_Price=("_price", "min"),
            Max_Price=("_price", "max"),
            Options=("Part Number", "nunique"),
        )
        .sort_values(["Car_Model_Clean", "Model_Years_Clean", "Variant_Clean"])
        .reset_index(drop=True)
    )

    models_df["Price"] = [
        _format_price_range(lo, hi) for lo, hi in zip(models_df["Min_Price"], models_df["Max_Price"])
    ]
    models_df.rename(
        columns={
            "Car_Model_Clean": "Car Model",
            "Model_Years_Clean": "Model Years",
            "Variant_Clean": "Supported Variant",
        },
        inplace=True,
    )
    return models_df[["Car Model", "Model Years", "Supported Variant", "Price", "Options"]]


def build_category_donut(f_sku: pd.DataFrame, sel_cat: str) -> tuple[go.Figure, str, str]:
    """
    Colorful Category Covered donut chart.
    Automatically drills down to Sub Category when a single top-level Part Category is selected.
    """
    if sel_cat == "All Part Categories" and f_sku["Part Category"].nunique() > 1:
        group_col = "Part Category"
        title = "Categories Covered"
        desc = "Share of unique parts across each car system"
    else:
        group_col = "Sub Category"
        title = f"Inside {sel_cat}" if sel_cat != "All Part Categories" else "Part Groups Covered"
        desc = "Breakdown of part groups in your current view"

    pie_df = (
        f_sku.groupby(group_col, as_index=False)["Standard Part Name"]
        .nunique()
        .rename(columns={"Standard Part Name": "Parts"})
        .sort_values("Parts", ascending=False)
    )

    if len(pie_df) > 8:
        top8 = pie_df.head(8)
        other_sum = int(pie_df.iloc[8:]["Parts"].sum())
        pie_df = pd.concat(
            [top8, pd.DataFrame([{group_col: "Other Groups", "Parts": other_sum}])],
            ignore_index=True,
        )

    fig = go.Figure(
        go.Pie(
            labels=pie_df[group_col],
            values=pie_df["Parts"],
            hole=0.58,
            marker=dict(
                colors=CHART_PALETTE[: len(pie_df)],
                line=dict(color="#FFFFFF", width=2.5),
            ),
            textposition="inside",
            textinfo="percent",
            insidetextorientation="horizontal",
            textfont=dict(size=12, color="#FFFFFF", family="Plus Jakarta Sans, sans-serif"),
            hovertemplate="<b>%{label}</b><br>Unique Parts: %{value:,}<br>Share: %{percent}<extra></extra>",
        )
    )
    fig.update_layout(
        showlegend=True,
        legend=dict(
            orientation="v",
            yanchor="middle",
            y=0.5,
            xanchor="left",
            x=1.02,
            font=dict(size=11, color="#334155"),
        ),
    )
    return _style_plotly(fig, height=320), title, desc


def build_price_trend_chart(
    f_sku: pd.DataFrame,
    month_cols: list[str],
    label: str,
) -> tuple[go.Figure | None, str, str]:
    """Builds a Maruti Auto Sport monthly price trend chart + plain-English takeaway badge."""
    if not month_cols or f_sku.empty:
        return None, "Not enough monthly price snapshots yet.", "neutral"

    avg_series = [float(f_sku[m].mean()) for m in month_cols]
    first_val = avg_series[0]
    last_val = avg_series[-1]
    pct = ((last_val - first_val) / first_val * 100.0) if first_val > 0 else 0.0

    if len(month_cols) < 2:
        takeaway = f"Current avg price for {label}: ₹{last_val:,.0f} (1 month tracked)"
        tone = "neutral"
    elif pct > 0.05:
        takeaway = f"{label} went up +{pct:.1f}% (₹{first_val:,.0f} → ₹{last_val:,.0f})"
        tone = "red"
    else:
        takeaway = f"{label} stayed steady around ₹{last_val:,.0f}"
        tone = "green"

    line_color = "#E11D48" if tone == "red" else "#1D4ED8"
    fill_color = "rgba(225, 29, 72, 0.12)" if tone == "red" else "rgba(29, 78, 216, 0.12)"

    fig = go.Figure(
        go.Scatter(
            x=month_cols,
            y=avg_series,
            mode="lines+markers+text",
            text=[f"₹{v:,.0f}" for v in avg_series],
            textposition="top center",
            textfont=dict(size=11, color="#0B1F3A"),
            line=dict(color=line_color, width=3.2, shape="spline"),
            marker=dict(size=9, color=line_color, line=dict(width=2, color="#FFFFFF")),
            fill="tozeroy",
            fillcolor=fill_color,
            hovertemplate="<b>%{x}</b><br>Avg Price: ₹%{y:,.0f}<extra></extra>",
        )
    )
    y_max = max(avg_series) if avg_series else 100
    y_min = min(avg_series) if avg_series else 0
    pad = max((y_max - y_min) * 0.35, y_max * 0.08, 10)
    fig.update_yaxes(tickprefix="₹", range=[max(0, y_min - pad * 0.4), y_max + pad])
    return _style_plotly(fig, height=285), takeaway, tone


def build_coverage_donut(cov_summary: dict) -> go.Figure:
    """Maruti Auto Sport Covered (Emerald) vs Missing (Racing Red) donut."""
    covered = cov_summary.get("covered", 0)
    missing = cov_summary.get("missing", 0)
    cov_pct = cov_summary.get("coverage_pct", 0.0)

    fig = go.Figure(
        go.Pie(
            labels=["Available in Catalog", "Not Listed for This Trim"],
            values=[covered, missing],
            hole=0.64,
            marker=dict(colors=["#059669", "#E11D48"], line=dict(color="#FFFFFF", width=2.5)),
            textinfo="percent",
            textfont=dict(size=12, color="#FFFFFF"),
            hovertemplate="<b>%{label}</b><br>Parts: %{value:,}<br>Share: %{percent}<extra></extra>",
        )
    )
    fig.update_layout(
        showlegend=True,
        legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5),
        annotations=[
            dict(
                text=f"<b>{cov_pct:.1f}%</b><br>Covered",
                x=0.5,
                y=0.5,
                font=dict(size=15, color="#0B1F3A"),
                showarrow=False,
            )
        ],
    )
    return _style_plotly(fig, height=285)


def build_grouped_part_table(
    f_master: pd.DataFrame,
    f_sku: pd.DataFrame,
    latest_month: str,
) -> pd.DataFrame:
    """
    Aggregates catalog to 1 clean row per Standard Part Name (zero Part Numbers shown).
    Displays Avg Price, Price Range, 3M Change %, Friendly Price Status, and MGP Link.
    """
    price_col = latest_month if latest_month in f_sku.columns else "MRP (₹)"
    sku_info = f_sku[
        ["Part Number", price_col, "3M_Change_%", "Price_Trend", "Part Page"]
    ].drop_duplicates(subset=["Part Number"])

    joined = f_master[
        ["Part Number", "Standard Part Name", "Part Category", "Sub Category", "Part_Role", "Vehicle_Key"]
    ].merge(sku_info, on="Part Number", how="inner")

    if joined.empty:
        return pd.DataFrame()

    grouped = (
        joined.groupby(["Standard Part Name", "Part Category", "Sub Category"], as_index=False)
        .agg(
            Options=("Part Number", "nunique"),
            Fits_Variants=("Vehicle_Key", "nunique"),
            Avg_Price=(price_col, "mean"),
            Min_Price=(price_col, "min"),
            Max_Price=(price_col, "max"),
            Change_3M=("3M_Change_%", "mean"),
            Any_Increased=("Price_Trend", lambda s: "Price Went Up" if (s == "Increased").any() else "Steady"),
            MGP_Link=("Part Page", lambda s: next((u for u in s if isinstance(u, str) and u.startswith("http")), None)),
        )
        .sort_values(["Avg_Price", "Standard Part Name"], ascending=[False, True])
        .reset_index(drop=True)
    )

    grouped["Price Range"] = [
        _format_price_range(lo, hi) for lo, hi in zip(grouped["Min_Price"], grouped["Max_Price"])
    ]
    grouped["Avg_Price"] = grouped["Avg_Price"].round(0)
    grouped["Change_3M"] = grouped["Change_3M"].round(2)

    return grouped.rename(
        columns={
            "Standard Part Name": "Part Name",
            "Part Category": "Category",
            "Sub Category": "Part Group",
            "Fits_Variants": "Fits Models",
            "Avg_Price": f"Avg Price ({latest_month})",
            "Change_3M": "3M Change %",
            "Any_Increased": "Price Status",
            "MGP_Link": "MGP Link",
        }
    )[
        [
            "Part Name",
            "Category",
            "Part Group",
            f"Avg Price ({latest_month})",
            "Price Range",
            "Options",
            "Fits Models",
            "3M Change %",
            "Price Status",
            "MGP Link",
        ]
    ]


# ==============================================================================
# 6. STREAMLIT APP UI
# ==============================================================================
def render_app() -> None:
    try:
        data = load_all_data()
    except Exception as exc:
        st.error(f"Could not load dashboard data: {exc}")
        st.stop()

    master_df: pd.DataFrame = data["master_df"]
    merged_sku: pd.DataFrame = data["merged_sku"]
    vehicle_keys_df: pd.DataFrame = data["vehicle_keys_df"]
    month_cols: list[str] = data["month_cols"]

    latest_month = month_cols[-1] if month_cols else "MRP (₹)"
    first_month = month_cols[0] if month_cols else latest_month

    for key, default in (
        ("active_view", "finder"),
        ("sel_model_lbl", "All Car Models"),
        ("sel_cat", "All Part Categories"),
        ("sel_part", "All Parts"),
        ("include_fasteners", False),
    ):
        if key not in st.session_state:
            st.session_state[key] = default

    # ---------------- 1. HERO TITLE BAR ----------------
    st.markdown(
        f"""
        <div class="hero-bar">
            <div>
                <h1 class="hero-title">Maruti Genuine Parts — Price &amp; Catalog Explorer</h1>
                <div class="hero-subtitle">Pick a car, pick a category, and see parts &amp; price changes in plain English</div>
            </div>
            <div class="hero-pill">Latest Data: {latest_month} &nbsp;•&nbsp; Window: {first_month} – {latest_month}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    kpi_placeholder = st.empty()

    # ---------------- 2. CLEAN 3-BOX CASCADING SEARCH BAR ----------------
    real_vk = vehicle_keys_df[vehicle_keys_df["Vehicle_Key"] != UNMAPPED_VEHICLE_KEY].copy()
    if not real_vk.empty:
        real_vk = real_vk.sort_values("Model_Filter_Label")
    label_to_vkey = dict(zip(real_vk["Model_Filter_Label"], real_vk["Vehicle_Key"]))
    model_options = ["All Car Models"] + real_vk["Model_Filter_Label"].tolist()

    if st.session_state.sel_model_lbl not in model_options:
        st.session_state.sel_model_lbl = "All Car Models"

    with st.container(border=True):
        s_head_l, s_head_r = st.columns([2.2, 1.3])
        with s_head_l:
            st.markdown('<div class="section-title">Quick Search</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="section-desc">Pick a Car Model, Part Category, or Part Name — each box narrows the next</div>',
                unsafe_allow_html=True,
            )
        with s_head_r:
            t_col, r_col = st.columns([1.8, 1.0])
            include_fasteners = t_col.toggle(
                "Include Screws & Clips",
                key="include_fasteners",
                help="Turn on to include small fasteners like bolts, nuts, clips, and washers.",
            )
            if r_col.button("Reset Search", type="secondary", use_container_width=True):
                st.session_state.sel_model_lbl = "All Car Models"
                st.session_state.sel_cat = "All Part Categories"
                st.session_state.sel_part = "All Parts"
                st.rerun()

        pool_df = master_df if include_fasteners else master_df[master_df["Part_Role"] != "Hardware & Fasteners"]

        c_mod, c_cat, c_part = st.columns([1.5, 1.0, 1.3])

        sel_model_lbl = c_mod.selectbox(
            "Car Model",
            options=model_options,
            key="sel_model_lbl",
            label_visibility="collapsed",
        )
        sel_vkey = label_to_vkey.get(sel_model_lbl)

        df_after_model = pool_df[pool_df["Vehicle_Key"] == sel_vkey] if sel_vkey else pool_df

        cat_options = ["All Part Categories"] + sorted(df_after_model["Part Category"].dropna().unique().tolist())
        if st.session_state.sel_cat not in cat_options:
            st.session_state.sel_cat = "All Part Categories"
        sel_cat = c_cat.selectbox(
            "Part Category",
            options=cat_options,
            key="sel_cat",
            label_visibility="collapsed",
        )

        df_after_cat = (
            df_after_model[df_after_model["Part Category"] == sel_cat]
            if sel_cat != "All Part Categories"
            else df_after_model
        )

        part_options = ["All Parts"] + sorted(df_after_cat["Standard Part Name"].dropna().unique().tolist())
        if st.session_state.sel_part not in part_options:
            st.session_state.sel_part = "All Parts"
        sel_part = c_part.selectbox(
            "Part Name",
            options=part_options,
            key="sel_part",
            label_visibility="collapsed",
        )

    f_master = (
        df_after_cat[df_after_cat["Standard Part Name"] == sel_part]
        if sel_part != "All Parts"
        else df_after_cat
    )
    valid_skus = set(f_master["Part Number"].unique())
    f_sku = merged_sku[merged_sku["Part Number"].isin(valid_skus)].copy()

    # ---------------- 3. TOP 4 KPI CARDS (MARUTI AUTO SPORT ACCENTS) ----------------
    real_filtered_vkeys = f_master[f_master["Vehicle_Key"] != UNMAPPED_VEHICLE_KEY]["Vehicle_Key"].nunique()
    if "Car Model" in f_master.columns:
        distinct_cars = f_master[f_master["Vehicle_Key"] != UNMAPPED_VEHICLE_KEY]["Car Model"].dropna().nunique()
    else:
        distinct_cars = real_filtered_vkeys

    total_skus = int(f_sku["Part Number"].nunique())
    total_parts = int(f_master["Standard Part Name"].nunique())
    avg_3m_pct = float(f_sku["3M_Change_%"].mean()) if total_skus else 0.0
    inc_cnt = int((f_sku["Price_Trend"] == "Increased").sum()) if total_skus else 0
    inc_share = (inc_cnt / total_skus * 100.0) if total_skus else 0.0

    kpi_placeholder.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-card kpi-blue">
                <div class="kpi-label">Models Covered</div>
                <div class="kpi-value">{distinct_cars:,}</div>
                <div class="kpi-sub">{real_filtered_vkeys:,} car variants matched</div>
            </div>
            <div class="kpi-card kpi-red">
                <div class="kpi-label">Total SKUs</div>
                <div class="kpi-value">{total_skus:,}</div>
                <div class="kpi-sub">Unique factory part items</div>
            </div>
            <div class="kpi-card kpi-emerald">
                <div class="kpi-label">Total Parts</div>
                <div class="kpi-value">{total_parts:,}</div>
                <div class="kpi-sub">Distinct standard part types</div>
            </div>
            <div class="kpi-card kpi-amber">
                <div class="kpi-label">3-Month Price Change</div>
                <div class="kpi-value">+{avg_3m_pct:.2f}%</div>
                <div class="kpi-sub"><span class="kpi-badge">{inc_share:.1f}%</span> of items went up</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if f_sku.empty or f_master.empty:
        st.info("No parts matched this combination. Click **Reset Search** or turn on **Include Screws & Clips**.")
        st.stop()

    # ---------------- 4. TWO SIMPLE VIEWS ----------------
    v1, v2, _sp = st.columns([1.2, 1.2, 3.6])
    if v1.button(
        "Part Finder & Coverage",
        type="primary" if st.session_state.active_view == "finder" else "secondary",
        use_container_width=True,
    ):
        st.session_state.active_view = "finder"
        st.rerun()

    if v2.button(
        "Biggest Price Hikes",
        type="primary" if st.session_state.active_view == "hikes" else "secondary",
        use_container_width=True,
    ):
        st.session_state.active_view = "hikes"
        st.rerun()

    st.markdown("<div style='height: 0.45rem;'></div>", unsafe_allow_html=True)

    # ==========================================================================
    # VIEW A: PART FINDER & COVERAGE
    # ==========================================================================
    if st.session_state.active_view == "finder":
        vis_l, vis_r = st.columns(2)

        with vis_l:
            with st.container(border=True):
                fig_cat, cat_title, cat_desc = build_category_donut(f_sku, sel_cat)
                st.markdown(f'<div class="section-title">{cat_title}</div>', unsafe_allow_html=True)
                st.markdown(f'<div class="section-desc">{cat_desc}</div>', unsafe_allow_html=True)
                st.plotly_chart(fig_cat, use_container_width=True, config={"displayModeBar": False})

        with vis_r:
            with st.container(border=True):
                if sel_part != "All Parts":
                    st.markdown(f'<div class="section-title">Price Trend — {sel_part}</div>', unsafe_allow_html=True)
                    st.markdown('<div class="section-desc">How the average price moved month by month</div>', unsafe_allow_html=True)
                    fig_tr, takeaway, tone = build_price_trend_chart(f_sku, month_cols, sel_part)
                    pill_cls = "insight-pill-red" if tone == "red" else ("insight-pill-green" if tone == "green" else "")
                    st.markdown(f'<div class="insight-pill {pill_cls}">{takeaway}</div>', unsafe_allow_html=True)
                    if fig_tr is not None:
                        st.plotly_chart(fig_tr, use_container_width=True, config={"displayModeBar": False})
                    else:
                        st.info("Not enough monthly snapshots to plot a trend yet.")

                elif sel_vkey:
                    miss_df, cov_summary = compute_missing_parts_for_vehicle(
                        master_df, vehicle_keys_df, sel_vkey, include_fasteners
                    )
                    st.markdown('<div class="section-title">Catalog Variant Coverage</div>', unsafe_allow_html=True)
                    st.markdown(
                        f'<div class="section-desc">Parts found in this trim vs. all trims of {cov_summary.get("generation", "this car")}</div>',
                        unsafe_allow_html=True,
                    )
                    st.markdown(
                        f'<div class="insight-pill insight-pill-green">'
                        f'{cov_summary.get("covered", 0):,} of {cov_summary.get("pool_total", 0):,} parts covered '
                        f'({cov_summary.get("missing", 0):,} not listed for this trim)'
                        f"</div>",
                        unsafe_allow_html=True,
                    )
                    st.plotly_chart(build_coverage_donut(cov_summary), use_container_width=True, config={"displayModeBar": False})

                else:
                    label = sel_cat if sel_cat != "All Part Categories" else "Filtered Catalog"
                    st.markdown(f'<div class="section-title">Monthly Price Trend — {label}</div>', unsafe_allow_html=True)
                    st.markdown('<div class="section-desc">Average part price movement across all tracked months</div>', unsafe_allow_html=True)
                    fig_tr, takeaway, tone = build_price_trend_chart(f_sku, month_cols, label)
                    pill_cls = "insight-pill-red" if tone == "red" else ("insight-pill-green" if tone == "green" else "")
                    st.markdown(f'<div class="insight-pill {pill_cls}">{takeaway}</div>', unsafe_allow_html=True)
                    if fig_tr is not None:
                        st.plotly_chart(fig_tr, use_container_width=True, config={"displayModeBar": False})

        # Expandable Missing Parts table + CSV download when a specific Car Model is selected
        if sel_vkey:
            miss_df, cov_summary = compute_missing_parts_for_vehicle(
                master_df, vehicle_keys_df, sel_vkey, include_fasteners
            )
            if not miss_df.empty:
                with st.expander(
                    f"See {len(miss_df):,} parts not listed for {sel_model_lbl} (compared to other trims of {cov_summary.get('generation', 'this generation')})",
                    expanded=False,
                ):
                    dl_col, _sp2 = st.columns([1.2, 3.8])
                    csv_bytes = miss_df.to_csv(index=False).encode("utf-8-sig")
                    safe_fname = re.sub(r"[^A-Za-z0-9_\-]+", "_", sel_vkey)
                    dl_col.download_button(
                        label="Download Missing Parts (CSV)",
                        data=csv_bytes,
                        file_name=f"missing_parts_{safe_fname}.csv",
                        mime="text/csv",
                        type="primary",
                    )
                    st.dataframe(
                        miss_df,
                        use_container_width=True,
                        hide_index=True,
                        height=280,
                        column_config={
                            "Est. Avg Price (₹)": st.column_config.NumberColumn("Est. Avg Price", format="₹%.0f"),
                        },
                    )

        # Clean Grouped Part List + Click-to-View Supported Models
        with st.container(border=True):
            grouped_tbl = build_grouped_part_table(f_master, f_sku, latest_month)
            display_tbl = grouped_tbl.head(500).reset_index(drop=True)
            st.markdown('<div class="section-title">Parts List</div>', unsafe_allow_html=True)
            st.markdown(
                f'<div class="section-desc">Showing {len(display_tbl):,} of {len(grouped_tbl):,} clean part groups — <b>click any row</b> to see all supported car models &amp; trims below</div>',
                unsafe_allow_html=True,
            )

            price_col_label = f"Avg Price ({latest_month})"
            table_col_cfg = {
                price_col_label: st.column_config.NumberColumn(price_col_label, format="₹%.0f"),
                "Fits Models": st.column_config.NumberColumn("Fits Models", format="%d trims"),
                "3M Change %": st.column_config.NumberColumn("3M Change", format="+%.2f%%"),
                "MGP Link": st.column_config.LinkColumn("View Online", display_text="Open"),
            }

            selected_idx: int | None = None
            try:
                event = st.dataframe(
                    display_tbl,
                    use_container_width=True,
                    hide_index=True,
                    height=400,
                    column_config=table_col_cfg,
                    on_select="rerun",
                    selection_mode="single-row",
                    key="parts_list_table",
                )
                sel_rows = getattr(getattr(event, "selection", None), "rows", None) or []
                if sel_rows:
                    selected_idx = int(sel_rows[0])
            except TypeError:
                st.dataframe(
                    display_tbl,
                    use_container_width=True,
                    hide_index=True,
                    height=400,
                    column_config=table_col_cfg,
                )
                pick_lbl = st.selectbox(
                    "See supported models for a part",
                    options=["Select a part to view supported models..."] + display_tbl["Part Name"].tolist(),
                    label_visibility="collapsed",
                )
                if pick_lbl != "Select a part to view supported models...":
                    matches = display_tbl.index[display_tbl["Part Name"] == pick_lbl].tolist()
                    if matches:
                        selected_idx = int(matches[0])

            if selected_idx is not None and 0 <= selected_idx < len(display_tbl):
                clicked = display_tbl.iloc[selected_idx]
                c_part_name = str(clicked["Part Name"])
                c_cat_name = str(clicked["Category"])
                c_sub_name = str(clicked["Part Group"])

                supported_df = get_supported_models_for_part(
                    f_master=f_master,
                    f_sku=f_sku,
                    vehicle_keys_df=vehicle_keys_df,
                    part_name=c_part_name,
                    category=c_cat_name,
                    sub_category=c_sub_name,
                    latest_month=latest_month,
                )
                n_cars = supported_df["Car Model"].nunique() if not supported_df.empty else 0
                n_trims = len(supported_df)

                st.markdown(
                    f"""
                    <div class="models-banner">
                        <div class="models-banner-title">Supported Models for: {c_part_name}</div>
                        <div class="models-banner-sub">{c_cat_name} • {c_sub_name} &nbsp;|&nbsp; Fits <b>{n_cars:,} car model(s)</b> across <b>{n_trims:,} trim(s)</b></div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                if supported_df.empty:
                    st.info("No specific car model trims are listed for this part in the current filter.")
                else:
                    st.dataframe(
                        supported_df,
                        use_container_width=True,
                        hide_index=True,
                        height=min(320, 42 + len(supported_df) * 35),
                    )

    # ==========================================================================
    # VIEW B: BIGGEST PRICE HIKES
    # ==========================================================================
    else:
        h_left, h_right = st.columns([1.0, 1.6])

        with h_left:
            with st.container(border=True):
                st.markdown('<div class="section-title">Average 3-Month Hike by Category</div>', unsafe_allow_html=True)
                st.markdown('<div class="section-desc">Which part groups increased the most in price</div>', unsafe_allow_html=True)

                grp_col = "Part Category" if f_sku["Part Category"].nunique() > 1 else "Sub Category"
                hike_cat = (
                    f_sku.groupby(grp_col, as_index=False)["3M_Change_%"]
                    .mean()
                    .sort_values("3M_Change_%", ascending=True)
                    .tail(10)
                )
                bar_colors = [CHART_PALETTE[i % len(CHART_PALETTE)] for i in range(len(hike_cat))]
                fig_hike = go.Figure(
                    go.Bar(
                        x=hike_cat["3M_Change_%"],
                        y=hike_cat[grp_col],
                        orientation="h",
                        marker=dict(color=bar_colors, line=dict(width=0)),
                        text=[f"+{v:.2f}%" for v in hike_cat["3M_Change_%"]],
                        textposition="outside",
                        hovertemplate="<b>%{y}</b><br>Avg 3M Hike: +%{x:.2f}%<extra></extra>",
                    )
                )
                max_x = float(hike_cat["3M_Change_%"].max()) if not hike_cat.empty else 1.0
                fig_hike.update_xaxes(ticksuffix="%", range=[0, max(max_x * 1.25, 0.5)])
                st.plotly_chart(_style_plotly(fig_hike, height=380), use_container_width=True, config={"displayModeBar": False})

        with h_right:
            with st.container(border=True):
                st.markdown('<div class="section-title">Top 30 Parts That Went Up in Price</div>', unsafe_allow_html=True)
                st.markdown(
                    f'<div class="section-desc">Highest 3-month increases ({first_month} → {latest_month}), grouped by Standard Part Name</div>',
                    unsafe_allow_html=True,
                )

                hiked_skus = f_sku[f_sku["3M_Change_%"] > 0].copy()
                if hiked_skus.empty:
                    st.info("No price hikes found in the current selection — all matching parts stayed steady.")
                else:
                    agg_dict = {
                        "Part Category": "first",
                        "3M_Change_%": "mean",
                        "Latest_Diff (₹)": "mean",
                    }
                    if first_month in hiked_skus.columns:
                        agg_dict[first_month] = "mean"
                    if latest_month in hiked_skus.columns:
                        agg_dict[latest_month] = "mean"

                    top_hikes = (
                        hiked_skus.groupby("Standard Part Name", as_index=False)
                        .agg(agg_dict)
                        .sort_values("3M_Change_%", ascending=False)
                        .head(30)
                        .reset_index(drop=True)
                    )
                    top_hikes["3M_Change_%"] = top_hikes["3M_Change_%"].round(2)
                    top_hikes["Latest_Diff (₹)"] = top_hikes["Latest_Diff (₹)"].round(0)

                    top_hikes.rename(
                        columns={
                            "Standard Part Name": "Part Name",
                            "Part Category": "Category",
                            "Latest_Diff (₹)": "Latest Jump (₹)",
                            "3M_Change_%": "3M Increase %",
                        },
                        inplace=True,
                    )

                    col_cfg = {
                        "Latest Jump (₹)": st.column_config.NumberColumn("Latest Jump", format="+₹%.0f"),
                        "3M Increase %": st.column_config.NumberColumn("3M Increase", format="+%.2f%%"),
                    }
                    if first_month in top_hikes.columns:
                        top_hikes[first_month] = top_hikes[first_month].round(0)
                        col_cfg[first_month] = st.column_config.NumberColumn(first_month, format="₹%.0f")
                    if latest_month in top_hikes.columns:
                        top_hikes[latest_month] = top_hikes[latest_month].round(0)
                        col_cfg[latest_month] = st.column_config.NumberColumn(latest_month, format="₹%.0f")

                    st.dataframe(
                        top_hikes,
                        use_container_width=True,
                        hide_index=True,
                        height=380,
                        column_config=col_cfg,
                    )


if __name__ == "__main__":
    render_app()