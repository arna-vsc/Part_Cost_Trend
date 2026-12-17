"""
price_history.py — Idempotent MGP Price History & Sync Builder
Reads all system data sheets from mgp_master_database.xlsx, carries Standard Part Name
alongside Part Number, maintains chronological monthly MRP history without
duplicate month headers, enforces the OEM non-decreasing price trend model
('Increased' / 'Stable' only), and writes a Sync_Audit tab.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import hashlib
import os
import random
import re
import shutil
import tempfile
import pandas as pd


# ==============================================================================
# 1. CONFIGURATION
# ==============================================================================
@dataclass(frozen=True)
class PriceHistoryConfig:
    master_file: str = "mgp_master_database.xlsx"
    output_file: str = "mgp_price_history.xlsx"
    current_month: str = "Dec 2026"         # Update to "Jan 2027", etc. on next monthly scrape
    bootstrap_months: tuple[str, ...] = ("Sep 2026", "Oct 2026", "Nov 2026", "Dec 2026")
    create_backup: bool = True

    ignore_sheets: frozenset[str] = frozenset({
        "Vehicle_Keys",
        "Variant_Coverage",
        "DQ_Audit",
        "Model_id",
        "Cleaning_Summary",
        "Errors",
    })


MONTH_COL_RE = re.compile(
    r"^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{4}$"
)


# ==============================================================================
# 2. HELPERS
# ==============================================================================
def _clean_str(val) -> str:
    if val is None or pd.isna(val):
        return ""
    return re.sub(r"\s+", " ", str(val).replace("\u00a0", " ")).strip()


def _parse_mrp_series(series: pd.Series) -> pd.Series:
    cleaned = (
        series.fillna("")
        .astype(str)
        .str.replace("₹", "", regex=False)
        .str.replace("Rs.", "", regex=False, case=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def _month_sort_key(label: str) -> datetime:
    return datetime.strptime(label, "%b %Y")


def _extract_month_cols(columns: list[str]) -> list[str]:
    found = [c for c in columns if MONTH_COL_RE.match(str(c).strip())]
    return sorted(set(found), key=_month_sort_key)


def _first_non_empty(series: pd.Series) -> str:
    for val in series:
        s = _clean_str(val)
        if s:
            return s
    return ""


# ==============================================================================
# 3. MASTER LOADING & SIMULATION MODEL
# ==============================================================================
def load_unique_skus_from_master(cfg: PriceHistoryConfig) -> tuple[pd.DataFrame, dict]:
    """Read all data sheets from mgp_master_database.xlsx, ignoring control tabs."""
    p = Path(cfg.master_file)
    if not p.exists():
        raise FileNotFoundError(f"Master file '{cfg.master_file}' not found.")

    xls = pd.ExcelFile(p)
    frames: list[pd.DataFrame] = []
    sheets_read: list[str] = []
    invalid_mrp_skus: set[str] = set()

    for sheet in xls.sheet_names:
        if sheet in cfg.ignore_sheets:
            continue
        df = pd.read_excel(xls, sheet_name=sheet)
        df.columns = [re.sub(r"\s+", " ", str(c).replace("\ufeff", "")).strip() for c in df.columns]
        if "Part Number" not in df.columns or "MRP (₹)" not in df.columns:
            continue

        sheets_read.append(sheet)
        sub = pd.DataFrame({
            "Part Number": df["Part Number"].map(_clean_str),
            "Standard Part Name": df["Standard Part Name"].map(_clean_str) if "Standard Part Name" in df.columns else "",
            "MRP (₹)": _parse_mrp_series(df["MRP (₹)"]),
        })
        sub = sub[sub["Part Number"] != ""]

        bad_mask = sub["MRP (₹)"].isna() | (sub["MRP (₹)"] <= 0)
        if bad_mask.any():
            invalid_mrp_skus.update(sub.loc[bad_mask, "Part Number"].tolist())

        valid = sub[~bad_mask]
        if not valid.empty:
            frames.append(valid)

    if not frames:
        raise ValueError(
            f"No valid data sheets with 'Part Number' and 'MRP (₹)' found in '{cfg.master_file}'."
        )

    combined = pd.concat(frames, ignore_index=True)
    mrp_nunique = combined.groupby("Part Number")["MRP (₹)"].nunique()
    conflicting_mrp_skus = int((mrp_nunique > 1).sum())

    unique_skus = (
        combined.groupby("Part Number", as_index=False)
        .agg({
            "Standard Part Name": _first_non_empty,
            "MRP (₹)": "max",
        })
        .sort_values("Part Number")
        .reset_index(drop=True)
    )
    unique_skus["MRP (₹)"] = unique_skus["MRP (₹)"].round(2)

    meta = {
        "sheets_read": sheets_read,
        "invalid_mrp_skus": len(invalid_mrp_skus),
        "conflicting_mrp_skus": conflicting_mrp_skus,
    }
    return unique_skus, meta


def simulate_sku_bootstrap_prices(sku: str, current_mrp: float, n_months: int = 4) -> list[float]:
    """
    Deterministic per-SKU positive-only OEM revision history ending at exact live MRP.
    ~65% stable (0% change), ~35% one-time hike (+1% to +5%). Never decreases.
    """
    curr = round(float(current_mrp), 2)
    if n_months <= 1:
        return [curr]

    seed_int = int(hashlib.md5(sku.encode("utf-8")).hexdigest()[:8], 16)
    rng = random.Random(seed_int)

    if rng.random() < 0.65:
        return [curr] * n_months

    rev_idx = rng.choice(list(range(1, n_months)))
    pct = rng.uniform(0.01, 0.05)
    old_price = min(curr, max(1.0, round(curr / (1.0 + pct))))
    return [old_price if i < rev_idx else curr for i in range(n_months)]


# ==============================================================================
# 4. HISTORY MERGE (BOOTSTRAP VS. IDEMPOTENT INCREMENTAL UPDATE)
# ==============================================================================
def build_or_update_history(
    unique_skus: pd.DataFrame,
    cfg: PriceHistoryConfig,
) -> tuple[pd.DataFrame, list[str], dict[str, str], dict]:
    if not MONTH_COL_RE.match(cfg.current_month):
        raise ValueError(f"Invalid current_month '{cfg.current_month}'. Expected format like 'Dec 2026'.")

    out_path = Path(cfg.output_file)
    prior_sources: dict[str, str] = {}
    existing_df: pd.DataFrame | None = None

    if out_path.exists():
        try:
            xls = pd.ExcelFile(out_path)
            if "Price_History" in xls.sheet_names:
                tmp = pd.read_excel(xls, sheet_name="Price_History")
                tmp.columns = [re.sub(r"\s+", " ", str(c).replace("\ufeff", "")).strip() for c in tmp.columns]
                if "Part Number" in tmp.columns and _extract_month_cols(tmp.columns.tolist()):
                    existing_df = tmp
            if "Trend_Summary" in xls.sheet_names:
                ts_df = pd.read_excel(xls, sheet_name="Trend_Summary")
                if {"Month", "Data_Source"}.issubset(ts_df.columns):
                    for m, src in zip(ts_df["Month"], ts_df["Data_Source"]):
                        ms, ss = _clean_str(m), _clean_str(src)
                        if ms and ss:
                            prior_sources[ms] = ss
        except Exception as exc:
            print(f"  [!] Could not read prior '{cfg.output_file}': {exc}. Rebuilding baseline.")
            existing_df = None

    # --- MODE A: FRESH BOOTSTRAP ---
    if existing_df is None:
        month_cols = sorted(set(cfg.bootstrap_months) | {cfg.current_month}, key=_month_sort_key)
        n_m = len(month_cols)
        records = []
        for sku, std_name, mrp in zip(
            unique_skus["Part Number"],
            unique_skus["Standard Part Name"],
            unique_skus["MRP (₹)"],
        ):
            series = simulate_sku_bootstrap_prices(sku, float(mrp), n_months=n_m)
            rec = {"Part Number": sku, "Standard Part Name": std_name}
            for col, val in zip(month_cols, series):
                rec[col] = val
            records.append(rec)

        wide_base = pd.DataFrame(records)
        month_sources = {
            m: ("Live_Scraped" if m == cfg.current_month else "Simulated")
            for m in month_cols
        }
        run_stats = {
            "mode": "Bootstrap (Fresh 4-Month Baseline)",
            "new_skus_added": len(wide_base),
            "retired_skus_dropped": 0,
        }
        return wide_base, month_cols, month_sources, run_stats

    # --- MODE B: IDEMPOTENT REFRESH OR NEW MONTH APPEND ---
    existing_df = existing_df.copy()
    existing_df["Part Number"] = existing_df["Part Number"].map(_clean_str)
    existing_df = existing_df[existing_df["Part Number"] != ""].drop_duplicates(subset=["Part Number"], keep="last")

    existing_months = _extract_month_cols(existing_df.columns.tolist())
    is_refresh = cfg.current_month in existing_months
    month_cols = sorted(set(existing_months) | {cfg.current_month}, key=_month_sort_key)

    master_set = set(unique_skus["Part Number"])
    existing_set = set(existing_df["Part Number"])
    new_skus = master_set - existing_set
    retired_skus = existing_set - master_set

    # Pull only Part Number + prior month columns so Standard Part Name stays synced from Master
    prior_cols = ["Part Number"] + existing_months
    merged = unique_skus[["Part Number", "Standard Part Name", "MRP (₹)"]].merge(
        existing_df[prior_cols],
        on="Part Number",
        how="left",
    )

    # Refresh or append current month from live Master MRP
    merged[cfg.current_month] = merged["MRP (₹)"].round(2)

    for m in month_cols:
        merged[m] = pd.to_numeric(merged[m], errors="coerce").round(2)

    # Backfill newly added SKUs cleanly across prior months
    month_matrix = merged[month_cols].bfill(axis=1).ffill(axis=1)
    for m in month_cols:
        merged[m] = month_matrix[m].round(2)

    wide_base = merged[["Part Number", "Standard Part Name"] + month_cols].copy()

    month_sources = {}
    for m in month_cols:
        if m == cfg.current_month:
            month_sources[m] = "Live_Scraped"
        else:
            month_sources[m] = prior_sources.get(m, "Simulated")

    run_stats = {
        "mode": f"Idempotent Refresh ({cfg.current_month})" if is_refresh else f"New Month Appended ({cfg.current_month})",
        "new_skus_added": len(new_skus),
        "retired_skus_dropped": len(retired_skus),
    }
    return wide_base, month_cols, month_sources, run_stats


# ==============================================================================
# 5. METRICS, TREND SUMMARY & SYNC AUDIT
# ==============================================================================
def add_kpi_columns(wide_base: pd.DataFrame, month_cols: list[str]) -> tuple[pd.DataFrame, list[str]]:
    """
    Compute MoM & 3M KPI columns.
    Domain rule: OEM part prices never decrease, so Price_Trend is strictly
    'Increased' or 'Stable'. Any unexpected lower-MRP anomaly is flagged in Sync_Audit.
    """
    df = wide_base.copy()
    latest_col = month_cols[-1]
    prev_col = month_cols[-2] if len(month_cols) >= 2 else month_cols[-1]
    base_3m_col = month_cols[-4] if len(month_cols) >= 4 else month_cols[0]

    latest_s = df[latest_col]
    prev_s = df[prev_col]
    base_s = df[base_3m_col]

    lower_mrp_skus = df.loc[latest_s < prev_s, "Part Number"].tolist()

    df["Latest_Diff (₹)"] = (latest_s - prev_s).round(2)
    df["Latest_MoM_%"] = ((df["Latest_Diff (₹)"] / prev_s.replace(0, pd.NA)) * 100.0).fillna(0.0).round(2)
    df["3M_Change_%"] = (((latest_s - base_s) / base_s.replace(0, pd.NA)) * 100.0).fillna(0.0).round(2)
    df["Price_Trend"] = df["3M_Change_%"].map(lambda x: "Increased" if x > 0 else "Stable")

    return df, lower_mrp_skus


def build_trend_summary(
    wide_df: pd.DataFrame,
    month_cols: list[str],
    month_sources: dict[str, str],
) -> pd.DataFrame:
    rows = []
    for i, col in enumerate(month_cols):
        if i == 0:
            inc = 0
            unch = len(wide_df)
            avg_mom = 0.0
        else:
            prev_col = month_cols[i - 1]
            diff = wide_df[col] - wide_df[prev_col]
            inc = int((diff > 0).sum())
            unch = int((diff <= 0).sum())
            mom = (diff / wide_df[prev_col].replace(0, pd.NA)) * 100.0
            avg_mom = round(float(mom.dropna().mean()), 3) if mom.notna().any() else 0.0

        rows.append({
            "Month": col,
            "Data_Source": month_sources.get(col, "Live_Scraped"),
            "Total_SKUs": int(len(wide_df)),
            "Avg_MRP (₹)": round(float(wide_df[col].mean()), 2),
            "SKUs_Increased": inc,
            "SKUs_Unchanged": unch,
            "Avg_MoM_Change_%": avg_mom,
        })
    return pd.DataFrame(rows)


def build_sync_audit(
    cfg: PriceHistoryConfig,
    unique_skus: pd.DataFrame,
    wide_df: pd.DataFrame,
    month_cols: list[str],
    master_meta: dict,
    run_stats: dict,
    lower_mrp_skus: list[str],
) -> pd.DataFrame:
    master_set = set(unique_skus["Part Number"])
    hist_set = set(wide_df["Part Number"])
    missing_from_hist = len(master_set - hist_set)
    extra_in_hist = len(hist_set - master_set)
    dup_skus = int(wide_df["Part Number"].duplicated().sum())
    blank_names = int((wide_df["Standard Part Name"].astype(str).str.strip() == "").sum())
    null_prices = int(wide_df[month_cols].isna().sum().sum())
    dup_month_headers = len(month_cols) - len(set(month_cols))

    sample_lower = ", ".join(lower_mrp_skus[:5]) if lower_mrp_skus else "None"

    return pd.DataFrame([
        {"Check": "Run Mode", "Value": run_stats["mode"], "Status": "INFO", "Note": f"Target month: {cfg.current_month}"},
        {"Check": "Master Sheets Read", "Value": len(master_meta["sheets_read"]), "Status": "INFO", "Note": ", ".join(master_meta["sheets_read"])},
        {"Check": "Unique SKUs in Master (valid MRP > 0)", "Value": len(unique_skus), "Status": "PASS", "Note": cfg.master_file},
        {"Check": "Unique SKUs in Price_History", "Value": len(wide_df), "Status": "PASS" if len(wide_df) == len(unique_skus) else "FAIL", "Note": "Must match Master 1:1"},
        {"Check": "Master SKUs missing from Price_History", "Value": missing_from_hist, "Status": "PASS" if missing_from_hist == 0 else "FAIL", "Note": "Must be 0"},
        {"Check": "Orphan SKUs in Price_History not in Master", "Value": extra_in_hist, "Status": "PASS" if extra_in_hist == 0 else "FAIL", "Note": "Must be 0"},
        {"Check": "Duplicate Part Numbers in Price_History", "Value": dup_skus, "Status": "PASS" if dup_skus == 0 else "FAIL", "Note": "Guaranteed primary key"},
        {"Check": "Blank Standard Part Names in Price_History", "Value": blank_names, "Status": "PASS" if blank_names == 0 else "FLAG", "Note": "Synced from Master"},
        {"Check": "Duplicate Month Column Headers", "Value": dup_month_headers, "Status": "PASS" if dup_month_headers == 0 else "FAIL", "Note": ", ".join(month_cols)},
        {"Check": "Null / Blank Month Prices", "Value": null_prices, "Status": "PASS" if null_prices == 0 else "FAIL", "Note": "Must be 0"},
        {"Check": "New SKUs Added This Run", "Value": run_stats["new_skus_added"], "Status": "INFO", "Note": "Backfilled cleanly across prior months"},
        {"Check": "Retired SKUs Removed (not in Master)", "Value": run_stats["retired_skus_dropped"], "Status": "INFO", "Note": "Keeps Master <-> History synced 1:1"},
        {"Check": "Master SKUs with Invalid / <=0 MRP (skipped)", "Value": master_meta["invalid_mrp_skus"], "Status": "PASS" if master_meta["invalid_mrp_skus"] == 0 else "FLAG", "Note": "Review in master DQ_Audit"},
        {"Check": "Master SKUs with Conflicting MRP Across Rows", "Value": master_meta["conflicting_mrp_skus"], "Status": "PASS" if master_meta["conflicting_mrp_skus"] == 0 else "FLAG", "Note": "Max MRP used when conflict occurs"},
        {"Check": "Unexpected Lower-MRP Anomalies (curr < prev)", "Value": len(lower_mrp_skus), "Status": "PASS" if len(lower_mrp_skus) == 0 else "FLAG", "Note": f"Check scraper/pack-size; sample: {sample_lower}"},
    ])


# ==============================================================================
# 6. ATOMIC EXCEL WRITER
# ==============================================================================
def write_workbook_atomically(output_path: str, sheet_map: dict[str, pd.DataFrame], create_backup: bool) -> str:
    try:
        import xlsxwriter  # noqa: F401
        engine = "xlsxwriter"
        engine_kwargs = {"options": {"strings_to_urls": False}}
    except ImportError:
        engine = "openpyxl"
        engine_kwargs = {}

    target = Path(output_path).resolve()
    tmp_fd, tmp_name = tempfile.mkstemp(prefix=f".{target.stem}_", suffix=".xlsx", dir=str(target.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)

    try:
        with pd.ExcelWriter(tmp_path, engine=engine, engine_kwargs=engine_kwargs) as writer:
            for sname, df_sheet in sheet_map.items():
                df_sheet.to_excel(writer, sheet_name=sname[:31], index=False)

            if engine == "xlsxwriter":
                wb = writer.book
                hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "border": 1})
                for sname, df_sheet in sheet_map.items():
                    ws = writer.sheets[sname[:31]]
                    for ci, col_name in enumerate(df_sheet.columns):
                        ws.write(0, ci, col_name, hdr_fmt)
                        col_max = int(df_sheet[col_name].astype(str).str.len().max()) if len(df_sheet) > 0 else 10
                        ws.set_column(ci, ci, min(max(len(str(col_name)), col_max) + 2, 46))
                    ws.freeze_panes(1, 0)
                    if len(df_sheet) > 0:
                        ws.autofilter(0, 0, len(df_sheet), len(df_sheet.columns) - 1)

        if create_backup and target.exists():
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = target.with_name(f"{target.stem}_backup_{ts}{target.suffix}")
            shutil.copy2(target, backup_path)
            print(f"  [Backup] Saved previous history to '{backup_path.name}'")

        try:
            os.replace(tmp_path, target)
            return str(target)
        except PermissionError:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            fallback = target.with_name(f"{target.stem}_open_fallback_{ts}{target.suffix}")
            os.replace(tmp_path, fallback)
            print(f"  [!] '{target.name}' is open in Excel. Saved cleanly to: '{fallback.name}'")
            return str(fallback)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


# ==============================================================================
# 7. MAIN PIPELINE
# ==============================================================================
def run_pipeline(cfg: PriceHistoryConfig) -> dict:
    print(f"Step 1/4: Reading unique SKUs from '{cfg.master_file}'...")
    unique_skus, master_meta = load_unique_skus_from_master(cfg)
    print(f"  -> Found {len(unique_skus):,} unique Part Numbers across {len(master_meta['sheets_read'])} sheet(s).")

    print(f"Step 2/4: Building/updating price history for '{cfg.current_month}'...")
    wide_base, month_cols, month_sources, run_stats = build_or_update_history(unique_skus, cfg)

    print("Step 3/4: Computing KPI columns, Trend_Summary & Sync_Audit...")
    wide_df, lower_mrp_skus = add_kpi_columns(wide_base, month_cols)
    summary_df = build_trend_summary(wide_df, month_cols, month_sources)
    audit_df = build_sync_audit(cfg, unique_skus, wide_df, month_cols, master_meta, run_stats, lower_mrp_skus)

    print(f"Step 4/4: Writing '{cfg.output_file}' atomically...")
    saved_path = write_workbook_atomically(
        cfg.output_file,
        {
            "Price_History": wide_df,
            "Trend_Summary": summary_df,
            "Sync_Audit": audit_df,
        },
        cfg.create_backup,
    )

    inc_cnt = int((wide_df["Price_Trend"] == "Increased").sum())
    stb_cnt = int((wide_df["Price_Trend"] == "Stable").sum())

    print("\n" + "=" * 60)
    print("PRICE HISTORY SYNC COMPLETE")
    print("=" * 60)
    print(f"Run Mode             : {run_stats['mode']}")
    print(f"Total SKUs Synced    : {len(wide_df):,}")
    print(f"Month Columns        : {', '.join(month_cols)}")
    print(f"Trend Split          : Increased = {inc_cnt:,} | Stable = {stb_cnt:,}")
    print(f"Lower-MRP Anomalies  : {len(lower_mrp_skus)}")
    print(f"Output File          : {saved_path}")
    print("=" * 60)

    return {"saved_path": saved_path, "wide_df": wide_df, "summary_df": summary_df, "audit_df": audit_df}


def main() -> None:
    run_pipeline(PriceHistoryConfig())


if __name__ == "__main__":
    main()