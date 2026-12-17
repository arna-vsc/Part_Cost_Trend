"""
updater.py — Live Monthly MRP Updater for MGP Master Database & Price History
Fetches live prices from the Maruti Suzuki Genuine Parts GraphQL API, enforces a
partial-scrape safety gate, keeps 100% of parts & fasteners (including <= ₹100)
synced 1:1 across mgp_master_database.xlsx and mgp_price_history.xlsx, enforces
the OEM non-decreasing Price_Trend rule ('Increased' / 'Stable' only), and writes
atomically with pre-write backups.

Usage:
    python updater.py                    # Uses current month (e.g., "Dec 2026")
    python updater.py "Jan 2027"         # Explicit target month
    python updater.py "Jan 2027" --force # Bypass partial-scrape safety gate
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import json
import os
import re
import shutil
import sys
import tempfile
import time
import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ==============================================================================
# 1. CONFIGURATION
# ==============================================================================
@dataclass(frozen=True)
class UpdaterConfig:
    base_url: str = "https://www.marutisuzuki.com/genuine-parts/api/graphql"
    master_file: str = "mgp_master_database.xlsx"
    history_file: str = "mgp_price_history.xlsx"
    create_backup: bool = True
    min_fetch_coverage_pct: float = 50.0  # Abort overwrite if API returns < 50% of Master SKUs
    batch_size: int = 50
    request_timeout: int = 45
    batch_sleep_sec: float = 0.30
    bucket_sleep_sec: float = 0.35

    ignore_sheets: frozenset[str] = frozenset({
        "Vehicle_Keys",
        "Variant_Coverage",
        "DQ_Audit",
        "Model_id",
        "Cleaning_Summary",
        "Errors",
    })


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        " (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json",
    "Referer": "https://www.marutisuzuki.com/genuine-parts/",
    "magento-customer-group": "b6589fc6ab0dc82cf12099d1c2d40ab994e8410c",
    "magento-environment-id": "f965c128-4aa4-4044-aaf9-3dcae2ad92b9",
    "magento-store-code": "genuine_parts_store",
    "magento-store-view-code": "parts",
    "magento-website-code": "genuine_parts",
}

PRICE_SEARCH_QUERY = """
query productSearch(
  $phrase: String!
  $pageSize: Int
  $currentPage: Int = 1
  $filter: [SearchClauseInput!]
  $sort: [ProductSearchSortInput!]
) {
  productSearch(
    phrase: $phrase
    page_size: $pageSize
    current_page: $currentPage
    filter: $filter
    sort: $sort
  ) {
    items {
      productView {
        sku
        ... on SimpleProductView {
          price { final { amount { value } } }
        }
        ... on ComplexProductView {
          priceRange { minimum { final { amount { value } } } }
        }
        attributes(roles: []) {
          name
          value
        }
      }
    }
    page_info {
      current_page
      total_pages
    }
  }
}
"""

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


def _sort_month_cols(cols: list[str]) -> list[str]:
    return sorted(set(cols), key=lambda m: datetime.strptime(m, "%b %Y"))


def _extract_month_cols(columns: list[str]) -> list[str]:
    found = [str(c).strip() for c in columns if MONTH_COL_RE.match(str(c).strip())]
    return _sort_month_cols(found)


def _first_non_empty(series: pd.Series) -> str:
    for val in series:
        s = _clean_str(val)
        if s:
            return s
    return ""


# ==============================================================================
# 3. API CLIENT & LIVE PRICE FETCHER
# ==============================================================================
def create_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(HEADERS)
    retries = Retry(
        total=5,
        backoff_factor=2,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )
    s.mount("https://", HTTPAdapter(max_retries=retries))
    return s


def fetch_graphql(session: requests.Session, cfg: UpdaterConfig, variables: dict) -> tuple[dict, requests.Session]:
    params = {
        "query": PRICE_SEARCH_QUERY,
        "variables": json.dumps(variables, separators=(",", ":")),
    }
    for attempt in range(1, 6):
        try:
            resp = session.get(cfg.base_url, params=params, timeout=cfg.request_timeout)
            resp.raise_for_status()
            return resp.json(), session
        except Exception as exc:
            print(f"   [Retry {attempt}/5] Connection issue: {exc}")
            time.sleep(3 * attempt)
            session = create_session()
    raise RuntimeError("GraphQL request failed after 5 retries.")


def extract_mrp(pv: dict) -> float | None:
    raw_attrs = {a["name"]: a.get("value") for a in pv.get("attributes", []) if isinstance(a, dict)}
    price_val = raw_attrs.get("unit_price")
    if not price_val:
        if pv.get("price"):
            price_val = ((pv["price"].get("final") or {}).get("amount") or {}).get("value")
        elif pv.get("priceRange"):
            price_val = (((pv["priceRange"].get("minimum") or {}).get("final") or {}).get("amount") or {}).get("value")
    try:
        val = round(float(price_val), 2)
        return val if val > 0 else None
    except Exception:
        return None


def fetch_live_prices(target_skus: set[str], cfg: UpdaterConfig) -> dict[str, float]:
    """Tries fast batch SKU lookup first; falls back to full price-bucket scan (incl. ₹0.01–₹100)."""
    session = create_session()
    live_prices: dict[str, float] = {}
    sku_list = sorted(target_skus)

    # Fast-path probe: check if API supports batch 'sku' filter
    test_batch = sku_list[:20]
    batch_supported = False
    try:
        res, session = fetch_graphql(session, cfg, {
            "phrase": "",
            "filter": [
                {"attribute": "visibility", "in": ["Catalog", "Catalog, Search"]},
                {"attribute": "sku", "in": test_batch},
            ],
            "currentPage": 1,
            "pageSize": cfg.batch_size,
        })
        items = ((res.get("data") or {}).get("productSearch") or {}).get("items") or []
        if items:
            batch_supported = True
            for item in items:
                pv = item.get("productView") or {}
                sku = _clean_str(pv.get("sku"))
                mrp = extract_mrp(pv)
                if sku in target_skus and mrp is not None:
                    live_prices[sku] = mrp
    except Exception:
        batch_supported = False

    if batch_supported:
        print("  -> Fast batch SKU filter supported! Fetching remaining SKUs...")
        remaining = sku_list[20:]
        total_batches = (len(remaining) + cfg.batch_size - 1) // cfg.batch_size
        for idx in range(0, len(remaining), cfg.batch_size):
            batch = remaining[idx : idx + cfg.batch_size]
            res, session = fetch_graphql(session, cfg, {
                "phrase": "",
                "filter": [
                    {"attribute": "visibility", "in": ["Catalog", "Catalog, Search"]},
                    {"attribute": "sku", "in": batch},
                ],
                "currentPage": 1,
                "pageSize": cfg.batch_size,
            })
            items = ((res.get("data") or {}).get("productSearch") or {}).get("items") or []
            for item in items:
                pv = item.get("productView") or {}
                sku = _clean_str(pv.get("sku"))
                mrp = extract_mrp(pv)
                if sku in target_skus and mrp is not None:
                    live_prices[sku] = mrp
            b_num = (idx // cfg.batch_size) + 1
            if b_num % 10 == 0 or b_num == total_batches:
                print(f"    Batch {b_num}/{total_batches} | Live prices found: {len(live_prices):,}/{len(target_skus):,}")
            time.sleep(cfg.batch_sleep_sec)
        return live_prices

    # Full-catalog fallback: includes ₹0.01–₹100 so retained hardware & fasteners are covered
    print("  -> Batch SKU filter unavailable; running full price-bucket scan (incl. <= ₹100)...")
    price_buckets = [
        {"from": 0.01, "to": 100},
        {"from": 100.01, "to": 300},
        {"from": 300.01, "to": 800},
        {"from": 800.01, "to": 2500},
        {"from": 2500.01, "to": 10000},
        {"from": 10000.01, "to": 1000000},
    ]

    for bucket in price_buckets:
        print(f"    Bucket ₹{bucket['from']} - ₹{bucket['to']}...")
        page = 1
        while True:
            try:
                res, session = fetch_graphql(session, cfg, {
                    "phrase": "",
                    "filter": [
                        {"attribute": "visibility", "in": ["Catalog", "Catalog, Search"]},
                        {"attribute": "price", "range": {"from": bucket["from"], "to": bucket["to"]}},
                    ],
                    "sort": [{"attribute": "position", "direction": "DESC"}],
                    "currentPage": page,
                    "pageSize": cfg.batch_size,
                })
            except Exception as exc:
                print(f"    [!] Skipping bucket {bucket['from']}-{bucket['to']} page {page}: {exc}")
                break

            s_data = (res.get("data") or {}).get("productSearch")
            if not s_data:
                break

            items = s_data.get("items") or []
            for item in items:
                pv = item.get("productView") or {}
                sku = _clean_str(pv.get("sku"))
                if sku in target_skus:
                    mrp = extract_mrp(pv)
                    if mrp is not None:
                        live_prices[sku] = mrp

            total_pages = (s_data.get("page_info") or {}).get("total_pages", page)
            if page % 10 == 0 or page >= total_pages:
                print(f"      Page {page}/{total_pages} | Matched SKUs: {len(live_prices):,}/{len(target_skus):,}")
            if page >= total_pages or not items:
                break
            page += 1
            time.sleep(cfg.bucket_sleep_sec)

    return live_prices


# ==============================================================================
# 4. MASTER LOADING & HISTORY SYNC
# ==============================================================================
def load_master_sheets(cfg: UpdaterConfig) -> tuple[dict[str, pd.DataFrame], pd.DataFrame, list[str]]:
    """
    Loads all sheets from mgp_master_database.xlsx (preserving control sheets untouched)
    and extracts the authoritative unique SKU -> (Standard Part Name, MRP) table.
    """
    p = Path(cfg.master_file)
    if not p.exists():
        raise FileNotFoundError(f"Master file '{cfg.master_file}' not found.")

    xls = pd.ExcelFile(p)
    sheets: dict[str, pd.DataFrame] = {}
    data_frames: list[pd.DataFrame] = []
    data_sheets: list[str] = []

    for name in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=name)
        df.columns = [re.sub(r"\s+", " ", str(c).replace("\ufeff", "")).strip() for c in df.columns]
        sheets[name] = df

        if name in cfg.ignore_sheets:
            continue
        if "Part Number" not in df.columns or "MRP (₹)" not in df.columns:
            continue

        data_sheets.append(name)
        sub = pd.DataFrame({
            "Part Number": df["Part Number"].map(_clean_str),
            "Standard Part Name": df["Standard Part Name"].map(_clean_str) if "Standard Part Name" in df.columns else "",
            "MRP (₹)": _parse_mrp_series(df["MRP (₹)"]),
        })
        sub = sub[sub["Part Number"] != ""]
        valid = sub[sub["MRP (₹)"].notna() & (sub["MRP (₹)"] > 0)]
        if not valid.empty:
            data_frames.append(valid)

    if not data_frames:
        raise ValueError("No valid data sheets with Part Number and MRP (₹) found in the master file.")

    combined = pd.concat(data_frames, ignore_index=True)
    master_skus = (
        combined.groupby("Part Number", as_index=False)
        .agg({"Standard Part Name": _first_non_empty, "MRP (₹)": "max"})
        .sort_values("Part Number")
        .reset_index(drop=True)
    )
    master_skus["MRP (₹)"] = master_skus["MRP (₹)"].round(2)
    return sheets, master_skus, data_sheets


def update_price_history_tables(
    master_skus: pd.DataFrame,
    live_prices: dict[str, float],
    target_month: str,
    cfg: UpdaterConfig,
    data_sheets: list[str],
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, dict]:
    hist_path = Path(cfg.history_file)
    if not hist_path.exists():
        raise FileNotFoundError(f"'{cfg.history_file}' not found. Run price_history.py first.")

    xls = pd.ExcelFile(hist_path)
    hist_raw = pd.read_excel(xls, sheet_name="Price_History")
    hist_raw.columns = [re.sub(r"\s+", " ", str(c).replace("\ufeff", "")).strip() for c in hist_raw.columns]
    hist_raw["Part Number"] = hist_raw["Part Number"].map(_clean_str)
    hist_raw = hist_raw[hist_raw["Part Number"] != ""].drop_duplicates(subset=["Part Number"], keep="last")

    source_map: dict[str, str] = {}
    if "Trend_Summary" in xls.sheet_names:
        old_summary = pd.read_excel(xls, sheet_name="Trend_Summary")
        if {"Month", "Data_Source"}.issubset(old_summary.columns):
            for m, src in zip(old_summary["Month"], old_summary["Data_Source"]):
                ms, ss = _clean_str(m), _clean_str(src)
                if ms and ss:
                    source_map[ms] = ss

    existing_months = _extract_month_cols(hist_raw.columns.tolist())
    if not existing_months:
        raise ValueError("No valid month columns found in the Price_History sheet.")

    is_refresh = target_month in existing_months
    month_cols = _sort_month_cols(existing_months + [target_month])
    target_idx = month_cols.index(target_month)
    prev_month = month_cols[target_idx - 1] if target_idx > 0 else target_month

    master_set = set(master_skus["Part Number"])
    existing_set = set(hist_raw["Part Number"])
    new_skus_cnt = len(master_set - existing_set)
    retired_skus_cnt = len(existing_set - master_set)

    # Sync 1:1 with Master SKUs and pull fresh Standard Part Name from Master
    merged = master_skus[["Part Number", "Standard Part Name", "MRP (₹)"]].merge(
        hist_raw[["Part Number"] + existing_months],
        on="Part Number",
        how="left",
    )

    for m in existing_months:
        merged[m] = pd.to_numeric(merged[m], errors="coerce").round(2)

    # Build target_month values: live API price -> prior month carry-forward -> Master MRP
    target_vals = []
    changes_rows = []
    carried_forward_cnt = 0

    for sku, std_name, master_mrp, prev_val in zip(
        merged["Part Number"],
        merged["Standard Part Name"],
        merged["MRP (₹)"],
        merged[prev_month] if prev_month in merged.columns else pd.Series([pd.NA] * len(merged)),
    ):
        prev_num = float(prev_val) if pd.notna(prev_val) else None
        if sku in live_prices:
            curr_val = round(float(live_prices[sku]), 2)
        elif prev_num is not None:
            curr_val = round(prev_num, 2)
            carried_forward_cnt += 1
        else:
            curr_val = round(float(master_mrp), 2)
            carried_forward_cnt += 1

        target_vals.append(curr_val)

        if prev_num is not None and curr_val != prev_num:
            diff = round(curr_val - prev_num, 2)
            pct = round((diff / prev_num) * 100.0, 2) if prev_num else 0.0
            changes_rows.append({
                "Part Number": sku,
                "Standard Part Name": std_name,
                "Old_MRP (₹)": prev_num,
                "New_MRP (₹)": curr_val,
                "Price_Diff (₹)": diff,
                "Change_%": pct,
                "Updated_Month": target_month,
                "Anomaly_Flag": "Lower_MRP_Check" if diff < 0 else "OK",
            })

    merged[target_month] = target_vals
    source_map[target_month] = "Live_Scraped"

    # Backfill any newly added Master SKUs cleanly across prior months
    month_matrix = merged[month_cols].bfill(axis=1).ffill(axis=1)
    for m in month_cols:
        merged[m] = month_matrix[m].round(2)

    # Compute KPIs under OEM non-decreasing Price_Trend rule ('Increased' / 'Stable' only)
    latest_col = month_cols[-1]
    prev_col = month_cols[-2] if len(month_cols) >= 2 else latest_col
    base_3m_col = month_cols[-4] if len(month_cols) >= 4 else month_cols[0]

    latest_s = merged[latest_col]
    prev_s = merged[prev_col]
    base_s = merged[base_3m_col]

    lower_mrp_skus = merged.loc[latest_s < prev_s, "Part Number"].tolist()

    merged["Latest_Diff (₹)"] = (latest_s - prev_s).round(2)
    merged["Latest_MoM_%"] = ((merged["Latest_Diff (₹)"] / prev_s.replace(0, pd.NA)) * 100.0).fillna(0.0).round(2)
    merged["3M_Change_%"] = (((latest_s - base_s) / base_s.replace(0, pd.NA)) * 100.0).fillna(0.0).round(2)
    merged["Price_Trend"] = merged["3M_Change_%"].map(lambda x: "Increased" if x > 0 else "Stable")

    ordered_cols = (
        ["Part Number", "Standard Part Name"]
        + month_cols
        + ["Latest_Diff (₹)", "Latest_MoM_%", "3M_Change_%", "Price_Trend"]
    )
    hist_df = merged[ordered_cols].sort_values("Part Number").reset_index(drop=True)

    # Rebuild Trend_Summary (strictly SKUs_Increased & SKUs_Unchanged)
    summary_rows = []
    for i, col in enumerate(month_cols):
        curr_m = hist_df[col]
        if i == 0:
            inc = 0
            unch = int(curr_m.notna().sum())
            avg_mom = 0.0
        else:
            prev_m = hist_df[month_cols[i - 1]]
            diff = curr_m - prev_m
            inc = int((diff > 0).sum())
            unch = int((diff <= 0).sum())
            mom = (diff / prev_m.replace(0, pd.NA)) * 100.0
            avg_mom = round(float(mom.dropna().mean()), 3) if mom.notna().any() else 0.0

        summary_rows.append({
            "Month": col,
            "Data_Source": source_map.get(col, "Live_Scraped"),
            "Total_SKUs": int(curr_m.notna().sum()),
            "Avg_MRP (₹)": round(float(curr_m.mean()), 2) if curr_m.notna().any() else 0.0,
            "SKUs_Increased": inc,
            "SKUs_Unchanged": unch,
            "Avg_MoM_Change_%": avg_mom,
        })
    summary_df = pd.DataFrame(summary_rows)

    changes_df = pd.DataFrame(
        changes_rows,
        columns=[
            "Part Number", "Standard Part Name", "Old_MRP (₹)", "New_MRP (₹)",
            "Price_Diff (₹)", "Change_%", "Updated_Month", "Anomaly_Flag",
        ],
    )

    fetch_pct = round((len(live_prices) / len(master_skus)) * 100.0, 1) if len(master_skus) else 0.0
    blank_std = int((hist_df["Standard Part Name"].astype(str).str.strip() == "").sum())
    null_prices = int(hist_df[month_cols].isna().sum().sum())
    sample_lower = ", ".join(lower_mrp_skus[:5]) if lower_mrp_skus else "None"

    run_mode = f"Live Refresh ({target_month})" if is_refresh else f"Live Month Appended ({target_month})"
    audit_df = pd.DataFrame([
        {"Check": "Run Mode", "Value": run_mode, "Status": "INFO", "Note": f"Target month: {target_month}"},
        {"Check": "Master Sheets Read", "Value": len(data_sheets), "Status": "INFO", "Note": ", ".join(data_sheets)},
        {"Check": "Unique SKUs in Master", "Value": len(master_skus), "Status": "PASS", "Note": cfg.master_file},
        {"Check": "Unique SKUs in Price_History", "Value": len(hist_df), "Status": "PASS" if len(hist_df) == len(master_skus) else "FAIL", "Note": "Synced 1:1 with Master"},
        {"Check": "Live API SKUs Fetched", "Value": f"{len(live_prices):,} ({fetch_pct}%)", "Status": "PASS" if fetch_pct >= cfg.min_fetch_coverage_pct else "FLAG", "Note": f"Carry-forward SKUs: {carried_forward_cnt:,}"},
        {"Check": "Duplicate Month Headers", "Value": len(month_cols) - len(set(month_cols)), "Status": "PASS", "Note": ", ".join(month_cols)},
        {"Check": "Blank Standard Part Names", "Value": blank_std, "Status": "PASS" if blank_std == 0 else "FLAG", "Note": "Synced from Master"},
        {"Check": "Null / Blank Month Prices", "Value": null_prices, "Status": "PASS" if null_prices == 0 else "FAIL", "Note": "Must be 0"},
        {"Check": "New SKUs Added This Run", "Value": new_skus_cnt, "Status": "INFO", "Note": "Backfilled across prior months"},
        {"Check": "Retired SKUs Removed (not in Master)", "Value": retired_skus_cnt, "Status": "INFO", "Note": "No orphan SKUs left"},
        {"Check": "Price Changes Recorded", "Value": len(changes_df), "Status": "INFO", "Note": "See Latest_Price_Changes sheet"},
        {"Check": "Unexpected Lower-MRP Anomalies (curr < prev)", "Value": len(lower_mrp_skus), "Status": "PASS" if len(lower_mrp_skus) == 0 else "FLAG", "Note": f"Verify scraper/pack-size; sample: {sample_lower}"},
    ])

    stats = {
        "run_mode": run_mode,
        "fetch_pct": fetch_pct,
        "carried_forward": carried_forward_cnt,
        "lower_mrp_count": len(lower_mrp_skus),
        "month_cols": month_cols,
    }
    return hist_df, summary_df, changes_df, audit_df, stats


# ==============================================================================
# 5. ATOMIC EXCEL WRITER (HYPERLINK-SAFE)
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
                df_sheet.to_excel(writer, sheet_name=str(sname)[:31], index=False)

            if engine == "xlsxwriter":
                wb = writer.book
                hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "border": 1})
                for sname, df_sheet in sheet_map.items():
                    ws = writer.sheets[str(sname)[:31]]
                    for ci, col_name in enumerate(df_sheet.columns):
                        ws.write(0, ci, col_name, hdr_fmt)
                    ws.freeze_panes(1, 0)
                    if len(df_sheet) > 0:
                        ws.autofilter(0, 0, len(df_sheet), len(df_sheet.columns) - 1)
                    if sname in (
                        "Price_History", "Trend_Summary", "Latest_Price_Changes", "Sync_Audit",
                        "Vehicle_Keys", "Variant_Coverage", "DQ_Audit", "Model_id",
                    ):
                        for ci, col_name in enumerate(df_sheet.columns):
                            col_max = int(df_sheet[col_name].astype(str).str.len().max()) if len(df_sheet) > 0 else 10
                            ws.set_column(ci, ci, min(max(len(str(col_name)), col_max) + 2, 46))

        if create_backup and target.exists():
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = target.with_name(f"{target.stem}_backup_{ts}{target.suffix}")
            shutil.copy2(target, backup_path)
            print(f"  [Backup] Saved previous copy to '{backup_path.name}'")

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
# 6. MAIN PIPELINE
# ==============================================================================
def run_update(
    target_month: str,
    cfg: UpdaterConfig = UpdaterConfig(),
    force: bool = False,
    price_fetcher=None,
) -> dict:
    if not MONTH_COL_RE.match(target_month):
        raise ValueError(f"Invalid month format '{target_month}'. Use format like 'Jan 2027'.")

    print(f"Step 1/4: Reading master database '{cfg.master_file}'...")
    master_sheets, master_skus, data_sheets = load_master_sheets(cfg)
    target_skus = set(master_skus["Part Number"])
    print(f"  -> Active unique SKUs in master: {len(target_skus):,} across {len(data_sheets)} sheet(s).")

    print(f"Step 2/4: Fetching live MRP for '{target_month}' from MGP API...")
    fetcher = price_fetcher or (lambda skus: fetch_live_prices(skus, cfg))
    live_prices = fetcher(target_skus)
    fetch_pct = round((len(live_prices) / len(target_skus)) * 100.0, 1) if target_skus else 0.0
    print(f"  -> Live MRP fetched: {len(live_prices):,} / {len(target_skus):,} ({fetch_pct}%)")

    # Partial-scrape safety gate: protect existing workbooks from incomplete API runs
    if fetch_pct < cfg.min_fetch_coverage_pct and not force:
        raise RuntimeError(
            f"Safety gate triggered: only {fetch_pct}% of SKUs fetched (< {cfg.min_fetch_coverage_pct}%). "
            f"Aborting overwrite to protect '{cfg.master_file}' and '{cfg.history_file}'. "
            "Pass --force if you intentionally want to apply a partial update."
        )

    print(f"Step 3/4: Syncing '{cfg.history_file}'...")
    hist_df, summary_df, changes_df, audit_df, stats = update_price_history_tables(
        master_skus=master_skus,
        live_prices=live_prices,
        target_month=target_month,
        cfg=cfg,
        data_sheets=data_sheets,
    )
    saved_hist = write_workbook_atomically(
        cfg.history_file,
        {
            "Price_History": hist_df,
            "Trend_Summary": summary_df,
            "Latest_Price_Changes": changes_df,
            "Sync_Audit": audit_df,
        },
        cfg.create_backup,
    )

    print(f"Step 4/4: Updating live MRP (₹) inside '{cfg.master_file}'...")
    master_rows_updated = 0
    for s_name, df in master_sheets.items():
        if s_name in cfg.ignore_sheets or "Part Number" not in df.columns or "MRP (₹)" not in df.columns:
            continue
        skus_clean = df["Part Number"].map(_clean_str)
        mapped = skus_clean.map(live_prices)
        current_mrp = _parse_mrp_series(df["MRP (₹)"])
        changed_mask = mapped.notna() & (current_mrp != mapped)
        master_rows_updated += int(changed_mask.sum())
        df.loc[mapped.notna(), "MRP (₹)"] = mapped[mapped.notna()]

    saved_master = write_workbook_atomically(cfg.master_file, master_sheets, cfg.create_backup)

    print("\n" + "=" * 62)
    print(f"LIVE UPDATE COMPLETE ({target_month})")
    print("=" * 62)
    print(f"Run Mode              : {stats['run_mode']}")
    print(f"Live SKUs Fetched     : {len(live_prices):,} / {len(target_skus):,} ({fetch_pct}%)")
    print(f"Price Changes Found   : {len(changes_df):,}")
    print(f"Lower-MRP Anomalies   : {stats['lower_mrp_count']}")
    print(f"Master Rows Updated   : {master_rows_updated:,}")
    print(f"Saved History File    : {saved_hist}")
    print(f"Saved Master File     : {saved_master}")
    print("=" * 62)

    return {
        "saved_hist": saved_hist,
        "saved_master": saved_master,
        "hist_df": hist_df,
        "summary_df": summary_df,
        "changes_df": changes_df,
        "audit_df": audit_df,
    }


def main() -> None:
    args = [a for a in sys.argv[1:] if a != "--force"]
    force = "--force" in sys.argv[1:]
    target_month = args[0].strip() if args else datetime.now().strftime("%b %Y")
    run_update(target_month=target_month, force=force)


if __name__ == "__main__":
    main()