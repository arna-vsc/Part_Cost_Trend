from collections import Counter, defaultdict
from datetime import datetime
import json
import re
import time
import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://www.marutisuzuki.com/genuine-parts/api/graphql"
OUTPUT_FILE = "all_parts_raw.xlsx"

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

FACET_QUERY = """
query productSearch($phrase: String!, $filter: [SearchClauseInput!]) {
  productSearch(phrase: $phrase, page_size: 1, current_page: 1, filter: $filter) {
    facets {
      attribute
      buckets {
        title
        __typename
        ... on CategoryView { name path }
        ... on ScalarBucket { count }
      }
    }
  }
}
"""

SEARCH_QUERY = """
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
    total_count
    items {
      productView {
        sku
        name
        url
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

# Official Model -> 2-letter Model_id
MODEL_ID_TABLE = {
    "BREZZA": "BZ",
    "DZIRE": "DZ",
    "SWIFT": "SF",
    "SX4": "SX",
    "S-CROSS": "SS",
    "BALENO": "BL",
    "ERTIGA": "ER",
    "XL6": "XL",
    "CIAZ": "CI",
    "INVICTO": "IN",
    "VICTORIS": "VC",
    "WagonR": "WR",
    "GRAND VITARA": "GV",
    "CELERIO": "CL",
    "FRONX": "FR",
    "ALTO 800": "AL",
    "ALTO K10": "AK",
    "S-PRESSO": "SP",
    "RITZ": "RT",
    "EECO": "EC",
    "JIMNY": "JM",
    "IGNIS": "IG",
    "ZEN ESTILO": "ZE",
    "SUPER CARRY": "SC",
    "A-STAR": "AS",
    "e VITARA": "EV",
    "ALL MARUTI MODELS": "ALL",
}

# Verified Fallback Mapping (Cross-checked against Maruti Genuine Parts catalog)
FALLBACK_CODE_TO_MODEL = {
    "AA": "ALTO 800",
    "ALTO": "ALTO 800",
    "Y0M": "ALTO K10",
    "YOM": "ALTO K10",
    "T": "ALTO K10",
    "TT": "ALTO K10",
    "YRA": "BALENO",
    "YTA": "BALENO",
    "YBA": "BREZZA",
    "YXA": "BREZZA",
    "CL": "CELERIO",
    "YNC": "CELERIO",
    "CZ": "CIAZ",
    "YSD": "DZIRE",
    "YDA": "DZIRE",
    "J": "DZIRE",
    "S": "DZIRE",
    "R1": "EECO",
    "WR": "EECO",
    "EECO": "EECO",
    "Q": "ERTIGA",
    "YHB": "ERTIGA",
    "YTB": "FRONX",
    "YFG": "GRAND VITARA",
    "YJC": "IGNIS",
    "Y8B": "INVICTO",
    "Y2K": "INVICTO",
    "YWD": "JIMNY",
    "Y5M": "JIMNY",
    "D": "RITZ",
    "YAD": "S-CROSS",
    "YMA": "S-CROSS",
    "Y1K": "S-PRESSO",
    "Y9T": "SUPER CARRY",
    "H": "SWIFT",
    "YED": "SWIFT",
    "YED11": "SWIFT",
    "YEDNB": "SWIFT",
    "YSD11": "SWIFT",
    "F": "SX4",
    "Y17": "VICTORIS",
    "W": "WagonR",
    "YCA": "WagonR",
    "WAGON R": "WagonR",
    "YHC": "XL6",
    "YHA": "XL6",
    "M": "ZEN ESTILO",
    "P": "A-STAR",
    "YY8": "e VITARA",
}

CANONICAL_MODEL_NAMES = {k.upper(): k for k in MODEL_ID_TABLE}
CANONICAL_MODEL_NAMES.update({
    "WAGON R": "WagonR",
    "WAGONR": "WagonR",
    "WAGON-R": "WagonR",
    "E VITARA": "e VITARA",
    "EVITARA": "e VITARA",
    "SCROSS": "S-CROSS",
    "S CROSS": "S-CROSS",
    "SPRESSO": "S-PRESSO",
    "S PRESSO": "S-PRESSO",
    "ASTAR": "A-STAR",
    "A STAR": "A-STAR",
    "VITARA BREZZA": "BREZZA",
    "SWIFT DZIRE": "DZIRE",
    "ALTO K 10": "ALTO K10",
})


def clean_official_model_name(name: str) -> str:
  raw = re.sub(r"\s+", " ", str(name or "")).strip()
  return CANONICAL_MODEL_NAMES.get(raw.upper(), raw.upper())


def create_session():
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


session = create_session()


def fetch_graphql(query, variables):
  global session
  params = {
      "query": query,
      "variables": json.dumps(variables, separators=(",", ":")),
  }
  for attempt in range(1, 6):
    try:
      resp = session.get(BASE_URL, params=params, timeout=45)
      resp.raise_for_status()
      return resp.json()
    except Exception as e:
      print(f"   [Retry {attempt}/5] Connection issue: {e}")
      time.sleep(3 * attempt)
      session = create_session()
  raise Exception("GraphQL request failed after 5 retries.")


def slug_to_title(slug):
  if not slug:
    return ""
  return str(slug).replace("-", " ").title()


def parse_myv_entry(entry):
  """Extracts (raw_code, start_year, explicit_end_year, variant) from MYV string."""
  raw = str(entry).strip()
  parts = raw.split("_", 2)
  if len(parts) == 3:
    m_code, yr_part, variant = parts
  elif len(parts) == 2:
    m_code, yr_part = parts
    variant = "ALL VARIANTS"
  else:
    m_code = raw.split("_")[0]
    yr_part = raw
    variant = "ALL VARIANTS"

  m_key = m_code.strip().upper()
  yrs_found = [
      int(y) for y in re.findall(r"\b(199\d|20[0-2]\d)\b", str(yr_part))
  ]
  if not yrs_found:
    yrs_found = [int(y) for y in re.findall(r"\b(199\d|20[0-2]\d)\b", raw)]

  start_yr = min(yrs_found) if yrs_found else None
  explicit_end_yr = (
      max(yrs_found)
      if len(yrs_found) >= 2 and max(yrs_found) > start_yr
      else None
  )
  variant_clean = re.sub(r"\s+", " ", str(variant or "ALL VARIANTS")).strip()
  return m_key, start_yr, explicit_end_yr, variant_clean or "ALL VARIANTS"


def build_auto_code_map(unique_products):
  """Auto-learns raw_code -> Car Model directly from MGP API attributes."""
  votes = defaultdict(Counter)
  model_attr_candidates = (
      "car_model",
      "model",
      "model_name",
      "vehicle_model",
      "models",
  )

  for pv in unique_products.values():
    raw_attrs = {a["name"]: a.get("value") for a in pv.get("attributes", [])}
    myv_list = raw_attrs.get("model_year_variant") or []
    if isinstance(myv_list, str):
      myv_list = [myv_list]

    raw_codes = {
        str(e).split("_", 1)[0].strip().upper()
        for e in myv_list
        if "_" in str(e)
    }
    if len(raw_codes) != 1:
      continue

    code = next(iter(raw_codes))
    for attr_key in model_attr_candidates:
      val = raw_attrs.get(attr_key)
      if not val:
        continue
      vals = [val] if isinstance(val, str) else list(val)
      clean_vals = [
          clean_official_model_name(v)
          for v in vals
          if str(v).strip() and str(v).strip().upper() != code
      ]
      if len(set(clean_vals)) == 1:
        votes[code][clean_vals[0]] += 1
        break

  resolved = dict(FALLBACK_CODE_TO_MODEL)
  learned_count = 0
  for code, counter in votes.items():
    best_model, count = counter.most_common(1)[0]
    if count >= 3 and best_model in MODEL_ID_TABLE:
      resolved[code] = best_model
      learned_count += 1

  print(f"  Auto-verified {learned_count} model codes directly from MGP API.")
  return resolved


def main():
  print("Step 1/4: Fetching category labels...")
  facet_vars = {
      "phrase": "",
      "filter": [
          {"attribute": "visibility", "in": ["Catalog", "Catalog, Search"]}
      ],
  }
  facet_res = fetch_graphql(FACET_QUERY, facet_vars)
  facets = facet_res.get("data", {}).get("productSearch", {}).get("facets", [])

  cat_label_map = {}
  for f in facets:
    if f.get("attribute") == "categories":
      for b in f.get("buckets", []):
        p = b.get("path", "")
        n = b.get("name", "")
        if p and n:
          cat_label_map[p.split("/")[-1]] = n

  PRICE_BUCKETS = [
      {"from": 0, "to": 100},
      {"from": 100.01, "to": 300},
      {"from": 300.01, "to": 800},
      {"from": 800.01, "to": 2500},
      {"from": 2500.01, "to": 10000},
      {"from": 10000.01, "to": 1000000},
  ]

  unique_products = {}
  errors_log = []

  print("\nStep 2/4: Fetching all parts from MGP GraphQL API...")
  for bucket in PRICE_BUCKETS:
    print(f"  Price bucket ₹{bucket['from']} - ₹{bucket['to']}...")
    page = 1
    while True:
      variables = {
          "phrase": "",
          "filter": [
              {"attribute": "visibility", "in": ["Catalog", "Catalog, Search"]},
              {
                  "attribute": "price",
                  "range": {"from": bucket["from"], "to": bucket["to"]},
              },
          ],
          "sort": [{"attribute": "position", "direction": "DESC"}],
          "currentPage": page,
          "pageSize": 50,
      }
      try:
        res = fetch_graphql(SEARCH_QUERY, variables)
      except Exception as e:
        errors_log.append({
            "Part Page": f"Bucket {bucket['from']}-{bucket['to']} Page {page}",
            "Category": "API Fetch",
            "Error": str(e),
            "Time": datetime.now().isoformat(timespec="seconds"),
        })
        break

      s_data = (res.get("data") or {}).get("productSearch")
      if not s_data:
        break

      items = s_data.get("items", [])
      for item in items:
        pv = item.get("productView", {})
        sku = pv.get("sku")
        if sku and sku not in unique_products:
          unique_products[sku] = pv

      total_pages = s_data["page_info"]["total_pages"]
      print(
          f"    Page {page}/{total_pages} | Unique SKUs fetched:"
          f" {len(unique_products):,}"
      )
      if page >= total_pages or not items:
        break
      page += 1
      time.sleep(0.4)

  print(
      f"\nStep 3/4: Resolving Car Models & building accurate Model Years"
      f" ({len(unique_products):,} SKUs)..."
  )
  code_to_model = build_auto_code_map(unique_products)

  model_years_map = defaultdict(set)
  parsed_items = []
  unmapped_codes = set()

  for sku, pv in unique_products.items():
    raw_attrs = {a["name"]: a.get("value") for a in pv.get("attributes", [])}
    raw_part_name = str(pv.get("name") or "").strip()

    cat_l1_slug = str(raw_attrs.get("category_l1") or "").lower().strip()
    cat_l2_slug = str(raw_attrs.get("category_l2") or "").strip()
    cat_l3_slug = str(raw_attrs.get("category_l3") or "").strip()

    if not cat_l1_slug or cat_l1_slug == "uncategorized":
      cat_l1_slug = "body"
      cat_l2_slug = cat_l2_slug or "body-exteriors"
      cat_l3_slug = cat_l3_slug or "body-components"

    parent_label = cat_label_map.get(cat_l1_slug, slug_to_title(cat_l1_slug))
    child_label = cat_label_map.get(cat_l2_slug, slug_to_title(cat_l2_slug))
    sub_label = cat_label_map.get(cat_l3_slug, slug_to_title(cat_l3_slug))
    category_str = " > ".join(
        [p for p in [parent_label, child_label, sub_label] if p]
    )

    price_val = raw_attrs.get("unit_price")
    if not price_val:
      if pv.get("price"):
        price_val = pv["price"]["final"]["amount"]["value"]
      elif pv.get("priceRange"):
        price_val = pv["priceRange"]["minimum"]["final"]["amount"]["value"]
    try:
      mrp_int = int(round(float(price_val)))
    except Exception:
      mrp_int = 0

    req_url = str(raw_attrs.get("request_url") or "").strip()
    if req_url:
      part_url = f"https://www.marutisuzuki.com/genuine-parts/{req_url.lstrip('/')}"
    else:
      part_url = str(pv.get("url") or "").replace(
          "http://mcprod.marutisuzuki.com/parts/",
          "https://www.marutisuzuki.com/genuine-parts/",
      )

    if not part_url.lower().endswith(f"/{sku.lower()}"):
      errors_log.append({
          "Part Page": part_url,
          "Category": category_str,
          "Error": f"URL does not match SKU {sku}",
          "Time": datetime.now().isoformat(timespec="seconds"),
      })

    myv_list = raw_attrs.get("model_year_variant") or []
    if isinstance(myv_list, str):
      myv_list = [myv_list]

    parsed_entries = []
    for entry in myv_list:
      m_key, sy, explicit_ey, variant = parse_myv_entry(entry)
      car_model = code_to_model.get(m_key)
      if not car_model:
        car_model = m_key
        unmapped_codes.add(m_key)

      parsed_entries.append((car_model, sy, explicit_ey, variant))
      if sy is not None:
        model_years_map[car_model].add(sy)
      if explicit_ey is not None:
        model_years_map[car_model].add(explicit_ey)

    parsed_items.append(
        (sku, raw_part_name, mrp_int, category_str, part_url, parsed_entries)
    )

  # Build model-level next-year lookup (e.g. BREZZA: 2016->2018, 2018->2020, 2026->Present)
  next_year_lookup = {}
  for car_model, yr_set in model_years_map.items():
    sorted_yrs = sorted(yr_set)
    for idx, yr in enumerate(sorted_yrs):
      next_year_lookup[(car_model, yr)] = (
          str(sorted_yrs[idx + 1]) if idx + 1 < len(sorted_yrs) else "Present"
      )

  rows = []
  for (
      sku,
      raw_part_name,
      mrp_int,
      category_str,
      part_url,
      parsed_entries,
  ) in parsed_items:
    if parsed_entries:
      for car_model, sy, explicit_ey, variant in parsed_entries:
        model_id = MODEL_ID_TABLE.get(car_model, car_model[:2].upper())
        if sy is not None:
          ey = (
              str(explicit_ey)
              if explicit_ey is not None
              else next_year_lookup.get((car_model, sy), "Present")
          )
          model_years_str = f"{sy} - {ey}"
        else:
          model_years_str = "2000 - Present"

        rows.append({
            "Part Number": sku,
            "Part Name": raw_part_name,
            "MRP (₹)": mrp_int,
            "Car Model": car_model,
            "Model_id": model_id,
            "Model Years": model_years_str,
            "Applicable Variant": variant,
            "Category": category_str,
            "Part Page": part_url,
        })
    else:
      rows.append({
          "Part Number": sku,
          "Part Name": raw_part_name,
          "MRP (₹)": mrp_int,
          "Car Model": "ALL MARUTI MODELS",
          "Model_id": "ALL",
          "Model Years": "2000 - Present",
          "Applicable Variant": "ALL VARIANTS",
          "Category": category_str,
          "Part Page": part_url,
      })

  RAW_COLUMNS = [
      "Part Number",
      "Part Name",
      "MRP (₹)",
      "Car Model",
      "Model_id",
      "Model Years",
      "Applicable Variant",
      "Category",
      "Part Page",
  ]

  df_raw = pd.DataFrame(rows, columns=RAW_COLUMNS).drop_duplicates()
  model_ref_df = pd.DataFrame(
      [{"Car Model": k, "Model_id": v} for k, v in MODEL_ID_TABLE.items()]
  )
  errors_df = pd.DataFrame(
      errors_log, columns=["Part Page", "Category", "Error", "Time"]
  )

  print(f"\nStep 4/4: Saving '{OUTPUT_FILE}'...")
  saved_path = OUTPUT_FILE
  try:
    with pd.ExcelWriter(saved_path, engine="openpyxl") as writer:
      df_raw.to_excel(writer, sheet_name="All Parts", index=False)
      model_ref_df.to_excel(writer, sheet_name="Model_id", index=False)
      errors_df.to_excel(writer, sheet_name="Errors", index=False)
  except PermissionError:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    saved_path = f"all_parts_raw_backup_{ts}.xlsx"
    print(f"  [!] '{OUTPUT_FILE}' is currently open in Excel. Saving backup to: {saved_path}")
    with pd.ExcelWriter(saved_path, engine="openpyxl") as writer:
      df_raw.to_excel(writer, sheet_name="All Parts", index=False)
      model_ref_df.to_excel(writer, sheet_name="Model_id", index=False)
      errors_df.to_excel(writer, sheet_name="Errors", index=False)

  # Auto-Verification Report
  print("\n" + "=" * 60)
  print("PHASE 1 COMPLETE: ALL PARTS RAW FILE READY")
  print("=" * 60)
  print(f"Unique SKUs Fetched : {len(unique_products):,}")
  print(f"Total Raw Rows      : {len(df_raw):,}")
  print(f"Unique Car Models   : {df_raw['Car Model'].nunique()}")
  print(f"Unmapped Raw Codes  : {sorted(unmapped_codes) if unmapped_codes else 'None (0)'}")
  print(f"Errors Logged       : {len(errors_df)}")
  print(f"Saved File          : {saved_path}")

  # Quick spot-checks
  chk1 = df_raw[df_raw["Part Number"] == "39510M82P00-B9Z"]
  if not chk1.empty:
    print(f"\n[Check 1] 39510M82P00-B9Z Model Years -> {chk1['Model Years'].unique().tolist()}")
  chk2 = df_raw[df_raw["Part Number"] == "33690M77M10"]
  if not chk2.empty:
    has_ignis = "IGNIS" in chk2["Car Model"].values
    print(f"[Check 2] 33690M77M10 has IGNIS -> {has_ignis} | Total Models: {chk2['Car Model'].nunique()}")
  print("=" * 60)


if __name__ == "__main__":
  main()