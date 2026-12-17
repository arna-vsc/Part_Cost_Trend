# MGP Part Cost Trend Analysis

> An end-to-end automotive parts data pipeline and interactive analytics dashboard for tracking **Maruti Genuine Parts (MGP)** pricing, master catalog completeness, and historical price movements.

---

## Overview

Automotive aftermarket and OEM estimation workflows often suffer from inconsistent part naming, missing variant coverage, and unlogged price revisions. This project automates the full lifecycle of MGP parts data—from raw collection and standardization to master database updates, historical cost tracking, and visual exploration.

### Key Capabilities
- **Automated Data Collection:** Pulls raw part records and pricing snapshots into a structured staging workbook.
- **Rule-Based Standardization:** Cleans noisy part descriptions, normalizes head nouns, and resolves label anomalies (such as misclassified components or zero/missing entries).
- **Master Catalog & Coverage Tracking:** Maintains a central master database while tracking model- and variant-level parts coverage.
- **Historical Price Ledger:** Records price changes over time so cost trends and inflation/revisions can be audited cleanly.
- **Interactive Analytics Dashboard:** Lets users filter models/variants, inspect price trends, and monitor parts coverage visually.

---

## Pipeline Architecture

scraper.py --> all_parts_raw.xlsx --> cleaner.py --> updater.py --> mgp_master_database.xlsx (Model & Variant Coverage)
                                                  --> price_history.py --> mgp_price_history.xlsx (Historical Price Log)
                                                  --> dashboard.py (Interactive Visuals & Filters)

---

## Project Structure

| File | Role | Description |
| :--- | :--- | :--- |
| `scraper.py` | Ingestion | Collects raw parts pricing data and exports `all_parts_raw.xlsx` |
| `cleaner.py` | Transformation | Normalizes part names, head nouns, and fixes data anomalies |
| `updater.py` | Master Sync | Updates `mgp_master_database.xlsx` and tracks model/variant coverage |
| `price_history.py` | Time Series | Appends and tracks price changes in `mgp_price_history.xlsx` |
| `dashboard.py` | Visualization | Interactive dashboard for cost trends, filters, and coverage charts |
| `requirements.txt` | Dependencies | Required Python packages for running the pipeline and dashboard |

---

## Setup & Execution

pip install -r requirements.txt
python scraper.py
python cleaner.py
python updater.py
python price_history.py
streamlit run dashboard.py

---

## Key Analytical & Engineering Highlights
- **Maintainable Normalization:** Focuses on clean rule-based part name and head-noun standardization rather than one-off hardcoded patches.
- **Variant-Aware Coverage:** Accounts for differences across car models and variants so coverage metrics reflect actual part availability.
- **Auditability:** Separates raw data (`all_parts_raw.xlsx`), master state (`mgp_master_database.xlsx`), and historical price movements (`mgp_price_history.xlsx`).

