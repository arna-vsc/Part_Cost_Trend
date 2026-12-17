\# MGP Part Cost Trend Analysis



End-to-end automotive parts pricing, master catalog management, and price trend analytics pipeline for Maruti Genuine Parts (MGP).



\## Project Structure



\- `scraper.py` — Collects raw automotive parts pricing data (`all\_parts\_raw.xlsx`)

\- `cleaner.py` — Cleans and normalizes part names, head nouns, and data anomalies

\- `updater.py` — Updates the master parts database (`mgp\_master\_database.xlsx`) and tracks model/variant coverage

\- `price\_history.py` — Logs and tracks historical price changes (`mgp\_price\_history.xlsx`)

\- `dashboard.py` — Interactive dashboard for exploring part cost trends and coverage

\- `requirements.txt` — Python dependencies



\## Setup \& Usage



pip install -r requirements.txt



Run the pipeline scripts in order as needed:



python scraper.py

python cleaner.py

python updater.py

python price\_history.py

streamlit run dashboard.py

