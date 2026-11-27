"""One-time copy of the local data folder into the Google Sheet.

Run on your PC after adding GOOGLE_SHEET_ID and [gcp_service_account] to
.streamlit/secrets.toml:

    python migrate_to_sheet.py
"""

import json
import os
import sys
from pathlib import Path

os.chdir(Path(__file__).resolve().parent)

import storage  # noqa: E402

local = storage.LocalStore()
sheet = storage.get_store()
if sheet.kind != "sheet":
    sys.exit("Google Sheet is not configured in .streamlit/secrets.toml.")

daily = local.load_daily()
sheet.save_daily(daily)
print(f"Daily bounce rates: {len(daily)} days")

settings = {k: v for k, v in local.load_settings().items() if k != "api_key"}
if settings:
    sheet.save_settings(settings)
print(f"Settings: {sorted(settings) or 'defaults'}")

runs = sorted(local.list_runs(), key=lambda run: run["completed_at"])
if runs:
    sheet.save_report_rows(runs[-1]["rows"])
    print(f"Report rows: {len(runs[-1]['rows'])} (from run {runs[-1]['run_id']})")
for run in runs:
    sheet.save_run({k: v for k, v in run.items() if k != "rows"})
print(f"Runs: {len(runs)}")
print(f"Done. Open https://docs.google.com/spreadsheets/d/{sheet.sheet_id}")
