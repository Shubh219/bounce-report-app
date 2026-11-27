"""Where the app keeps its data: a Google Sheet when configured, else local files.

Streamlit Community Cloud and GitHub Actions both start from a clean disk, so
anything that must survive (recorded daily bounce rates, report rows used as
history, run summaries, settings) lives in the Google Sheet there.

Configuration (environment variables, or Streamlit secrets with the same names):
    GOOGLE_SHEET_ID               the spreadsheet ID from its URL
    GOOGLE_SERVICE_ACCOUNT_JSON   the service account key file's JSON text
or, in Streamlit secrets, a [gcp_service_account] table instead of the JSON text.
"""

import json
import os
import sys
import threading
import time
from datetime import date
from pathlib import Path

DATA_DIR = Path(__file__).resolve().parent / "data"
DATA_DIR.mkdir(exist_ok=True)

DAILY_COLUMNS = ["Date", "Bounce Rate", "Sent", "Bounced", "Source", "Recorded On", "Days Late"]
ROW_COLUMNS = ["Date", "Campaign", "Sequence", "Sent", "Bounced", "Replies",
               "Positive", "Negative", "Future", "OOO", "Campaign ID"]
ROW_KEYS = ["date", "campaign", "sequence", "sent", "bounced", "replies",
            "positive", "negative", "future", "ooo", "campaign_id"]
RUN_COLUMNS = ["Run ID", "Completed At", "Start Date", "End Date", "Duration (s)", "Sent",
               "Bounced", "Replies", "Positive", "Negative", "Future", "OOO",
               "Mismatched Campaigns", "Late Events", "Excluded Events", "Triggered By"]
TOTAL_KEYS = ["sent", "bounced", "replies", "positive", "negative", "future", "ooo"]


def _secret(name):
    value = os.environ.get(name)
    if value:
        return value
    try:
        import streamlit as st

        return st.secrets.get(name)
    except Exception:
        return None


def _service_account_info():
    raw = _secret("GOOGLE_SERVICE_ACCOUNT_JSON")
    if raw:
        return json.loads(raw) if isinstance(raw, str) else dict(raw)
    try:
        import streamlit as st

        if "gcp_service_account" in st.secrets:
            return dict(st.secrets["gcp_service_account"])
    except Exception:
        pass
    return None


def _int_or_none(value):
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return None


# ============================================================
# Local files (your PC)
# ============================================================

ON_STREAMLIT_CLOUD = Path("/mount/src").exists()


class LocalStore:
    kind = "local"
    label = (
        "the app server's disk (temporary: wiped when the app restarts)"
        if ON_STREAMLIT_CLOUD else "this computer (data folder)"
    )
    # On Streamlit Cloud any visitor could type a key on the Settings page, so
    # the key comes only from the app's secrets there.
    keeps_api_key = not ON_STREAMLIT_CLOUD

    daily_file = DATA_DIR / "daily_bounce_rates.json"
    settings_file = DATA_DIR / "settings.json"
    rows_file = DATA_DIR / "report_rows.json"
    runs_dir = DATA_DIR / "runs"

    def __init__(self):
        self.runs_dir.mkdir(parents=True, exist_ok=True)

    @staticmethod
    def _read(path, default):
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return default

    @staticmethod
    def _write(path, value):
        path.write_text(json.dumps(value, indent=2), encoding="utf-8")

    def load_daily(self):
        return self._read(self.daily_file, {})

    def save_daily(self, store):
        self._write(self.daily_file, dict(sorted(store.items())))

    def load_settings(self):
        return self._read(self.settings_file, {})

    def save_settings(self, settings):
        self._write(self.settings_file, settings)

    def load_report_rows(self):
        return self._read(self.rows_file, None)

    def save_report_rows(self, rows):
        self._write(self.rows_file, rows)

    def save_run(self, summary):
        self._write(self.runs_dir / f"run-{summary['run_id']}.json", summary)

    def list_runs(self):
        runs = [self._read(path, None) for path in sorted(self.runs_dir.glob("run-*.json"), reverse=True)]
        return [run for run in runs if run]


# ============================================================
# Google Sheet (cloud)
# ============================================================

class SheetStore:
    kind = "sheet"
    label = "Google Sheet"
    keeps_api_key = False  # never write the API key into a spreadsheet
    CACHE_SECONDS = 60

    def __init__(self, sheet_id, account_info):
        import gspread

        self.client = gspread.service_account_from_dict(account_info)
        self.book = self.client.open_by_key(sheet_id)
        self.sheet_id = sheet_id
        self.service_email = account_info.get("client_email", "")
        self._cache = {}
        self._lock = threading.Lock()

    # -- helpers -------------------------------------------------

    def _tab(self, title, columns):
        import gspread

        try:
            tab = self.book.worksheet(title)
        except gspread.WorksheetNotFound:
            tab = self.book.add_worksheet(title=title, rows=100, cols=len(columns))
            tab.update([columns], "A1")
            tab.freeze(rows=1)
            tab.format("1:1", {"textFormat": {"bold": True}})
        return tab

    def _records(self, title, columns):
        with self._lock:
            hit = self._cache.get(title)
            if hit and time.time() - hit[0] < self.CACHE_SECONDS:
                return hit[1]
        values = self._tab(title, columns).get_all_values()
        header = values[0] if values else columns
        records = [dict(zip(header, row)) for row in values[1:] if any(cell.strip() for cell in row)]
        with self._lock:
            self._cache[title] = (time.time(), records)
        return records

    def _replace(self, title, columns, rows):
        tab = self._tab(title, columns)
        tab.clear()
        tab.resize(rows=max(len(rows) + 1, 2), cols=len(columns))
        tab.update([columns] + rows, "A1", value_input_option="USER_ENTERED")
        with self._lock:
            self._cache.pop(title, None)
        return tab

    # -- daily bounce rates --------------------------------------

    def load_daily(self):
        store = {}
        for rec in self._records("Daily Bounce Rates", DAILY_COLUMNS):
            day = str(rec.get("Date", "")).strip()
            rate = str(rec.get("Bounce Rate", "")).strip().replace("%", "")
            if not day or not rate:
                continue
            try:
                value = float(rate)
            except ValueError:
                continue
            # The tab shows percentages; a cell holding "0.25" means 0.25%.
            store[day] = {
                "rate": value / 100,
                "sent": _int_or_none(rec.get("Sent")),
                "bounced": _int_or_none(rec.get("Bounced")),
                "source": rec.get("Source") or "report",
                "recorded_on": rec.get("Recorded On", ""),
                "days_late": _int_or_none(rec.get("Days Late")),
            }
        return store

    def save_daily(self, store):
        rows = [
            [day, round(value["rate"] * 100, 4), value.get("sent") or "", value.get("bounced") or "",
             value.get("source", ""), value.get("recorded_on", ""),
             "" if value.get("days_late") is None else value["days_late"]]
            for day, value in sorted(store.items())
        ]
        self._replace("Daily Bounce Rates", DAILY_COLUMNS, rows)

    # -- settings ------------------------------------------------

    def load_settings(self):
        settings = {}
        for rec in self._records("Settings", ["Key", "Value"]):
            try:
                settings[rec["Key"]] = json.loads(rec["Value"])
            except (KeyError, ValueError):
                continue
        return settings

    def save_settings(self, settings):
        rows = [[key, json.dumps(value)] for key, value in settings.items() if key != "api_key"]
        self._replace("Settings", ["Key", "Value"], rows)

    # -- report rows (history for the next run, Campaigns page) ---

    def load_report_rows(self):
        records = self._records("Report Rows", ROW_COLUMNS)
        if not records:
            return None
        rows = []
        for rec in records:
            row = {key: rec.get(column, "") for key, column in zip(ROW_KEYS, ROW_COLUMNS)}
            for key in TOTAL_KEYS:
                row[key] = _int_or_none(row[key]) or 0
            rows.append(row)
        return rows

    def save_report_rows(self, rows):
        values = [[row.get(key, "") for key in ROW_KEYS] for row in sorted(
            rows, key=lambda r: (r["date"], r["campaign"].lower(), r["sequence"]))]
        # RAW keeps campaign names like "=..." or "+..." from turning into formulas.
        tab = self._tab("Report Rows", ROW_COLUMNS)
        tab.clear()
        tab.resize(rows=max(len(values) + 1, 2), cols=len(ROW_COLUMNS))
        tab.update([ROW_COLUMNS] + values, "A1", value_input_option="RAW")
        with self._lock:
            self._cache.pop("Report Rows", None)

    # -- runs ----------------------------------------------------

    def save_run(self, summary):
        totals = summary.get("totals", {})
        row = [summary["run_id"], summary.get("completed_at", ""), summary.get("start_date", ""),
               summary.get("end_date", ""), summary.get("duration_seconds", 0)]
        row += [totals.get(key, 0) for key in TOTAL_KEYS]
        row += [json.dumps(summary.get("mismatched_campaigns", [])), summary.get("late_events", 0),
                summary.get("excluded_events", 0), summary.get("triggered_by", "")]
        self._tab("Runs", RUN_COLUMNS).append_row(row, value_input_option="RAW")
        with self._lock:
            self._cache.pop("Runs", None)

    def list_runs(self):
        runs = []
        for rec in self._records("Runs", RUN_COLUMNS):
            try:
                mismatched = json.loads(rec.get("Mismatched Campaigns") or "[]")
            except ValueError:
                mismatched = []
            runs.append({
                "run_id": rec.get("Run ID", ""),
                "completed_at": rec.get("Completed At", ""),
                "start_date": rec.get("Start Date", ""),
                "end_date": rec.get("End Date", ""),
                "duration_seconds": _int_or_none(rec.get("Duration (s)")) or 0,
                "totals": {key: _int_or_none(rec.get(column)) or 0
                           for key, column in zip(TOTAL_KEYS, RUN_COLUMNS[5:12])},
                "mismatched_campaigns": mismatched,
                "late_events": _int_or_none(rec.get("Late Events")) or 0,
                "excluded_events": _int_or_none(rec.get("Excluded Events")) or 0,
                "triggered_by": rec.get("Triggered By", ""),
                "excel_file": f"report-{rec.get('Run ID', '')}.xlsx",
            })
        return sorted(runs, key=lambda run: run["completed_at"], reverse=True)


# ============================================================
# Pick the store once per process
# ============================================================

# Cached per module load, so a code update (which reloads this module) also
# picks up changed store behavior without restarting the app.
_STORE = None


def get_store():
    global _STORE
    if _STORE is None:
        sheet_id = _secret("GOOGLE_SHEET_ID")
        account = _service_account_info()
        _STORE = SheetStore(sheet_id, account) if sheet_id and account else LocalStore()
    return _STORE


def rows_for_engine(rows):
    """Convert stored rows into report_engine's existing-rows mapping."""
    existing = {}
    for row in rows or []:
        try:
            day = date.fromisoformat(str(row["date"]))
        except ValueError:
            continue
        item = {key: row.get(key, 0) for key in TOTAL_KEYS}
        item.update({
            "date": day, "campaign_id": row["campaign_id"], "campaign": row["campaign"],
            "sequence": row["sequence"], "excluded_sent": 0,
        })
        existing[(day, row["campaign_id"], row["sequence"])] = item
    return existing
