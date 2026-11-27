"""Runs the Instantly report and keeps its state and history.

The app starts a run in a background thread; the scheduled GitHub Actions job
calls `run_blocking`.  Both save through `storage`, which is the Google Sheet
in the cloud and the local data folder on your PC.

The run state lives on the sys module, so it survives Streamlit reruns, module
reloads and closing the browser tab: the next page load shows the running report.
"""

import json
import os
import re
import shutil
import sys
import threading
import time
import traceback
from collections import deque
from datetime import date, datetime, timezone

import report_engine as engine
import storage

DATA_DIR = engine.DATA_DIR
RUNS_DIR = DATA_DIR / "runs"
RUNS_DIR.mkdir(parents=True, exist_ok=True)

DEFAULT_SETTINGS = {
    "api_key": "",
    "refresh_days": 30,
    "excluded_campaigns": [
        {"id": "fe69b9fe-17db-483c-9c79-8382dab71086", "name": "Substack_India_BNT_Nurture_Data-WB"},
        {"id": "34de09f7-3b61-4e07-b487-98548eb6fae1", "name": "India_BNT_Nurture_Part-2-WB"},
        {"id": "40e29f3c-f314-4725-90c0-c35069481a9f", "name": "India_BNT_Nurture_Part-1-WB"},
        {"id": "6b9e2869-b47e-42b3-b02f-277e026b82b7", "name": "USA_BNT_Nurture_ WB"},
        {"id": "7932b902-8b4e-4b48-9e7b-224b0bf43dfe", "name": "Nurture_New_Campaign"},
    ],
    "excluded_mailboxes": ["rupesh@frugaltestingin.com"],
}

REPLY_PROGRESS = re.compile(r"Attributing received record (\d+)/(\d+)")
CAMPAIGN_PROGRESS = re.compile(r"^\[(\d+)/(\d+)\]")


def store():
    return storage.get_store()


# ------------------------------------------------------------
# Settings
# ------------------------------------------------------------

def load_settings():
    settings = json.loads(json.dumps(DEFAULT_SETTINGS))
    settings.update(store().load_settings() or {})
    return settings


def save_settings(settings):
    store().save_settings(settings)


def resolve_api_key(secrets_key=""):
    """A key saved on the Settings page (PC only) wins, then secrets, then env."""
    saved = load_settings().get("api_key") if store().keeps_api_key else ""
    return (saved or secrets_key or os.environ.get("INSTANTLY_API_KEY", "")).strip()


# ------------------------------------------------------------
# Run state
# ------------------------------------------------------------

class RunState:
    def __init__(self):
        self.lock = threading.Lock()
        self.status = "idle"  # idle | running | done | error | stopped
        self.stage = -1
        self.stage_detail = ""
        self.log = deque(maxlen=400)
        self.started_at = None
        self.finished_at = None
        self.error = ""
        self.thread = None
        self.cancel_event = threading.Event()
        self.echo = False  # also print log lines (scheduled runs)

    def snapshot(self):
        with self.lock:
            return {
                "status": self.status,
                "stage": self.stage,
                "stage_detail": self.stage_detail,
                "log": list(self.log),
                "started_at": self.started_at,
                "finished_at": self.finished_at,
                "error": self.error,
            }


STATE = getattr(sys, "_bounce_report_run_state", None)
if STATE is None:
    STATE = RunState()
    sys._bounce_report_run_state = STATE


def _on_log(line):
    if STATE.echo:
        print(line, flush=True)
    with STATE.lock:
        for part in str(line).splitlines() or [""]:
            if part.strip() and not set(part.strip()) <= {"="}:
                STATE.log.append(part)
        match = REPLY_PROGRESS.search(line) or CAMPAIGN_PROGRESS.search(line)
        if match:
            STATE.stage_detail = f"{match.group(1)}/{match.group(2)}"


def _on_stage(index, detail=""):
    if STATE.echo:
        print(f"--- Step {index + 1}/{len(engine.STAGES)}: {engine.STAGES[index]}", flush=True)
    with STATE.lock:
        STATE.stage = index
        STATE.stage_detail = detail


def is_running():
    return STATE.status == "running" and STATE.thread is not None and STATE.thread.is_alive()


def _prepare(api_key):
    settings = load_settings()
    engine.INSTANTLY_API_KEY = api_key
    engine.REFRESH_DAYS = int(settings.get("refresh_days") or 30)
    engine.EXCLUDED_CAMPAIGN_IDS.clear()
    engine.EXCLUDED_CAMPAIGN_IDS.update(
        item["id"].strip() for item in settings["excluded_campaigns"] if item.get("id", "").strip()
    )
    engine.EXCLUDED_MAILBOXES.clear()
    engine.EXCLUDED_MAILBOXES.update(
        mailbox.strip().lower() for mailbox in settings["excluded_mailboxes"] if mailbox.strip()
    )
    engine.LOG_CALLBACK = _on_log
    engine.STAGE_CALLBACK = _on_stage
    STATE.cancel_event.clear()
    engine.CANCEL_EVENT = STATE.cancel_event
    with STATE.lock:
        STATE.status = "running"
        STATE.stage = -1
        STATE.stage_detail = ""
        STATE.log.clear()
        STATE.started_at = time.time()
        STATE.finished_at = None
        STATE.error = ""


def start_run(api_key):
    """Start a run from the app in a background thread."""
    if is_running():
        return False
    _prepare(api_key)
    STATE.thread = threading.Thread(
        target=_execute, args=("app",), name="instantly-report", daemon=True
    )
    STATE.thread.start()
    return True


def run_blocking(api_key, triggered_by="schedule"):
    """Run in the current thread (GitHub Actions). Returns the final status."""
    STATE.echo = True
    _prepare(api_key)
    STATE.thread = threading.current_thread()
    _execute(triggered_by)
    return STATE.snapshot()


def stop_run():
    STATE.cancel_event.set()


def _execute(triggered_by):
    try:
        saved_rows = store().load_report_rows()
        existing = storage.rows_for_engine(saved_rows) if saved_rows is not None else None
        result = engine.update_last_30_days(existing)
        _save_run(result, triggered_by)
        status, error = "done", ""
    except engine.ReportCancelled:
        status, error = "stopped", "Report stopped."
    except Exception as exc:  # shown in the UI instead of a traceback page
        _on_log(traceback.format_exc())
        status, error = "error", str(exc).strip() or exc.__class__.__name__
    with STATE.lock:
        STATE.status = status
        STATE.error = error
        STATE.finished_at = time.time()


# ------------------------------------------------------------
# History
# ------------------------------------------------------------

def _save_run(result, triggered_by):
    now = datetime.now(engine.IST)
    stamp = now.strftime("%Y%m%d-%H%M%S")
    result["run_id"] = stamp
    result["completed_at"] = now.isoformat(timespec="seconds")
    result["duration_seconds"] = round(time.time() - (STATE.started_at or time.time()))
    result["triggered_by"] = triggered_by
    excel_copy = RUNS_DIR / f"report-{stamp}.xlsx"
    shutil.copyfile(engine.OUTPUT_FILE, excel_copy)
    result["excel_file"] = excel_copy.name

    added = freeze_completed_days(result)
    _on_log(f"Recorded daily bounce rates: {', '.join(added) if added else 'none new'}")
    store().save_report_rows(result["rows"])
    summary = {key: value for key, value in result.items()
               if key not in ("rows", "validation", "daily_bounce_rates", "daily_sent", "daily_bounced")}
    store().save_run(summary)
    _on_log(f"Saved to {store().label}.")


def list_runs():
    return store().list_runs()


def latest_run():
    runs = list_runs()
    if not runs:
        return None
    run = dict(runs[0])
    if not run.get("rows"):
        run["rows"] = store().load_report_rows() or []
    return run


def excel_path(run):
    return RUNS_DIR / run.get("excel_file", "missing.xlsx")


# ------------------------------------------------------------
# Frozen daily bounce rates
# ------------------------------------------------------------
#
# A day's bounce rate is recorded once, by the first run after that UTC day has
# ended, and never recalculated.  Instantly's lead-level bounce data keeps
# changing afterwards, so a later recalculation drifts away from the value you
# recorded the next day (which is what your Google Sheet holds).

def load_daily():
    return store().load_daily()


def save_daily(daily):
    store().save_daily(daily)


def freeze_completed_days(result):
    """Record every finished day that has no value yet. Returns the new days."""
    daily = load_daily()
    today_utc = datetime.now(timezone.utc).date()
    added = []
    for day, rate in result["daily_bounce_rates"].items():
        day_date = date.fromisoformat(day)
        sent = result.get("daily_sent", {}).get(day, 0)
        if day_date >= today_utc or day in daily or sent <= 0:
            continue
        daily[day] = {
            "rate": rate,
            "sent": sent,
            "bounced": result.get("daily_bounced", {}).get(day, round(rate * sent)),
            "source": "report",
            "recorded_on": result.get("completed_at", ""),
            "days_late": (today_utc - day_date).days,
        }
        added.append(day)
    if added:
        save_daily(daily)
    return added


SHEET_LINE = re.compile(r"^\s*(?P<day>[^\t,;]+?)\s*[\t,;]\s*(?P<rate>-?[\d.]+)\s*%?\s*$")


def import_daily_rates(text):
    """Import "14-Nov<tab>1.42%" lines copied from your own sheet.

    Imported values replace what the app recorded, because your sheet is the
    record of truth.  Returns (imported_days, lines_not_understood).
    """
    daily = load_daily()
    today = datetime.now(engine.IST).date()
    imported, bad = [], []
    for line in text.splitlines():
        if not line.strip():
            continue
        match = SHEET_LINE.match(line)
        day = _parse_sheet_day(match.group("day"), today) if match else None
        if day is None:
            bad.append(line.strip())
            continue
        previous = daily.get(day.isoformat(), {})
        daily[day.isoformat()] = {
            "rate": float(match.group("rate")) / 100,
            "sent": previous.get("sent"),
            "bounced": None,
            "source": "sheet",
            "recorded_on": datetime.now(engine.IST).isoformat(timespec="seconds"),
            "days_late": None,
        }
        imported.append(day.isoformat())
    if imported:
        save_daily(daily)
    return imported, bad


def _parse_sheet_day(text, today):
    text = text.strip()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m-%d-%Y", "%d %b %Y", "%d-%b-%Y", "%d-%b-%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    for fmt in ("%d-%b", "%d %b", "%b %d", "%d-%B", "%d %B"):
        try:
            parsed = datetime.strptime(f"{text} {today.year}", f"{fmt} %Y").date()
        except ValueError:
            continue
        # "14-Nov" in January means last year's November.
        return parsed.replace(year=today.year - 1) if parsed > today else parsed
    return None
