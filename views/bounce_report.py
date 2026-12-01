import re
import time
from datetime import date, datetime, timedelta

import altair as alt
import pandas as pd
import streamlit as st

import report_engine as engine
import runner
import ui
from ui import esc, fmt_int, fmt_pct, icon

HIGH_BOUNCE = 0.03  # days at or above this bounce rate are drawn in red


def period_label():
    settings = runner.load_settings()
    end = datetime.now(engine.IST).date()
    start = max(engine.FIRST_REPORT_DATE, end - timedelta(days=int(settings["refresh_days"]) - 1))
    return f"Last {settings['refresh_days']} days · {start:%d %b} – {end:%d %b %Y} (IST)"


def start_report():
    key = ui.api_key()
    if not key:
        st.session_state.flash = "Add your Instantly API key on the Settings page first."
        return
    runner.start_run(key)
    st.session_state.was_running = True


# ------------------------------------------------------------
# Header
# ------------------------------------------------------------

left, right = st.columns([2.2, 3], vertical_alignment="center")
with left:
    ui.page_header("Bounce Report", "Analyze your email deliverability performance")
with right:
    with st.container(key="hdr_links", horizontal=True, horizontal_alignment="right", gap="small"):
        st.button(
            "Run Report", type="primary", icon=":material/play_circle:",
            on_click=start_report, disabled=runner.is_running(), key="hdr_run",
        )
        st.page_link("views/reports.py", label="History", icon=":material/history:")
        st.page_link("views/settings.py", label="Settings", icon=":material/settings:")

if st.session_state.get("flash"):
    st.warning(st.session_state.pop("flash"), icon=":material/key:")


# ------------------------------------------------------------
# Live run panel (refreshes itself every second while running)
# ------------------------------------------------------------

def fmt_elapsed(seconds):
    seconds = int(seconds)
    hours, rest = divmod(seconds, 3600)
    minutes, secs = divmod(rest, 60)
    return f"{hours}:{minutes:02d}:{secs:02d}" if hours else f"{minutes}:{secs:02d}"


def log_html(lines):
    out = []
    for line in lines[-80:]:
        cls = ""
        if re.search(r"rate limited|retrying|waiting", line, re.I):
            cls = "warn"
        elif re.search(r"error|traceback|exception", line, re.I):
            cls = "err"
        out.append(f'<div class="{cls}">{esc(line)}</div>')
    return '<div class="logbox"><div>' + "".join(out) + "</div></div>"


def stages_html(snap):
    status, current, detail = snap["status"], snap["stage"], snap["stage_detail"]
    items = []
    for index, name in enumerate(engine.STAGES):
        if status == "done" or index < current:
            cls, ico = "done", icon("check_box", "fill")
        elif index == current and status == "running":
            cls, ico = "now", icon("progress_activity", "spin")
            if detail and index in (2, 4, 5):
                name = f"{name} {detail}"
        elif index == current:
            cls, ico = "now", icon("error", "fill")
        else:
            cls, ico = "", icon("check_box_outline_blank")
        items.append(f'<div class="stage {cls}">{ico}{esc(name)}</div>')
    return '<div class="stages">' + "".join(items) + "</div>"


def progress_fraction(snap):
    if snap["status"] == "done":
        return 1.0
    stage = max(snap["stage"], 0)
    part = 0.0
    match = re.match(r"(\d+)/(\d+)", snap["stage_detail"] or "")
    if match and int(match.group(2)):
        part = int(match.group(1)) / int(match.group(2))
    return min(1.0, (stage + part) / len(engine.STAGES))


snapshot = runner.STATE.snapshot()


@st.fragment(run_every=1.0 if snapshot["status"] == "running" else None)
def live_panel():
    snap = runner.STATE.snapshot()
    running = snap["status"] == "running"

    # The run just ended: rerun the whole page so the results below refresh.
    # Every open tab watching a run remembers it, not only the tab that
    # clicked Run, so all of them update when it finishes.
    if st.session_state.get("was_running") and not running:
        st.session_state.was_running = False
        st.rerun()
    if running:
        st.session_state.was_running = True

    with st.container(key="genbox"):
        cols = st.columns([3.2, 1.6, 1], vertical_alignment="center")
        cols[0].html(
            f'<div class="gen-title"><div class="ico">{icon("calendar_month")}</div>'
            f'<div><b>Generate Report</b><small>{esc(period_label())}</small></div></div>'
        )
        if running:
            elapsed = fmt_elapsed(time.time() - snap["started_at"])
            cols[1].html(
                f'<div class="running-pill">{icon("progress_activity", "spin")}Running… {elapsed}</div>'
            )
            cols[2].button(
                "Stop", icon=":material/stop_circle:", on_click=runner.stop_run,
                width="stretch", key="stop_btn",
            )
        else:
            cols[2].button(
                "Run", type="primary", icon=":material/play_arrow:", on_click=start_report,
                width="stretch", key="card_run",
            )
            if snap["status"] in ("done", "stopped", "error") and snap["finished_at"]:
                took = fmt_elapsed(snap["finished_at"] - snap["started_at"])
                label = {"done": "Finished", "stopped": "Stopped", "error": "Failed"}[snap["status"]]
                cols[1].html(f'<div class="running-pill">{label} · {took}</div>')

    if snap["status"] == "idle":
        return

    step = min(max(snap["stage"], 0) + 1, len(engine.STAGES))
    st.html(
        f'<div class="prog-label">Progress · step {step} of {len(engine.STAGES)}</div>'
        f'<div class="prog-track"><div class="prog-fill" style="width:{progress_fraction(snap) * 100:.1f}%"></div></div>'
        + stages_html(snap)
        + log_html(snap["log"])
    )
    if snap["status"] == "error":
        st.error(f"The report failed: {snap['error']}", icon=":material/error:")
    elif snap["status"] == "stopped":
        st.info("The report was stopped. Nothing was saved from this run.", icon=":material/stop_circle:")


live_panel()


# ------------------------------------------------------------
# Last completed run
# ------------------------------------------------------------

st.write("")
run = runner.latest_run()

if run is None:
    st.html(
        f'<div class="empty">{icon("insights")}<p style="margin:8px 0 0">'
        "Run your first report to see bounce rate, replies, and the daily chart here.</p></div>"
    )
    st.stop()

completed = datetime.fromisoformat(run["completed_at"])
head, action = st.columns([4, 1.2], vertical_alignment="center")
daily = runner.load_daily()
yesterday = max(daily) if daily else None
yesterday_date = date.fromisoformat(yesterday) if yesterday else None
head.html(
    f'<div class="sec-head">{icon("event", "fill")}'
    + (f"Yesterday · {yesterday_date:%a %d %b}" if yesterday else "No finished day recorded yet")
    + f'<span style="color:#6B6884;font-weight:400">&nbsp;· last run {completed:%d %b, %I:%M %p}</span></div>'
)
excel = runner.excel_path(run)
if excel.exists():
    action.download_button(
        "Download Excel", data=excel.read_bytes(),
        file_name=f"instantly_bounce_report_{completed:%Y-%m-%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        icon=":material/download:", width="stretch",
    )

# Yesterday's numbers.  The bounce rate is the recorded (frozen) value; the
# other counts come from the report rows for that send date.
day_rows = [row for row in run.get("rows", []) if row["date"] == yesterday]
totals = {
    key: sum(row[key] for row in day_rows)
    for key in ("sent", "bounced", "replies", "positive", "negative", "future", "ooo")
}
record = daily.get(yesterday, {})
sent = record.get("sent") or totals["sent"]
bounce_rate = record.get("rate", 0)
reply_rate = totals["replies"] / sent if sent else 0

st.html(
    '<div class="metrics">'
    f'<div class="metric m-blue">{icon("send", "fill")}<div><small>Sent</small><b>{fmt_int(sent)}</b></div></div>'
    f'<div class="metric m-green">{icon("change_history")}<div><small>Bounce rate</small><b>{fmt_pct(bounce_rate)}</b></div></div>'
    f'<div class="metric m-violet">{icon("reply", "fill")}<div><small>Replies</small><b>{fmt_int(totals["replies"])}</b></div></div>'
    f'<div class="metric m-pink">{icon("trending_up")}<div><small>Reply rate</small><b>{fmt_pct(reply_rate)}</b></div></div>'
    "</div>"
    '<div class="pills">'
    f'<span class="pill p-pos">Positive {fmt_int(totals["positive"])}</span>'
    f'<span class="pill p-neg">Negative {fmt_int(totals["negative"])}</span>'
    f'<span class="pill p-fut">Future {fmt_int(totals["future"])}</span>'
    f'<span class="pill p-ooo">OOO {fmt_int(totals["ooo"])}</span>'
    "</div>"
)

# Daily bounce rate chart: the last 14 recorded (frozen) days.
days = sorted(daily)[-14:]
if days:
    frame = pd.DataFrame({
        "day": [date.fromisoformat(day) for day in days],
        "rate": [daily[day]["rate"] for day in days],
        "sent": [daily[day].get("sent") or 0 for day in days],
        "source": [
            "Google Sheet" if daily[day]["source"] == "sheet" else "Recorded by app"
            for day in days
        ],
    })
    frame["label"] = frame["day"].map(lambda d: d.strftime("%d %b"))
    peak = frame.loc[frame["rate"].idxmax()]

    with st.container(key="chartbox", border=True):
        st.html(f'<div class="sec-head">{icon("bar_chart", "fill")}Daily average bounce rate</div>')
        chart = (
            alt.Chart(frame)
            .mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3, size=34)
            .encode(
                x=alt.X("label:N", sort=list(frame["label"]), title=None,
                        axis=alt.Axis(labels=False, ticks=False, domain=True)),
                y=alt.Y("rate:Q", title=None,
                        axis=alt.Axis(format=".1%", tickCount=4, grid=True)),
                color=alt.condition(
                    alt.datum.rate >= HIGH_BOUNCE, alt.value("#F25C5C"), alt.value("#3B8FF0")
                ),
                tooltip=[
                    alt.Tooltip("label:N", title="Date"),
                    alt.Tooltip("rate:Q", title="Bounce rate", format=".2%"),
                    alt.Tooltip("sent:Q", title="Sent", format=","),
                    alt.Tooltip("source:N", title="Value from"),
                ],
            )
            .properties(height=200)
            .configure_view(strokeWidth=0)
        )
        st.altair_chart(chart, width="stretch")
        st.html(
            '<div style="display:flex;justify-content:space-between;font-size:12.5px;color:#4A4766;margin-top:-8px">'
            f'<span>{frame["label"].iloc[0]}</span>'
            f'<span>{peak["label"]} - {fmt_pct(peak["rate"])} (peak)</span>'
            f'<span>{frame["label"].iloc[-1]}</span></div>'
        )

mismatched = run.get("mismatched_campaigns", [])
if mismatched:
    noun = "campaign doesn't" if len(mismatched) == 1 else "campaigns don't"
    st.html(
        f'<div class="warnbar">{icon("warning", "fill")}'
        f"{len(mismatched)} {noun} match Instantly's totals. "
        "Check the Validation tab before copying.</div>"
    )
