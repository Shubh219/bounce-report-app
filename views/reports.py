from datetime import date, datetime

import streamlit as st

import runner
import ui
from ui import fmt_int, fmt_pct

ui.page_header("Reports", "Every completed run, with its Excel file", "description")
st.write("")

daily = runner.load_daily()
if daily:
    st.subheader("Daily bounce rates")
    st.caption(
        "Each day is recorded once, the day after it ends, and never recalculated. "
        "Days marked late were first recorded more than a day after they ended, "
        "so they may differ slightly from your sheet; import the sheet values on "
        "the Settings page to replace them."
    )
    import pandas as pd

    table = pd.DataFrame([
        {
            "Date": date.fromisoformat(day),
            "Bounce rate": value["rate"],
            "Sent": value.get("sent"),
            "Bounced": value.get("bounced"),
            "Value from": (
                "Google Sheet" if value["source"] == "sheet"
                else "App (late)" if (value.get("days_late") or 0) > 1
                else "App"
            ),
        }
        for day, value in sorted(daily.items(), reverse=True)
    ])
    st.dataframe(
        table, hide_index=True, height=320,
        column_config={
            "Date": st.column_config.DateColumn(format="DD MMM YYYY"),
            "Bounce rate": st.column_config.NumberColumn(format="percent"),
            "Sent": st.column_config.NumberColumn(format="localized"),
        },
    )
    st.subheader("Runs")

runs = runner.list_runs()
if not runs:
    st.html('<div class="empty">No reports yet. Completed runs are listed here.</div>')
    st.stop()

for index, run in enumerate(runs):
    completed = datetime.fromisoformat(run["completed_at"])
    totals = run["totals"]
    sent = totals["sent"]
    start, end = date.fromisoformat(run["start_date"]), date.fromisoformat(run["end_date"])
    minutes = run.get("duration_seconds", 0) / 60

    with st.container(border=True):
        info, numbers, action = st.columns([2.2, 3, 1.3], vertical_alignment="center")
        info.markdown(
            f"**{completed:%d %b %Y, %I:%M %p}**"
            + ("  :violet-badge[Latest]" if index == 0 else "")
            + f"  \n:gray[{start:%d %b} – {end:%d %b} · took {minutes:.0f} min]"
        )
        mismatch = len(run.get("mismatched_campaigns", []))
        numbers.markdown(
            f"Sent **{fmt_int(sent)}** · Bounce **{fmt_pct(totals['bounced'] / sent if sent else 0)}**"
            f" · Reply **{fmt_pct(totals['replies'] / sent if sent else 0)}**  \n"
            + (f":orange[{mismatch} campaign(s) differ from Instantly]" if mismatch
               else ":green[Matches Instantly's totals]")
        )
        excel = runner.excel_path(run)
        if excel.exists():
            action.download_button(
                "Excel", data=excel.read_bytes(), file_name=excel.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/download:", width="stretch", key=f"dl_{run['run_id']}",
            )
