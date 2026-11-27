from datetime import date

import pandas as pd
import streamlit as st

import runner
import ui

ui.page_header("Campaigns", "Bounce and reply performance per campaign", "campaign")
st.write("")

run = runner.latest_run()
if run is None or not run.get("rows"):
    st.html('<div class="empty">Run a report first. Campaign results show up here.</div>')
    st.stop()

rows = pd.DataFrame(run["rows"])
rows["date"] = rows["date"].map(date.fromisoformat)

first, last = rows["date"].min(), rows["date"].max()
default_start = max(first, date.fromisoformat(run["start_date"]))
picked = st.date_input(
    "Date range", value=(default_start, last), min_value=first, max_value=last,
    format="DD/MM/YYYY",
)
start, end = picked if isinstance(picked, tuple) and len(picked) == 2 else (default_start, last)
rows = rows[(rows["date"] >= start) & (rows["date"] <= end)]

metrics = ["sent", "bounced", "replies", "positive", "negative", "future", "ooo"]
by_campaign = rows.groupby("campaign", as_index=False)[metrics].sum()
by_campaign = by_campaign[by_campaign["sent"] > 0]
by_campaign["bounce_rate"] = by_campaign["bounced"] / by_campaign["sent"]
by_campaign["reply_rate"] = by_campaign["replies"] / by_campaign["sent"]
by_campaign = by_campaign.sort_values("sent", ascending=False)

st.caption(f"{len(by_campaign)} campaigns sent emails between {start:%d %b} and {end:%d %b %Y}.")

percent = lambda label: st.column_config.NumberColumn(label, format="percent")  # noqa: E731
st.dataframe(
    by_campaign,
    hide_index=True,
    column_order=["campaign", "sent", "bounced", "bounce_rate", "replies", "reply_rate",
                  "positive", "negative", "future", "ooo"],
    column_config={
        "campaign": st.column_config.TextColumn("Campaign", width="large"),
        "sent": st.column_config.NumberColumn("Sent", format="localized"),
        "bounced": "Bounced",
        "bounce_rate": percent("Bounce rate"),
        "replies": "Replies",
        "reply_rate": percent("Reply rate"),
        "positive": "Positive",
        "negative": "Negative",
        "future": "Future",
        "ooo": "OOO",
    },
)

st.subheader("By sequence step")
campaign = st.selectbox("Campaign", by_campaign["campaign"].tolist())
steps = (
    rows[rows["campaign"] == campaign]
    .groupby("sequence", as_index=False)[metrics].sum()
    .sort_values("sequence")
)
steps["bounce_rate"] = steps["bounced"] / steps["sent"].where(steps["sent"] > 0)
steps["reply_rate"] = steps["replies"] / steps["sent"].where(steps["sent"] > 0)
st.dataframe(
    steps,
    hide_index=True,
    column_order=["sequence", "sent", "bounced", "bounce_rate", "replies", "reply_rate",
                  "positive", "negative", "future", "ooo"],
    column_config={
        "sequence": "Sequence",
        "sent": "Sent",
        "bounced": "Bounced",
        "bounce_rate": percent("Bounce rate"),
        "replies": "Replies",
        "reply_rate": percent("Reply rate"),
        "ooo": "OOO",
    },
)
