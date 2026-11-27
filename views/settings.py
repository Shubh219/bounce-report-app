import pandas as pd
import streamlit as st

import runner
import ui

ui.page_header("Settings", "API key and what the report leaves out", "settings")
st.write("")

settings = runner.load_settings()
store = runner.store()

st.caption(f"Data is saved to: **{store.label}**")

st.subheader("Instantly API key")
new_key = ""
if not store.keeps_api_key:
    # In the cloud the key lives only in the app's secrets, never in the sheet.
    if ui.secrets_api_key():
        st.success("Using the key from the app's secrets.", icon=":material/key:")
    else:
        st.warning(
            "No API key. Add INSTANTLY_API_KEY in the app's Settings → Secrets.",
            icon=":material/key_off:",
        )
else:
    if settings.get("api_key"):
        st.success("A key is saved on this page.", icon=":material/key:")
    elif ui.secrets_api_key():
        st.success("Using the key from Streamlit secrets.", icon=":material/key:")
    else:
        st.warning("No API key yet. Add one below to run reports.", icon=":material/key_off:")
    new_key = st.text_input(
        "New API key", type="password", placeholder="Paste an Instantly API v2 key",
        help="Saved only on this machine in data/settings.json. Leave empty to keep the current key.",
    )

st.subheader("Report window")
refresh_days = st.number_input(
    "Days to refresh on each run", min_value=1, max_value=90, step=1,
    value=int(settings["refresh_days"]),
    help="Older days are kept from the previous report and are not fetched again.",
)

st.subheader("Excluded campaigns")
campaigns = st.data_editor(
    pd.DataFrame(settings["excluded_campaigns"], columns=["name", "id"]),
    num_rows="dynamic", hide_index=True, width="stretch",
    column_config={
        "name": st.column_config.TextColumn("Name (for your reference)"),
        "id": st.column_config.TextColumn("Campaign ID", required=True),
    },
)

st.subheader("Excluded mailboxes")
mailboxes = st.text_area(
    "One sending mailbox per line",
    value="\n".join(settings["excluded_mailboxes"]),
    help="Sends, replies, and bounces from these mailboxes are left out of the report.",
)

if st.button("Save settings", type="primary", icon=":material/save:"):
    if new_key.strip():
        settings["api_key"] = new_key.strip()
    settings["refresh_days"] = int(refresh_days)
    settings["excluded_campaigns"] = [
        {"name": str(row["name"] or "").strip(), "id": str(row["id"]).strip()}
        for row in campaigns.fillna("").to_dict("records")
        if str(row["id"]).strip()
    ]
    settings["excluded_mailboxes"] = [
        line.strip().lower() for line in mailboxes.splitlines() if line.strip()
    ]
    runner.save_settings(settings)
    st.toast("Settings saved", icon=":material/check:")
    st.rerun()

st.divider()
st.subheader("Import daily bounce rates from your sheet")
st.caption(
    "Copy the Date and Avg Bounce Rate columns from the Google Sheet and paste "
    "them here. Imported values replace the app's own, and the app never "
    "recalculates a day once it is recorded."
)
pasted = st.text_area("Pasted rows", placeholder="14-Nov\t1.42%\n15-Nov\t1.36%", height=160)
if st.button("Import rates", icon=":material/upload:"):
    imported, bad = runner.import_daily_rates(pasted)
    if imported:
        st.success(f"Imported {len(imported)} days ({min(imported)} to {max(imported)}).")
    if bad:
        st.warning("Couldn't read these lines: " + "; ".join(bad[:5]))
    if not imported and not bad:
        st.info("Paste at least one row first.")

st.divider()
if settings.get("api_key") and st.button("Remove saved key", icon=":material/delete:"):
    settings["api_key"] = ""
    runner.save_settings(settings)
    st.rerun()
