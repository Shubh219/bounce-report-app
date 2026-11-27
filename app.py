import streamlit as st

import ui

st.set_page_config(
    page_title="Bounce Analytics",
    page_icon=":material/bar_chart:",
    layout="wide",
    initial_sidebar_state="expanded",
)
st.html(ui.CSS)

PAGES = [
    st.Page("views/bounce_report.py", title="Bounce Report", icon=":material/bar_chart:", default=True),
    st.Page("views/campaigns.py", title="Campaigns", icon=":material/campaign:"),
    st.Page("views/reports.py", title="Reports", icon=":material/description:"),
    st.Page("views/settings.py", title="Settings", icon=":material/settings:"),
]

navigation = st.navigation(PAGES, position="hidden")
ui.sidebar(PAGES)
navigation.run()
