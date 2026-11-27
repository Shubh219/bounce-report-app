"""Shared look and feel: theme CSS, sidebar, small HTML helpers."""

import html

import streamlit as st

import runner

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

:root {
  --violet: #6D4AFF; --violet-dark: #4B2FD6; --violet-soft: #EFEBFF;
  --ink: #1E1B3A; --muted: #6B6884; --line: #E7E4F3;
}
body, .stApp, .stMarkdown, button, input, textarea { font-family: 'Inter', 'Source Sans Pro', sans-serif; }
.ms { font-family: 'Material Symbols Rounded'; font-weight: normal; font-style: normal;
      line-height: 1; display: inline-block; vertical-align: middle; font-size: 20px;
      -webkit-font-feature-settings: 'liga'; font-feature-settings: 'liga'; }
.ms.fill { font-variation-settings: 'FILL' 1; }

[data-testid="stHeader"] { background: transparent; }
[data-testid="stMainBlockContainer"] { padding-top: 2.2rem; max-width: 1080px; }

/* Sidebar */
[data-testid="stSidebar"] { background: #F7F5FF; border-right: 1px solid var(--line); }
[data-testid="stSidebarHeader"] { display: none; }
[data-testid="stSidebarUserContent"] { padding-top: 1.5rem; }
.brand { text-align: center; margin-bottom: 1.6rem; }
.brand .logo { width: 64px; height: 64px; margin: 0 auto 10px; border-radius: 18px;
  background: linear-gradient(135deg, #8B6DFF, #6D4AFF); color: #fff;
  display: flex; align-items: center; justify-content: center; position: relative; }
.brand .logo .ms { font-size: 34px; }
.brand .logo .badge { position: absolute; right: -6px; bottom: -6px; width: 26px; height: 26px;
  border-radius: 50%; background: #fff; color: var(--violet); display: flex;
  align-items: center; justify-content: center; box-shadow: 0 2px 6px rgba(80,50,200,.25); }
.brand .logo .badge .ms { font-size: 17px; }
.brand h3 { margin: 0; font-size: 19px; font-weight: 600; color: var(--ink); padding: 0; }
.brand p { margin: 2px 0 0; font-size: 12.5px; color: var(--muted); }
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"] {
  padding: 9px 14px; border-radius: 10px; margin-bottom: 4px; }
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"] p { font-size: 14px; color: var(--ink); }
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"] span[data-testid="stIconMaterial"] { color: var(--violet); }
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"]:hover { background: #EDE9FF; }
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"][aria-current="page"] { background: #E6E0FF; }
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"][aria-current="page"] p { color: var(--violet-dark); font-weight: 600; }
.side-foot { margin-top: 3rem; text-align: center; }
.side-foot .art { width: 150px; height: 120px; margin: 0 auto 14px; border-radius: 50%;
  background: #ECE7FF; display: flex; align-items: center; justify-content: center; gap: 4px; color: var(--violet); }
.side-foot .art .ms { font-size: 54px; }
.side-foot .art .ms.small { font-size: 36px; color: #8B6DFF; }
.side-foot p { font-size: 12.5px; color: var(--muted); margin: 0; }

/* Page header */
.page-title { display: flex; align-items: center; gap: 10px; }
.page-title .ms { color: var(--violet); font-size: 30px; }
.page-title h1 { font-size: 28px; font-weight: 700; margin: 0; padding: 0; color: var(--ink); }
.page-sub { color: var(--muted); font-size: 14px; margin: 2px 0 0 42px; }

/* Buttons */
.stButton > button, .stDownloadButton > button, [data-testid="stPageLink-NavLink"].hdr {
  border-radius: 10px; font-weight: 500; }
.stButton > button[kind="primary"] { background: var(--violet); border-color: var(--violet); }
.stButton > button[kind="primary"]:hover { background: var(--violet-dark); border-color: var(--violet-dark); }
.stButton > button[kind="primary"]:disabled { background: #B7A8FF; border-color: #B7A8FF; color: #fff; opacity: 1; }
.stButton > button[kind="secondary"], .stDownloadButton > button {
  border: 1.5px solid #C9BEFF; color: var(--violet-dark); background: #fff; }
.stButton > button[kind="secondary"]:hover, .stDownloadButton > button:hover {
  border-color: var(--violet); color: var(--violet); background: #F7F5FF; }
.st-key-hdr_links [data-testid="stPageLink-NavLink"] {
  border: 1px solid var(--line); border-radius: 10px; padding: 6px 12px; background: #fff; justify-content: center; }
.st-key-hdr_links [data-testid="stPageLink-NavLink"] p { font-size: 13.5px; color: var(--ink); }

/* Generate card */
.st-key-genbox { background: #F7F5FF; border: 1px solid #DCD3FF !important; border-radius: 14px; padding: 6px 8px; }
.gen-title { display: flex; gap: 14px; align-items: center; }
.gen-title .ico { width: 40px; height: 40px; border-radius: 10px; background: #E6E0FF; color: var(--violet);
  display: flex; align-items: center; justify-content: center; }
.gen-title b { font-size: 16px; color: var(--ink); font-weight: 600; }
.gen-title small { display: block; color: var(--muted); font-size: 13px; }
.running-pill { display: flex; align-items: center; justify-content: center; gap: 8px; height: 40px;
  border: 1px solid #DCD3FF; border-radius: 10px; background: #fff; color: var(--violet-dark); font-weight: 500; font-size: 14px; }
.spin { animation: spin 1.1s linear infinite; color: var(--violet); }
@keyframes spin { to { transform: rotate(360deg); } }

/* Progress */
.prog-label { font-size: 14px; font-weight: 600; color: var(--ink); margin: 6px 0 8px; }
.prog-track { height: 8px; background: #E9E6F2; border-radius: 6px; overflow: hidden; }
.prog-fill { height: 100%; background: linear-gradient(90deg, #6D4AFF, #8B6DFF); border-radius: 6px; transition: width .4s; }
.stages { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px 14px; margin: 14px 0 12px; }
.stage { display: flex; align-items: center; gap: 7px; font-size: 13.5px; color: var(--muted); }
.stage.done { color: #138A4B; } .stage.done .ms { color: #1BA75B; }
.stage.now { color: var(--violet-dark); font-weight: 600; } .stage .ms { font-size: 20px; color: #B9B5CC; }
.stage.now .ms { color: var(--violet); }
.logbox { background: #F6F6F9; border: 1px solid var(--line); border-radius: 10px; padding: 10px 14px;
  font-family: 'Consolas', 'Menlo', monospace; font-size: 12.5px; line-height: 1.75; color: #2D2A45;
  height: 118px; overflow-y: auto; white-space: pre-wrap; word-break: break-word; display: flex; flex-direction: column-reverse; }
.logbox .warn { color: #E07B00; } .logbox .err { color: #D23B3B; }

/* Results */
.sec-head { display: flex; align-items: center; gap: 8px; font-size: 14px; font-weight: 500; color: var(--ink); }
.sec-head .ms { color: var(--violet); }
.metrics { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 14px; }
.metric { border-radius: 12px; padding: 16px 18px; display: flex; gap: 14px; align-items: flex-start; border: 1px solid; }
.metric .ms { font-size: 26px; margin-top: 2px; }
.metric small { display: block; font-size: 13px; color: var(--ink); }
.metric b { display: block; font-size: 24px; font-weight: 700; color: var(--ink); margin-top: 2px; }
.m-blue { background: #EAF3FF; border-color: #CFE2FF; } .m-blue .ms { color: #2B7BE4; }
.m-green { background: #EAF8EF; border-color: #C9EBD5; } .m-green .ms { color: #1BA75B; }
.m-violet { background: #F0ECFF; border-color: #D8CEFF; } .m-violet .ms { color: var(--violet); }
.m-pink { background: #FFEEF1; border-color: #FBD3DB; } .m-pink .ms { color: #E5486A; }
.pills { display: flex; gap: 8px; flex-wrap: wrap; margin: 14px 0 4px; }
.pill { font-size: 13px; padding: 5px 14px; border-radius: 999px; border: 1px solid; }
.p-pos { background: #EAF8EF; color: #138A4B; border-color: #C9EBD5; }
.p-neg { background: #FFEEF1; color: #C4304F; border-color: #FBD3DB; }
.p-fut { background: #EAF3FF; color: #1D64C2; border-color: #CFE2FF; }
.p-ooo { background: #F3F3F6; color: #4A4766; border-color: #E2E1EA; }
.st-key-chartbox { border: 1px solid var(--line) !important; border-radius: 14px; }
.warnbar { display: flex; align-items: center; gap: 10px; background: #FFF6E0; border: 1px solid #F7D98B;
  color: #7A5300; border-radius: 10px; padding: 11px 16px; font-size: 13.5px; }
.warnbar .ms { color: #E99A00; }
.empty { border: 1px dashed #D3CBFF; border-radius: 14px; padding: 28px; text-align: center; color: var(--muted); background: #FBFAFF; }

@media (max-width: 760px) {
  .metrics, .stages { grid-template-columns: repeat(2, minmax(0, 1fr)); }
}
</style>
"""


def icon(name, cls=""):
    return f'<span class="ms {cls}">{html.escape(name)}</span>'


def esc(value):
    return html.escape(str(value))


def secrets_api_key():
    try:
        return st.secrets.get("INSTANTLY_API_KEY", "")
    except Exception:  # no secrets.toml
        return ""


def api_key():
    return runner.resolve_api_key(secrets_api_key())


def page_header(title, subtitle, icon_name="bar_chart"):
    st.html(
        f'<div class="page-title">{icon(icon_name, "fill")}<h1>{esc(title)}</h1></div>'
        f'<p class="page-sub">{esc(subtitle)}</p>'
    )


def sidebar(pages):
    with st.sidebar:
        st.html(
            '<div class="brand"><div class="logo">'
            f'{icon("mail", "fill")}<span class="badge">{icon("bar_chart", "fill")}</span></div>'
            '<h3>Bounce Analytics</h3><p>Track · Analyze · Improve</p></div>'
        )
        for page in pages:
            st.page_link(page)
        st.html(
            '<div class="side-foot"><div class="art">'
            f'{icon("mail", "fill")}{icon("bar_chart", "small fill")}</div>'
            '<p>Built with <span style="color:#E5486A">&#9829;</span> using Streamlit</p></div>'
        )


def fmt_pct(value):
    return f"{value * 100:.2f}%"


def fmt_int(value):
    return f"{int(value):,}"
