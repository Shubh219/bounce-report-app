# Bounce Analytics

A one-click web UI for the Instantly bounce/reply report (`report_engine.py`,
adapted from `Bounce_Rate_Script.py`).

## Run it on your computer

```powershell
pip install -r requirements.txt
python run.py
```

Then open http://localhost:8501 and click **Run Report**.

The report keeps running if you close the tab or switch pages; open the
Bounce Report page again to see its progress.

## Files

| File | What it does |
|---|---|
| `app.py` | Page setup, sidebar, navigation |
| `views/bounce_report.py` | Run button, live progress and log, results, chart |
| `views/campaigns.py` | Per-campaign and per-sequence tables |
| `views/reports.py` | Every completed run with its Excel download |
| `views/settings.py` | API key, refresh days, excluded campaigns and mailboxes |
| `runner.py` | Runs the report in the background, saves history |
| `report_engine.py` | The original report logic (Instantly API → Excel) |
| `ui.py` | Theme CSS and shared helpers |

## Where things are saved

* `.streamlit/secrets.toml` – the Instantly API key (`INSTANTLY_API_KEY = "..."`).
  Never commit this file; it is in `.gitignore`.
* `data/instantly_corrected_report.xlsx` – the latest full report. Each run
  refreshes the last N days and keeps older days from this file.
* `data/runs/` – one JSON summary and one Excel copy per completed run.
* `data/settings.json` – what you save on the Settings page.

## Deploying (Streamlit Community Cloud)

1. Push this folder to a **private** GitHub repo (secrets and `data/` are ignored).
2. On share.streamlit.io, create an app from the repo with `app.py` as the main file.
3. In the app's **Settings → Secrets**, add `INSTANTLY_API_KEY = "..."`.
4. In **Sharing**, allow only your team's email addresses.

Note: Streamlit Cloud does not keep files between restarts, so `data/` is
wiped. Before relying on the history there, move storage to Google Sheets or
Google Drive.
