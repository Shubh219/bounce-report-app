"""Daily report run for GitHub Actions (or any scheduler).

Needs INSTANTLY_API_KEY, GOOGLE_SHEET_ID and GOOGLE_SERVICE_ACCOUNT_JSON in the
environment.  Exits non-zero when the report fails so the Actions run shows red.
"""

import os
import sys

import runner
import storage


def main():
    api_key = os.environ.get("INSTANTLY_API_KEY", "").strip()
    if not api_key:
        sys.exit("INSTANTLY_API_KEY is not set.")
    store = storage.get_store()
    if store.kind != "sheet" and os.environ.get("CI"):
        sys.exit("Google Sheet storage is not configured; results would be lost.")
    print(f"Saving to: {store.label}", flush=True)

    final = runner.run_blocking(api_key, triggered_by="schedule")
    if final["status"] != "done":
        sys.exit(f"Report {final['status']}: {final['error']}")
    print("Report finished.", flush=True)


if __name__ == "__main__":
    main()
