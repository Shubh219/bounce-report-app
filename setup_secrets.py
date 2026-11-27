"""Write .streamlit/secrets.toml from a service account JSON file.

    python setup_secrets.py "C:\\path\\to\\key.json"

Keeps the INSTANTLY_API_KEY already in secrets.toml (or asks for one) and
never prints any secret.  Paste the resulting file's contents into the
Streamlit Cloud app's Settings -> Secrets.
"""

import getpass
import json
import sys
import tomllib
from pathlib import Path

SHEET_ID = "1SDTVpVwMfdqfQRI_BnKexEc-WinnnBlzLo89IFg9kpA"
SECRETS = Path(__file__).resolve().parent / ".streamlit" / "secrets.toml"


def toml_string(value):
    return json.dumps(str(value))  # JSON string escaping is valid TOML basic-string escaping


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    account = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    if account.get("type") != "service_account":
        sys.exit("That file is not a service account key.")

    current = tomllib.loads(SECRETS.read_text(encoding="utf-8")) if SECRETS.exists() else {}
    api_key = current.get("INSTANTLY_API_KEY") or getpass.getpass("Instantly API key (hidden): ").strip()
    if input("Replace the Instantly API key with a new one? [y/N] ").strip().lower() == "y":
        api_key = getpass.getpass("New Instantly API key (hidden): ").strip()

    lines = [
        f"INSTANTLY_API_KEY = {toml_string(api_key)}",
        f"GOOGLE_SHEET_ID = {toml_string(SHEET_ID)}",
        "",
        "[gcp_service_account]",
    ]
    lines += [f"{key} = {toml_string(value)}" for key, value in account.items()]
    SECRETS.parent.mkdir(exist_ok=True)
    SECRETS.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Wrote {SECRETS}")
    print(f"Share the Google Sheet with: {account['client_email']}  (Editor)")


if __name__ == "__main__":
    main()
