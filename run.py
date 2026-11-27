"""Start the app from its own folder so .streamlit/config.toml and secrets load.

Usage:  python run.py
"""

import os
import sys
from pathlib import Path

from streamlit.web import cli

os.chdir(Path(__file__).resolve().parent)
sys.argv = ["streamlit", "run", "app.py", "--server.port", "8501", *sys.argv[1:]]
sys.exit(cli.main())
