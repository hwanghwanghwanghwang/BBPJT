"""Streamlit entry point; re-executes the dashboard on each Streamlit rerun."""

import runpy
import sys
from pathlib import Path


APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

runpy.run_path(str(APP_DIR / "inventory_app.py"), run_name="__main__")
