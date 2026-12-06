from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parents[1]
DEFAULT_BASE_PATH = BASE_DIR / "downloaders-main" / "outputs"
DEFAULT_OUTPUT_PATH = DEFAULT_BASE_PATH

DATABASE_URL = os.getenv("DATABASE_URL", "")
SECRET_KEY = os.getenv("SECRET_KEY", "dev-secret")

DEFAULT_FISCAL_YEARS = ["FY2026", "FY2025", "FY2024"]
DEFAULT_QUARTERS = ["Q1", "Q2", "Q3", "Q4"]
