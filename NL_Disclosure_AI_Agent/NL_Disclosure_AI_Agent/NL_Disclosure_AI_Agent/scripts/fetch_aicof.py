import sys
import os

# Ensure repo root is on sys.path so `extractors` package can be imported
repo_root = os.path.dirname(os.path.dirname(__file__))
if repo_root not in sys.path:
    sys.path.insert(0, repo_root)

from extractors.aicofindia_extractor import run
import json

# Try several years/quarters until we find files
years = ["2025-2026", "2024-2025", "2023-2024", "2022-2023"]
quarters = ["Q1", "Q2", "Q3", "Q4"]

for y in years:
    print(f"Trying {y}...")
    try:
        files = run(y, quarters)
        print(json.dumps(files, ensure_ascii=False))
        if files:
            break
    except Exception as e:
        print("Error:", e)
