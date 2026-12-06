#!/usr/bin/env python3
"""
Downloads all consolidated PDFs from the GitHub repo into
outputs/FY{xx}/Q{N}/Consolidated/{original_filename}
"""

import csv
import json
import subprocess
import urllib.parse
import urllib.request
from pathlib import Path

BASE_DIR = Path(__file__).parent.parent / "outputs"
CONSOLIDATED_CSV = Path(__file__).parent.parent / "data" / "consolidated_links.csv"

REPO = "Ayush-Anand-744/All_NLs_Database"
RAW_BASE = f"https://raw.githubusercontent.com/{REPO}/main"

FY_DIR_MAP = {
    "FY_24_(2023-2024)": ("FY2324", "FY24"),
    "FY_25_(2024-2025)": ("FY2425", "FY25"),
    "FY_26_(2025-2026)": ("FY2526", "FY26"),
}

# Map filename prefix → (company_key, company_name)
COMPANY_MAP = {
    "ACKO":              ("Acko",           "Acko General Insurance"),
    "ADITYA_BIRLA":      ("AdityaBirla",    "Aditya Birla Health Insurance"),
    "AICOF":             ("AIC",            "Agriculture Insurance Company of India"),
    "CARE_HEALTH":       ("CareHealth",     "Care Health Insurance"),
    "CHOLA":             ("CholaMandalam",  "Cholamandalam MS General Insurance"),
    "ECGC":              ("ECGC",           "Export Credit Guarantee Corporation"),
    "GALAXY_HEALTH":     ("GalaxyHealth",   "Galaxy Health Insurance"),
    "GENERALI_CENTRAL":  ("FutureGenerali", "Future Generali India Insurance"),
    "IFFCO_Tokio":       ("IffcoTokio",     "IFFCO Tokio General Insurance"),
    "IFFCO_TOKIO":       ("IffcoTokio",     "IFFCO Tokio General Insurance"),
    "INDUSIND_RELIANCE": ("IndusindGeneral","IndusInd General Insurance"),
    "LIBERTY":           ("LibertyGeneral", "Liberty General Insurance"),
    "MAGMA":             ("MagmaGeneral",   "Magma General Insurance"),
    "MANIPAL_CIGNA":     ("ManipakCigna",   "Manipal Cigna Health Insurance"),
    "NARAYANA_HEALTH":   ("NarayanaHealth", "Narayana Health Insurance"),
    "NAVI":              ("NaviGeneral",    "Navi General Insurance"),
    "NEWINDIA":          ("NewIndia",       "New India Assurance"),
    "NIVABUPA":          ("NivaBupa",       "Niva Bupa Health Insurance"),
    "SBI":               ("SBIGeneral",     "SBI General Insurance"),
    "SHRIRAM":           ("ShriramGeneral", "Shriram General Insurance"),
    "STAR_HEALTH":       ("StarHealth",     "Star Health and Allied Insurance"),
}


def match_company(filename):
    stem = filename.replace(".pdf", "").upper()
    # Try longest prefix match
    for key in sorted(COMPANY_MAP, key=len, reverse=True):
        if stem.startswith(key.upper()):
            return COMPANY_MAP[key]
    return None


def fetch_tree():
    url = f"https://api.github.com/repos/{REPO}/git/trees/HEAD?recursive=1"
    with urllib.request.urlopen(url, timeout=30) as r:
        return json.loads(r.read())["tree"]


def download(raw_url, dest):
    result = subprocess.run(
        ["curl", "-sL", "--max-time", "120", "-A", "Mozilla/5.0",
         "-o", str(dest), raw_url],
        capture_output=True,
    )
    if result.returncode != 0:
        return False, result.stderr.decode().strip()
    if not dest.exists() or dest.stat().st_size < 500:
        dest.unlink(missing_ok=True)
        return False, "too small"
    with open(dest, "rb") as f:
        if f.read(4) != b"%PDF":
            dest.unlink(missing_ok=True)
            return False, "not a PDF"
    return True, None


def main():
    tree = fetch_tree()
    blobs = [i for i in tree if i["type"] == "blob" and i["path"].endswith(".pdf")]
    print(f"Found {len(blobs)} PDFs in repo\n")

    # Load existing consolidated CSV
    with open(CONSOLIDATED_CSV, newline="") as f:
        existing_rows = list(csv.DictReader(f))
    existing_keys = {(r["company_key"], r["fy"], r["quarter"]) for r in existing_rows}

    new_rows = []
    ok = fail = skip = 0

    for item in blobs:
        # path: "FY_24_(2023-2024)/Q1/CONSOLIDATED/ACKO_CONSOLIDATED.pdf"
        parts = item["path"].split("/")
        if len(parts) != 4 or parts[2].upper() != "CONSOLIDATED":
            continue

        fy_dir, quarter, _, filename = parts
        if fy_dir not in FY_DIR_MAP:
            print(f"  SKIP unknown FY dir: {fy_dir}")
            continue

        fy_key, fy_short = FY_DIR_MAP[fy_dir]

        company = match_company(filename)
        if company is None:
            print(f"  SKIP unknown company: {filename}")
            continue

        company_key, company_name = company
        dest_dir = BASE_DIR / fy_short / quarter / "Consolidated"
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest = dest_dir / filename

        # Build raw URL with proper encoding for parens
        encoded_path = urllib.parse.quote(item["path"], safe="/")
        raw_url = f"{RAW_BASE}/{encoded_path}"

        if dest.exists() and dest.stat().st_size > 500:
            skip += 1
            key = (company_key, fy_key, quarter)
            if key not in existing_keys:
                new_rows.append({"company_key": company_key, "company_name": company_name,
                                 "fy": fy_key, "quarter": quarter,
                                 "zip_url": raw_url, "status": "downloaded"})
                existing_keys.add(key)
            continue

        print(f"  {fy_short} {quarter} {company_key} …", flush=True)
        success, err = download(raw_url, dest)
        if success:
            ok += 1
            key = (company_key, fy_key, quarter)
            if key not in existing_keys:
                new_rows.append({"company_key": company_key, "company_name": company_name,
                                 "fy": fy_key, "quarter": quarter,
                                 "zip_url": raw_url, "status": "downloaded"})
                existing_keys.add(key)
        else:
            fail += 1
            print(f"    FAILED: {err}")

    # Append new rows to consolidated CSV
    if new_rows:
        all_rows = existing_rows + new_rows
        with open(CONSOLIDATED_CSV, "w", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["company_key", "company_name", "fy", "quarter", "zip_url", "status"])
            w.writeheader()
            w.writerows(all_rows)
        print(f"\nAdded {len(new_rows)} entries to consolidated_links.csv")

    print(f"\nDone — downloaded: {ok}  skipped: {skip}  failed: {fail}")


if __name__ == "__main__":
    main()
