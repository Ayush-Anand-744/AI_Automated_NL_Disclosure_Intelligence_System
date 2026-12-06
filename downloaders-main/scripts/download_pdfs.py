#!/usr/bin/env python3
"""
IRDAI NL Form PDF Downloader
Downloads all PDFs from data/individual_links.csv into outputs/{FY}/{Q}/{NL}/
"""

import csv
import os
import re
import subprocess
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import urlparse, unquote

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_DIR = Path(__file__).parent.parent / "outputs"
CSV_PATH = Path(__file__).parent.parent / "data" / "individual_links.csv"
FAILED_LOG = Path(__file__).parent.parent / "data" / "failed_downloads.csv"

FY_MAP = {
    "FY2324": "FY24",
    "FY2425": "FY25",
    "FY2526": "FY26",
}

COMPANY_SHORT = {
    "Bajaj Allianz General Insurance": "BajajGeneral",
    "GoDigit": "GoDigit",
    "HDFCErgo": "HDFCErgo",
    "ICICI Lombard General Insurance": "ICICILombard",
    "Kshema General Insurance": "Kshema",
    "Oriental Insurance Company": "OrientalInsurance",
    "RahejaQBE": "RahejaQBE",
    "RoyalSundaram": "RoyalSundaram",
    "TataAIG": "TataAIG",
    "United India Insurance Company": "UnitedIndia",
    "Universal Sompo General Insurance": "UniversalSompo",
    "Zuno": "Zuno",
    "Zurich Kotak General Insurance": "ZurichKotak",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "application/pdf,application/octet-stream,*/*",
}

_local = threading.local()


def get_session():
    if not hasattr(_local, "session"):
        s = requests.Session()
        retry = Retry(total=3, backoff_factor=1.5, status_forcelist=[429, 500, 502, 503, 504])
        adapter = HTTPAdapter(max_retries=retry)
        s.mount("https://", adapter)
        s.mount("http://", adapter)
        _local.session = s
    return _local.session


def dest_filename(company, url):
    short = COMPANY_SHORT.get(company, re.sub(r"[^a-zA-Z0-9]", "", company))
    path = urlparse(url).path
    name = unquote(os.path.basename(path)) or "document.pdf"
    if not name.lower().endswith(".pdf"):
        name += ".pdf"
    name = re.sub(r"[^\w\-_. ]", "_", name)
    return f"{short}_{name}"


def curl_download(url, dest):
    r = subprocess.run(
        ["curl", "-s", "-L", "--max-time", "60",
         "-A", HEADERS["User-Agent"], "-o", str(dest), url],
        capture_output=True,
    )
    if r.returncode != 0 or not dest.exists() or dest.stat().st_size < 200:
        dest.unlink(missing_ok=True)
        return False, r.stderr.decode().strip() or "curl failed"
    return True, None


def download_one(row):
    url = row["pdf_url"]

    if url.startswith("RSAPI://"):
        return "rsapi", row, "RSAPI placeholder — needs re-scrape"

    fy_short = FY_MAP.get(row["fy"], row["fy"])
    dest_dir = BASE_DIR / fy_short / row["quarter"] / row["nl_form"]
    dest_dir.mkdir(parents=True, exist_ok=True)

    fname = dest_filename(row["company_name"], url)
    dest = dest_dir / fname

    if dest.exists() and dest.stat().st_size > 200:
        return "skip", row, "already exists"

    # UIIC needs curl due to TLS compatibility
    if "uiic.co.in" in url:
        ok, err = curl_download(url, dest)
        return ("ok", row, None) if ok else ("fail", row, err)

    try:
        resp = get_session().get(url, headers=HEADERS, timeout=45, stream=True)
        resp.raise_for_status()
        with open(dest, "wb") as f:
            for chunk in resp.iter_content(65536):
                f.write(chunk)
        if dest.stat().st_size < 200:
            dest.unlink(missing_ok=True)
            return "fail", row, "response too small (not a PDF)"
        return "ok", row, None
    except Exception as e:
        dest.unlink(missing_ok=True)
        return "fail", row, str(e)


def main():
    with open(CSV_PATH) as f:
        rows = list(csv.DictReader(f))

    http_rows = [r for r in rows if not r["pdf_url"].startswith("RSAPI://")]
    rsapi_rows = [r for r in rows if r["pdf_url"].startswith("RSAPI://")]

    print(f"Total rows : {len(rows)}")
    print(f"HTTP URLs  : {len(http_rows)}")
    print(f"RSAPI skip : {len(rsapi_rows)}  (RoyalSundaram — handled separately)")
    print()

    counts = {"ok": 0, "fail": 0, "skip": 0, "rsapi": 0}
    failures = []
    lock = threading.Lock()

    with ThreadPoolExecutor(max_workers=8) as ex:
        futures = {ex.submit(download_one, row): row for row in http_rows}
        done = 0
        for fut in as_completed(futures):
            status, row, msg = fut.result()
            with lock:
                counts[status] += 1
                done += 1
                if status == "fail":
                    failures.append({**row, "error": msg})
                if done % 200 == 0 or done == len(http_rows):
                    print(
                        f"  [{done}/{len(http_rows)}]  "
                        f"ok={counts['ok']}  skip={counts['skip']}  fail={counts['fail']}",
                        flush=True,
                    )

    if failures:
        with open(FAILED_LOG, "w", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["nl_form", "fy", "quarter", "company_name", "pdf_url", "error"])
            w.writeheader()
            w.writerows(failures)
        print(f"\n{len(failures)} failures logged → failed_downloads.csv")

    print(f"\nDone — downloaded: {counts['ok']}  skipped: {counts['skip']}  failed: {counts['fail']}  rsapi: {len(rsapi_rows)}")


if __name__ == "__main__":
    main()
