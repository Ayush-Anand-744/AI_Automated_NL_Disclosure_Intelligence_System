#!/usr/bin/env python3
"""
ICICI Lombard PDF Downloader — uses tls-client to bypass Akamai WAF.
"""

import csv
import os
import re
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import urlparse, unquote

import tls_client

BASE_DIR = Path(__file__).parent.parent / "outputs"
CSV_PATH = Path(__file__).parent.parent / "data" / "individual_links.csv"
FAILED_LOG = Path(__file__).parent.parent / "data" / "failed_icici.csv"

FY_MAP = {"FY2324": "FY24", "FY2425": "FY25", "FY2526": "FY26"}

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/pdf,application/octet-stream,*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.icicilombard.com/investor-relations/public-disclosures",
}

_local = threading.local()
_lock = threading.Lock()


def get_session():
    if not hasattr(_local, "sess"):
        _local.sess = tls_client.Session(
            client_identifier="chrome_120",
            random_tls_extension_order=True,
        )
    return _local.sess


def dest_filename(url):
    path = urlparse(url).path
    name = unquote(os.path.basename(path)) or "document.pdf"
    if not name.lower().endswith(".pdf"):
        name += ".pdf"
    name = re.sub(r"[^\w\-_. ]", "_", name)
    return f"ICICILombard_{name}"


def download_one(row):
    url = row["pdf_url"]
    fy_short = FY_MAP.get(row["fy"], row["fy"])
    dest_dir = BASE_DIR / fy_short / row["quarter"] / row["nl_form"]
    dest_dir.mkdir(parents=True, exist_ok=True)

    fname = dest_filename(url)
    dest = dest_dir / fname

    if dest.exists() and dest.stat().st_size > 200:
        return "skip", row, "already exists"

    try:
        resp = get_session().get(url, headers=HEADERS, timeout_seconds=45)
        if resp.status_code != 200:
            return "fail", row, f"HTTP {resp.status_code}"
        if not resp.content[:4] == b"%PDF":
            return "fail", row, "response is not a PDF"
        dest.write_bytes(resp.content)
        return "ok", row, None
    except Exception as e:
        dest.unlink(missing_ok=True)
        return "fail", row, str(e)


def main():
    with open(CSV_PATH) as f:
        rows = [r for r in csv.DictReader(f) if r["company_name"] == "ICICI Lombard General Insurance"]

    print(f"ICICI Lombard rows: {len(rows)}")

    counts = {"ok": 0, "fail": 0, "skip": 0}
    failures = []

    with ThreadPoolExecutor(max_workers=4) as ex:
        futures = {ex.submit(download_one, row): row for row in rows}
        done = 0
        for fut in as_completed(futures):
            status, row, msg = fut.result()
            with _lock:
                counts[status] += 1
                done += 1
                if status == "fail":
                    failures.append({**row, "error": msg})
                if done % 50 == 0 or done == len(rows):
                    print(
                        f"  [{done}/{len(rows)}]  ok={counts['ok']}  skip={counts['skip']}  fail={counts['fail']}",
                        flush=True,
                    )

    if failures:
        with open(FAILED_LOG, "w", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["nl_form", "fy", "quarter", "company_name", "pdf_url", "error"])
            w.writeheader()
            w.writerows(failures)
        print(f"\n{len(failures)} failures → failed_icici.csv")

    print(f"\nDone — ok: {counts['ok']}  skip: {counts['skip']}  fail: {counts['fail']}")


if __name__ == "__main__":
    main()
