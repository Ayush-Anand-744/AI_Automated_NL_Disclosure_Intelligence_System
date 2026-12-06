#!/usr/bin/env python3
"""
Royal Sundaram PDF Downloader
POSTs to their masterservice API, decodes base64 response, saves PDF.
"""

import base64
import csv
import json
import re
import threading
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

BASE_DIR = Path(__file__).parent.parent / "outputs"
CSV_PATH = Path(__file__).parent.parent / "data" / "individual_links.csv"
FAILED_LOG = Path(__file__).parent.parent / "data" / "failed_rs.csv"

API_URL = "https://mslive.royalsundaram.in/masterservice/Services/MasterData/fetchDocumentByFilter"

FY_MAP = {"FY2324": "FY24", "FY2425": "FY25", "FY2526": "FY26"}

_lock = threading.Lock()


def parse_rsapi(url):
    """Parse RSAPI://fetchDocumentByFilter?year=...&period=...&formNumber=..."""
    qs = urllib.parse.parse_qs(url.split("?", 1)[1])
    return {
        "year": qs["year"][0],
        "period": qs["period"][0],
        "formNumber": qs["formNumber"][0],
        "typeOfDocument": "Public Disclosure",
    }


def safe_filename(form_number, year, period):
    name = f"RoyalSundaram_{form_number}_{year}_{period}.pdf"
    return re.sub(r"[^\w\-_. ]", "_", name)


def download_one(row):
    url = row["pdf_url"]
    if not url.startswith("RSAPI://"):
        return "skip", row, "not RSAPI"

    params = parse_rsapi(url)
    fy_short = FY_MAP.get(row["fy"], row["fy"])
    dest_dir = BASE_DIR / fy_short / row["quarter"] / row["nl_form"]
    dest_dir.mkdir(parents=True, exist_ok=True)

    fname = safe_filename(params["formNumber"], params["year"], params["period"])
    dest = dest_dir / fname

    if dest.exists() and dest.stat().st_size > 200:
        return "skip", row, "already exists"

    try:
        payload = json.dumps(params).encode()
        req = urllib.request.Request(
            API_URL,
            data=payload,
            headers={"Content-Type": "application/json"},
        )
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = json.loads(resp.read())

        if data.get("message") != "Data Fetched Successfully":
            return "fail", row, f"API: {data.get('message', 'unknown')}"

        items = data.get("dataList", [])
        if not items:
            return "fail", row, "API returned empty dataList"

        pdf_bytes = base64.b64decode(items[0]["file"])
        if not pdf_bytes.startswith(b"%PDF"):
            return "fail", row, "response is not a PDF"

        dest.write_bytes(pdf_bytes)
        return "ok", row, None

    except Exception as e:
        dest.unlink(missing_ok=True)
        return "fail", row, str(e)


def main():
    with open(CSV_PATH) as f:
        rows = [r for r in csv.DictReader(f) if r["pdf_url"].startswith("RSAPI://")]

    print(f"Royal Sundaram RSAPI rows: {len(rows)}")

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
        print(f"\n{len(failures)} failures → failed_rs.csv")

    print(f"\nDone — ok: {counts['ok']}  skip: {counts['skip']}  fail: {counts['fail']}")


if __name__ == "__main__":
    main()
