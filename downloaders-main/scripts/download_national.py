#!/usr/bin/env python3
"""
National Insurance ZIP Downloader
Downloads quarterly ZIP files, extracts individual NL PDFs,
merges multi-part forms (e.g. NL-20 has 2 tables → 1 PDF),
saves to outputs/FY/Q/NL{N}/, and appends rows to data/individual_links.csv.
"""

import csv
import io
import re
import os
import subprocess
import tempfile
import zipfile
from pathlib import Path

from pypdf import PdfWriter, PdfReader

BASE_DIR = Path(__file__).parent.parent / "outputs"
CONSOLIDATED_CSV = Path(__file__).parent.parent / "data" / "consolidated_links.csv"
MASTER_CSV = Path(__file__).parent.parent / "data" / "individual_links.csv"

FY_MAP = {"FY2324": "FY24", "FY2425": "FY25", "FY2526": "FY26"}

COMPANY_NAME = "National Insurance Company"

NL_RE = re.compile(r"^NL[-\s]?(\d+)", re.IGNORECASE)


def extract_nl_number(filename):
    """Return integer NL form number from a filename like 'NL-20 SEGMENTAL.pdf'."""
    m = NL_RE.match(filename)
    return int(m.group(1)) if m else None


def merge_pdfs(pdf_bytes_list):
    """Merge a list of PDF byte strings into one; return merged bytes."""
    writer = PdfWriter()
    for b in pdf_bytes_list:
        reader = PdfReader(io.BytesIO(b))
        for page in reader.pages:
            writer.add_page(page)
    buf = io.BytesIO()
    writer.write(buf)
    return buf.getvalue()


def process_zip(row):
    fy = row["fy"]
    quarter = row["quarter"]
    zip_url = row["zip_url"]
    fy_short = FY_MAP.get(fy, fy)

    print(f"  Downloading {fy_short} {quarter} ZIP …", flush=True)

    zip_bytes = None
    for attempt in range(3):
        try:
            with tempfile.NamedTemporaryFile(suffix=".zip", delete=False) as tmp:
                tmp_path = tmp.name
            result = subprocess.run(
                ["curl", "-sL", "--max-time", "300", "-A", "Mozilla/5.0",
                 "-o", tmp_path, zip_url],
                capture_output=True,
            )
            if result.returncode != 0:
                raise RuntimeError(result.stderr.decode().strip() or "curl failed")
            with open(tmp_path, "rb") as f:
                zip_bytes = f.read()
            os.unlink(tmp_path)
            # Validate it's actually a ZIP
            if not zip_bytes[:4] == b"PK\x03\x04":
                raise ValueError(f"not a ZIP (got {zip_bytes[:20]!r})")
            break
        except Exception as e:
            print(f"    attempt {attempt+1} failed: {e}", flush=True)
            zip_bytes = None
    if zip_bytes is None:
        print(f"    FAILED to download ZIP after 3 attempts")
        return [], "failed"

    # Group PDF bytes by NL number; preserve part order by insertion order
    nl_parts: dict[int, list[tuple[str, bytes]]] = {}

    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        for entry in sorted(zf.namelist()):
            name = Path(entry).name
            if not name.lower().endswith(".pdf"):
                continue
            nl_num = extract_nl_number(name)
            if nl_num is None:
                print(f"    SKIP (no NL#): {name}")
                continue
            data = zf.read(entry)
            nl_parts.setdefault(nl_num, []).append((name, data))

    master_rows = []
    saved = 0

    for nl_num, parts in sorted(nl_parts.items()):
        dest_dir = BASE_DIR / fy_short / quarter / f"NL{nl_num}"
        dest_dir.mkdir(parents=True, exist_ok=True)

        if len(parts) == 1:
            orig_name, pdf_bytes = parts[0]
            safe_name = re.sub(r"[^\w\-_. ]", "_", orig_name)
            out_name = f"NationalInsurance_{safe_name}"
            (dest_dir / out_name).write_bytes(pdf_bytes)
        else:
            # Multiple parts (e.g. NL-20 has 2 tables) → merge into one PDF
            part_names = [p[0] for p in parts]
            print(f"    NL{nl_num}: merging {len(parts)} parts → {part_names}")
            merged = merge_pdfs([p[1] for p in parts])
            out_name = f"NationalInsurance_NL{nl_num}_merged.pdf"
            (dest_dir / out_name).write_bytes(merged)

        master_rows.append({
            "nl_form": f"NL{nl_num}",
            "fy": fy,
            "quarter": quarter,
            "company_name": COMPANY_NAME,
            "pdf_url": zip_url,
        })
        saved += 1

    print(f"    {fy_short} {quarter}: {saved} NL forms saved")
    return master_rows, "downloaded"


def main():
    with open(CONSOLIDATED_CSV, newline="") as f:
        rows = list(csv.DictReader(f))

    all_master_rows = []
    updated_rows = []

    for row in rows:
        if row["company_key"] != "NationalInsurance":
            updated_rows.append(row)
            continue
        if row["status"] == "downloaded":
            print(f"  {row['fy']} {row['quarter']}: already downloaded, skipping")
            updated_rows.append(row)
            continue

        master_rows, new_status = process_zip(row)
        all_master_rows.extend(master_rows)
        updated_rows.append({**row, "status": new_status})

    # Append new rows to master CSV (deduplicate by nl_form+fy+quarter+company_name)
    existing_keys = set()
    with open(MASTER_CSV, newline="") as f:
        for r in csv.DictReader(f):
            if r["company_name"] == COMPANY_NAME:
                existing_keys.add((r["nl_form"], r["fy"], r["quarter"]))

    new_rows = [
        r for r in all_master_rows
        if (r["nl_form"], r["fy"], r["quarter"]) not in existing_keys
    ]

    if new_rows:
        with open(MASTER_CSV, "a", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["nl_form", "fy", "quarter", "company_name", "pdf_url"])
            w.writerows(new_rows)
        print(f"\nAppended {len(new_rows)} rows to BajajGeneral_links.csv")

    # Rewrite consolidated_links.csv with updated statuses
    with open(CONSOLIDATED_CSV, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["company_key", "company_name", "fy", "quarter", "zip_url", "status"])
        w.writeheader()
        w.writerows(updated_rows)

    print("Done.")


if __name__ == "__main__":
    main()
