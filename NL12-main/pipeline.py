"""
pipeline.py — Config-driven NL-12 Investment Schedule extraction pipeline.

Usage:
  python3 pipeline.py                          # incremental (default)
  python3 pipeline.py --force                  # re-extract everything
  python3 pipeline.py --force-company bgil sbi
  python3 pipeline.py --quarter Q1 Q3          # override config quarters
  python3 pipeline.py --dry-run                # show what would run, don't extract
  python3 pipeline.py --skip-consolidated      # ignore consolidated PDFs this run
"""

import argparse
import hashlib
import logging
import os
import sys
import yaml
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import logging as _logging
_st_log = _logging.getLogger("streamlit")
_st_level = _st_log.level
_st_log.setLevel(_logging.ERROR)
import nl12_formatter as _nl12
_st_log.setLevel(_st_level)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-5s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extraction_config.yaml")


@dataclass
class ScanResult:
    pdf_path: str
    fname: str
    company_key: str
    quarter: str
    fiscal_year: str
    year: int
    source_type: str  # "direct" or "consolidated"
    file_hash: str
    year_code: str = ""


def _file_hash(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _resolve_quarters(quarters_config) -> List[str]:
    if quarters_config in ("all", ["all"]):
        return ["Q1", "Q2", "Q3", "Q4"]
    if isinstance(quarters_config, list):
        return [str(q).strip() for q in quarters_config]
    return ["Q1", "Q2", "Q3", "Q4"]


def scan(config: Dict[str, Any]) -> Tuple[List[ScanResult], List[str], List[str]]:
    base_path = config.get("base_path", "").strip()
    fiscal_years = config.get("fiscal_years", [])
    quarters = _resolve_quarters(config.get("quarters", "all"))

    if not base_path:
        raise ValueError("base_path is not set in extraction_config.yaml")
    if not os.path.exists(base_path):
        raise FileNotFoundError(f"base_path does not exist: {base_path}")

    results: List[ScanResult] = []
    unrecognized: List[str] = []
    redundant: List[str] = []

    for fy in fiscal_years:
        fy_path = os.path.join(base_path, str(fy))
        if not os.path.isdir(fy_path):
            logger.warning(f"Fiscal year folder not found, skipping: {fy_path}")
            continue

        try:
            year = int(str(fy).replace("FY", ""))
        except ValueError:
            year = 2025
        year_code = _nl12._fy_to_year_code_nl12(str(fy))

        for quarter in quarters:
            q_path = os.path.join(fy_path, quarter)
            if not os.path.isdir(q_path):
                continue

            direct_companies: set = set()

            # --- Scan NL12/ subfolder (individual files) ---
            for direct_name in ["NL-12", "NL12"]:
                direct_path = os.path.join(q_path, direct_name)
                if not os.path.isdir(direct_path):
                    continue
                for fname in sorted(os.listdir(direct_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl12.detect_company_from_filename(fname)
                    if company_key:
                        pdf_path = os.path.abspath(os.path.join(direct_path, fname))
                        results.append(ScanResult(
                            pdf_path=pdf_path,
                            fname=fname,
                            company_key=company_key,
                            quarter=quarter,
                            fiscal_year=str(fy),
                            year=year,
                            source_type="direct",
                            file_hash=_file_hash(pdf_path),
                            year_code=year_code,
                        ))
                        direct_companies.add(company_key)
                    else:
                        unrecognized.append(
                            os.path.abspath(os.path.join(direct_path, fname))
                        )

            # --- Scan Consolidated/ subfolder ---
            consol_path = os.path.join(q_path, "Consolidated")
            if config.get("consolidated_mode", "dynamic") != "skip" and os.path.isdir(consol_path):
                for fname in sorted(os.listdir(consol_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl12.detect_company_from_filename(fname)
                    if company_key is None:
                        unrecognized.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    if company_key in direct_companies:
                        redundant.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    pdf_path = os.path.abspath(os.path.join(consol_path, fname))
                    results.append(ScanResult(
                        pdf_path=pdf_path,
                        fname=fname,
                        company_key=company_key,
                        quarter=quarter,
                        fiscal_year=str(fy),
                        year=year,
                        source_type="consolidated",
                        file_hash=_file_hash(pdf_path),
                        year_code=year_code,
                    ))

    logger.info(
        f"Scan complete: {len(results)} detected, "
        f"{len(unrecognized)} unrecognized, {len(redundant)} redundant"
    )
    return results, unrecognized, redundant


def filter_unprocessed(
    scan_results: List[ScanResult],
    log: dict,
    force: bool = False,
    force_company: Optional[List[str]] = None,
) -> List[ScanResult]:
    if force:
        return list(scan_results)

    out = []
    processed = log.get("processed", {})
    for r in scan_results:
        if force_company:
            if r.company_key in force_company:
                out.append(r)
            continue
        prev = processed.get(r.pdf_path)
        already_done = (
            prev and
            prev.get("file_hash") == r.file_hash and
            prev.get("quarter") == r.quarter and
            prev.get("fiscal_year") == r.fiscal_year
        )
        if not already_done:
            out.append(r)

    return out


def load_config(config_path: str) -> dict:
    if not os.path.exists(config_path):
        raise FileNotFoundError(
            f"Config file not found: {config_path}\n"
            f"Expected at: {config_path}"
        )
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def validate_config(config: dict) -> None:
    if not config.get("base_path", "").strip():
        raise ValueError(
            "base_path is not set in extraction_config.yaml\n"
            "Set it to the folder containing your FY* subfolders."
        )
    if not config.get("master_sheet_path", "").strip():
        raise ValueError(
            "master_sheet_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the output Excel file."
        )
    if not config.get("processed_log_path", "").strip():
        raise ValueError(
            "processed_log_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the processed log JSON file."
        )


def main():
    parser = argparse.ArgumentParser(description="NL-12 Config-Driven Extraction Pipeline")
    parser.add_argument("--force", action="store_true",
                        help="Re-extract all files regardless of processed log")
    parser.add_argument("--force-company", nargs="+", default=None,
                        help="Re-extract only these company keys across all quarters")
    parser.add_argument("--quarter", nargs="+", default=None,
                        help="Override config quarters e.g. --quarter Q1 Q3")
    parser.add_argument("--dry-run", action="store_true",
                        help="Show what would be extracted without running")
    parser.add_argument("--skip-consolidated", action="store_true",
                        help="Ignore consolidated PDFs this run")
    parser.add_argument("--config", type=str, default=CONFIG_PATH,
                        help="Path to config file (default: extraction_config.yaml)")
    args = parser.parse_args()

    # --- Load and validate config ---
    try:
        config = load_config(args.config)
        print(f"DEBUG: Using config from {args.config}")
        print(f"DEBUG: base_path is {config.get('base_path')}")
        validate_config(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    # Apply CLI overrides
    if args.quarter:
        config["quarters"] = args.quarter
    if args.skip_consolidated:
        config["consolidated_mode"] = "skip"

    if args.force_company:
        args.force_company = [_nl12._canonical_company_key(k) for k in args.force_company
                              if _nl12._canonical_company_key(k)]

    # --- Scan for PDFs ---
    logger.info("Scanning folder structure...")
    try:
        scan_results, unrecognized, redundant = scan(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    if not scan_results:
        logger.info("No PDFs found matching the config. Check base_path and fiscal_years.")
        sys.exit(0)

    # --- Reconstruct & Filter ---
    log_path = config["processed_log_path"]
    log = _nl12.load_processed_log(log_path)
    to_process, cached_results = _nl12.reconstruct_results_from_log(
        scan_results, log,
        force=args.force,
        force_company=args.force_company,
    )

    master_path = config["master_sheet_path"]
    if not to_process and Path(master_path).exists():
        logger.info("All files are up-to-date and master sheet exists. Nothing to extract.")
        logger.info("Use --force to re-extract everything.")
        sys.exit(0)

    # --- Dry run ---
    if args.dry_run:
        ind_map = defaultdict(set)
        con_map = defaultdict(set)

        for r in to_process:
            meta = _nl12.get_company_meta(r.company_key)
            display_name = (meta[0] or r.company_key.replace("_", " ").title())
            if r.source_type == "direct":
                ind_map[display_name].add(r.quarter)
            else:
                con_map[display_name].add(r.quarter)

        print("\n" + "=" * 60)
        print("DRY RUN — Summary of files to be processed:")
        print("=" * 60)

        print(f"\nINDIVIDUAL ({len(ind_map)} companies):")
        for name in sorted(ind_map.keys()):
            qs = ", ".join(sorted(list(ind_map[name])))
            print(f"  - {name:25s} ({qs})")

        print(f"\nCONSOLIDATED ({len(con_map)} companies):")
        for name in sorted(con_map.keys()):
            qs = ", ".join(sorted(list(con_map[name])))
            print(f"  - {name:25s} ({qs})")

        if unrecognized:
            print(f"\nUNDETECTED FILES ({len(unrecognized)}):")
            for path in sorted(unrecognized):
                print(f"  [!] {os.path.basename(path)}  ({path})")

        if redundant:
            print(f"\nREDUNDANT CONSOLIDATED FILES (SKIPPED) ({len(redundant)}):")
            for path in sorted(redundant):
                print(f"  [-] {os.path.basename(path)}  (Direct file already exists)")

        print("\n" + "=" * 60)
        sys.exit(0)

    # --- Extract ---
    consol_mode = config.get("consolidated_mode", "dynamic")

    succeeded = 0
    failed = 0
    failed_files = []
    results = []

    for scan_result in to_process:
        logger.info(
            f"Extracting [{scan_result.source_type}] {scan_result.company_key} "
            f"{scan_result.fiscal_year} {scan_result.quarter}"
        )

        try:
            with open(scan_result.pdf_path, "rb") as f:
                pdf_bytes = f.read()

            if scan_result.source_type == "consolidated" and consol_mode == "skip":
                logger.info("  Skipped (consolidated_mode=skip)")
                continue

            current_date = _nl12.build_quarter_info_date(scan_result.quarter, scan_result.year)
            prev_date    = _nl12.build_prev_quarter_info_date(scan_result.quarter, scan_result.year)

            nl12_data = _nl12.extract_nl12_from_pdf(
                pdf_bytes, current_date, prev_date, scan_result.company_key
            )

            company_name, company_code, sector, industry_competitors, gi_companies_type = \
                _nl12.get_company_meta(scan_result.company_key)

            # Determine year_info from folder structure
            inferred = _nl12.infer_period_from_input_folder(scan_result.pdf_path)
            year_info = inferred[2] if inferred else (
                "Previous Year" if scan_result.quarter == "Q4" else "Current Year"
            )

            record = {
                "filename":             scan_result.fname,
                "source_pdf":           scan_result.pdf_path,
                "nl12_data":            nl12_data,
                "company_name":         company_name,
                "company_code":         company_code,
                "company_key":          scan_result.company_key,
                "quarter":              scan_result.quarter,
                "current_date":         current_date,
                "prev_date":            prev_date,
                "year":                 scan_result.year,
                "year_info":            year_info,
                "sector":               sector,
                "industry_competitors": industry_competitors,
                "gi_companies_type":    gi_companies_type,
            }
            results.append(record)

            # Update processed log
            _nl12.update_processed_log(log, scan_result, record=record)
            _nl12.save_processed_log(log_path, log)

            succeeded += 1
            logger.info(f"  Done: {scan_result.company_key} ({company_name})")

        except Exception as e:
            logger.error(f"  Failed: {scan_result.company_key} — {e}", exc_info=True)
            failed += 1
            failed_files.append((scan_result.pdf_path, str(e)))

    # --- Write output workbook ---
    all_results = cached_results + results
    if all_results:
        Path(master_path).parent.mkdir(parents=True, exist_ok=True)

        stats = {
            "files_processed": succeeded + failed,
            "files_succeeded": succeeded,
            "files_failed":    failed,
        }

        logger.info(f"Writing master workbook to {master_path}")
        consolidated_buf = _nl12.build_consolidated_nl12_excel(all_results, stats=stats)
        Path(master_path).write_bytes(consolidated_buf.getvalue())
        logger.info(f"Saved: {master_path}")

        # Run validations and append validation sheets
        import io
        report_csv_path = str(Path(master_path).with_name("NL12_validation_report.csv"))
        validation_rows = _nl12.run_nl12_validations(all_results)
        _nl12.write_nl12_validation_report_csv(validation_rows, report_csv_path)
        _nl12.append_nl12_validation_sheets_from_csv(master_path, report_csv_path, stats=stats)
        logger.info(f"Validation report: {report_csv_path} ({len(validation_rows)} rows)")

        # Write individual ZIP
        import zipfile
        zip_path = str(Path(master_path).with_name(
            Path(master_path).stem + "_individual.zip"
        ))
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in all_results:
                one = _nl12.build_single_nl12_excel(
                    r["nl12_data"], r["company_name"], r["company_code"],
                    r["quarter"], r["current_date"], r["prev_date"],
                    r["year"], r["year_info"],
                    r["sector"], r["industry_competitors"], r["gi_companies_type"],
                )
                zf.writestr(
                    f"NL12_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx",
                    one.getvalue(),
                )
        logger.info(f"Individual workbooks ZIP: {zip_path}")

    # --- Summary ---
    logger.info("=" * 60)
    logger.info("Pipeline complete.")
    logger.info(f"  Succeeded: {succeeded}")
    logger.info(f"  Failed:    {failed}")
    if failed_files:
        logger.info("  Failed files:")
        for path, reason in failed_files:
            logger.info(f"    {path} — {reason}")


if __name__ == "__main__":
    main()
