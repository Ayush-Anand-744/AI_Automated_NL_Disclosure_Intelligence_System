"""
pipeline.py — Config-driven NL-16 Miscellaneous Assets extraction pipeline.

Usage:
  python3 pipeline.py                          # incremental (default)
  python3 pipeline.py --force                  # re-extract everything
  python3 pipeline.py --force-company bgil sbi
  python3 pipeline.py --quarter Q1 Q3          # override config quarters
  python3 pipeline.py --dry-run                # show what would run, don't extract
  python3 pipeline.py --skip-consolidated      # ignore consolidated PDFs this run
"""

import argparse
import logging
import os
import sys
import yaml
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import nl16_extractor as _nl16

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-5s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extraction_config.yaml")


# ---------------------------------------------------------------------------
# Config helpers
# ---------------------------------------------------------------------------

def load_config(config_path: str) -> dict:
    if not os.path.exists(config_path):
        raise FileNotFoundError(
            f"Config file not found: {config_path}\n"
            f"Expected at: {config_path}"
        )
    with open(config_path, "r", encoding="utf-8") as f:
        loaded = yaml.safe_load(f) or {}
    # Merge with NL16 defaults so missing keys don't break the pipeline
    cfg = dict(_nl16.PIPELINE_CONFIG_DEFAULTS)
    cfg.update(loaded)
    return cfg


def validate_config(config: dict) -> None:
    if not str(config.get("base_path", "")).strip():
        raise ValueError(
            "base_path is not set in extraction_config.yaml\n"
            "Set it to the folder containing your FY* subfolders."
        )
    if not str(config.get("master_sheet_path", "")).strip():
        raise ValueError(
            "master_sheet_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the output Excel file."
        )
    if not str(config.get("processed_log_path", "")).strip():
        raise ValueError(
            "processed_log_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the processed log JSON file."
        )


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="NL-16 Config-Driven Extraction Pipeline")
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
        logger.info(f"Using config from {args.config}")
        logger.info(f"base_path = {config.get('base_path')}")
        validate_config(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    # Apply CLI overrides
    if args.quarter:
        config["quarters"] = args.quarter
    if args.skip_consolidated:
        config["consolidated_mode"] = "skip"

    force_company = None
    if args.force_company:
        force_company = [
            _nl16._canonical_company_key(k)
            for k in args.force_company
            if _nl16._canonical_company_key(k)
        ]

    # --- Dry run: scan only ---
    if args.dry_run:
        logger.info("Scanning folder structure (dry-run)...")
        try:
            scan_results = _nl16.scan_nl16_pipeline(config)
        except (FileNotFoundError, ValueError) as e:
            logger.error(str(e))
            sys.exit(1)

        log_data = _nl16.load_processed_log(config["processed_log_path"])
        to_process = _nl16.filter_unprocessed_nl16(
            scan_results, log_data,
            force=args.force,
            force_company=force_company,
        )

        print("\n" + "=" * 60)
        print("DRY RUN — Summary of files to be processed:")
        print("=" * 60)

        ind = [r for r in to_process if r.source_type == "direct"]
        con = [r for r in to_process if r.source_type == "consolidated"]

        print(f"\nINDIVIDUAL ({len(ind)} files):")
        for r in sorted(ind, key=lambda x: x.company_key):
            name, code, *_ = _nl16.get_company_meta(r.company_key)
            print(f"  - {(name or r.company_key):30s}  [{r.quarter}]  {r.fiscal_year}")

        print(f"\nCONSOLIDATED ({len(con)} files):")
        for r in sorted(con, key=lambda x: x.company_key):
            name, code, *_ = _nl16.get_company_meta(r.company_key)
            print(f"  - {(name or r.company_key):30s}  [{r.quarter}]  {r.fiscal_year}")

        print(f"\nTotal files to process: {len(to_process)}")
        print("=" * 60)
        sys.exit(0)

    # --- Run pipeline ---
    logger.info("Starting NL-16 extraction pipeline...")
    try:
        result = _nl16.run_nl16_pipeline(
            config=config,
            force=args.force,
            force_company=force_company,
            dry_run=False,
            skip_consolidated=args.skip_consolidated,
        )
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    # --- Summary ---
    stats = result.get("stats", {})
    errors = result.get("errors", [])

    logger.info("=" * 60)
    logger.info("Pipeline complete.")
    logger.info(f"  Files found:     {stats.get('files_found', 0)}")
    logger.info(f"  Files to process:{stats.get('files_to_process', 0)}")
    logger.info(f"  Succeeded:       {stats.get('files_succeeded', 0)}")
    logger.info(f"  Failed:          {stats.get('files_failed', 0)}")

    if errors:
        logger.info("  Errors:")
        for err in errors:
            logger.info(f"    {err}")

    master_path = config.get("master_sheet_path", "")
    if master_path and Path(master_path).exists():
        logger.info(f"  Master workbook: {master_path}")

    processed_log = config.get("processed_log_path", "")
    if processed_log and Path(processed_log).exists():
        logger.info(f"  Processed log:   {processed_log}")


if __name__ == "__main__":
    main()
