#!/usr/bin/env python3
"""
Renames all PDFs in outputs/ to standard format:
  Individual NL forms:  NL{N}_Q{N}_FY{XX}_{CompanyKey}.pdf
  Consolidated:         Consolidated_Q{N}_FY{XX}_{CompanyKey}.pdf

Also deletes old URL-named duplicates in Consolidated/ folders.
"""

import re
from pathlib import Path

BASE_DIR = Path(__file__).parent.parent / "outputs"

# Maps uppercase filename prefix → clean company key
CONSOL_PREFIX_MAP = {
    "ACKO":              "Acko",
    "ADITYA_BIRLA":      "AdityaBirla",
    "AICOF":             "AIC",
    "CARE_HEALTH":       "CareHealth",
    "CHOLA":             "CholaMandalam",
    "ECGC":              "ECGC",
    "GALAXY_HEALTH":     "GalaxyHealth",
    "GENERALI_CENTRAL":  "FutureGenerali",
    "IFFCO_TOKIO":       "IffcoTokio",
    "INDUSIND_RELIANCE": "IndusindGeneral",
    "LIBERTY":           "LibertyGeneral",
    "MAGMA":             "MagmaGeneral",
    "MANIPAL_CIGNA":     "ManipalCigna",
    "NARAYANA_HEALTH":   "NarayanaHealth",
    "NAVI":              "NaviGeneral",
    "NEWINDIA":          "NewIndia",
    "NIVABUPA":          "NivaBupa",
    "SBI":               "SBIGeneral",
    "SHRIRAM":           "ShriramGeneral",
    "STAR_HEALTH":       "StarHealth",
}

# Known individual company prefixes (used as-is)
INDIVIDUAL_PREFIXES = {
    "BajajGeneral", "GoDigit", "HDFCErgo", "ICICILombard", "Kshema",
    "NationalInsurance", "OrientalInsurance", "RahejaQBE", "RoyalSundaram",
    "TataAIG", "UnitedIndia", "UniversalSompo", "Zuno", "ZurichKotak",
}


def match_consol_company(filename):
    """Match ACKO_CONSOLIDATED.pdf or STAR_HEALTH_CONSOLIDATED_Q1_2025-2026.pdf → company key."""
    stem = filename.upper().replace(".PDF", "")
    for prefix in sorted(CONSOL_PREFIX_MAP, key=len, reverse=True):
        if stem.startswith(prefix) and ("_CONSOLIDATED" in stem or stem == prefix):
            return CONSOL_PREFIX_MAP[prefix]
    return None


def is_github_file(filename):
    return "_CONSOLIDATED" in filename.upper()


def rename_all(dry_run=False):
    renamed = deleted = skipped = errors = 0

    for fy_dir in sorted(BASE_DIR.iterdir()):
        if not fy_dir.is_dir() or not fy_dir.name.startswith("FY"):
            continue
        fy = fy_dir.name  # e.g. FY24

        for q_dir in sorted(fy_dir.iterdir()):
            if not q_dir.is_dir() or not q_dir.name.startswith("Q"):
                continue
            quarter = q_dir.name  # e.g. Q1

            for form_dir in sorted(q_dir.iterdir()):
                if not form_dir.is_dir():
                    continue
                folder = form_dir.name  # NL1, NL20, Consolidated

                if folder == "Consolidated":
                    # Step 1: delete non-GitHub files (old URL-named downloads)
                    for f in list(form_dir.glob("*.pdf")):
                        # skip files already in the correct format
                        if f.name.startswith("Consolidated_"):
                            continue
                        if not is_github_file(f.name):
                            print(f"  DEL  {f.relative_to(BASE_DIR)}")
                            if not dry_run:
                                f.unlink()
                            deleted += 1

                    # Step 2: rename GitHub files
                    for f in list(form_dir.glob("*.pdf")):
                        company = match_consol_company(f.name)
                        if company is None:
                            print(f"  SKIP (unknown company): {f.relative_to(BASE_DIR)}")
                            skipped += 1
                            continue
                        new_name = f"Consolidated_{quarter}_{fy}_{company}.pdf"
                        new_path = form_dir / new_name
                        if f.name == new_name:
                            continue
                        if new_path.exists():
                            print(f"  DEL dupe {f.name}")
                            if not dry_run:
                                f.unlink()
                            deleted += 1
                            continue
                        print(f"  {f.name}  →  {new_name}")
                        if not dry_run:
                            f.rename(new_path)
                        renamed += 1

                else:
                    # Individual NL form folder: NL1, NL20, etc.
                    nl_match = re.fullmatch(r"NL(\d+)", folder)
                    if nl_match is None:
                        continue
                    nl_num = nl_match.group(1)

                    for f in list(form_dir.glob("*.pdf")):
                        # Extract company from prefix before first underscore
                        company = f.name.split("_")[0]
                        if company not in INDIVIDUAL_PREFIXES:
                            print(f"  SKIP (unknown prefix '{company}'): {f.relative_to(BASE_DIR)}")
                            skipped += 1
                            continue
                        new_name = f"NL{nl_num}_{quarter}_{fy}_{company}.pdf"
                        new_path = form_dir / new_name
                        if f.name == new_name:
                            continue
                        if new_path.exists():
                            print(f"  CONFLICT: {new_path} already exists, skipping {f.name}")
                            errors += 1
                            continue
                        print(f"  {f.name}  →  {new_name}")
                        if not dry_run:
                            f.rename(new_path)
                        renamed += 1

    print(f"\n{'DRY RUN — ' if dry_run else ''}renamed: {renamed}  deleted: {deleted}  skipped: {skipped}  errors: {errors}")


if __name__ == "__main__":
    import sys
    dry = "--dry-run" in sys.argv
    rename_all(dry_run=dry)
