import sys
from pathlib import Path
import json

import pdfplumber

ROOT = Path(__file__).resolve().parent
PKG = ROOT / "NL_Disclosure_AI_Agent" / "NL_Disclosure_AI_Agent"
sys.path.insert(0, str(PKG))

from extractors import zNL_16_formatter_NEW_3 as nl16

INPUT_DIR = Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3")
MAX_PAGES = 2
OUTPUT_JSON = Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\tmp_infer_nl16_rules.json")


def _calc_without(row, keys):
    vals = []
    for k in keys:
        v = nl16._to_calc_number(row[nl16.INDEX_BY_KEY[k]])
        if v is not None:
            vals.append(v)
    return sum(vals) if vals else None


def _net_agents_total(row):
    total_idx = nl16.INDEX_BY_KEY["oa_agents_balances_total"]
    if row[total_idx] is not None:
        return
    agents = nl16._to_calc_number(row[nl16.INDEX_BY_KEY["oa_agents_balances"]])
    less = nl16._to_calc_number(row[nl16.INDEX_BY_KEY["oa_agents_balances_less_prov"]])
    if agents is not None and less is not None:
        row[total_idx] = agents - less


def _extract_text_lines_limited(pdf_path):
    lines = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for i, page in enumerate(pdf.pages[:MAX_PAGES]):
            text = page.extract_text() or ""
            for ln in text.splitlines():
                ln = ln.strip()
                if ln:
                    lines.append(ln)
    return lines


def _collect_raw_from_text(pdf_path):
    pdf_bytes = pdf_path.read_bytes()
    meta = nl16.extract_nl16_meta(pdf_bytes, filename=pdf_path.name, company_key="")
    data = nl16._empty_nl16_data()
    data["meta"] = meta
    pages = _extract_text_lines_limited(pdf_path)
    data["meta"]["signals"] = nl16._scan_extraction_signals(pages, tables=[])

    record_verification = len(data["extras"].get("verification_lines", [])) < 3
    text_data = nl16._parse_from_text_lines(
        pages,
        nl16.build_quarter_info_date("Q3", 2026),
        nl16.build_prev_quarter_info_date("Q3", 2026),
        company_key=meta["company_key"],
        record_verification=record_verification,
    )
    data = nl16._merge_data(data, text_data)
    data = nl16._apply_adv_gst_from_text_lines(pages, data)
    data = nl16._remove_gst_from_adv_others(data)
    return data


def _choose_formula(exp_others, exp_total, without):
    if exp_total is None or without is None:
        return None
    if exp_others is not None:
        a = abs(exp_others - (exp_total - without))
        b = abs(exp_others - (without - exp_total))
        return "total_minus_without" if a <= b else "without_minus_total"
    if exp_total < without:
        return "without_minus_total"
    return "total_minus_without"


def main():
    adv_rules = {}
    oa_rules = {}
    skipped = []
    for pdf in sorted(INPUT_DIR.glob("*.pdf")):
        try:
            data = _collect_raw_from_text(pdf)
        except Exception:
            skipped.append(str(pdf))
            continue
        key = data.get("meta", {}).get("company_key") or ""
        if not key:
            continue
        adv_votes = []
        oa_votes = []
        for fr in range(2):
            row = data["rows"][fr]
            _net_agents_total(row)

            adv_without = _calc_without(row, nl16.ADV_WITHOUT_OTHERS_KEYS)
            adv_total = nl16._to_calc_number(row[nl16.INDEX_BY_KEY["adv_total"]])
            adv_others = nl16._to_calc_number(row[nl16.INDEX_BY_KEY["adv_others_total"]])
            adv_choice = _choose_formula(adv_others, adv_total, adv_without)
            if adv_choice:
                adv_votes.append(adv_choice)

            oa_keys = nl16.KSHEMA_OA_WITHOUT_OTHERS_KEYS if key == "kshema" else nl16.OA_WITHOUT_OTHERS_KEYS
            oa_without = _calc_without(row, oa_keys)
            oa_total = nl16._to_calc_number(row[nl16.INDEX_BY_KEY["oa_total"]])
            oa_others = nl16._to_calc_number(row[nl16.INDEX_BY_KEY["oa_others_total"]])
            oa_choice = _choose_formula(oa_others, oa_total, oa_without)
            if oa_choice:
                oa_votes.append(oa_choice)

        adv_rules[key] = max(set(adv_votes), key=adv_votes.count) if adv_votes else "unknown"
        oa_rules[key] = max(set(oa_votes), key=oa_votes.count) if oa_votes else "unknown"

    OUTPUT_JSON.write_text(json.dumps({
        "advances": adv_rules,
        "other_assets": oa_rules,
        "skipped": skipped,
    }, indent=2))
    print("WROTE", str(OUTPUT_JSON))


if __name__ == "__main__":
    main()
