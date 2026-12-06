from pathlib import Path
from NL_Disclosure_AI_Agent.extractors import zNL_16_formatter_NEW as f

base = Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3")
files = ["NL_16_2025-2026_Q3_ECGC.pdf", "NL_16_2025-2026_Q3_SHRIRAM.pdf"]
cd = f.build_quarter_info_date("Q3", 2025)
pd = f.build_prev_quarter_info_date("Q3", 2025)

for fn in files:
    p = base / fn
    b = p.read_bytes()
    ck = f.detect_company(fn, b, str(p))
    d = f.extract_nl16_from_pdf(b, cd, pd, company_key=ck, filename=fn)
    print("\n=====", fn, "company_key=", ck, "=====")
    for fr, period in [(0, "CY"), (1, "PY")]:
        row = d["rows"][fr]
        vals = {
            "K": row[f.INDEX_BY_KEY["adv_reserve_deposits"]],
            "L": row[f.INDEX_BY_KEY["adv_application_money"]],
            "M": row[f.INDEX_BY_KEY["adv_prepayments"]],
            "N": row[f.INDEX_BY_KEY["adv_directors_officers"]],
            "O": row[f.INDEX_BY_KEY["adv_advance_tax_tds"]],
            "P": row[f.INDEX_BY_KEY["adv_gst_credit"]],
            "S": row[f.INDEX_BY_KEY["adv_total"]],
            "T": row[f.INDEX_BY_KEY["oa_income_accrued_on_investments"]],
            "U": row[f.INDEX_BY_KEY["oa_outstanding_premiums_total"]],
            "V": row[f.INDEX_BY_KEY["oa_outstanding_premiums_less_prov"]],
            "W": row[f.INDEX_BY_KEY["oa_agents_balances_total"]],
            "X": row[f.INDEX_BY_KEY["oa_agents_balances"]],
            "Y": row[f.INDEX_BY_KEY["oa_agents_balances_less_prov"]],
            "Z": row[f.INDEX_BY_KEY["oa_foreign_agencies_balances"]],
            "AA": row[f.INDEX_BY_KEY["oa_due_from_other_entities_total"]],
            "AB": row[f.INDEX_BY_KEY["oa_due_from_other_entities_less_prov"]],
            "AC": row[f.INDEX_BY_KEY["oa_investments_policyholders_fund"]],
            "AD": row[f.INDEX_BY_KEY["oa_interest_unclaimed_policyholders"]],
            "AE": row[f.INDEX_BY_KEY["oa_due_from_subsidiaries_holding"]],
            "AF": row[f.INDEX_BY_KEY["oa_investments_unclaimed_total"]],
            "AG": row[f.INDEX_BY_KEY["oa_investments_unclaimed_investments"]],
            "AH": row[f.INDEX_BY_KEY["oa_investment_income_unclaimed"]],
            "AI": row[f.INDEX_BY_KEY["oa_assets_unclaimed_policyholders"]],
            "AL": row[f.INDEX_BY_KEY["oa_recovery_bank_guarantee"]],
            "AM": row[f.INDEX_BY_KEY["oa_total"]],
        }
        print(period, vals)
    unmatched = [u for u in d.get("extras", {}).get("unmatched_lines", []) if (u.get("section") in {"adv", "oa"})]
    print("unmatched_count", len(unmatched))
    for u in unmatched[:40]:
        print("UNMATCHED", u)
