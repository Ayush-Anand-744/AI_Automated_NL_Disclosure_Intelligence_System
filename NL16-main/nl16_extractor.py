import argparse
import copy
import csv
import glob
import hashlib
import io
import json
import logging
import os
import re
import shutil
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import openpyxl
import pdfplumber

try:
    import yaml
except Exception:
    yaml = None

from dateutil import parser as dtparser
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


# ── defaults ──────────────────────────────────────────────────────────────────
PDF_INPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"

NL_CODE = "NL16"


# ── company registry ──────────────────────────────────────────────────────────
COMPANY_MAP = {
    "bajaj": ("BGIL", "00-BGIL", "Private Sector Insurers", "BGIL", "GI Company"),
    "bgil": ("BGIL", "00-BGIL", "Private Sector Insurers", "BGIL", "GI Company"),
    "icici": ("ICICILombard", "01-ICICILombard", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "lombard": ("ICICILombard", "01-ICICILombard", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "icicilombard": ("ICICILombard", "01-ICICILombard", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tata": ("TATAAIG", "02-TATAAIG", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tataaig": ("TATAAIG", "02-TATAAIG", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfc": ("HDFCERGO", "03-HDFCERGO", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfcergo": ("HDFCERGO", "03-HDFCERGO", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "digit": ("GODIGIT", "04-GODIGIT", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "godigit": ("GODIGIT", "04-GODIGIT", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbi": ("SBI", "05-SBI", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbigeneral": ("SBI", "05-SBI", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "star": ("STAR", "06-STAR", "SAHI", "Others", "Others"),
    "starhealth": ("STAR", "06-STAR", "SAHI", "Others", "Others"),
    "generali": ("GeneraliCentral", "07-GenraliCentral", "Private Sector Insurers", "Others", "GI Company"),
    "newindia": ("NEWINDIA", "08-NEWINDIA", "Public Sector Insurers", "Others", "GI Company"),
    "new india": ("NEWINDIA", "08-NEWINDIA", "Public Sector Insurers", "Others", "GI Company"),
    "oriental": ("ORIENTAL", "09-ORIENTAL", "Public Sector Insurers", "Others", "GI Company"),
    "indusind": ("INDUSIND", "10-INDUSIND", "Private Sector Insurers", "Others", "GI Company"),
    "nic": ("NIC", "11-NIC", "Public Sector Insurers", "Others", "GI Company"),
    "national": ("NIC", "11-NIC", "Public Sector Insurers", "Others", "GI Company"),
    "unitedindia": ("UNITEDINDIA", "12-UNITEDINDIA", "Public Sector Insurers", "Others", "GI Company"),
    "united india": ("UNITEDINDIA", "12-UNITEDINDIA", "Public Sector Insurers", "Others", "GI Company"),
    "care": ("CARE_HEALTH", "13-CARE_HEALTH", "SAHI", "Others", "Others"),
    "carehealth": ("CARE_HEALTH", "13-CARE_HEALTH", "SAHI", "Others", "Others"),
    "chola": ("CHOLA_MS", "14-CHOLA_MS", "Private Sector Insurers", "Others", "GI Company"),
    "cholams": ("CHOLA_MS", "14-CHOLA_MS", "Private Sector Insurers", "Others", "GI Company"),
    "nivabupa": ("NIVABUPA", "15-NIVABUPA", "SAHI", "Others", "Others"),
    "niva bupa": ("NIVABUPA", "15-NIVABUPA", "SAHI", "Others", "Others"),
    "iffco": ("IFFCOTokio", "16-IFFCOTokio", "Private Sector Insurers", "Others", "GI Company"),
    "iffcotokio": ("IFFCOTokio", "16-IFFCOTokio", "Private Sector Insurers", "Others", "GI Company"),
    "aditya": ("ADITYA_BIRLA", "17-ADITYA_BIRLA", "SAHI", "Others", "Others"),
    "adityabirla": ("ADITYA_BIRLA", "17-ADITYA_BIRLA", "SAHI", "Others", "Others"),
    "universal": ("UNIVERSAL_SOMPO", "18-UNIVERSAL_SOMPO", "Private Sector Insurers", "Others", "GI Company"),
    "royal": ("ROYAL_SUNDARAM", "19-ROYAL_SUNDARAM", "Private Sector Insurers", "Others", "GI Company"),
    "royalsundaram": ("ROYAL_SUNDARAM", "19-ROYAL_SUNDARAM", "Private Sector Insurers", "Others", "GI Company"),
    "magma": ("MAGMA_HDI", "20-MAGMA_HDI", "Private Sector Insurers", "Others", "GI Company"),
    "liberty": ("LIBERTY", "21-LIBERTY", "Private Sector Insurers", "Others", "GI Company"),
    "manipal": ("MANIPAL_CIGNA", "22-MANIPAL_CIGNA", "SAHI", "Others", "Others"),
    "manipalcigna": ("MANIPAL_CIGNA", "22-MANIPAL_CIGNA", "SAHI", "Others", "Others"),
    "kotak": ("KOTAK", "23-KOTAK", "Private Sector Insurers", "Others", "GI Company"),
    "zuno": ("ZUNO", "24-ZUNO", "Private Sector Insurers", "Others", "GI Company"),
    "raheja": ("RAHEJA_QBE", "25-RAHEJA_QBE", "Private Sector Insurers", "Others", "GI Company"),
    "aic": ("AICOF", "26-AICOF", "Specialized Insurers", "Others", "Others"),
    "aicof": ("AICOF", "26-AICOF", "Specialized Insurers", "Others", "Others"),
    "kshema": ("KSHEMA", "27-KSHEMA", "Private Sector Insurers", "Others", "GI Company"),
    "shriram": ("SHRIRAM", "28-SHRIRAM", "Private Sector Insurers", "Others", "GI Company"),
    "acko": ("ACKO", "29-ACKO", "Private Sector Insurers", "Others", "GI Company"),
    "ecgc": ("ECGC", "30-ECGC", "Specialized Insurers", "Others", "Others"),
    "future": ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others", "GI Company"),
    "futuregenerali": ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others", "GI Company"),
    "reliance": ("RELIANCE", "32-RELIANCE", "Private Sector Insurers", "Others", "GI Company"),
    "galaxy": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "galaxyhealth": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "galaxy health": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "navi": ("NAVI", "31-NAVI", "Private Sector Insurers", "Others", "GI Company"),
    "narayana": ("NARAYANA HEALTH", "33-NARAYANA HEALTH", "SAHI", "Others", "Others"),
    "narayanahealth": ("NARAYANA HEALTH", "33-NARAYANA HEALTH", "SAHI", "Others", "Others"),
    "narayana health": ("NARAYANA HEALTH", "33-NARAYANA HEALTH", "SAHI", "Others", "Others"),
}

PDF_TEXT_KEYWORDS = {
    "bajaj allianz": "bajaj",
    "bajaj": "bajaj",
    "bgil": "bgil",
    "icici lombard": "icici",
    "tata aig": "tata",
    "hdfc ergo": "hdfc",
    "go digit": "digit",
    "godigit": "digit",
    "sbi general": "sbi",
    "star health": "star",
    "future generali": "future",
    "generali": "generali",
    "new india": "newindia",
    "oriental": "oriental",
    "indusind": "indusind",
    "national insurance": "nic",
    "united india": "unitedindia",
    "care health": "care",
    "cholamandalam": "chola",
    "chola ms": "chola",
    "niva bupa": "nivabupa",
    "iffco tokio": "iffco",
    "aditya birla": "aditya",
    "universal sompo": "universal",
    "royal sundaram": "royal",
    "magma hdi": "magma",
    "liberty": "liberty",
    "manipal cigna": "manipal",
    "kotak": "kotak",
    "zuno": "zuno",
    "raheja qbe": "raheja",
    "kshema": "kshema",
    "shriram": "shriram",
    "acko": "acko",
    "ecgc": "ecgc",
    "reliance": "reliance",
    "galaxy health": "galaxy",
    "galaxyhealth": "galaxy",
    "agricultural insurance company": "aicof",
    "aicof": "aicof",
    "navi": "navi",
    "narayana health": "narayana",
    "narayanahealth": "narayana",
}

_COMPANY_KEY_ALIASES = {
    "new india": "newindia",
    "united india": "unitedindia",
    "niva bupa": "nivabupa",
    "iffco tokio": "iffco",
    "star health": "star",
    "tata aig": "tata",
    "hdfc ergo": "hdfc",
    "go digit": "digit",
    "raheja qbe": "raheja",
    "royal sundaram": "royal",
    "care health": "care",
    "chola ms": "chola",
    "manipal cigna": "manipal",
    "sbi general": "sbi",
    "galaxy health": "galaxy",
    "narayana health": "narayana",
}


def _canonical_company_key(key):
    if not key:
        return None
    k = str(key).strip().lower()
    if not k:
        return None
    k = _COMPANY_KEY_ALIASES.get(k, k)
    return k


def detect_company_from_filename(filename):
    name_clean = re.sub(r"[^a-z0-9 ]", " ", str(filename).lower())
    flat = re.sub(r"[^a-z0-9]", "", name_clean)
    for key in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        clean_key = re.sub(r"[^a-z0-9]", "", key)
        if clean_key in flat:
            return _canonical_company_key(key)
    return None


def detect_company_from_pdf_text(pdf_bytes):
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text_blob = " ".join((page.extract_text() or "").lower() for page in pdf.pages[:3])
    except Exception:
        return None
    for kw in sorted(PDF_TEXT_KEYWORDS.keys(), key=len, reverse=True):
        if kw in text_blob:
            return _canonical_company_key(PDF_TEXT_KEYWORDS[kw])
    return None


def detect_company_from_path_text(path_text):
    if not path_text:
        return None
    txt = re.sub(r"[^a-z0-9 ]", " ", str(path_text).lower())
    flat = re.sub(r"[^a-z0-9]", "", txt)
    for key in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        ck = re.sub(r"[^a-z0-9]", "", key)
        if ck in flat:
            return _canonical_company_key(key)
    return None


def detect_company(filename, pdf_bytes, file_path=""):
    return (
        detect_company_from_filename(filename)
        or detect_company_from_path_text(file_path)
        or detect_company_from_pdf_text(pdf_bytes)
    )


def get_company_meta(key):
    ck = _canonical_company_key(key)
    return COMPANY_MAP.get(ck, ("", "", "Private Sector Insurers", "Others", "GI Company"))


# ── schema constants ──────────────────────────────────────────────────────────
META_HEADERS = [
    "Company_Name", "Company", "NL", "Quarter", "Quarter_info", "Year", "Year_Info",
    "Sector", "Industry Competitors", "GI Company",
]

COL_DEFS = [
    (11, "adv_reserve_deposits",               "ADVANCES",     "Reserve deposits with ceding companies", None),
    (12, "adv_application_money",              "ADVANCES",     "Application money for investments", None),
    (13, "adv_prepayments",                    "ADVANCES",     "Prepayments", None),
    (14, "adv_directors_officers",             "ADVANCES",     "Advances to Directors/Officers", None),
    (15, "adv_advance_tax_tds",                "ADVANCES",     "Advance tax paid and taxes deducted at source", "(Net of Provision for taxation)"),
    (16, "adv_gst_credit",                     "ADVANCES",     "Goods and Service Tax Credit", None),
    (17, "adv_others_total",                   "ADVANCES",     "Others", "TOTAL"),
    (18, "adv_without_others_total",           "ADVANCES",     "Without Others", "TOTAL"),
    (19, "adv_total",                          "ADVANCES",     "TOTAL", None),
    (20, "oa_income_accrued_on_investments",   "OTHER ASSETS", "Income accured on Investments", None),
    (21, "oa_outstanding_premiums_total",      "OTHER ASSETS", "Outstanding Premiums", "TOTAL"),
    (22, "oa_outstanding_premiums_less_prov",  "OTHER ASSETS", "Outstanding Premiums", "Less: Provisions for (doubtful, if any) / (doubtful debts)"),
    (23, "oa_agents_balances_total",           "OTHER ASSETS", "Agent's Balances", "TOTAL"),
    (24, "oa_agents_balances",                 "OTHER ASSETS", "Agent's Balances", "Agent's Balances"),
    (25, "oa_agents_balances_less_prov",       "OTHER ASSETS", "Agent's Balances", "Less: Provisions for doubtful amounts"),
    (26, "oa_foreign_agencies_balances",       "OTHER ASSETS", "Foreign Agencies Balances", None),
    (27, "oa_due_from_other_entities_total",   "OTHER ASSETS", "Due from other entities carrying on insurance business (including reinsurers)", "TOTAL"),
    (28, "oa_due_from_other_entities_less_prov","OTHER ASSETS","Due from other entities carrying on insurance business (including reinsurers)", "Less: Provisions for (doubtful, if any) / (doubtful debts)"),
    (29, "oa_investments_policyholders_fund",  "OTHER ASSETS", "Investments pertaining to Policyholders Funds", None),
    (30, "oa_interest_unclaimed_policyholders","OTHER ASSETS", "Interest on Investment held for Unclaimed Amount of Policyholders", None),
    (31, "oa_due_from_subsidiaries_holding",   "OTHER ASSETS", "Due from subsidiaries/ holding", None),
    (32, "oa_investments_unclaimed_total",     "OTHER ASSETS", "Investments held for Unclaimed Amount of Policyholders", "TOTAL"),
    (33, "oa_investments_unclaimed_investments","OTHER ASSETS","Investments held for Unclaimed Amount of Policyholders", "Investments held for Unclaimed Amount of Policyholders"),
    (34, "oa_investment_income_unclaimed",     "OTHER ASSETS", "Investments held for Unclaimed Amount of Policyholders", "Add: Investment income accuring  on above"),
    (35, "oa_assets_unclaimed_policyholders",  "OTHER ASSETS", "Investments held for Unclaimed Amount of Policyholders", "Assets held for unclaimed amount of Policyholders"),
    (36, "oa_others_total",                    "OTHER ASSETS", "Others", "TOTAL"),
    (37, "oa_without_others_total",            "OTHER ASSETS", "Without Others", "TOTAL"),
    (38, "oa_recovery_bank_guarantee",         "OTHER ASSETS", "Recovery Against Bank Guarantee", None),
    (39, "oa_total",                           "OTHER ASSETS", "TOTAL", None),
    (40, "grand_total",                        "GRAND TOTAL",  "TOTAL (A + B)", None),
]

COLUMN_BY_KEY = {key: col for col, key, _, _, _ in COL_DEFS}
INDEX_BY_KEY = {key: idx for idx, (_, key, _, _, _) in enumerate(COL_DEFS)}
NUM_DATA_COLS = len(COL_DEFS)

ROW_META = [
    (0, True),
    (1, False),
]
PERIOD_IS_CURRENT = {0: True, 1: False}


# Global fold rules requested by the user
ADVANCES_FORCE_OTHERS_TITLES = {
    "advance to employees",
    "advances to employees",
    "mat credit entitlement",
    "investment sold pending settlement",
    "security deposits",
    "security deposit",
    "advance for expenses",
}
# Keep global OA fold rules minimal; company-specific folds are handled via COMPANY_OA_OTHERS_EXTRA.
OTHER_ASSETS_FORCE_OTHERS_TITLES = set()

COMPANY_ADV_OTHERS_EXTRA = {
    "sbi": {"security deposits"},
    "indusind": {"mat credit entitlement"},
    "navi": {"investment sold pending settlement"},
    "ecgc": {"advance for expenses"},
    "kshema": {"capital advances", "other short term advances", "other short-term advances"},
}
COMPANY_OA_OTHERS_EXTRA = {
    "ecgc": {
        "sundry debtors", "standard asset", "sub-standard asset", "sub standard asset",
        "doubtful asset", "amount recoverable from others", "sundry deposits",
        "ati participation on behalf of govt. of india", "ati participation on behalf of govt of india",
    },
    "manipal": {"unallocated premium", "refund payable premium", "refund payable - premium", "claims payable"},
    "manipalcigna": {"unallocated premium", "refund payable premium", "refund payable - premium", "claims payable"},
    "kshema": {"other deposits", "deposit under lien", "margin money deposits", "interest on fixed deposit receivable"},
}

SPECIAL_DIRECT_MAPS = {
    "aic": {
        "investment in fixed deposit with banks": "oa_investments_unclaimed_investments",
        "interest accrued but not due": "oa_investment_income_unclaimed",
    },
    "aicof": {
        "investment in fixed deposit with banks": "oa_investments_unclaimed_investments",
        "interest accrued but not due": "oa_investment_income_unclaimed",
    },
    "royal": {
        "unclaimed amount of policyholders assets": "oa_assets_unclaimed_policyholders",
        "unclaimed amount of policyholders - assets": "oa_assets_unclaimed_policyholders",
        "investment income accruing on unclaimed amount of policyholders": "oa_investment_income_unclaimed",
        "investment income accrued on unclaimed amount of policyholders": "oa_investment_income_unclaimed",
    },
    "royalsundaram": {
        "unclaimed amount of policyholders assets": "oa_assets_unclaimed_policyholders",
        "unclaimed amount of policyholders - assets": "oa_assets_unclaimed_policyholders",
        "investment income accruing on unclaimed amount of policyholders": "oa_investment_income_unclaimed",
        "investment income accrued on unclaimed amount of policyholders": "oa_investment_income_unclaimed",
    },
}


# ── helpers ───────────────────────────────────────────────────────────────────
def _normalise(text):
    text = "" if text is None else str(text)
    text = text.replace("\n", " ")
    text = re.sub(r"[^a-z0-9./()&' :,-]+", " ", text.lower())
    return re.sub(r"\s+", " ", text).strip()


def _normalise_keep_case(text):
    return re.sub(r"\s+", " ", str(text or "").replace("\n", " ")).strip()


def _is_blank_cell(val):
    return val is None or str(val).strip() == ""


def clean_number(val):
    if val is None:
        return None
    s = str(val).strip().replace(",", "").replace("\u2013", "-").replace("\u2014", "-")
    if s in ("", "-", "--"):
        return None
    if s.upper() in ("N/A", "NA", "N.A.", "NIL", "NIL.", "NULL"):
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    s = re.sub(r"^[^\d\-.]+", "", s)
    s = re.sub(r"[^\d.\-]", "", s)
    if s in ("", "-", ".", "-."):
        return None
    try:
        num = float(s)
        return -num if neg else num
    except Exception:
        return None


def _to_calc_number(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if not s:
        return None
    try:
        if s.startswith("(") and s.endswith(")"):
            return -float(s[1:-1].replace(",", ""))
        return float(s.replace(",", ""))
    except Exception:
        return None


def _sum_non_none(values):
    vals = []
    for v in values:
        n = _to_calc_number(v)
        if n is not None:
            vals.append(n)
    return sum(vals) if vals else None


def _parse_date_tokens(text):
    text = "" if text is None else str(text).replace("\n", " ")
    try:
        dt = dtparser.parse(text, fuzzy=True, dayfirst=True)
        return dt.year, dt.month, dt.day
    except Exception:
        pass
    m = re.search(r"(\d{1,2})[./ -](\d{1,2})[./ -](20\d{2})", text)
    if m:
        a, b, y = map(int, m.groups())
        d, mo = (a, b) if a > 12 else (b, a)
        return y, mo, d
    return None, None, None


_QUARTER_END_MONTHS = {
    "Q1": ("June", 6, 30),
    "Q2": ("September", 9, 30),
    "Q3": ("December", 12, 31),
    "Q4": ("March", 3, 31),
}


def build_quarter_info_date(quarter, year):
    month_name, month_num, day = _QUARTER_END_MONTHS.get(quarter, ("March", 3, 31))
    effective_year = year + 1 if quarter == "Q4" else year
    return f"As at {day} {month_name} {effective_year}"


def build_prev_quarter_info_date(quarter, year):
    month_name, month_num, day = _QUARTER_END_MONTHS.get(quarter, ("March", 3, 31))
    effective_year = year if quarter == "Q4" else year - 1
    return f"As at {day} {month_name} {effective_year}"


def infer_period_from_input_folder(folder_path):
    txt = (folder_path or "").replace("\\", "/")
    m = re.search(r"(20\d{2})\s*[-_]\s*(20\d{2}).*?(Q[1-4])", txt, flags=re.IGNORECASE)
    if not m:
        m = re.search(r"(Q[1-4]).*?(20\d{2})\s*[-_]\s*(20\d{2})", txt, flags=re.IGNORECASE)
        if not m:
            return None
        q = m.group(1).upper()
        y0 = int(m.group(2))
    else:
        y0 = int(m.group(1))
        q = m.group(3).upper()
    year_info = "Previous Year" if q == "Q4" else "Current Year"
    return q, y0, year_info


def _resolve_total(main_value, child_values):
    child_sum = _sum_non_none(child_values)
    return child_sum if child_sum is not None else main_value


def _set_metric(row_vec, key, value, additive=False):
    idx = INDEX_BY_KEY[key]
    if value is None:
        return
    if additive:
        current = _to_calc_number(row_vec[idx])
        row_vec[idx] = (current or 0.0) + float(value)
    else:
        if row_vec[idx] is None:
            row_vec[idx] = value
        else:
            # For non-additive metrics, avoid double counting across table/text passes.
            cur = _to_calc_number(row_vec[idx])
            new = _to_calc_number(value)
            if cur is None:
                row_vec[idx] = value
            elif new is not None:
                if abs(cur) <= 0.0001 and abs(new) > 0.0001:
                    row_vec[idx] = value
                # else: keep existing value as authoritative


def _compute_md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


# ── data structure ────────────────────────────────────────────────────────────
def _empty_nl16_data():
    return {
        "rows": [[None] * NUM_DATA_COLS for _ in range(2)],   # current / previous
        "raw_rows": [[None] * NUM_DATA_COLS for _ in range(2)],  # immutable raw extraction snapshot for verification
        "meta": {},
        "extras": {
            "advances_others_pool": [0.0, 0.0],
            "other_assets_others_pool": [0.0, 0.0],
            "advances_others_breakdown": {},
            "other_assets_others_breakdown": {},
            "verification_lines": [],
            "unmatched_lines": [],
        },
    }


@dataclass
class NL16ScanResult:
    pdf_path: str
    company_key: str
    company_raw: str
    quarter: str
    fiscal_year: str
    year_code: str
    source_type: str
    file_hash: str


# ── PDF collection ────────────────────────────────────────────────────────────
logger = logging.getLogger("nl16_formatter")


def _setup_logging(level=logging.INFO):
    if logger.handlers:
        return
    logger.setLevel(level)
    handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)-5s | %(message)s", "%Y-%m-%d %H:%M:%S"))
    logger.addHandler(handler)


def _collect_tables(pdf_bytes):
    settings_list = [
        {"vertical_strategy": "lines", "horizontal_strategy": "lines", "snap_tolerance": 4, "join_tolerance": 4, "min_words_vertical": 1},
        {"vertical_strategy": "lines", "horizontal_strategy": "text", "snap_tolerance": 3, "join_tolerance": 3, "min_words_vertical": 1, "min_words_horizontal": 1},
        None,
    ]
    all_tables = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                best = []
                for settings in settings_list:
                    try:
                        tbls = page.extract_tables(table_settings=settings) if settings else page.extract_tables()
                    except Exception:
                        tbls = []
                    good = [t for t in tbls if t and len(t) >= 4 and max(len(r) for r in t) >= 3]
                    if len(good) >= len(best):
                        best = good
                # Keep only NL-16-relevant tables when detectable; fallback to all.
                relevant = []
                for tbl in best:
                    table_text = _joined_table_text(tbl, limit_rows=min(len(tbl), 25))
                    has_key_terms = any(
                        kw in table_text
                        for kw in (
                            "advances",
                            "other assets",
                            "reserve deposits",
                            "outstanding premiums",
                            "investments held for unclaimed",
                            "recovery against bank guarantee",
                        )
                    )
                    if has_key_terms:
                        relevant.append(tbl)
                selected = relevant or best
                for tbl in selected:
                    all_tables.append({"page": page_num, "table": tbl})
    except Exception:
        return []
    return all_tables


def _extract_text_lines(pdf_bytes):
    pages = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                text = page.extract_text() or ""
                lines = [ln.rstrip() for ln in text.splitlines()]
                pages.append({"page": page_num, "lines": lines, "text": text})
    except Exception:
        return []
    return pages


def _scan_extraction_signals(pages, tables=None):
    lines = []
    for pg in pages:
        for ln in pg.get("lines", []):
            n = _normalise(ln)
            if n:
                lines.append(n)
    if tables:
        for item in tables:
            t = item.get("table") if isinstance(item, dict) else item
            if not t:
                continue
            lines.append(_joined_table_text(t, limit_rows=min(len(t), 40)))
    blob = " \n ".join(lines)

    def _is_gst_line(text):
        t = _normalise(text)
        return (
            "gst" in t
            or "goods and service" in t
            or "goods and services" in t
            or "input tax credit" in t
            or "service tax credit" in t
            or "itc" in f" {t} "
        )

    has_gst_numeric = False
    for page in pages:
        for ln in page.get("lines", []):
            if not _is_gst_line(ln):
                continue
            tokens = re.findall(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|[\d,]+(?:\.\d+)?|\d+\s+\d{2}|-", str(ln))
            nums = [clean_number(tok) for tok in tokens if tok.strip() != "-"]
            if any(v is not None for v in nums):
                has_gst_numeric = True
                break
        if has_gst_numeric:
            break

    return {
        "has_advances_section": "advances" in blob,
        "has_other_assets_section": "other assets" in blob,
        "has_adv_gst_label": any(
            kw in blob
            for kw in [
                "goods and service tax credit",
                "goods and services tax credit",
                "gst credit",
                "input tax credit",
                "service tax credit",
                "igst",
                "cgst",
                "sgst",
                " itc ",
            ]
        ),
        "has_adv_gst_numeric": has_gst_numeric,
    }


def _joined_table_text(table, limit_rows=12):
    return " ".join(
        _normalise(cell)
        for row in table[:limit_rows]
        for cell in row
        if not _is_blank_cell(cell)
    )


def _count_adv_core_label_hits(ln):
    ln = _normalise(ln)
    if not ln:
        return 0
    keywords = [
        "reserve deposits",
        "application money",
        "prepayments",
        "advances to directors",
        "advance tax",
        "tax deducted at source",
        "gst",
        "input tax credit",
        "others",
        "without others",
    ]
    return sum(1 for k in keywords if k in ln)


def _count_oa_core_label_hits(ln):
    ln = _normalise(ln)
    if not ln:
        return 0
    keywords = [
        "outstanding premiums",
        "agent's balances",
        "agents balances",
        "foreign agencies balances",
        "due from other entities",
        "including reinsurers",
        "investments held for unclaimed",
        "recovery against bank guarantee",
        "other assets",
    ]
    return sum(1 for k in keywords if k in ln)


def _record_others_breakdown(data, section, label, fr, value, source="table", page=None):
    if value is None:
        return
    clean_label = _normalise_keep_case(label)
    if not clean_label:
        return
    bucket = "advances_others_breakdown" if section == "adv" else "other_assets_others_breakdown"
    entry = data["extras"][bucket].setdefault(
        clean_label,
        {"values": [None, None], "sources": set(), "pages": set()},
    )
    if entry["values"][fr] is None:
        entry["values"][fr] = value
    entry["sources"].add(source)
    if page is not None:
        entry["pages"].add(page)


def _record_verification_line(data, label, section, path1, fr, value, source, page=None):
    data["extras"]["verification_lines"].append({
        "label": _normalise_keep_case(label),
        "section": section,
        "path1": path1,
        "fr": fr,
        "value": value,
        "source": source,
        "page": page,
    })


# ── header / period detection ────────────────────────────────────────────────
def _find_header_row(table):
    best_i, best_score = 0, -1
    for i, row in enumerate(table[:12]):
        score = 0
        for c in row:
            cn = _normalise(c)
            if re.search(r"20\d{2}", cn):
                score += 2
            if "advance" in cn or "other assets" in cn or "particular" in cn:
                score += 3
            if "amount" in cn or "current" in cn or "previous" in cn:
                score += 1
        if score > best_score:
            best_i, best_score = i, score
    return best_i


def _build_filled_header_grid(table, header_row_idx):
    ncols = max(len(r) for r in table)
    grid = [[""] * ncols for _ in range(header_row_idx + 1)]
    for i in range(header_row_idx + 1):
        row = list(table[i]) + [""] * (ncols - len(table[i]))
        prev = ""
        for j, cell in enumerate(row):
            txt = "" if _is_blank_cell(cell) else str(cell).strip()
            if txt:
                prev = txt
            else:
                txt = prev
            grid[i][j] = txt
    return grid


def _find_label_col(table, header_row_idx):
    row = list(table[header_row_idx])
    for j, c in enumerate(row):
        if not _is_blank_cell(c) and "particular" in _normalise(c):
            return j
    votes = defaultdict(int)
    ncols = max(len(r) for r in table)
    keywords = [
        "reserve deposits", "application money", "prepayments", "outstanding premiums",
        "agent", "foreign agencies", "unclaimed", "recovery against bank guarantee",
    ]
    for row in table[header_row_idx + 1:min(len(table), header_row_idx + 18)]:
        row = list(row) + [""] * (ncols - len(row))
        for j, cell in enumerate(row[:4]):
            txt = _normalise(cell)
            if not txt:
                continue
            if any(k in txt for k in keywords):
                votes[j] += 3
            if clean_number(cell) is None:
                votes[j] += 1
    return max(votes, key=votes.get) if votes else 0


def _detect_period_from_header(header_text, current_date, prev_date):
    hy, hm, _ = _parse_date_tokens(header_text)
    cy, cm, _ = _parse_date_tokens(current_date)
    py, pm, _ = _parse_date_tokens(prev_date)
    if hy is None:
        return None
    if hy == cy and hm == cm:
        return "CY"
    if hy == py and hm == pm:
        return "PY"
    return None


def _build_period_col_map(table, current_date, prev_date, label_col):
    header_row_idx = _find_header_row(table)
    grid = _build_filled_header_grid(table, header_row_idx)
    ncols = max(len(r) for r in table)
    col_map = {}

    for j in range(ncols):
        header_text = " | ".join(grid[i][j] for i in range(header_row_idx + 1) if grid[i][j])
        period = _detect_period_from_header(header_text, current_date, prev_date)
        if period == "CY":
            col_map[j] = 0
        elif period == "PY":
            col_map[j] = 1

    if len(set(col_map.values())) == 2:
        return col_map, header_row_idx

    numeric_votes = defaultdict(int)
    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        for j in range(label_col + 1, ncols):
            if clean_number(row[j]) is not None:
                numeric_votes[j] += 1

    if numeric_votes:
        max_vote = max(numeric_votes.values())
        # Prefer columns with strong numeric density and to the right of label column.
        dense_cols = [
            c for c, v in numeric_votes.items()
            if c > label_col and v >= max(2, int(max_vote * 0.6))
        ]
        dense_cols = sorted(dense_cols)
        if len(dense_cols) >= 2:
            return {dense_cols[0]: 0, dense_cols[1]: 1}, header_row_idx

        # Fallback: top-voted columns, then order left-to-right.
        top = sorted(numeric_votes.items(), key=lambda kv: (-kv[1], kv[0]))
        numeric_cols = sorted([c for c, _ in top[:2]])
        if len(numeric_cols) == 2:
            return {numeric_cols[0]: 0, numeric_cols[1]: 1}, header_row_idx

    return {}, header_row_idx


# ── canonical mapping ─────────────────────────────────────────────────────────
def _match_any(t, phrases):
    return any(p in t for p in phrases)


def _strip_number_tokens(text):
    t = _normalise(text)
    t = re.sub(r"\b[\d,().\-]+\b", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def _looks_like_total_label(text):
    t = _strip_number_tokens(text)
    return bool(re.match(r"^total(?:\b|[^a-z])", t))


def _is_adv_total_label(text):
    t = _strip_number_tokens(text)
    if "total of advances" in t or "total advances" in t:
        return True
    if re.search(r"\btotal\b.*\(\s*a\s*\)|\(\s*a\s*\).*\btotal\b", t):
        return True
    if _looks_like_total_label(t) and ("(a" in t or "a)" in t or " a " in f" {t} ") and "others" not in t:
        return True
    return False


def _is_oa_total_label(text):
    t = _strip_number_tokens(text)
    if "total of other assets" in t or "total other assets" in t:
        return True
    if re.search(r"\btotal\b.*\(\s*b\s*\)|\(\s*b\s*\).*\btotal\b", t):
        return True
    if _looks_like_total_label(t) and ("(b" in t or "b)" in t or " b " in f" {t} ") and "others" not in t:
        return True
    return False


def _infer_section_from_label(text):
    ln = _normalise(text)
    if not ln:
        return None
    if "grand total" in ln or "total (a + b)" in ln:
        return "gt"
    if any(k in ln for k in (
        "reserve deposits",
        "reserve deposit",
        "ceding companies",
        "ceding company",
        "application money",
        "pending allotment",
        "prepayments",
        "prepayment",
        "prepaid",
        "advances to directors",
        "advance tax",
        "tax deducted at source",
        "provision for taxation",
        "gst credit",
        "input tax credit",
        "without others",
        "total advances",
    )):
        return "adv"
    if any(k in ln for k in (
        "other assets",
        "outstanding premiums",
        "agents balances",
        "agent's balances",
        "foreign agencies balances",
        "due from other entities",
        "policyholders",
        "recovery against bank guarantee",
        "total other assets",
    )):
        return "oa"
    return None

def _section_hint_from_label(label):
    ln = _normalise(label)
    adv_hits = 0
    oa_hits = 0

    for k in (
        "advances",
        "advance tax",
        "tax deducted at source",
        "taxes deducted at source",
        "tds",
        "gst",
        "itc",
        "input tax credit",
        "reserve deposit",
        "application money",
        "prepayment",
        "total advances",
    ):
        if k in ln:
            adv_hits += 1

    for k in (
        "other assets",
        "outstanding premiums",
        "outstanding premium",
        "agents balances",
        "agent balance",
        "agent's balances",
        "foreign agencies balances",
        "due from other entities",
        "due from other entity",
        "due from entities",
        "policyholders",
        "recovery against bank guarantee",
        "total other assets",
        "investment held for unclaimed amount of policyholders",
        "investments held for unclaimed amount of policyholders",
    ):
        if k in ln:
            oa_hits += 1

    if adv_hits > oa_hits and adv_hits > 0:
        return "adv"
    if oa_hits > adv_hits and oa_hits > 0:
        return "oa"
    return None



def _is_adv_gst_credit_label(text):
    """Return True only for GST/ITC credit rows that belong in ADVANCES Column P.

    This intentionally excludes MAT credit / entitlement style labels, because
    those are not Goods and Service Tax Credit and may remain under Others.
    """
    ln = _normalise(text)
    if not ln:
        return False
    if "mat credit" in ln or "mat entitlement" in ln or "minimum alternate tax" in ln:
        return False
    if ("gst" in ln and ("goods and service tax" in ln or "goods and services tax" in ln or "tax credit" in ln or "unutilised" in ln or "unutilized" in ln or "input" in ln)):
        return True
    return any(k in ln for k in (
        "goods and service tax credit",
        "goods and services tax credit",
        "goods & service tax credit",
        "goods & services tax credit",
        "gst credit",
        "gst receivable",
        "gst input balance recoverable",
        "gst input credit",
        "input tax credit",
        "service tax input credit",
        "service tax credit",
        "pre-deposit gst",
        "pre deposit gst",
        "gst input balance",
        "unavailed input tax credit",
        "unutilised input tax credit",
        "unutilized input tax credit",
        "unutilised tax credit",
        "unutilized tax credit",
        "igst", "cgst", "sgst",
    )) or re.fullmatch(r"itc", ln) is not None



def _is_oa_due_from_other_entities_label(text):
    """True for NL-16 OTHER ASSETS row: Due from other entities carrying on
    insurance business (including reinsurers).

    This statutory row must always map to Column AA, never Agent's Balances
    Column W and never Others, even when the PDF text extraction splits the
    numeric row and the label row across two different lines.
    """
    ln = _normalise(text)
    if not ln:
        return False
    patterns = (
        "due from other entities carrying on insurance business",
        "due from other entities",
        "due from other entity",
        "due from entities carrying on insurance business",
        "due from entities",
        "including reinsurers",
        "including re-insurers",
        "due from reinsurers",
        "due from re-insurers",
        "balances with reinsurers",
        "balance with reinsurers",
        "reinsurance receivable",
        "reinsurance recoverable",
        "re-insurance receivable",
        "re-insurance recoverable",
        "amount due from reinsurers",
        "amount due from re-insurers",
    )
    if any(p in ln for p in patterns):
        return True
    # Compact OCR-safe fallback for split/line-wrapped strings.
    compact = re.sub(r"[^a-z0-9]+", "", ln)
    return (
        "duefromotherentities" in compact
        or "duefromentitiescarryingoninsurancebusiness" in compact
        or "duefromentities" in compact
        or "includingreinsurers" in compact
        or "duefromreinsurers" in compact
        or "reinsurancereceivable" in compact
        or "reinsurancerecoverable" in compact
    )


def _is_oa_due_from_other_entities_provision_label(text):
    """True for provision row under Due from other entities/reinsurers."""
    ln = _normalise(text)
    if not ln:
        return False
    return (
        ("provision" in ln or "provisions" in ln or "doubtful" in ln or "less" in ln)
        and (
            _is_oa_due_from_other_entities_label(ln)
            or "reinsurer" in ln
            or "re-insurer" in ln
            or "due from other" in ln
        )
    )


def _net_base_less(base, less_value):
    """Return base net of a Less:/Provision value, preserving blank values.

    PDF provision rows may appear as either (160.98) or 160.98 after extraction.
    In both cases the value should reduce the related asset balance.
    """
    b = _to_calc_number(base)
    l = _to_calc_number(less_value)
    if b is None:
        return None
    if l is None:
        return b
    return b - abs(l)


def _looks_like_numeric_stub_label(text):
    """Detect labels created from line-wrapped PDF rows like '5 10,552.69 -'."""
    t = _normalise(text)
    return bool(re.fullmatch(r"\d+[.)]?", t or ""))


def _next_line_label_for_numeric_stub(lines, index):
    """When pdfplumber splits a row into numeric line then label line, return the
    next label line so routing is based on the actual statutory label, not on
    the previous path context.
    """
    if index + 1 >= len(lines):
        return ""
    nxt = _normalise_keep_case(lines[index + 1])
    n = _normalise(nxt)
    if not n:
        return ""
    # A true next-label line normally has words and no extractable current/PY pair.
    # Reject the next line when it is another numbered row such as
    # "4 Foreign Agencies Balances - -"; otherwise a numeric stub like
    # "3 170 94" would borrow the wrong following label.
    if not re.search(r"[a-z]", n):
        return ""
    if re.match(r"^\s*\d+[.)]?\s+", n):
        return ""
    if _extract_last_two_numbers(nxt) is not None:
        return ""
    return nxt


def _remove_oa_due_from_others_breakdown(data):
    """Remove Due-from-reinsurer rows from OTHER ASSETS Others audit buckets and
    move the values to Column AA/AB if they reached Others before routing had
    enough context.
    """
    extras = data.get("extras", {}) or {}
    breakdown = extras.get("other_assets_others_breakdown", {}) or {}
    remove_labels = []
    for label, entry in list(breakdown.items()):
        is_due = _is_oa_due_from_other_entities_label(label)
        is_prov = _is_oa_due_from_other_entities_provision_label(label)
        if not (is_due or is_prov):
            continue
        vals = entry.get("values", [None, None])
        target = "oa_due_from_other_entities_less_prov" if is_prov else "oa_due_from_other_entities_total"
        for fr in range(2):
            v = vals[fr] if fr < len(vals) else None
            if v is None:
                continue
            if _to_calc_number(data["rows"][fr][INDEX_BY_KEY[target]]) is None:
                _set_metric(data["rows"][fr], target, v)
            n = _to_calc_number(v)
            if n is not None:
                extras["other_assets_others_pool"][fr] = (extras.get("other_assets_others_pool", [0.0, 0.0])[fr] or 0.0) - n
        remove_labels.append(label)
    for label in remove_labels:
        breakdown.pop(label, None)
    for fr in range(2):
        if abs(extras.get("other_assets_others_pool", [0.0, 0.0])[fr] or 0.0) < 1e-9:
            extras["other_assets_others_pool"][fr] = 0.0
    return data


def _repair_oa_due_from_agent_misplacement(data):
    """Dynamic guard for all companies: if a Due-from/reinsurer value was placed
    into Agent's Balances because of inherited context, move it to Column AA and
    clear the wrong Agent's Balances value when there is no real agent evidence.
    """
    extras = data.get("extras", {}) or {}
    vlines = extras.get("verification_lines", []) or []

    due_vals = [[None, None], [None, None]]  # [total/provision][fr]
    real_agent_value = [False, False]

    for vl in vlines:
        label = vl.get("label") or ""
        fr = vl.get("fr")
        if fr not in (0, 1):
            continue
        n = _to_calc_number(vl.get("value"))
        if n is None:
            continue
        if _is_oa_due_from_other_entities_provision_label(label):
            due_vals[1][fr] = n
        elif _is_oa_due_from_other_entities_label(label):
            due_vals[0][fr] = n
        elif ("agent" in _normalise(label)) and not _is_oa_due_from_other_entities_label(label):
            real_agent_value[fr] = True

    for fr in range(2):
        # If label evidence exists, enforce AA/AB.
        if due_vals[0][fr] is not None:
            data["rows"][fr][INDEX_BY_KEY["oa_due_from_other_entities_total"]] = due_vals[0][fr]
        if due_vals[1][fr] is not None:
            data["rows"][fr][INDEX_BY_KEY["oa_due_from_other_entities_less_prov"]] = due_vals[1][fr]

        aa = _to_calc_number(data["rows"][fr][INDEX_BY_KEY["oa_due_from_other_entities_total"]])
        w = _to_calc_number(data["rows"][fr][INDEX_BY_KEY["oa_agents_balances_total"]])

        # If the same amount appears in W and AA, W is a duplicate misplacement
        # unless a separate real Agent's Balances line had numeric evidence.
        if aa is not None and w is not None and abs(aa - w) <= 0.05 and not real_agent_value[fr]:
            data["rows"][fr][INDEX_BY_KEY["oa_agents_balances_total"]] = 0.0

    return data


def _sanitize_oa_due_from_entities(data):
    data = _remove_oa_due_from_others_breakdown(data)
    data = _repair_oa_due_from_agent_misplacement(data)
    return data


def _statutory_label_from_serial(section, serial):
    """Return statutory NL-16 row label from serial number when PDF extraction
    drops the label text but keeps only the serial and values.

    This is dynamic by section/serial, not company-specific. It fixes rows like
    SBI OTHER ASSETS serial 3 where the text layer shows only "3 170 94".
    """
    try:
        sn = int(str(serial or "").strip().strip(".)"))
    except Exception:
        return ""
    if section == "oa":
        return {
            1: "Income accrued on investments",
            2: "Outstanding Premiums",
            3: "Agents' Balances",
            4: "Foreign Agencies Balances",
            5: "Due from other entities carrying on insurance business (including reinsurers)",
            6: "Due from subsidiaries/ holding",
            7: "Investments held for Unclaimed Amount of Policyholders",
            8: "Interest on Investment held for Unclaimed Amount of Policyholders",
            9: "Others",
        }.get(sn, "")
    if section == "adv":
        return {
            1: "Reserve deposits with ceding companies",
            2: "Application money for investments",
            3: "Prepayments",
            4: "Advances to Directors/Officers",
            5: "Advance tax paid and taxes deducted at source (Net of provision for taxation)",
            6: "Goods and Service Tax Credit",
            7: "Others",
            8: "Others",
        }.get(sn, "")
    return ""

def _canonical_target(section, path1, label, company_key=""):
    ln = _normalise(label)
    full = _normalise(" ".join(x for x in [section, path1, label] if x))
    key = (company_key or "").lower()

    # company-specific direct maps first
    company_map = SPECIAL_DIRECT_MAPS.get(key, {})
    for src, target in company_map.items():
        if src in full:
            return target

    # global direct rules first
    if "investment income" in full and "unclaimed amount of policyholders" in full:
        return "oa_investment_income_unclaimed"

    # ADVANCES
    if section == "adv":
        if _is_adv_total_label(label) or _is_adv_total_label(full):
            return "adv_total"
        if path1 == "advance tax tds" and (
            "net of provision for taxation" in full
            or "provision for taxation" in full
            or "tax deducted at source" in full
            or re.fullmatch(r"net", ln)
        ):
            return "adv_advance_tax_tds"
        if path1 == "gst credit" and _is_adv_gst_credit_label(ln):
            return "adv_gst_credit"
        # GST/ITC Credit must always be placed in ADVANCES Column P, even if
        # the PDF text/table parser is currently inside an "Others" path.  This
        # prevents GST values from being pooled into Others.
        if _is_adv_gst_credit_label(ln):
            return "adv_gst_credit"
        if path1 == "others" and not (
            re.fullmatch(r"others", ln)
            or "others total" in full
            or "without others" in full
            or re.fullmatch(r"total", ln)
            or "total advances" in full
            or "total of advances" in full
            or _is_adv_gst_credit_label(full)
            or _is_adv_gst_credit_label(ln)
        ):
            return "adv_others_pool"
        if "reserve deposits with ceding companies" in full or (
            "reserve deposit" in full and ("ceding" in full or "reinsurer" in full or "re-insurer" in full)
        ):
            return "adv_reserve_deposits"
        if (
            "application money for investments" in full
            or "application money" in full
            or "application pending allotment" in full
        ):
            return "adv_application_money"
        if "prepayments" in full or "prepayment" in full or "prepaid" in full:
            return "adv_prepayments"
        if (
            "advances to directors" in full
            or "advance to directors" in full
            or "advances to officers" in full
            or "advance to officers" in full
            or "advance to directors/employees" in full
            or "advances to directors/employees" in full
            or "directors/employees" in full
            or "directors employees" in full
        ):
            return "adv_directors_officers"
        if (
            "advance tax" in full
            or "taxes deducted at source" in full
            or "tax deducted at source" in full
            or "tds" in full
            or "net of provision for taxation" in full
            or "tax refundable" in full
        ):
            return "adv_advance_tax_tds"
        if "advances recoverable in cash or in kind" in full:
            return "adv_others_pool"
        if _is_adv_gst_credit_label(ln):
            return "adv_gst_credit"
        if re.fullmatch(r"others", ln) or "others total" in full:
            return "adv_others_total"
        if path1 == "others" and re.fullmatch(r"total", ln):
            return "adv_others_total"
        if "without others" in full:
            return "adv_without_others_total"
        if (path1 is None and re.fullmatch(r"total", ln)) or "total advances" in full or "total of advances" in full:
            return "adv_total"
        if _match_any(ln, ADVANCES_FORCE_OTHERS_TITLES | COMPANY_ADV_OTHERS_EXTRA.get(key, set())):
            return "adv_others_pool"
        return None

    # OTHER ASSETS
    if section == "oa":
        # Statutory Due-from/reinsurer row must be routed before Agent's Balances
        # and before generic Others context. This prevents KSHEMA-style line wraps
        # from placing Column AA values into Column W.
        if _is_oa_due_from_other_entities_provision_label(label) or (
            path1 == "due from other entities" and ("less" in ln or "provision" in ln or "doubtful" in ln)
        ):
            return "oa_due_from_other_entities_less_prov"
        # For the main Due-from row, use the actual row label only, not the
        # inherited path. Otherwise the following row, e.g. "Due from
        # subsidiaries/holding", can be wrongly pulled into Column AA.
        if _is_oa_due_from_other_entities_label(label) or _is_oa_due_from_other_entities_label(ln):
            return "oa_due_from_other_entities_total"
        if _is_oa_total_label(label) or _is_oa_total_label(full):
            return "oa_total"
        # Direct statutory labels take priority over inherited context.
        # Example: a blank/serial-only Agents row may inherit Outstanding Premiums;
        # it must still map to Agent's Balances.
        if "foreign agencies balances" in ln or "foreign agencies' balances" in ln:
            return "oa_foreign_agencies_balances"
        if "agents balances" in ln or "agents' balances" in ln or "agent's balances" in ln or "agent balance" in ln:
            return "oa_agents_balances_total"
        if "due from subsidiaries" in ln or "due from holding" in ln or "subsidiaries/ holding" in ln or "subsidiaries/holding" in ln:
            return "oa_due_from_subsidiaries_holding"
        if path1 == "others" and not (
            re.fullmatch(r"others", ln)
            or "others total" in full
            or "without others" in full
            or re.fullmatch(r"total", ln)
            or "total other assets" in full
            or "total of other assets" in full
        ):
            return "oa_others_pool"
        if "income accured on investments" in full or "income accrued on investments" in full:
            return "oa_income_accrued_on_investments"
        # Re-apply direct statutory labels before path-based outstanding-premium routing.
        if "foreign agencies balances" in ln or "foreign agencies' balances" in ln:
            return "oa_foreign_agencies_balances"
        if "agents balances" in ln or "agents' balances" in ln or "agent's balances" in ln or "agent balance" in ln:
            return "oa_agents_balances_total"
        if "due from subsidiaries" in ln or "due from holding" in ln or "subsidiaries/ holding" in ln or "subsidiaries/holding" in ln:
            return "oa_due_from_subsidiaries_holding"
        if "outstanding premiums" in full and "less" in full and "provision" in full:
            return "oa_outstanding_premiums_less_prov"
        if path1 == "outstanding premiums" and ("less" in ln and "provision" in ln):
            return "oa_outstanding_premiums_less_prov"
        if "outstanding premiums" in full or "outstanding premium" in full:
            return "oa_outstanding_premiums_total"
        # Foreign Agencies must be evaluated before Agent's Balances because
        # inherited agent context can otherwise steal Foreign Agencies values.
        if "foreign agencies balances" in full or "foreign agencies' balances" in full:
            return "oa_foreign_agencies_balances"
        if (
            "agents balances" in full
            or "agent's balances" in full
            or path1 in {"agent balances", "agent's balances"}
        ) and ("less" in ln and "provision" in ln):
            return "oa_agents_balances_less_prov"
        if path1 in {"agent balances", "agent's balances"} and (
            "agents balances" in ln
            or "agent's balances" in ln
            or re.fullmatch(r"balances", ln)
        ):
            return "oa_agents_balances"
        if "agents balances" in full or "agent's balances" in full or "agent balance" in full:
            return "oa_agents_balances_total"
        if "foreign agencies balances" in full:
            return "oa_foreign_agencies_balances"
        if "due from other entities" in full and "less" in full and "provision" in full:
            return "oa_due_from_other_entities_less_prov"
        if path1 == "due from other entities" and ("less" in ln and "provision" in ln):
            return "oa_due_from_other_entities_less_prov"
        if "due from other entities carrying on insurance business" in full or "due from entities carrying on insurance business" in full or "due from other entity" in full or "due from entities" in full or "due from reinsurers" in full:
            return "oa_due_from_other_entities_total"
        if "investments pertaining to policyholders funds" in full:
            return "oa_investments_policyholders_fund"
        if "interest on investment held for unclaimed amount of policyholders" in full:
            return "oa_interest_unclaimed_policyholders"
        if "due from subsidiaries" in full or "due from holding" in full:
            return "oa_due_from_subsidiaries_holding"
        if "amount recoverable from others" in full or "amount recoverable from other" in full or "recoverable from others" in full:
            return "oa_recovery_bank_guarantee"
        if "provision for doubtful recovery" in full:
            return "oa_others_pool"
        if path1 == "investments held for unclaimed amount of policyholders":
            if "add" in ln and "investment income" in ln:
                return "oa_investment_income_unclaimed"
            if "assets held for unclaimed amount of policyholders" in full or "unclaimed amount of policyholders assets" in full:
                return "oa_assets_unclaimed_policyholders"
            if "investments held for unclaimed amount of policyholders" in full:
                return "oa_investments_unclaimed_investments"
            if "policyholders" in full and "asset" not in full and "investment" not in full:
                return "oa_investment_income_unclaimed"
        if "investment held for unclaimed amount of policyholders" in full:
            return "oa_investments_unclaimed_investments"
        if "investments held for unclaimed amount of policyholders" in full:
            return "oa_investments_unclaimed_total"
        if re.fullmatch(r"others", ln) or "others total" in full:
            return "oa_others_total"
        if path1 == "others" and re.fullmatch(r"total", ln):
            return "oa_others_total"
        if "without others" in full:
            return "oa_without_others_total"
        if "recovery against bank guarantee" in full:
            return "oa_recovery_bank_guarantee"
        if (path1 is None and re.fullmatch(r"total", ln)) or "total other assets" in full or "total of other assets" in full:
            return "oa_total"
        if _match_any(ln, OTHER_ASSETS_FORCE_OTHERS_TITLES | COMPANY_OA_OTHERS_EXTRA.get(key, set())):
            return "oa_others_pool"
        return None

    if section == "gt":
        return "grand_total"

    return None


def _update_path_context(section, ln, path1):
    if section == "adv":
        if (
            "advance tax" in ln
            or "taxes deducted at source" in ln
            or "tax deducted at source" in ln
            or "net of provision for taxation" in ln
        ):
            return "advance tax tds"
        if _is_adv_gst_credit_label(ln):
            return "gst credit"
        if "without others" in ln or _is_adv_total_label(ln) or re.fullmatch(r"total", ln) or "total advances" in ln or "total of advances" in ln:
            return None
        if re.fullmatch(r"others", ln) or ("others" in ln and "without others" not in ln):
            return "others"
    if section == "oa":
        if "outstanding premiums" in ln or "outstanding premium" in ln:
            return "outstanding premiums"
        if _is_oa_due_from_other_entities_label(ln):
            return "due from other entities"
        if "due from subsidiaries" in ln or "due from holding" in ln or "subsidiaries/ holding" in ln or "subsidiaries/holding" in ln:
            return None
        if "foreign agencies balances" in ln or "foreign agencies' balances" in ln:
            return None
        if "agent's balances" in ln or "agents balances" in ln or "agent balance" in ln:
            return "agent balances"
        if "investments held for unclaimed amount of policyholders" in ln:
            return "investments held for unclaimed amount of policyholders"
        if "investment held for unclaimed amount of policyholders" in ln:
            return "investments held for unclaimed amount of policyholders"
        if "without others" in ln or _is_oa_total_label(ln) or re.fullmatch(r"total", ln) or "total other assets" in ln or "total of other assets" in ln:
            return None
        if re.fullmatch(r"others", ln) or ("others" in ln and "without others" not in ln):
            return "others"
    return path1


# ── parser ────────────────────────────────────────────────────────────────────
def _is_section_header(text):
    ln = _normalise(text)
    if re.fullmatch(r"(?:\(?a\)?\s*)?advances", ln or ""):
        return "adv"
    if re.fullmatch(r"(?:\(?b\)?\s*)?other assets", ln or ""):
        return "oa"
    if "grand total" in ln or "total (a + b)" in ln:
        return "gt"
    return None




def _numeric_tokens_with_positions(text):
    out = []
    for m in re.finditer(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|-?\d[\d,]*(?:\.\d+)?|-", str(text)):
        tok = m.group(0)
        # Ignore pure serial numbers at the very start; caller can decide if needed.
        out.append((tok, clean_number(tok), m.start(), m.end()))
    return out


def _financial_numbers_from_line(line):
    """Return likely financial number tokens, excluding leading statutory serials."""
    toks = _numeric_tokens_with_positions(line)
    if not toks:
        return []
    # Drop first token if it is a small serial before alphabetic text or at line start.
    text = str(line)
    cleaned = []
    for idx, (tok, val, st, en) in enumerate(toks):
        prefix = text[:st]
        # serial like '1 Outstanding...' or '(i)' is not a financial value.
        if idx == 0 and re.fullmatch(r"\d{1,2}", tok.strip()) and st <= 3:
            continue
        cleaned.append((tok, val, st, en))
    return cleaned


def _values_from_row_text_for_periods(text, three_periods=False, provision_line=False):
    """Extract CY/PY from a row text.

    - Normal 2-period PDFs: use last two financial values.
    - 3-period PDFs (Dec-25, Mar-25, Dec-24): use first and last values.
    - Provision rows with displayed net subtotals: use provision values, not subtotal values.
    """
    toks = _financial_numbers_from_line(text)
    vals = [v for _, v, _, _ in toks]
    if len(vals) < 2:
        return None
    if provision_line and len(vals) >= 4:
        # e.g. HDFC: Less Provision (14,985) 78,601 (326) 205,186
        # first and third are actual provision values; second/fourth are net subtotals.
        return [vals[0], vals[2]]
    if three_periods and len(vals) >= 3:
        return [vals[0], vals[-1]]
    return vals[-2:]


def _pdf_has_three_period_columns(pages):
    blob = " ".join(pg.get("text", "") or "" for pg in pages[:2])
    n = _normalise(blob)
    return bool(re.search(r"dec(?:ember)?\s*31[^\n]{0,80}2025", n) and re.search(r"march\s*31[^\n]{0,80}2025", n) and re.search(r"dec(?:ember)?\s*31[^\n]{0,80}2024", n))


def _fix_period_values_for_full_row(row_text, vals, pages_three_periods=False, target=None):
    norm_row_for_prov = _normalise(row_text)
    provision_line = bool(("less" in norm_row_for_prov or "doubtful" in norm_row_for_prov or "provision for doubtful" in norm_row_for_prov) and "provision for taxation" not in norm_row_for_prov)
    # Do not apply provision picking to totals or ordinary rows.
    if target in {"oa_outstanding_premiums_less_prov", "oa_agents_balances_less_prov", "oa_due_from_other_entities_less_prov"} or provision_line:
        alt = _values_from_row_text_for_periods(row_text, provision_line=True)
        if alt is not None:
            return {0: alt[0], 1: alt[1]}
    if pages_three_periods:
        alt = _values_from_row_text_for_periods(row_text, three_periods=True)
        if alt is not None:
            return {0: alt[0], 1: alt[1]}
    return vals


def _looks_like_three_period_table(table):
    head = _joined_table_text(table, limit_rows=min(len(table), 8))
    return ("march" in head and "2025" in head and "2024" in head and ("december" in head or "dec" in head))

def _parse_main_table(table, current_date, prev_date, company_key="", page_num=None):
    data = _empty_nl16_data()
    header_row_idx = _find_header_row(table)
    label_col = _find_label_col(table, header_row_idx)
    period_col_map, _ = _build_period_col_map(table, current_date, prev_date, label_col)
    table_three_periods = _looks_like_three_period_table(table)
    if not period_col_map:
        return data

    ncols = max(len(r) for r in table)
    section = None
    path1 = None

    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        label = "" if label_col >= len(row) or row[label_col] is None else str(row[label_col]).strip()
        row_text = " ".join(str(c).strip() for c in row if c is not None and str(c).strip())
        probe = label or row_text
        ln = _normalise(probe)
        if not ln:
            continue

        # Skip collapsed label rows that contain multiple core labels.
        if (
            (_count_adv_core_label_hits(ln) >= 2 or _count_oa_core_label_hits(ln) >= 2)
            and not _looks_like_total_label(ln)
            and not _is_oa_due_from_other_entities_label(ln)
            and not _is_oa_due_from_other_entities_provision_label(ln)
        ):
            data["extras"]["unmatched_lines"].append({
                "label": label or row_text,
                "section": section,
                "page": page_num,
                "source": "table_collapsed_row_skipped",
            })
            continue

        sec = _is_section_header(probe)
        if sec:
            section = sec
            path1 = None
            continue

        inferred = _infer_section_from_label(probe)
        section_hint = _section_hint_from_label(probe)
        if section is None and inferred in {"adv", "oa", "gt"}:
            section = inferred
            path1 = None
        elif (
            inferred == "oa"
            and section == "adv"
            and section_hint == inferred
        ):
            # Some PDFs omit explicit subsection headers between ADV and OA rows.
            # Never switch back from OTHER ASSETS to ADVANCES based on GST/ITC text
            # inside OTHER ASSETS Others, because that misroutes OA GST rows to Column P
            # and breaks TOTAL(B) placement.
            section = inferred
            path1 = None

        # Force-map section totals directly from row label text before context routing.
        if section == "adv" and _is_adv_total_label(probe):
            vals = {
                period_idx: clean_number(row[col])
                for col, period_idx in period_col_map.items()
                if col < len(row)
            }
            for fr, v in vals.items():
                if v is not None:
                    _set_metric(data["rows"][fr], "adv_total", v)
            path1 = None
            continue
        if section == "oa" and _is_oa_total_label(probe):
            vals = {
                period_idx: clean_number(row[col])
                for col, period_idx in period_col_map.items()
                if col < len(row)
            }
            for fr, v in vals.items():
                if v is not None:
                    _set_metric(data["rows"][fr], "oa_total", v)
            path1 = None
            continue

        path1 = _update_path_context(section, ln, path1)

        vals = {
            period_idx: clean_number(row[col])
            for col, period_idx in period_col_map.items()
            if col < len(row)
        }
        if not any(v is not None for v in vals.values()):
            continue

        # Prefer the explicit label cell for strict placement; fallback to row text.
        route_text = (label or row_text or "").strip()
        # If the label cell is blank/numeric-only but the serial number is present,
        # recover the statutory row label from section + serial.
        if (not label or _looks_like_numeric_stub_label(label)) and row:
            recovered = _statutory_label_from_serial(section, row[0])
            if recovered:
                route_text = recovered
        if section == "oa":
            row_norm = _normalise(row_text)
            label_norm = _normalise(label)
            if "due from other entities" in row_norm or "due from reinsurers" in row_norm:
                route_text = row_text
            elif label_norm in {"balances", "balance"} and "due from other entities" in row_norm:
                route_text = row_text
        target = _canonical_target(section, path1, route_text, company_key=company_key)
        if target is None and section == "adv":
            alt_section = "oa"
            alt_target = None
            if _section_hint_from_label(route_text or ln) == alt_section:
                alt_path = _update_path_context(alt_section, ln, None)
                alt_target = _canonical_target(alt_section, alt_path, route_text, company_key=company_key)
            if alt_target is not None:
                section = alt_section
                path1 = alt_path
                target = alt_target
        if target is None:
            data["extras"]["unmatched_lines"].append({"label": route_text or row_text, "section": section, "page": None})
            continue

        vals = _fix_period_values_for_full_row(row_text or route_text, vals, pages_three_periods=table_three_periods, target=target)

        for fr, v in vals.items():
            if v is None:
                continue
            _record_verification_line(data, route_text or row_text, section, path1, fr, v, "table", page=page_num)
            if target == "adv_others_pool":
                data["extras"]["advances_others_pool"][fr] += float(v)
                _record_others_breakdown(data, "adv", route_text or row_text, fr, v, source="table", page=page_num)
            elif target == "oa_others_pool":
                data["extras"]["other_assets_others_pool"][fr] += float(v)
                _record_others_breakdown(data, "oa", route_text or row_text, fr, v, source="table", page=page_num)
            else:
                _set_metric(data["rows"][fr], target, v)

    return data


def _extract_last_two_numbers(line):
    nums = re.findall(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|[\d,]+(?:\.\d+)?|-", str(line))
    if len(nums) < 2:
        return None
    last = nums[-2:]
    cleaned = []
    for n in last:
        cleaned.append(0.0 if n.strip() == "-" else clean_number(n))
    return cleaned


def _extract_two_values_relaxed(line, next_line=""):
    text = f"{line or ''} {next_line or ''}"
    # Convert common PDF kerning-decimal style: "6 06" -> "6.06"
    text = re.sub(r"(?<!\d)(\d{1,3})\s+(\d{2})(?!\d)", r"\1.\2", text)
    nums = re.findall(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|[\d,]+(?:\.\d+)?|-", str(text))
    if len(nums) < 2:
        return None
    cleaned = [None if n.strip() == "-" else clean_number(n) for n in nums]

    # Prefer pairs with more numeric values; break ties by right-most position.
    best_pair = cleaned[-2:]
    best_score = -1
    best_idx = -1
    for i in range(0, len(cleaned) - 1):
        pair = cleaned[i:i + 2]
        score = sum(1 for v in pair if v is not None)
        if score > best_score or (score == best_score and i > best_idx):
            best_pair = pair
            best_score = score
            best_idx = i
    return best_pair


def _strip_last_two_numbers(line):
    temp = str(line)
    for _ in range(2):
        temp = re.sub(r"(\(\s*[\d,]+(?:\.\d+)?\s*\)|[\d,]+(?:\.\d+)?|-)\s*$", "", temp).rstrip()
    return _normalise_keep_case(temp)


def _parse_from_text_lines(pages, current_date, prev_date, company_key="", record_verification=True):
    data = _empty_nl16_data()
    pages_three_periods = _pdf_has_three_period_columns(pages)
    section = None
    path1 = None

    for page in pages:
        lines = page.get("lines", [])
        for i, raw in enumerate(lines):
            line = _normalise_keep_case(raw)
            ln = _normalise(raw)
            if not ln:
                continue

            sec = _is_section_header(line)
            if sec:
                section = sec
                path1 = None
                continue

            inferred = _infer_section_from_label(line)
            section_hint = _section_hint_from_label(line)
            if (
                inferred == "oa"
                and section == "adv"
                and section_hint == inferred
            ):
                section = inferred
                path1 = None

            if section is None:
                if inferred in {"adv", "oa", "gt"}:
                    section = inferred
                    path1 = None
                else:
                    continue

            # Force-map TOTAL (A)/(B) lines before generic canonical routing.
            vals = _values_from_row_text_for_periods(line, three_periods=pages_three_periods)
            if section == "adv" and _is_adv_total_label(line) and vals is not None:
                for fr, v in enumerate(vals):
                    if v is not None:
                        _set_metric(data["rows"][fr], "adv_total", v)
                path1 = None
                continue
            if section == "oa" and _is_oa_total_label(line) and vals is not None:
                for fr, v in enumerate(vals):
                    if v is not None:
                        _set_metric(data["rows"][fr], "oa_total", v)
                path1 = None
                continue

            path1 = _update_path_context(section, ln, path1)
            vals = _values_from_row_text_for_periods(line, three_periods=pages_three_periods, provision_line=bool(("less" in ln or "doubtful" in ln or "provision for doubtful" in ln) and "provision for taxation" not in ln))
            if vals is None:
                continue

            label = _strip_last_two_numbers(line)
            if pages_three_periods:
                # Remove all financial value tokens for routing on 3-period PDFs.
                label = _normalise_keep_case(re.sub(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|-?\d[\d,]*(?:\.\d+)?|-", " ", str(line)))
            # Some PDFs split a row as: "5 10,552.69 -" followed by
            # "Due from other entities carrying on insurance business...".
            # In that case the numeric stub must use the next line's label;
            # otherwise it inherits the previous Agent's Balances context and
            # wrongly lands in Column W.
            next_label = _next_line_label_for_numeric_stub(lines, i) if _looks_like_numeric_stub_label(label) else ""
            route_label = next_label or label
            if _looks_like_numeric_stub_label(label) and not next_label:
                recovered = _statutory_label_from_serial(section, label)
                if recovered:
                    route_label = recovered
            target = _canonical_target(section, path1, route_label, company_key=company_key)
            if target is None and section == "adv":
                alt_section = "oa"
                target = None
                if _section_hint_from_label(route_label or ln) == alt_section:
                    alt_path = _update_path_context(alt_section, ln, None)
                    target = _canonical_target(alt_section, alt_path, route_label, company_key=company_key)
                if target is not None:
                    section = alt_section
                    path1 = alt_path
            if target is None:
                noisy = _normalise(label or line)
                should_log = (
                    bool(re.search(r"[a-z]", noisy))
                    and len(noisy) >= 6
                    and "form nl-16" not in noisy
                    and "date of upload" not in noisy
                    and "version" not in noisy
                )
                if should_log:
                    data["extras"]["unmatched_lines"].append({"label": route_label or line, "section": section, "page": page.get("page")})
                continue

            for fr, v in enumerate(vals):
                if v is None:
                    continue
                if record_verification:
                    _record_verification_line(data, route_label or line, section, path1, fr, v, "text", page=page.get("page"))
                if target == "adv_others_pool":
                    data["extras"]["advances_others_pool"][fr] += float(v)
                    _record_others_breakdown(data, "adv", route_label or line, fr, v, source="text", page=page.get("page"))
                elif target == "oa_others_pool":
                    data["extras"]["other_assets_others_pool"][fr] += float(v)
                    _record_others_breakdown(data, "oa", route_label or line, fr, v, source="text", page=page.get("page"))
                else:
                    _set_metric(data["rows"][fr], target, v)

    return data


def _apply_adv_gst_from_text_lines(pages, data):
    section = None
    for page in pages:
        lines = page.get("lines", [])
        for i, raw in enumerate(lines):
            line = _normalise_keep_case(raw)
            ln = _normalise(raw)
            if not ln:
                continue

            sec = _is_section_header(line)
            if sec:
                section = sec
                continue

            is_gst_line = (
                ("gst" in ln or "itc" in f" {ln} ")
                and (
                    "credit" in ln
                    or "tax credit" in ln
                    or "unavailed" in ln
                    or "unutilised" in ln
                )
            )
            if not is_gst_line:
                continue
            # Only ADVANCES GST/ITC belongs to Column P. GST rows under
            # OTHER ASSETS Others must remain in OTHER ASSETS Others.
            if section != "adv":
                continue

            next_line = lines[i + 1] if i + 1 < len(lines) else ""
            if re.search(r"\d+\s+\d{2}\s+\d+\s+\d{2}", line):
                vals = _extract_two_values_relaxed(line, next_line)
            else:
                vals = _extract_last_two_numbers(line)
                if vals is None or all(v is None for v in vals):
                    vals = _extract_two_values_relaxed(line, next_line)
            if vals is None:
                continue

            for fr, v in enumerate(vals):
                if v is None:
                    continue
                if _to_calc_number(data["rows"][fr][INDEX_BY_KEY["adv_gst_credit"]]) is None:
                    _set_metric(data["rows"][fr], "adv_gst_credit", v)
                    _record_verification_line(data, line, "adv", "gst credit", fr, v, "text", page=page.get("page"))
    return data


def _merge_data(primary, secondary):
    for fr in range(2):
        for idx in range(NUM_DATA_COLS):
            if primary["rows"][fr][idx] is None and secondary["rows"][fr][idx] is not None:
                primary["rows"][fr][idx] = secondary["rows"][fr][idx]
            sec_raw = secondary.get("raw_rows", secondary["rows"])[fr][idx]
            if primary["raw_rows"][fr][idx] is None and sec_raw is not None:
                primary["raw_rows"][fr][idx] = sec_raw
        # Avoid double counting: table + text parsers see the same rows.
        if abs(primary["extras"]["advances_others_pool"][fr]) < 1e-9:
            primary["extras"]["advances_others_pool"][fr] = secondary["extras"]["advances_others_pool"][fr]
        if abs(primary["extras"]["other_assets_others_pool"][fr]) < 1e-9:
            primary["extras"]["other_assets_others_pool"][fr] = secondary["extras"]["other_assets_others_pool"][fr]

    for label, entry in (secondary["extras"].get("advances_others_breakdown") or {}).items():
        tgt = primary["extras"]["advances_others_breakdown"].setdefault(
            label, {"values": [None, None], "sources": set(), "pages": set()}
        )
        for fr in range(2):
            if tgt["values"][fr] is None and entry.get("values", [None, None])[fr] is not None:
                tgt["values"][fr] = entry.get("values", [None, None])[fr]
        tgt["sources"].update(entry.get("sources", set()))
        tgt["pages"].update(entry.get("pages", set()))

    for label, entry in (secondary["extras"].get("other_assets_others_breakdown") or {}).items():
        tgt = primary["extras"]["other_assets_others_breakdown"].setdefault(
            label, {"values": [None, None], "sources": set(), "pages": set()}
        )
        for fr in range(2):
            if tgt["values"][fr] is None and entry.get("values", [None, None])[fr] is not None:
                tgt["values"][fr] = entry.get("values", [None, None])[fr]
        tgt["sources"].update(entry.get("sources", set()))
        tgt["pages"].update(entry.get("pages", set()))

    if not primary["extras"].get("verification_lines"):
        primary["extras"]["verification_lines"] = list(secondary["extras"].get("verification_lines", []))
    elif len(primary["extras"]["verification_lines"]) < 3:
        primary["extras"]["verification_lines"].extend(secondary["extras"].get("verification_lines", []))
    primary["extras"]["unmatched_lines"].extend(secondary["extras"]["unmatched_lines"])
    return primary


# ── post-fixes and derived totals ─────────────────────────────────────────────
ADV_WITHOUT_OTHERS_KEYS = [
    "adv_reserve_deposits",
    "adv_application_money",
    "adv_prepayments",
    "adv_directors_officers",
    "adv_advance_tax_tds",
    "adv_gst_credit",
]

OA_WITHOUT_OTHERS_KEYS = [
    "oa_income_accrued_on_investments",
    "oa_outstanding_premiums_total",
    "oa_outstanding_premiums_less_prov",
    "oa_agents_balances_total",
    "oa_foreign_agencies_balances",
    "oa_due_from_other_entities_total",
    "oa_due_from_other_entities_less_prov",
    "oa_investments_policyholders_fund",
    "oa_interest_unclaimed_policyholders",
    "oa_due_from_subsidiaries_holding",
    "oa_investments_unclaimed_total",
    "oa_recovery_bank_guarantee",
]

KSHEMA_OA_WITHOUT_OTHERS_KEYS = [
    "oa_income_accrued_on_investments",
    "oa_outstanding_premiums_total",
    "oa_outstanding_premiums_less_prov",
    "oa_agents_balances_total",
    "oa_foreign_agencies_balances",
    "oa_due_from_other_entities_total",
    "oa_due_from_other_entities_less_prov",
    "oa_investments_policyholders_fund",
    "oa_interest_unclaimed_policyholders",
    "oa_due_from_subsidiaries_holding",
    "oa_investments_unclaimed_total",
    "oa_recovery_bank_guarantee",
]

ADV_ZERO_DEFAULT_KEYS = [
    "adv_reserve_deposits",
    "adv_application_money",
    "adv_directors_officers",
    "adv_gst_credit",
]

OA_ZERO_DEFAULT_KEYS = [
    "oa_outstanding_premiums_total",
    "oa_outstanding_premiums_less_prov",
    "oa_agents_balances_total",
    "oa_agents_balances",
    "oa_agents_balances_less_prov",
    "oa_foreign_agencies_balances",
    "oa_investments_policyholders_fund",
    "oa_interest_unclaimed_policyholders",
    "oa_due_from_subsidiaries_holding",
    "oa_investments_unclaimed_total",
    "oa_investments_unclaimed_investments",
    "oa_investment_income_unclaimed",
    "oa_assets_unclaimed_policyholders",
    "oa_recovery_bank_guarantee",
]


def _apply_total_rules(data, company_key=""):
    """Apply dynamic NL-16 total rules without forcing pooled sub-items over PDF totals.

    Important correction:
    The ``*_others_pool`` values are extracted from detailed rows under an "Others"
    bucket. They are useful as a breakdown, but they are not always equal to the
    explicit PDF "Others" total because insurers may disclose rolled-up/implicit
    rows, collapsed subtotal rows, or netted amounts.  Therefore:
      1. explicit PDF totals are preserved whenever extracted;
      2. calculated values are used only to fill blanks;
      3. pooled Others are used only as a fallback when the explicit Others cell
         and the Total-minus-Without-Others calculation are both unavailable.
    This keeps Master and Verification sheets aligned to the PDF while avoiding
    false validation failures.
    """
    key = _canonical_company_key(company_key or "") or ""

    for fr in range(2):
        row = data["rows"][fr]

        # Component totals that can safely be resolved from explicit child rows.
        _set_metric(row, "oa_outstanding_premiums_total",
                    _resolve_total(row[INDEX_BY_KEY["oa_outstanding_premiums_total"]],
                                   [row[INDEX_BY_KEY["oa_outstanding_premiums_total"]], None]))

        agents_total_cur = _to_calc_number(row[INDEX_BY_KEY["oa_agents_balances_total"]])
        agents = _to_calc_number(row[INDEX_BY_KEY["oa_agents_balances"]])
        less = _to_calc_number(row[INDEX_BY_KEY["oa_agents_balances_less_prov"]])
        if agents is not None and (agents_total_cur is None or abs(agents_total_cur) <= 0.0001):
            row[INDEX_BY_KEY["oa_agents_balances_total"]] = _net_base_less(agents, less)

        # Preserve explicit total; do not add provisions (avoid inflating AA).
        # If the total is missing, leave it blank rather than summing provisions.

        _set_metric(row, "oa_investments_unclaimed_total",
                    _resolve_total(row[INDEX_BY_KEY["oa_investments_unclaimed_total"]],
                                   [row[INDEX_BY_KEY["oa_investments_unclaimed_investments"]],
                                    row[INDEX_BY_KEY["oa_investment_income_unclaimed"]],
                                    row[INDEX_BY_KEY["oa_assets_unclaimed_policyholders"]]]))

        adv_rule_locked = False
        oa_rule_locked = False
        if key == "kshema":
            explicit_adv_total = _to_calc_number(row[INDEX_BY_KEY["adv_total"]])
            explicit_oa_total = _to_calc_number(row[INDEX_BY_KEY["oa_total"]])
            adv_rule_locked = explicit_adv_total is not None
            oa_rule_locked = explicit_oa_total is not None
            if adv_rule_locked:
                kshema_adv_without = _sum_non_none([row[INDEX_BY_KEY[k]] for k in ADV_WITHOUT_OTHERS_KEYS])
                if kshema_adv_without is not None:
                    row[INDEX_BY_KEY["adv_without_others_total"]] = kshema_adv_without
                    row[INDEX_BY_KEY["adv_others_total"]] = explicit_adv_total - kshema_adv_without
            if oa_rule_locked:
                kshema_oa_without = _sum_non_none([row[INDEX_BY_KEY[k]] for k in KSHEMA_OA_WITHOUT_OTHERS_KEYS])
                if kshema_oa_without is not None:
                    row[INDEX_BY_KEY["oa_without_others_total"]] = kshema_oa_without
                    row[INDEX_BY_KEY["oa_others_total"]] = explicit_oa_total - kshema_oa_without

        # ── ADVANCES totals ────────────────────────────────────────────────
        if not adv_rule_locked:
            explicit_adv_without = _to_calc_number(row[INDEX_BY_KEY["adv_without_others_total"]])
            explicit_adv_total = _to_calc_number(row[INDEX_BY_KEY["adv_total"]])
            explicit_adv_others = _to_calc_number(row[INDEX_BY_KEY["adv_others_total"]])
            pool_adv_others = _to_calc_number(data.get("extras", {}).get("advances_others_pool", [None, None])[fr])

            # Rescue Column P/GST only when the PDF has an explicit Without-Others
            # total and the components K:O are present. This fills a blank component;
            # it never overwrites an extracted GST value.
            p_current = _to_calc_number(row[INDEX_BY_KEY["adv_gst_credit"]])
            k_to_o_sum = _sum_non_none([
                row[INDEX_BY_KEY["adv_reserve_deposits"]],
                row[INDEX_BY_KEY["adv_application_money"]],
                row[INDEX_BY_KEY["adv_prepayments"]],
                row[INDEX_BY_KEY["adv_directors_officers"]],
                row[INDEX_BY_KEY["adv_advance_tax_tds"]],
            ])
            # Do not derive GST/ITC from Without-Others balancing. That wrongly
            # converts non-GST rows such as Security Deposits into Column P.
            # Column P must come only from an actual GST/ITC label in ADVANCES.
            if False:
                row[INDEX_BY_KEY["adv_gst_credit"]] = explicit_adv_without - k_to_o_sum

            computed_adv_without = _sum_non_none([row[INDEX_BY_KEY[k]] for k in ADV_WITHOUT_OTHERS_KEYS])
            adv_without = explicit_adv_without if explicit_adv_without is not None else computed_adv_without

            # Final Others must reconcile to TOTAL - Without Others whenever both
            # are available. Plain rows named "Others" may be sub-items, not the
            # statutory Others total.
            if explicit_adv_total is not None and adv_without is not None:
                adv_others = explicit_adv_total - adv_without
            elif explicit_adv_others is not None:
                adv_others = explicit_adv_others
            elif pool_adv_others is not None and abs(pool_adv_others) > 1e-9:
                adv_others = pool_adv_others
            else:
                adv_others = None

            if explicit_adv_total is not None:
                adv_total = explicit_adv_total
            elif adv_without is not None and adv_others is not None:
                adv_total = adv_without + adv_others
            else:
                adv_total = None

            if adv_without is None and adv_total is not None and adv_others is not None:
                adv_without = adv_total - adv_others

            row[INDEX_BY_KEY["adv_without_others_total"]] = adv_without
            row[INDEX_BY_KEY["adv_others_total"]] = adv_others
            row[INDEX_BY_KEY["adv_total"]] = adv_total

        # ── OTHER ASSETS totals ─────────────────────────────────────────────
        if not oa_rule_locked:
            explicit_oa_without = _to_calc_number(row[INDEX_BY_KEY["oa_without_others_total"]])
            explicit_oa_total = _to_calc_number(row[INDEX_BY_KEY["oa_total"]])
            explicit_oa_others = _to_calc_number(row[INDEX_BY_KEY["oa_others_total"]])
            pool_oa_others = _to_calc_number(data.get("extras", {}).get("other_assets_others_pool", [None, None])[fr])

            computed_oa_without = _sum_non_none([row[INDEX_BY_KEY[k]] for k in OA_WITHOUT_OTHERS_KEYS])
            oa_without = explicit_oa_without if explicit_oa_without is not None else computed_oa_without

            oa_total = explicit_oa_total
            if oa_total is None:
                adv_total_for_fallback = _to_calc_number(row[INDEX_BY_KEY["adv_total"]])
                gt_for_fallback = _to_calc_number(row[INDEX_BY_KEY["grand_total"]])
                if adv_total_for_fallback is not None and gt_for_fallback is not None:
                    oa_total = gt_for_fallback - adv_total_for_fallback

            # Final Others must reconcile to TOTAL(B) - Without Others whenever
            # both are available. Plain "Others - -" heading rows must not lock
            # Column AJ to zero.
            if oa_total is not None and oa_without is not None:
                oa_others = oa_total - oa_without
            elif explicit_oa_others is not None:
                oa_others = explicit_oa_others
            elif pool_oa_others is not None and abs(pool_oa_others) > 1e-9:
                oa_others = pool_oa_others
            else:
                oa_others = None

            if oa_total is None and oa_without is not None and oa_others is not None:
                oa_total = oa_without + oa_others
            if oa_without is None and oa_total is not None and oa_others is not None:
                oa_without = oa_total - oa_others

            row[INDEX_BY_KEY["oa_without_others_total"]] = oa_without
            row[INDEX_BY_KEY["oa_others_total"]] = oa_others
            row[INDEX_BY_KEY["oa_total"]] = oa_total

        explicit_gt = _to_calc_number(row[INDEX_BY_KEY["grand_total"]])
        computed_gt = _sum_non_none([row[INDEX_BY_KEY["adv_total"]], row[INDEX_BY_KEY["oa_total"]]])
        row[INDEX_BY_KEY["grand_total"]] = explicit_gt if explicit_gt is not None else computed_gt

    return data

def _apply_company_post_fixes(data, company_key):
    key = (company_key or "").lower()

    # First repair statutory OTHER ASSETS placements before totals are derived.
    # This is global and prevents Due-from/reinsurer amounts from remaining in
    # Agent's Balances or Others buckets for any insurer.
    data = _sanitize_oa_due_from_entities(data)

    for fr in range(2):
        row = data["rows"][fr]

        # global and company pools already collected in parser; these are direct remaps if source landed elsewhere
        if key in {"aicof", "aic"}:
            # interest accrued but not due must be in AH (oa_investment_income_unclaimed)
            pass

        if key in {"royal", "royalsundaram"}:
            pass

        # derive totals after remaps
    data = _apply_total_rules(data, company_key=company_key)
    return data


# ── metadata extraction ───────────────────────────────────────────────────────
def extract_nl16_meta(pdf_bytes, filename="", company_key=""):
    meta = {
        "nl_code": NL_CODE,
        "source_file": filename or "",
        "company_key": _canonical_company_key(company_key or ""),
        "company_name": "",
        "quarter_info": "",
        "quarter": "",
        "year": None,
        "year_info": "",
    }
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            first_pages = "\n".join((page.extract_text() or "") for page in pdf.pages[:3])
    except Exception:
        first_pages = ""

    detected_key = meta["company_key"] or detect_company(filename, pdf_bytes, filename)
    meta["company_key"] = _canonical_company_key(detected_key or "")
    company_name, company_code, sector, industry_competitors, gi_type = get_company_meta(meta["company_key"])
    meta["company_name"] = company_name
    meta["company_code"] = company_code
    meta["sector"] = sector
    meta["industry_competitors"] = industry_competitors
    meta["gi_companies_type"] = gi_type

    m = re.search(r"(?:as at|date:)\s*([0-9]{1,2}[a-z]{0,2}\s+[A-Za-z]+\s+[0-9]{4}|[A-Za-z]+\s+[0-9]{1,2},?\s+[0-9]{4}|[0-9]{1,2}\s+[A-Za-z]+\s*,?\s*[0-9]{4})", first_pages, flags=re.IGNORECASE)
    if m:
        quarter_dt = m.group(1)
        meta["quarter_info"] = f"As at {quarter_dt.replace(',', '')}"
        year, month, _ = _parse_date_tokens(quarter_dt)
        if year:
            meta["year"] = year
            if month in (6, 9, 12):
                meta["quarter"] = {6: "Q1", 9: "Q2", 12: "Q3"}[month]
                meta["year_info"] = "Current Year"
            elif month == 3:
                meta["quarter"] = "Q4"
                meta["year_info"] = "Previous Year"
    return meta


# ── top-level orchestrator ────────────────────────────────────────────────────
def extract_nl16_from_pdf(pdf_bytes, current_date, prev_date, company_key="", filename=""):
    meta = extract_nl16_meta(pdf_bytes, filename=filename, company_key=company_key)
    data = _empty_nl16_data()
    data["meta"] = meta

    tables = _collect_tables(pdf_bytes)
    pages = _extract_text_lines(pdf_bytes)
    data["meta"]["signals"] = _scan_extraction_signals(pages, tables=tables)

    for item in tables:
        parsed = _parse_main_table(
            item["table"],
            current_date,
            prev_date,
            company_key=meta["company_key"],
            page_num=item.get("page"),
        )
        data = _merge_data(data, parsed)

    record_verification = len(data["extras"].get("verification_lines", [])) < 3
    text_data = _parse_from_text_lines(
        pages,
        current_date,
        prev_date,
        company_key=meta["company_key"],
        record_verification=record_verification,
    )
    data = _merge_data(data, text_data)
    data = _apply_adv_gst_from_text_lines(pages, data)

    # Keep immutable raw extraction values for verification sheets.
    data["raw_rows"] = copy.deepcopy(data["rows"])

    data = _remove_gst_from_adv_others(data)
    data = _apply_company_post_fixes(data, meta["company_key"])
    data["raw_rows"] = copy.deepcopy(data["rows"])
    return data


# ── validation ────────────────────────────────────────────────────────────────
def _numbers_close(a, b, tol=0.05):
    na = _to_calc_number(a)
    nb = _to_calc_number(b)
    if na is None or nb is None:
        return True
    return abs(na - nb) <= tol


def _append_validation_issue(issues, filename, company_name, company_key, severity, check_name, row_idx, expected, actual, message):
    issues.append({
        "filename": filename or "",
        "company_name": company_name or "",
        "company_key": company_key or "",
        "severity": severity,
        "check_name": check_name,
        "row_index": row_idx,
        "expected": expected,
        "actual": actual,
        "message": message,
    })


def run_nl16_validations(results):
    issues = []
    for r in results:
        r = _sanitize_nl16_result(r)
        data = r["nl16_data"]
        filename = r.get("filename", "")
        company_name = r.get("company_name", "")
        company_key = r.get("company_key", "")
        key = _canonical_company_key(company_key or "") or ""
        signals = (data.get("meta", {}) or {}).get("signals", {}) or {}

        for fr in range(2):
            row = data["rows"][fr]

            adv_without = _sum_non_none([row[INDEX_BY_KEY[k]] for k in ADV_WITHOUT_OTHERS_KEYS])
            if signals.get("has_advances_section") and _to_calc_number(row[INDEX_BY_KEY["adv_total"]]) is None:
                _append_validation_issue(
                    issues,
                    filename,
                    company_name,
                    company_key,
                    "FAIL",
                    "adv_total_missing",
                    fr,
                    "non-blank ADVANCES total expected",
                    row[INDEX_BY_KEY["adv_total"]],
                    "Column S (ADVANCES total) should be extracted from PDF but is blank",
                )
            if adv_without is not None and not _numbers_close(row[INDEX_BY_KEY["adv_without_others_total"]], adv_without):
                _append_validation_issue(issues, filename, company_name, company_key, "FAIL", "adv_without_others_total", fr, adv_without, row[INDEX_BY_KEY["adv_without_others_total"]], "ADVANCES Without Others total mismatch")

            adv_expected_others = None
            if _to_calc_number(row[INDEX_BY_KEY["adv_total"]]) is not None and adv_without is not None:
                adv_expected_others = _to_calc_number(row[INDEX_BY_KEY["adv_total"]]) - adv_without
            if adv_expected_others is not None and not _numbers_close(row[INDEX_BY_KEY["adv_others_total"]], adv_expected_others):
                _append_validation_issue(issues, filename, company_name, company_key, "FAIL", "adv_others_total", fr, adv_expected_others, row[INDEX_BY_KEY["adv_others_total"]], "ADVANCES Others total must be Total - Without Others")

            # Do not validate ADVANCES Others total against the pooled sub-items.
            # The pool is an audit/breakdown extraction only and may be partial or netted;
            # the explicit PDF Others total / Total-minus-Without-Others value is authoritative.

            oa_without_keys = KSHEMA_OA_WITHOUT_OTHERS_KEYS if key == "kshema" else OA_WITHOUT_OTHERS_KEYS
            oa_without = _sum_non_none([row[INDEX_BY_KEY[k]] for k in oa_without_keys])
            if signals.get("has_other_assets_section") and _to_calc_number(row[INDEX_BY_KEY["oa_total"]]) is None:
                _append_validation_issue(
                    issues,
                    filename,
                    company_name,
                    company_key,
                    "FAIL",
                    "oa_total_missing",
                    fr,
                    "non-blank OTHER ASSETS total expected",
                    row[INDEX_BY_KEY["oa_total"]],
                    "Column AM (OTHER ASSETS total) should be extracted from PDF but is blank",
                )
            if oa_without is not None and not _numbers_close(row[INDEX_BY_KEY["oa_without_others_total"]], oa_without):
                _append_validation_issue(issues, filename, company_name, company_key, "FAIL", "oa_without_others_total", fr, oa_without, row[INDEX_BY_KEY["oa_without_others_total"]], "OTHER ASSETS Without Others total mismatch")

            oa_expected_others = None
            if _to_calc_number(row[INDEX_BY_KEY["oa_total"]]) is not None and oa_without is not None:
                oa_expected_others = _to_calc_number(row[INDEX_BY_KEY["oa_total"]]) - oa_without
            if oa_expected_others is not None and not _numbers_close(row[INDEX_BY_KEY["oa_others_total"]], oa_expected_others):
                _append_validation_issue(issues, filename, company_name, company_key, "FAIL", "oa_others_total", fr, oa_expected_others, row[INDEX_BY_KEY["oa_others_total"]], "OTHER ASSETS Others total must be Total - Without Others")

            # Do not validate OTHER ASSETS Others total against pooled sub-items.
            # The pool is retained in Others_of_OTHER_ASSETS for traceability, but it is
            # not a strict equality control against the PDF's displayed Others total.

            gt_expected = _sum_non_none([row[INDEX_BY_KEY["adv_total"]], row[INDEX_BY_KEY["oa_total"]]])
            if gt_expected is not None and not _numbers_close(row[INDEX_BY_KEY["grand_total"]], gt_expected):
                _append_validation_issue(issues, filename, company_name, company_key, "FAIL", "grand_total", fr, gt_expected, row[INDEX_BY_KEY["grand_total"]], "Grand total must equal ADVANCES total + OTHER ASSETS total")

            # Extraction quality checks to catch silent mapping misses.
            if signals.get("has_adv_gst_label") and signals.get("has_adv_gst_numeric") and _to_calc_number(row[INDEX_BY_KEY["adv_gst_credit"]]) is None:
                _append_validation_issue(
                    issues,
                    filename,
                    company_name,
                    company_key,
                    "FAIL",
                    "adv_gst_credit_missing",
                    fr,
                    "non-blank value expected when GST/ITC label exists in PDF",
                    row[INDEX_BY_KEY["adv_gst_credit"]],
                    "Column P (GST/ITC credit) appears missing although GST/ITC keywords are present in source PDF",
                )

            adv_components = [
                _to_calc_number(row[INDEX_BY_KEY["adv_reserve_deposits"]]),
                _to_calc_number(row[INDEX_BY_KEY["adv_application_money"]]),
                _to_calc_number(row[INDEX_BY_KEY["adv_prepayments"]]),
                _to_calc_number(row[INDEX_BY_KEY["adv_directors_officers"]]),
                _to_calc_number(row[INDEX_BY_KEY["adv_advance_tax_tds"]]),
                _to_calc_number(row[INDEX_BY_KEY["adv_gst_credit"]]),
            ]
            adv_total_num = _to_calc_number(row[INDEX_BY_KEY["adv_total"]])
            if adv_total_num is not None and all(v is None for v in adv_components):
                _append_validation_issue(
                    issues,
                    filename,
                    company_name,
                    company_key,
                    "FAIL",
                    "adv_components_all_blank",
                    fr,
                    "at least one ADV component non-blank when ADV total exists",
                    adv_components,
                    "ADVANCES total exists but all component columns K-P are blank",
                )

            if (
                signals.get("has_adv_gst_label")
                and signals.get("has_adv_gst_numeric")
                and adv_total_num is not None
                and _to_calc_number(row[INDEX_BY_KEY["adv_gst_credit"]]) is None
                and any(v is not None for v in adv_components[:5])
            ):
                _append_validation_issue(
                    issues,
                    filename,
                    company_name,
                    company_key,
                    "WARN",
                    "adv_col_p_blank",
                    fr,
                    "Column P may be expected based on nearby ADV component extraction",
                    row[INDEX_BY_KEY["adv_gst_credit"]],
                    "Column P is blank; verify GST/ITC credit placement against PDF",
                )

            unmatched_adv = [u for u in data.get("extras", {}).get("unmatched_lines", []) if (u.get("section") or "") == "adv"]
            if len(unmatched_adv) >= 8:
                _append_validation_issue(
                    issues,
                    filename,
                    company_name,
                    company_key,
                    "WARN",
                    "high_unmatched_adv_lines",
                    fr,
                    "< 20 unmatched ADV lines",
                    len(unmatched_adv),
                    "High unmatched ADVANCES lines may indicate mapping gaps",
                )

            if all(v is None for v in row):
                _append_validation_issue(issues, filename, company_name, company_key, "WARN", "empty_row", fr, "at least one value", "", "All extracted metric slots are blank")

    return issues


def write_nl16_validation_report_csv(issues, report_csv_path):
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["filename", "company_name", "company_key", "severity", "check_name", "row_index", "expected", "actual", "message"]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(issues)


# ── Excel layer ───────────────────────────────────────────────────────────────
_THIN = Side(style="thin", color="000000")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="BDD7EE")
_SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
_META_FILL = PatternFill("solid", fgColor="E2EFDA")
_DATA_FILL = PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL = PatternFill("solid", fgColor="EEF4FB")
_WARN_FILL = PatternFill("solid", fgColor="FFF3CD")
_FAIL_FILL = PatternFill("solid", fgColor="F8D7DA")
_F_HDR = Font(bold=True, name="Aptos Narrow", size=11)
_F_SUB = Font(bold=False, name="Aptos Narrow", size=11)
_F_DATA = Font(bold=False, name="Aptos Narrow", size=10)
_AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
_AL_R = Alignment(horizontal="right", vertical="center", wrap_text=False)


def _col_letter(col_1based):
    col_0, letters = col_1based - 1, ""
    while col_0 >= 0:
        letters = chr(col_0 % 26 + ord("A")) + letters
        col_0 = col_0 // 26 - 1
    return letters


def _wc(ws, row, col, value, font, align, fill, num_fmt=None):
    c = ws.cell(row=row, column=col)
    c.value = value
    c.font = font
    c.alignment = align
    c.fill = fill
    c.border = _BORDER
    if num_fmt and isinstance(value, (int, float)):
        c.number_format = num_fmt


def _write_nl16_header_rows(ws):
    for col in range(1, 41):
        ws.column_dimensions[_col_letter(col)].width = 16
    for r in [1, 2, 3, 4]:
        ws.row_dimensions[r].height = 34

    # Meta headers
    for idx, hdr in enumerate(META_HEADERS, start=1):
        _wc(ws, 1, idx, hdr, _F_HDR, _AL_C, _META_FILL)
        _wc(ws, 2, idx, None, _F_SUB, _AL_C, _META_FILL)
        _wc(ws, 3, idx, None, _F_SUB, _AL_C, _META_FILL)
        _wc(ws, 4, idx, None, _F_SUB, _AL_C, _META_FILL)

    # Data headers from Excel format
    for col, key, hdr1, hdr2, hdr3 in COL_DEFS:
        fill = _HDR_FILL if hdr1 in {"ADVANCES", "GRAND TOTAL"} else _SUB_FILL
        _wc(ws, 1, col, hdr1, _F_HDR, _AL_C, fill)
        _wc(ws, 2, col, hdr2, _F_SUB, _AL_C, fill)
        _wc(ws, 3, col, hdr3, _F_SUB, _AL_C, fill)
        _wc(ws, 4, col, None, _F_SUB, _AL_C, fill)


def _write_nl16_company_rows(ws, nl16_data, company_name, company_code, quarter, current_date, prev_date, year, year_info, sector, industry_competitors, gi_companies_type, start_row, row_fill):
    cur_row = start_row
    for row_idx, is_current in ROW_META:
        ws.row_dimensions[cur_row].height = 16
        qtr_info = current_date if is_current else prev_date
        meta_vals = [
            company_name, company_code, NL_CODE, quarter, qtr_info, int(year) if year else None,
            year_info, sector, industry_competitors, gi_companies_type,
        ]
        for col_idx, val in enumerate(meta_vals, start=1):
            _wc(ws, cur_row, col_idx, val, _F_DATA, _AL_L, row_fill)
        for col, key, _, _, _ in COL_DEFS:
            val = nl16_data["rows"][row_idx][INDEX_BY_KEY[key]]
            _wc(ws, cur_row, col, val, _F_DATA, _AL_R, row_fill, "#,##0.00" if isinstance(val, (int, float)) else None)
        cur_row += 1
    return cur_row



def _remove_gst_from_adv_others(data):
    """Move any GST/ITC-labelled Others breakdown line to Column P and remove it
    from ADVANCES Others pools/breakdowns. This is a dynamic safety net for rows
    that entered the Others bucket before canonical routing had enough context.
    """
    extras = data.get("extras", {})
    breakdown = extras.get("advances_others_breakdown", {}) or {}
    remove_labels = []
    for label, entry in list(breakdown.items()):
        if not _is_adv_gst_credit_label(label):
            continue
        vals = entry.get("values", [None, None])
        for fr in range(2):
            v = vals[fr] if fr < len(vals) else None
            if v is None:
                continue
            # Place in Column P if it is not already populated. Do not overwrite
            # an existing explicit Column P value from a cleaner parse.
            if _to_calc_number(data["rows"][fr][INDEX_BY_KEY["adv_gst_credit"]]) is None:
                _set_metric(data["rows"][fr], "adv_gst_credit", v)
            n = _to_calc_number(v)
            if n is not None:
                extras["advances_others_pool"][fr] = (extras.get("advances_others_pool", [0.0, 0.0])[fr] or 0.0) - n
        remove_labels.append(label)
    for label in remove_labels:
        breakdown.pop(label, None)
    # Avoid negative-zero noise in pools.
    for fr in range(2):
        if abs(extras.get("advances_others_pool", [0.0, 0.0])[fr] or 0.0) < 1e-9:
            extras["advances_others_pool"][fr] = 0.0
    return data


def _sanitize_nl16_result(result):
    data = result.get("nl16_data") or {}
    if data:
        _remove_gst_from_adv_others(data)
        _sanitize_oa_due_from_entities(data)
        _apply_total_rules(data, company_key=result.get("company_key", ""))
        # Verification mapping must compare final Master values with final
        # verification values. Raw PDF line detail remains in verification_lines.
        data["raw_rows"] = copy.deepcopy(data.get("rows", []))
    return result


def _write_pdf_like_others_sheet(wb, sheet_name, results, breakdown_key, title):
    """Write Others breakdown in a PDF-like company-wise layout instead of a flat dump."""
    ws = wb.create_sheet(title=sheet_name)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
    _wc(ws, 1, 1, title, _F_HDR, _AL_C, _HDR_FILL)
    row = 3
    for r in results:
        breakdown = (r.get("nl16_data", {}).get("extras", {}) or {}).get(breakdown_key, {}) or {}
        # Skip GST rows from ADV Others sheet even if a stale object reaches here.
        if breakdown_key == "advances_others_breakdown":
            breakdown = {k: v for k, v in breakdown.items() if not _is_adv_gst_credit_label(k)}
        visible = []
        for label, entry in breakdown.items():
            vals = entry.get("values", [None, None])
            cy = vals[0] if len(vals) > 0 else None
            py = vals[1] if len(vals) > 1 else None
            if cy is None and py is None:
                continue
            visible.append((label, entry, cy, py))
        if not visible:
            continue
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        _wc(ws, row, 1, f"{r.get('company_name','')} | {r.get('company_code','')} | {r.get('quarter','')} | {r.get('year','')} | Source: {r.get('filename','')}", _F_HDR, _AL_L, _SUB_FILL)
        row += 1
        headers = ["Sr No", "Particulars / Others Line Item", r.get("current_date", "Current Period"), r.get("prev_date", "Previous Period"), "Source", "Page", "Mapped Bucket"]
        for ci, h in enumerate(headers, 1):
            _wc(ws, row, ci, h, _F_HDR, _AL_C, _HDR_FILL)
        row += 1
        for idx, (label, entry, cy, py) in enumerate(sorted(visible, key=lambda x: str(x[0]).lower()), 1):
            sources = ", ".join(sorted(str(x) for x in entry.get("sources", set()) if x))
            pages = ", ".join(sorted(str(x) for x in entry.get("pages", set()) if x))
            vals = [idx, label, cy, py, sources, pages, "ADVANCES Others" if breakdown_key == "advances_others_breakdown" else "OTHER ASSETS Others"]
            for ci, val in enumerate(vals, 1):
                _wc(ws, row, ci, val, _F_DATA, _AL_R if ci in (1,3,4) and isinstance(val, (int, float)) else _AL_L, _DATA_FILL, "#,##0.00" if isinstance(val, (int, float)) else None)
            row += 1
        row += 1
    if row == 3:
        _wc(ws, row, 1, "No Others line items extracted", _F_DATA, _AL_L, _DATA_FILL)
    ws.freeze_panes = "A4"
    widths = {1:10, 2:70, 3:18, 4:18, 5:16, 6:10, 7:24}
    for col, width in widths.items():
        ws.column_dimensions[_col_letter(col)].width = width
    _style_validation_sheet(ws, header_rows=(1,))
    return ws

def build_consolidated_nl16_excel(results):
    results = [_sanitize_nl16_result(r) for r in results]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master_Data"
    _write_nl16_header_rows(ws)

    next_row = 5
    for idx, r in enumerate(results):
        row_fill = _DATA_FILL if idx % 2 == 0 else _ALT_FILL
        next_row = _write_nl16_company_rows(
            ws, r["nl16_data"], r["company_name"], r["company_code"], r["quarter"],
            r["current_date"], r["prev_date"], r["year"], r["year_info"], r["sector"],
            r["industry_competitors"], r["gi_companies_type"], next_row, row_fill
        )

    ws.freeze_panes = "A5"
    ws_meta = wb.create_sheet(title="_meta")
    meta_rows = [
        ["Key", "Value"],
        ["extraction_date", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["files_processed", len(results)],
        ["files_succeeded", len(results)],
        ["files_failed", 0],
        ["sheet_name", "Master_Data"],
    ]
    for rr in meta_rows:
        ws_meta.append(rr)
    for row in ws_meta.iter_rows():
        for c in row:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row == 1:
                c.font = _F_HDR
                c.fill = _HDR_FILL

    _write_pdf_like_others_sheet(
        wb,
        "Others_of_ADVANCES",
        results,
        "advances_others_breakdown",
        "NL-16 Others of ADVANCES — PDF-like Extracted Breakup",
    )
    _write_pdf_like_others_sheet(
        wb,
        "Others_of_OTHER_ASSETS",
        results,
        "other_assets_others_breakdown",
        "NL-16 Others of OTHER ASSETS — PDF-like Extracted Breakup",
    )

    for r in results:
        _write_nl16_verification_sheet(wb, r)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def build_single_nl16_excel(result):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = (result["company_name"] or "NL16")[:31]
    _write_nl16_header_rows(ws)
    _write_nl16_company_rows(
        ws, result["nl16_data"], result["company_name"], result["company_code"], result["quarter"],
        result["current_date"], result["prev_date"], result["year"], result["year_info"],
        result["sector"], result["industry_competitors"], result["gi_companies_type"], 5, _DATA_FILL
    )
    ws.freeze_panes = "A5"
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def _style_validation_sheet(ws, header_rows=(1,)):
    for row in ws.iter_rows():
        for c in row:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row in header_rows:
                c.font = _F_HDR
                c.fill = _HDR_FILL


def _style_validation_title_row(ws, title, max_col):
    ws.insert_rows(1)
    ws.cell(row=1, column=1, value=title)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    tcell = ws.cell(row=1, column=1)
    tcell.font = _F_HDR
    tcell.fill = _SUB_FILL
    tcell.alignment = _AL_L


def _safe_unique_sheet_name(wb, base_name):
    base = re.sub(r"[\\/*?:\[\]]", "_", str(base_name or "Sheet"))
    base = (base[:31] or "Sheet").strip()
    name = base
    i = 1
    while name in wb.sheetnames:
        suffix = f"_{i}"
        name = (base[: 31 - len(suffix)] + suffix).strip()
        i += 1
    return name


def _write_nl16_verification_sheet(wb, result):
    sheet_base = f"{result.get('company_name','COMP')}_{result.get('quarter','Q')}_{result.get('year','Y')}"
    ws = wb.create_sheet(_safe_unique_sheet_name(wb, sheet_base))
    company_name = result.get("company_name", "")
    company_code = result.get("company_code", "")
    quarter = result.get("quarter", "")
    year = result.get("year", "")
    source_file = Path(result.get("filename") or "").name
    # Use final rows for the mapping block so Validation can compare the same
    # values that are written in Master_Data. Source-level PDF lines above still
    # show the raw extracted labels and values.
    raw_rows = result["nl16_data"].get("rows") or result["nl16_data"].get("raw_rows")

    ws.merge_cells("A1:D1")
    _wc(ws, 1, 1, f"NL-16 Verification Sheet - {company_name}", _F_HDR, _AL_C, _HDR_FILL)
    _wc(ws, 2, 1, "Company", _F_SUB, _AL_L, _ALT_FILL)
    _wc(ws, 2, 2, company_name, _F_DATA, _AL_L, _DATA_FILL)
    _wc(ws, 2, 3, "Company Code", _F_SUB, _AL_L, _ALT_FILL)
    _wc(ws, 2, 4, company_code, _F_DATA, _AL_L, _DATA_FILL)
    _wc(ws, 3, 1, "Quarter", _F_SUB, _AL_L, _ALT_FILL)
    _wc(ws, 3, 2, quarter, _F_DATA, _AL_L, _DATA_FILL)
    _wc(ws, 3, 3, "Year", _F_SUB, _AL_L, _ALT_FILL)
    _wc(ws, 3, 4, year, _F_DATA, _AL_L, _DATA_FILL)
    _wc(ws, 4, 1, "Source File", _F_SUB, _AL_L, _ALT_FILL)
    ws.merge_cells("B4:D4")
    _wc(ws, 4, 2, source_file, _F_DATA, _AL_L, _DATA_FILL)

    headers = ["Section", "Label", "Current Period", "Previous Period", "Source", "Page"]
    for ci, hdr in enumerate(headers, 1):
        _wc(ws, 6, ci, hdr, _F_HDR, _AL_C, _HDR_FILL)

    vlines = result["nl16_data"].get("extras", {}).get("verification_lines", [])
    ordered = []
    index = {}
    for vl in vlines:
        key = (
            str(vl.get("section") or ""),
            str(vl.get("label") or ""),
            str(vl.get("source") or ""),
            str(vl.get("page") or ""),
        )
        if key not in index:
            index[key] = len(ordered)
            ordered.append({
                "section": vl.get("section"),
                "label": vl.get("label"),
                "values": [None, None],
                "source": vl.get("source"),
                "page": vl.get("page"),
            })
        pos = index[key]
        fr = vl.get("fr")
        if fr in (0, 1):
            ordered[pos]["values"][fr] = vl.get("value")

    out_row = 7
    last_section = None
    section_fill = PatternFill("solid", fgColor="D9E2F3")
    for item in ordered:
        section = (item.get("section") or "").upper()
        if section and section != last_section:
            ws.merge_cells(start_row=out_row, start_column=1, end_row=out_row, end_column=6)
            _wc(ws, out_row, 1, section, _F_SUB, _AL_L, section_fill)
            out_row += 1
            last_section = section
        cy, py = item["values"]
        _wc(ws, out_row, 1, section or "", _F_DATA, _AL_L, _DATA_FILL)
        _wc(ws, out_row, 2, item.get("label"), _F_DATA, _AL_L, _DATA_FILL)
        _wc(ws, out_row, 3, cy, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if isinstance(cy, (int, float)) else None)
        _wc(ws, out_row, 4, py, _F_DATA, _AL_R, _DATA_FILL, "#,##0.00" if isinstance(py, (int, float)) else None)
        _wc(ws, out_row, 5, item.get("source"), _F_DATA, _AL_L, _DATA_FILL)
        _wc(ws, out_row, 6, item.get("page"), _F_DATA, _AL_L, _DATA_FILL)
        out_row += 1

    out_row += 2
    _wc(ws, out_row, 1, "Verification_Mapping", _F_HDR, _AL_L, _HDR_FILL)
    out_row += 1
    map_headers = ["Company_Code", "Quarter", "Year", "Period", "P", "Q", "R", "S", "AJ", "AK", "AM", "AN"]
    for ci, hdr in enumerate(map_headers, 1):
        _wc(ws, out_row, ci, hdr, _F_HDR, _AL_C, _HDR_FILL)
    out_row += 1

    mapping = {
        "P": raw_rows[0][INDEX_BY_KEY["adv_gst_credit"]],
        "Q": raw_rows[0][INDEX_BY_KEY["adv_others_total"]],
        "R": raw_rows[0][INDEX_BY_KEY["adv_without_others_total"]],
        "S": raw_rows[0][INDEX_BY_KEY["adv_total"]],
        "AJ": raw_rows[0][INDEX_BY_KEY["oa_others_total"]],
        "AK": raw_rows[0][INDEX_BY_KEY["oa_without_others_total"]],
        "AM": raw_rows[0][INDEX_BY_KEY["oa_total"]],
        "AN": raw_rows[0][INDEX_BY_KEY["grand_total"]],
    }
    mapping_py = {
        "P": raw_rows[1][INDEX_BY_KEY["adv_gst_credit"]],
        "Q": raw_rows[1][INDEX_BY_KEY["adv_others_total"]],
        "R": raw_rows[1][INDEX_BY_KEY["adv_without_others_total"]],
        "S": raw_rows[1][INDEX_BY_KEY["adv_total"]],
        "AJ": raw_rows[1][INDEX_BY_KEY["oa_others_total"]],
        "AK": raw_rows[1][INDEX_BY_KEY["oa_without_others_total"]],
        "AM": raw_rows[1][INDEX_BY_KEY["oa_total"]],
        "AN": raw_rows[1][INDEX_BY_KEY["grand_total"]],
    }

    row_vals = [company_code, quarter, year, "CY"] + [mapping[k] for k in ["P", "Q", "R", "S", "AJ", "AK", "AM", "AN"]]
    for ci, val in enumerate(row_vals, 1):
        _wc(ws, out_row, ci, val, _F_DATA, _AL_R if ci > 4 else _AL_L, _DATA_FILL, "#,##0.00" if isinstance(val, (int, float)) else None)
    out_row += 1
    row_vals = [company_code, quarter, year, "PY"] + [mapping_py[k] for k in ["P", "Q", "R", "S", "AJ", "AK", "AM", "AN"]]
    for ci, val in enumerate(row_vals, 1):
        _wc(ws, out_row, ci, val, _F_DATA, _AL_R if ci > 4 else _AL_L, _DATA_FILL, "#,##0.00" if isinstance(val, (int, float)) else None)

    ws.freeze_panes = "A7"
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 10


def _compare_master_and_verification(workbook_path):
    wb = openpyxl.load_workbook(workbook_path)
    if "Master_Data" not in wb.sheetnames:
        return []

    issues = []
    ws = wb["Master_Data"]

    # Build map: (company_code, quarter, year, period) -> key metrics from master.
    master_map = {}
    row = 5
    while row <= ws.max_row:
        company_name = ws.cell(row=row, column=1).value
        if company_name is None:
            row += 1
            continue
        for ofs, period in [(0, "CY"), (1, "PY")]:
            rr = row + ofs
            company_code = ws.cell(rr, 2).value
            quarter = ws.cell(rr, 4).value
            year = ws.cell(rr, 6).value
            master_map[(str(company_code), str(quarter), str(year), period)] = {
                "P": ws.cell(rr, COLUMN_BY_KEY["adv_gst_credit"]).value,
                "Q": ws.cell(rr, COLUMN_BY_KEY["adv_others_total"]).value,
                "R": ws.cell(rr, COLUMN_BY_KEY["adv_without_others_total"]).value,
                "S": ws.cell(rr, COLUMN_BY_KEY["adv_total"]).value,
                "AJ": ws.cell(rr, COLUMN_BY_KEY["oa_others_total"]).value,
                "AK": ws.cell(rr, COLUMN_BY_KEY["oa_without_others_total"]).value,
                "AM": ws.cell(rr, COLUMN_BY_KEY["oa_total"]).value,
                "AN": ws.cell(rr, COLUMN_BY_KEY["grand_total"]).value,
            }
        row += 2

    excluded = {"Master_Data", "_meta", "Others_of_ADVANCES", "Others_of_OTHER_ASSETS", "Validation_Report", "Validation_Summary", "Validation_Detail"}
    for sname in wb.sheetnames:
        if sname in excluded:
            continue
        vs = wb[sname]
        if vs.max_row < 2:
            continue
        map_headers = ["Company_Code", "Quarter", "Year", "Period", "P", "Q", "R", "S", "AJ", "AK", "AM", "AN"]
        map_row = None
        for rr in range(1, vs.max_row + 1):
            row_vals = [str(vs.cell(rr, c).value or "").strip() for c in range(1, vs.max_column + 1)]
            if all(h in row_vals for h in map_headers):
                map_row = rr
                break
        if map_row is not None:
            header = [str(vs.cell(map_row, c).value or "").strip() for c in range(1, vs.max_column + 1)]
            idx = {h: i + 1 for i, h in enumerate(header)}
            for rr in range(map_row + 1, min(vs.max_row + 1, map_row + 3)):
                key = (
                    str(vs.cell(rr, idx["Company_Code"]).value),
                    str(vs.cell(rr, idx["Quarter"]).value),
                    str(vs.cell(rr, idx["Year"]).value),
                    str(vs.cell(rr, idx["Period"]).value),
                )
                mrow = master_map.get(key)
                if not mrow:
                    issues.append({
                        "filename": sname,
                        "company_name": "",
                        "company_key": "",
                        "severity": "FAIL",
                        "check_name": "verification_missing_master_key",
                        "row_index": rr,
                        "expected": "master key",
                        "actual": key,
                        "message": "Verification mapping key not found in Master_Data",
                    })
                    continue
                for colname in ["P", "Q", "R", "S", "AJ", "AK", "AM", "AN"]:
                    v = vs.cell(rr, idx[colname]).value
                    mv = mrow[colname]
                    if not _numbers_close(v, mv):
                        issues.append({
                            "filename": sname,
                            "company_name": vs.cell(2, 2).value or "",
                            "company_key": "",
                            "severity": "FAIL",
                            "check_name": "master_verification_mismatch",
                            "row_index": rr,
                            "expected": mv,
                            "actual": v,
                            "message": f"Mismatch in {colname} between verification sheet and Master_Data",
                        })
            continue

        issues.append({
            "filename": sname,
            "company_name": "",
            "company_key": "",
            "severity": "FAIL",
            "check_name": "verification_mapping_missing",
            "row_index": 0,
            "expected": "Verification_Mapping block",
            "actual": "missing",
            "message": "Verification mapping block not found; cannot compare with Master_Data",
        })

        # Table-format verification sheet: same layout as Master_Data headers with data in rows 5-6.
        if str(vs.cell(1, 1).value or "").strip() != "Company_Name" or str(vs.cell(1, 11).value or "").strip() != "ADVANCES":
            continue
        if vs.max_row < 6:
            continue

        for rr, period in [(5, "CY"), (6, "PY")]:
            key = (
                str(vs.cell(rr, 2).value),
                str(vs.cell(rr, 4).value),
                str(vs.cell(rr, 6).value),
                period,
            )
            mrow = master_map.get(key)
            if not mrow:
                continue
            table_vals = {
                "P": vs.cell(rr, COLUMN_BY_KEY["adv_gst_credit"]).value,
                "Q": vs.cell(rr, COLUMN_BY_KEY["adv_others_total"]).value,
                "R": vs.cell(rr, COLUMN_BY_KEY["adv_without_others_total"]).value,
                "S": vs.cell(rr, COLUMN_BY_KEY["adv_total"]).value,
                "AJ": vs.cell(rr, COLUMN_BY_KEY["oa_others_total"]).value,
                "AK": vs.cell(rr, COLUMN_BY_KEY["oa_without_others_total"]).value,
                "AM": vs.cell(rr, COLUMN_BY_KEY["oa_total"]).value,
                "AN": vs.cell(rr, COLUMN_BY_KEY["grand_total"]).value,
            }
            for colname, v in table_vals.items():
                mv = mrow[colname]
                if not _numbers_close(v, mv):
                    issues.append({
                        "filename": sname,
                        "company_name": vs.cell(rr, 1).value or "",
                        "company_key": "",
                        "severity": "FAIL",
                        "check_name": "master_verification_mismatch",
                        "row_index": rr,
                        "expected": mv,
                        "actual": v,
                        "message": f"Mismatch in {colname} between verification sheet and Master_Data",
                    })

    return issues


def append_nl16_validation_sheets(workbook_path, issues, stats=None):
    issues = list(issues or [])
    issues.extend(_compare_master_and_verification(workbook_path))
    wb = openpyxl.load_workbook(workbook_path)
    for name in ("Validation_Report", "Validation_Summary", "Validation_Detail"):
        if name in wb.sheetnames:
            del wb[name]

    ws = wb.create_sheet("Validation_Report")
    headers = ["filename", "company_name", "company_key", "severity", "check_name", "row_index", "expected", "actual", "message"]
    ws.append(headers)
    if issues:
        for issue in issues:
            ws.append([issue.get(h) for h in headers])
    else:
        ws.append(["", "", "", "INFO", "no_issues", "", "", "", "No validation issues found"])
    _style_validation_sheet(ws)
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Validation_Summary")
    ws.append(["Metric", "Value"])
    ws.append(["Generated At", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    if stats:
        for k, v in stats.items():
            ws.append([k, v])
    sev_counts = defaultdict(int)
    by_check = defaultdict(int)
    company_set = set()
    for issue in issues:
        sev_counts[(issue.get("severity") or "WARN").upper()] += 1
        by_check[issue.get("check_name") or "unknown"] += 1
        company_set.add(issue.get("company_name") or issue.get("company_key") or issue.get("filename"))
    ws.append(["FAIL count", sev_counts.get("FAIL", 0)])
    ws.append(["WARN count", sev_counts.get("WARN", 0)])
    ws.append(["Companies with issues", len([x for x in company_set if x])])
    ws.append(["Total issues", len(issues)])
    ws.append([])
    ws.append(["Check Name", "Count"])
    if by_check:
        for k, v in sorted(by_check.items()):
            ws.append([k, v])
    else:
        ws.append(["no_issues", 0])
    _style_validation_sheet(ws, header_rows=(1, 9))
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Validation_Detail")
    headers = ["Company", "Severity", "Check_Name", "Row_Index", "Expected", "Actual", "Message", "Filename", "Company_Key"]
    ws.append(headers)
    if issues:
        for row in issues:
            ws.append([
                row.get("company_name"), row.get("severity"), row.get("check_name"), row.get("row_index"),
                row.get("expected"), row.get("actual"), row.get("message"), row.get("filename"), row.get("company_key"),
            ])
    else:
        ws.append(["", "INFO", "no_issues", "", "", "", "No validation issues found", "", ""])
    _style_validation_sheet(ws)
    ws.freeze_panes = "A2"

    for row_idx in range(2, ws.max_row + 1):
        sev = str(ws.cell(row=row_idx, column=2).value or "").upper()
        fill = _FAIL_FILL if sev == "FAIL" else _WARN_FILL if sev == "WARN" else None
        if fill:
            for col_idx in range(1, ws.max_column + 1):
                ws.cell(row=row_idx, column=col_idx).fill = fill

    wb.save(workbook_path)


# ── file utilities ────────────────────────────────────────────────────────────
def scan_pdf_folder(folder_path):
    folder = Path(folder_path)
    if not folder.exists():
        return [], f"❌ Folder not found: {folder_path}"
    pdf_paths = sorted(glob.glob(str(folder / "*.pdf")))
    if not pdf_paths:
        return [], f"⚠️ No PDF files found in: {folder_path}"
    files = []
    for p in pdf_paths:
        try:
            with open(p, "rb") as f:
                files.append((p, Path(p).name, f.read()))
        except Exception:
            pass
    return files, None


def auto_save_file(buf, filename, folder_path):
    out_dir = Path(folder_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / filename
    with open(out_path, "wb") as f:
        f.write(buf.read())
    return str(out_path)


# ── pipeline helpers ──────────────────────────────────────────────────────────
PIPELINE_CONFIG_DEFAULTS = {
    "base_path": str(Path(PDF_INPUT_FOLDER).parents[1]) if len(Path(PDF_INPUT_FOLDER).parents) >= 2 else str(Path(PDF_INPUT_FOLDER).parent),
    "fiscal_years": ["FY2026"],
    "quarters": ["Q3"],
    "year_selection": "both",
    "master_sheet_path": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / "NL16_Master.xlsx"),
    "processed_log_path": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / ".NL16_processed_log.json"),
    "manifest_csv_path": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / "NL16_manifest.csv"),
    "organised_output_root": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / "organised"),
    "consolidated_mode": "dynamic",
}

NL16_PIPELINE_CONFIG_YAML = """# ============================================================
# NL-16 Miscellaneous Assets Extraction Pipeline
# ============================================================

base_path: "{base_path}"

fiscal_years:
  - FY2026

quarters:
  - Q3

year_selection: both

master_sheet_path: "{master_sheet_path}"
processed_log_path: "{processed_log_path}"
manifest_csv_path: "{manifest_csv_path}"
organised_output_root: "{organised_output_root}"

# dynamic | skip
consolidated_mode: dynamic
""".format(**PIPELINE_CONFIG_DEFAULTS)


def load_pipeline_config(config_path=None, overrides=None):
    cfg = dict(PIPELINE_CONFIG_DEFAULTS)
    if config_path:
        if yaml is None:
            raise RuntimeError("PyYAML is not installed in this environment")
        with open(config_path, "r", encoding="utf-8") as f:
            loaded = yaml.safe_load(f) or {}
        if not isinstance(loaded, dict):
            raise ValueError("Config YAML must contain a top-level mapping/object")
        cfg.update(loaded)
    if overrides:
        for k, v in overrides.items():
            if v is not None:
                cfg[k] = v
    return cfg


def write_sample_pipeline_config(config_path):
    out = Path(config_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(NL16_PIPELINE_CONFIG_YAML, encoding="utf-8")
    return str(out)


def _fy_to_year_code_nl16(fiscal_year):
    fy = str(fiscal_year).strip().upper().replace(" ", "")
    m = re.fullmatch(r"FY(20\d{2})", fy)
    if not m:
        return ""
    y = int(m.group(1))
    return f"{y-1}{str(y)[-2:]}"


def _resolve_quarters_config(quarters_config):
    if quarters_config == "all" or quarters_config == ["all"]:
        return ["Q1", "Q2", "Q3", "Q4"]
    if isinstance(quarters_config, (list, tuple)):
        return [str(q).strip().upper() for q in quarters_config]
    return ["Q1", "Q2", "Q3", "Q4"]


def _extract_company_key_from_any_filename(filename):
    name = Path(filename).stem.lower()
    clean_name = re.sub(r"[^a-z0-9]", "", name)
    for alias in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        alias_clean = re.sub(r"[^a-z0-9]", "", alias.lower())
        if alias_clean and alias_clean in clean_name:
            return _canonical_company_key(alias), alias
    return None


def _derive_year_base_from_scan(scan_result):
    inferred = infer_period_from_input_folder(scan_result.pdf_path)
    if inferred and inferred[1]:
        return int(inferred[1])
    yc = str(scan_result.year_code or "")
    if len(yc) >= 4 and yc[:4].isdigit():
        return int(yc[:4])
    return 2025


def _build_dates_for_scan(scan_result):
    year_base = _derive_year_base_from_scan(scan_result)
    return build_quarter_info_date(scan_result.quarter, year_base), build_prev_quarter_info_date(scan_result.quarter, year_base), year_base


def _detect_form_type_from_pdf_bytes(pdf_bytes):
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = " ".join((page.extract_text() or "") for page in pdf.pages[:3]).lower()
    except Exception:
        return None
    if "nl-16" in text or "nl 16" in text or "form nl-16" in text:
        return "NL16"
    return None


def detect_nl16_all(pdf_path):
    path = Path(pdf_path)
    pdf_bytes = path.read_bytes()
    company = detect_company(path.name, pdf_bytes, str(path))
    period = infer_period_from_input_folder(str(path.parent)) or infer_period_from_input_folder(str(path))
    quarter = period[0] if period else None
    year_base = period[1] if period else None
    year_code = None
    if year_base:
        year_code = f"{year_base}{str((year_base + 1) % 100).zfill(2)}" if quarter != "Q4" else f"{year_base-1}{str(year_base % 100).zfill(2)}"
    form_type = _detect_form_type_from_pdf_bytes(pdf_bytes)
    return form_type, company, quarter, year_code


def compute_nl16_confidence(form_type, company_key, quarter, year_code):
    score = int(form_type == "NL16") + int(bool(company_key)) + int(bool(quarter)) + int(bool(year_code))
    return {4: "HIGH", 3: "MEDIUM", 2: "LOW"}.get(score, "UNKNOWN")


def get_nl16_proposed_name(company_key, quarter, year_code):
    company_name = get_company_meta(company_key)[0] or (company_key or "UNKNOWN")
    return f"NL16_{quarter or 'Qx'}_{year_code or 'xxxxxx'}_{company_name}.pdf"


def generate_nl16_manifest(input_dir, output_csv):
    input_path = Path(input_dir)
    output_path = Path(output_csv)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    rows = []
    for pdf in sorted(input_path.glob("*.pdf")):
        form, company, quarter, year = detect_nl16_all(str(pdf))
        confidence = compute_nl16_confidence(form, company, quarter, year)
        rows.append({
            "filename": pdf.name,
            "detected_form": form or "-",
            "detected_company": company or "unknown",
            "detected_quarter": quarter or "-",
            "detected_year": year or "-",
            "confidence": confidence,
            "proposed_name": get_nl16_proposed_name(company, quarter, year) if confidence in {"HIGH", "MEDIUM"} and company else "-",
            "action": "proceed" if form == "NL16" and confidence != "UNKNOWN" else "uncategorised",
        })
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["filename", "detected_form", "detected_company", "detected_quarter", "detected_year", "confidence", "proposed_name", "action"])
        writer.writeheader()
        writer.writerows(rows)
    return len(rows)


def load_processed_log(log_path):
    if not os.path.exists(log_path):
        return {"version": 1, "processed": {}}
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"version": 1, "processed": {}}


def _make_json_serializable(data):
    if isinstance(data, dict):
        return {k: _make_json_serializable(v) for k, v in data.items()}
    elif isinstance(data, list):
        return [_make_json_serializable(v) for v in data]
    elif isinstance(data, set):
        return sorted(list(data))
    elif isinstance(data, tuple):
        return tuple(_make_json_serializable(v) for v in data)
    return data


def save_processed_log(log_path, log_data):
    Path(log_path).parent.mkdir(parents=True, exist_ok=True)
    serializable_log = _make_json_serializable(log_data)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(serializable_log, f, indent=2)


def update_processed_log(log_data, scan_result, record=None):
    entry = {
        "file_hash": scan_result.file_hash,
        "company_key": scan_result.company_key,
        "quarter": scan_result.quarter,
        "fiscal_year": scan_result.fiscal_year,
        "year_code": scan_result.year_code,
        "source_type": scan_result.source_type,
    }
    if record:
        entry.update({
            "filename":             record.get("filename"),
            "source_pdf":           record.get("source_pdf"),
            "nl16_data":            record.get("nl16_data"),
            "company_name":         record.get("company_name"),
            "company_code":         record.get("company_code"),
            "current_date":         record.get("current_date"),
            "prev_date":            record.get("prev_date"),
            "year":                 record.get("year"),
            "year_info":            record.get("year_info"),
            "sector":               record.get("sector"),
            "industry_competitors": record.get("industry_competitors"),
            "gi_companies_type":    record.get("gi_companies_type"),
            "year_code":            record.get("year_code"),
        })
    log_data.setdefault("processed", {})[scan_result.pdf_path] = entry
    return log_data


def filter_unprocessed_nl16(scan_results, log_data, force=False, force_company=None):
    to_process, _ = reconstruct_results_from_log(scan_results, log_data, force=force, force_company=force_company)
    return to_process


def reconstruct_results_from_log(scan_results, log_data, force=False, force_company=None):
    to_process = []
    cached_results = []
    processed = log_data.get("processed", {})
    force_set = {str(x).strip().lower() for x in (force_company or [])}
    for r in scan_results:
        entry = processed.get(r.pdf_path)
        is_fresh = (
            entry and
            entry.get("file_hash") == r.file_hash and
            entry.get("quarter") == r.quarter and
            entry.get("fiscal_year") == r.fiscal_year and
            "nl16_data" in entry
        )
        should_force = force or (force_set and r.company_key in force_set)
        if should_force or not is_fresh:
            to_process.append(r)
        else:
            cached_results.append({
                "filename":             entry.get("filename", r.fname),
                "source_pdf":           entry.get("source_pdf", r.pdf_path),
                "nl16_data":            entry["nl16_data"],
                "company_name":         entry.get("company_name"),
                "company_code":         entry.get("company_code"),
                "company_key":          entry.get("company_key", r.company_key),
                "quarter":              entry.get("quarter", r.quarter),
                "current_date":         entry.get("current_date"),
                "prev_date":            entry.get("prev_date"),
                "year":                 entry.get("year", r.year_code),
                "year_info":            entry.get("year_info"),
                "sector":               entry.get("sector"),
                "industry_competitors": entry.get("industry_competitors"),
                "gi_companies_type":    entry.get("gi_companies_type"),
                "source_type":          entry.get("source_type"),
                "fiscal_year":          entry.get("fiscal_year"),
                "year_code":            entry.get("year_code"),
            })
    return to_process, cached_results


def scan_nl16_pipeline(config):
    base_path = str(config.get("base_path", "")).strip()
    fiscal_years = config.get("fiscal_years", [])
    quarters = _resolve_quarters_config(config.get("quarters", "all"))
    if not base_path:
        raise ValueError("base_path is not set")
    if not os.path.exists(base_path):
        raise FileNotFoundError(f"base_path does not exist: {base_path}")
    results = []
    for fy in fiscal_years:
        fy_path = os.path.join(base_path, str(fy))
        if not os.path.isdir(fy_path):
            logger.warning(f"Fiscal year folder not found, skipping: {fy_path}")
            continue
        year_code = _fy_to_year_code_nl16(str(fy))
        for quarter in quarters:
            q_path = os.path.join(fy_path, quarter)
            if not os.path.isdir(q_path):
                continue
            direct_companies = set()
            for direct_name in ["NL-16", "NL16"]:
                nl_path = os.path.join(q_path, direct_name)
                if not os.path.isdir(nl_path):
                    continue
                for fname in sorted(os.listdir(nl_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    comp = _extract_company_key_from_any_filename(fname)
                    if not comp:
                        continue
                    company_key, company_raw = comp
                    pdf_path = os.path.join(nl_path, fname)
                    results.append(NL16ScanResult(os.path.abspath(pdf_path), company_key, company_raw, quarter, str(fy), year_code, "direct", _compute_md5(pdf_path)))
                    direct_companies.add(company_key)
            if config.get("consolidated_mode", "dynamic") != "skip":
                for cons_name in ["NL-16_Consolidated", "NL16_Consolidated"]:
                    cons_path = os.path.join(q_path, cons_name)
                    if not os.path.isdir(cons_path):
                        continue
                    for fname in sorted(os.listdir(cons_path)):
                        if not fname.lower().endswith(".pdf"):
                            continue
                        comp = _extract_company_key_from_any_filename(fname)
                        if not comp:
                            continue
                        company_key, company_raw = comp
                        if company_key in direct_companies:
                            continue
                        pdf_path = os.path.join(cons_path, fname)
                        results.append(NL16ScanResult(os.path.abspath(pdf_path), company_key, company_raw, quarter, str(fy), year_code, "consolidated", _compute_md5(pdf_path)))
    return results


def organise_nl16_pdfs(input_dir, output_root):
    input_path = Path(input_dir)
    output_path = Path(output_root)
    if not input_path.exists():
        return {"NL16": 0, "uncategorised": 0, "errors": 0}
    stats = {"NL16": 0, "uncategorised": 0, "errors": 0}
    for pdf in sorted(input_path.glob("*.pdf")):
        form_type, company_key, quarter, year_code = detect_nl16_all(str(pdf))
        confidence = compute_nl16_confidence(form_type, company_key, quarter, year_code)
        if form_type != "NL16":
            dest_dir = output_path / "uncategorised"
            dest_name = pdf.name
            stats["uncategorised"] += 1
        elif confidence == "UNKNOWN" or not (company_key and quarter and year_code):
            dest_dir = output_path / "errors"
            dest_name = pdf.name
            stats["errors"] += 1
        else:
            dest_dir = output_path / "NL16" / str(year_code) / str(quarter) / company_key
            dest_name = get_nl16_proposed_name(company_key, quarter, year_code)
            stats["NL16"] += 1
        dest_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(pdf, dest_dir / dest_name)
    return stats


def _result_to_pipeline_record(scan_result, nl16_data):
    current_date, prev_date, year_base = _build_dates_for_scan(scan_result)
    _, _, year_info = infer_period_from_input_folder(scan_result.pdf_path) or (scan_result.quarter, year_base, "Current Year")
    company_name, company_code, sector, industry_competitors, gi_companies_type = get_company_meta(scan_result.company_key)
    return {
        "filename": Path(scan_result.pdf_path).name,
        "nl16_data": nl16_data,
        "company_name": company_name,
        "company_code": company_code,
        "quarter": scan_result.quarter,
        "current_date": current_date,
        "prev_date": prev_date,
        "year": int(year_base),
        "year_info": year_info,
        "sector": sector,
        "industry_competitors": industry_competitors,
        "gi_companies_type": gi_companies_type,
        "source_pdf": scan_result.pdf_path,
        "company_key": scan_result.company_key,
        "source_type": scan_result.source_type,
        "fiscal_year": scan_result.fiscal_year,
        "year_code": scan_result.year_code,
    }


def _coalesce_results_by_company(results):
    """Merge multiple PDFs of the same company/period into one continuous output record."""
    grouped = {}
    order = []
    for r in results:
        gkey = (
            r.get("company_key") or r.get("company_code") or r.get("company_name"),
            r.get("quarter"),
            r.get("year"),
            r.get("current_date"),
            r.get("prev_date"),
        )
        if gkey not in grouped:
            grouped[gkey] = dict(r)
            grouped[gkey]["nl16_data"] = _empty_nl16_data()
            grouped[gkey]["filename"] = ""
            grouped[gkey]["source_pdfs"] = []
            order.append(gkey)

        grouped[gkey]["nl16_data"] = _merge_data(grouped[gkey]["nl16_data"], r.get("nl16_data", _empty_nl16_data()))
        fname = r.get("filename")
        if fname:
            grouped[gkey]["source_pdfs"].append(fname)

    out = []
    for gkey in order:
        item = grouped[gkey]
        uniq_files = []
        seen = set()
        for f in item.get("source_pdfs", []):
            if f not in seen:
                uniq_files.append(f)
                seen.add(f)
        item["filename"] = " | ".join(uniq_files)
        item["nl16_data"] = _remove_gst_from_adv_others(item["nl16_data"])
        item["nl16_data"] = _apply_company_post_fixes(item["nl16_data"], item.get("company_key", ""))
        item["nl16_data"]["raw_rows"] = copy.deepcopy(item["nl16_data"].get("rows", []))
        out.append(item)
    return out


def run_nl16_pipeline(config=None, force=False, force_company=None, dry_run=False, skip_consolidated=False):
    _setup_logging()
    cfg = dict(PIPELINE_CONFIG_DEFAULTS)
    if config:
        cfg.update(config)
    if skip_consolidated:
        cfg["consolidated_mode"] = "skip"
    scan_results = scan_nl16_pipeline(cfg)
    if dry_run:
        return {"scan_results": scan_results, "to_process": scan_results, "results": [], "stats": {"files_found": len(scan_results)}}
    log_data = load_processed_log(cfg["processed_log_path"])
    to_process, cached_results = reconstruct_results_from_log(scan_results, log_data, force=force, force_company=force_company)
    master_path = Path(cfg["master_sheet_path"])
    if not to_process and master_path.exists():
        logger.info("All files are up-to-date and master sheet exists. Nothing to extract.")
        return {
            "scan_results": scan_results,
            "to_process": to_process,
            "results": _coalesce_results_by_company(cached_results),
            "errors": [],
            "stats": {"files_found": len(scan_results), "files_to_process": 0, "files_processed": 0, "files_succeeded": 0, "files_failed": 0},
            "master_sheet_path": str(master_path),
            "processed_log_path": cfg["processed_log_path"],
            "validation_report_path": str(master_path.with_name("validation_report.csv")),
            "validation_issues": [],
        }
    stats = {"files_found": len(scan_results), "files_to_process": len(to_process), "files_processed": 0, "files_succeeded": 0, "files_failed": 0}
    results, errors = [], []
    for scan_result in to_process:
        stats["files_processed"] += 1
        try:
            pdf_bytes = Path(scan_result.pdf_path).read_bytes()
            current_date, prev_date, _ = _build_dates_for_scan(scan_result)
            nl16_data = extract_nl16_from_pdf(pdf_bytes, current_date, prev_date, scan_result.company_key, Path(scan_result.pdf_path).name)
            record = _result_to_pipeline_record(scan_result, nl16_data)
            results.append(record)
            stats["files_succeeded"] += 1
            update_processed_log(log_data, scan_result, record=record)
        except Exception as e:
            stats["files_failed"] += 1
            errors.append(f"{Path(scan_result.pdf_path).name} — {e}")

    save_processed_log(cfg["processed_log_path"], log_data)
    manifest_csv_path = cfg.get("manifest_csv_path")
    if manifest_csv_path:
        try:
            generate_nl16_manifest(cfg.get("base_path", ""), manifest_csv_path)
        except Exception:
            pass
    master_path = Path(cfg["master_sheet_path"])
    master_path.parent.mkdir(parents=True, exist_ok=True)
    validation_issues = []
    report_path = str(master_path.with_name("validation_report.csv"))
    all_results = cached_results + results
    coalesced_results = _coalesce_results_by_company(all_results)
    if coalesced_results:
        consolidated = build_consolidated_nl16_excel(coalesced_results)
        master_path.write_bytes(consolidated.getvalue())
        validation_issues = run_nl16_validations(coalesced_results)
        write_nl16_validation_report_csv(validation_issues, report_path)
        append_nl16_validation_sheets(str(master_path), validation_issues, stats=stats)

        zip_path = master_path.with_name(master_path.stem + "_individual.zip")
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in coalesced_results:
                one = build_single_nl16_excel(r)
                zf.writestr(f"NL16_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())
        try:
            organise_nl16_pdfs(cfg.get("base_path", ""), cfg.get("organised_output_root", ""))
        except Exception:
            pass
    return {
        "scan_results": scan_results,
        "to_process": to_process,
        "results": coalesced_results,
        "errors": errors,
        "stats": stats,
        "master_sheet_path": str(master_path),
        "processed_log_path": cfg["processed_log_path"],
        "validation_report_path": report_path,
        "validation_issues": validation_issues,
    }


def build_nl16_pipeline_summary_text(result):
    stats = result.get("stats", {})
    lines = [
        "=" * 60,
        "NL-16 Pipeline Summary",
        "=" * 60,
        f"Files found      : {stats.get('files_found', 0)}",
        f"Files to process : {stats.get('files_to_process', 0)}",
        f"Processed        : {stats.get('files_processed', 0)}",
        f"Succeeded        : {stats.get('files_succeeded', 0)}",
        f"Failed           : {stats.get('files_failed', 0)}",
    ]
    if result.get("master_sheet_path"):
        lines.append(f"Master workbook  : {result['master_sheet_path']}")
    if result.get("validation_report_path"):
        lines.append(f"Validation CSV   : {result['validation_report_path']}")
    if result.get("processed_log_path"):
        lines.append(f"Processed log    : {result['processed_log_path']}")
    if result.get("errors"):
        lines.append("Failed files:")
        lines.extend([f"  - {e}" for e in result["errors"]])
    return "\n".join(lines)


def generate_nl16_validation_artifacts_from_workbook(workbook_path, report_csv_path=None):
    wb = openpyxl.load_workbook(workbook_path)
    if "Master_Data" not in wb.sheetnames:
        return {"status": "ERROR", "message": "Workbook does not contain Master_Data sheet", "workbook": workbook_path}
    ws = wb["Master_Data"]
    results = []
    row = 5
    while row <= ws.max_row:
        company_name = ws.cell(row=row, column=1).value
        company_code = ws.cell(row=row, column=2).value
        if company_name is None:
            row += 1
            continue
        data = _empty_nl16_data()
        for fr in range(2):
            rr = row + fr
            for _, key, _, _, _ in COL_DEFS:
                col = COLUMN_BY_KEY[key]
                data["rows"][fr][INDEX_BY_KEY[key]] = ws.cell(row=rr, column=col).value
        company_key = ""
        for k, v in COMPANY_MAP.items():
            if v[0] == company_name or v[1] == company_code:
                company_key = _canonical_company_key(k)
                break
        results.append({
            "filename": f"{company_name}.pdf",
            "company_name": company_name,
            "company_code": company_code,
            "company_key": company_key,
            "nl16_data": data,
        })
        row += 2
    if report_csv_path is None:
        report_csv_path = str(Path(workbook_path).with_name("validation_report.csv"))
    issues = run_nl16_validations(results)
    write_nl16_validation_report_csv(issues, report_csv_path)
    append_nl16_validation_sheets(workbook_path, issues, stats={
        "files_processed": len(results),
        "files_succeeded": len(results),
        "files_failed": 0,
    })
    return {
        "status": "OK",
        "workbook": workbook_path,
        "validation_report_path": report_csv_path,
        "validation_issue_count": len(issues),
        "companies_parsed": len(results),
    }


def reaggregate_nl16_workbook(workbook_path):
    return generate_nl16_validation_artifacts_from_workbook(workbook_path, str(Path(workbook_path).with_name("validation_report_reagg.csv")))


def run_nl16_self_tests():
    d = _empty_nl16_data()
    # current row
    _set_metric(d["rows"][0], "adv_reserve_deposits", 10.0)
    _set_metric(d["rows"][0], "adv_application_money", 5.0)
    _set_metric(d["rows"][0], "adv_total", 20.0)
    d["extras"]["advances_others_pool"][0] = 2.0
    _set_metric(d["rows"][0], "oa_income_accrued_on_investments", 10.0)
    _set_metric(d["rows"][0], "oa_total", 50.0)
    d["extras"]["other_assets_others_pool"][0] = 7.0
    d = _apply_total_rules(d, company_key="sbi")
    assert abs(d["rows"][0][INDEX_BY_KEY["adv_without_others_total"]] - 15.0) < 0.001
    assert abs(d["rows"][0][INDEX_BY_KEY["adv_others_total"]] - 5.0) < 0.001
    assert abs(d["rows"][0][INDEX_BY_KEY["oa_others_total"]] - 40.0) < 0.001
    assert abs(d["rows"][0][INDEX_BY_KEY["grand_total"]] - 70.0) < 0.001

    # KSHEMA-style split row: numeric stub follows Agent's Balances but actual
    # next label is Due from other entities. It must route to AA, not W.
    assert _canonical_target("oa", "agent balances", "Due from other entities carrying on insurance business (including reinsurers)") == "oa_due_from_other_entities_total"
    assert _canonical_target("oa", "agent balances", "Less : Provisions for doubtful, if any due from other entities carrying on insurance business (including reinsurers)") == "oa_due_from_other_entities_less_prov"

    # SBI-style path inheritance: Security Deposits after a GST row must not go
    # to Column P; serial-only OA row 3 must map to Agent's Balances, not Foreign
    # Agencies or Outstanding Premiums.
    assert _canonical_target("adv", "gst credit", "Security Deposits", "sbi") == "adv_others_pool"
    assert _canonical_target("oa", "outstanding premiums", "Agents' Balances", "sbi") == "oa_agents_balances_total"
    assert _statutory_label_from_serial("oa", "3") == "Agents' Balances"

    d2 = _empty_nl16_data()
    _set_metric(d2["rows"][0], "oa_income_accrued_on_investments", 636.30)
    _set_metric(d2["rows"][0], "oa_outstanding_premiums_total", 13345.09)
    _set_metric(d2["rows"][0], "oa_outstanding_premiums_less_prov", -160.98)
    _set_metric(d2["rows"][0], "oa_due_from_other_entities_total", 10552.69)
    _set_metric(d2["rows"][0], "oa_total", 24741.42)
    d2 = _apply_total_rules(d2, company_key="kshema")
    assert abs(d2["rows"][0][INDEX_BY_KEY["oa_without_others_total"]] - 24373.10) < 0.01
    assert abs(d2["rows"][0][INDEX_BY_KEY["oa_others_total"]] - 368.32) < 0.01
    
    assert _is_oa_due_from_other_entities_label("Due from entities carrying on insurance business (including reinsurers)")
    assert _values_from_row_text_for_periods("Less : Provisions for doubtful debts (14,985) 78,601 (326) 205,186", provision_line=True) == [-14985.0, -326.0]
    assert _values_from_row_text_for_periods("6 Goods & Service Tax Credit - 872 51", three_periods=True) == [None, 51.0]
    assert _canonical_target("oa", "others", "Input Tax Credit-GST", "aicof") == "oa_others_pool"
    assert _is_adv_gst_credit_label("- Goods and service Tax (GST)")
    return {"status": "PASS", "tests": 16}


def run_nl16_terminal_e2e(input_folder=None, output_folder=None, quarter=None, year=None, year_info=None, show_progress=True):
    """Run scan + extract + autosave workflow fully in terminal mode."""
    input_folder = str(input_folder or PDF_INPUT_FOLDER)
    output_folder = str(output_folder or AUTO_SAVE_OUTPUT_FOLDER)

    inferred = infer_period_from_input_folder(input_folder)
    if inferred:
        auto_quarter, auto_year, auto_year_info = inferred
    else:
        auto_quarter, auto_year, auto_year_info = "Q3", 2025, "Current Year"

    quarter = str(quarter or auto_quarter)
    year = int(year if year is not None else auto_year)
    year_info = str(year_info or auto_year_info)

    current_date = build_quarter_info_date(quarter, int(year))
    prev_date = build_prev_quarter_info_date(quarter, int(year))

    if show_progress:
        print(f"[NL16] Scanning folder: {input_folder}")

    scanned_files, err = scan_pdf_folder(input_folder)
    if err:
        raise RuntimeError(err)

    if show_progress:
        print(f"[NL16] Found {len(scanned_files)} PDF file(s)")

    display_names = sorted({v[0] for v in COMPANY_MAP.values()})
    results = []
    errors = []

    for idx, (fpath, fname, fbytes) in enumerate(scanned_files, start=1):
        try:
            if show_progress:
                print(f"[NL16] Processing {idx}/{len(scanned_files)}: {fname}")
            detected_key = _canonical_company_key(detect_company(fname, fbytes, fpath or ""))
            detected_meta = get_company_meta(detected_key)
            detected_display = detected_meta[0] if detected_meta[0] else display_names[0]

            # In terminal automation we apply the same default selection logic as UI.
            selected_meta = get_company_meta(_canonical_company_key(next(
                (k for k, v in COMPANY_MAP.items() if v[0] == detected_display),
                detected_key,
            )))

            nl16_data = extract_nl16_from_pdf(fbytes, current_date, prev_date, detected_key, fname)
            results.append({
                "filename": fname,
                "nl16_data": nl16_data,
                "company_name": selected_meta[0],
                "company_code": selected_meta[1],
                "company_key": detected_key,
                "quarter": quarter,
                "current_date": current_date,
                "prev_date": prev_date,
                "year": int(year),
                "year_info": year_info,
                "sector": selected_meta[2],
                "industry_competitors": selected_meta[3],
                "gi_companies_type": selected_meta[4],
            })
        except Exception as e:
            errors.append(f"{fname} - {e}")
            if show_progress:
                print(f"[NL16] ERROR: {fname} - {e}")

    results = _coalesce_results_by_company(results)

    if show_progress:
        print(f"[NL16] Consolidated records: {len(results)}")

    consolidated_buf = build_consolidated_nl16_excel(results)
    consolidated_name = f"NL16_Consolidated_{quarter}_{int(year)}.xlsx"
    saved_path = auto_save_file(io.BytesIO(consolidated_buf.getvalue()), consolidated_name, output_folder)
    if show_progress:
        print(f"[NL16] Saved consolidated workbook: {saved_path}")

    issues = run_nl16_validations(results)
    report_csv_path = str(Path(saved_path).with_name("validation_report.csv"))
    write_nl16_validation_report_csv(issues, report_csv_path)
    append_nl16_validation_sheets(saved_path, issues, stats={
        "files_processed": len(results),
        "files_succeeded": len(results),
        "files_failed": len(errors),
    })
    if show_progress:
        print(f"[NL16] Saved validation report: {report_csv_path}")
        print(f"[NL16] Validation issues: {len(issues)}")

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for r in results:
            one = build_single_nl16_excel(r)
            zf.writestr(f"NL16_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())

    zip_name = f"NL16_Individual_{quarter}_{int(year)}.zip"
    saved_zip = auto_save_file(io.BytesIO(zip_buf.getvalue()), zip_name, output_folder)
    if show_progress:
        print(f"[NL16] Saved individual workbook zip: {saved_zip}")
        print("[NL16] End-to-end terminal run completed")

    return {
        "status": "OK",
        "input_folder": input_folder,
        "output_folder": output_folder,
        "quarter": quarter,
        "year": int(year),
        "year_info": year_info,
        "files_scanned": len(scanned_files),
        "companies_consolidated": len(results),
        "validation_issue_count": len(issues),
        "consolidated_workbook": saved_path,
        "validation_report": report_csv_path,
        "individual_zip": saved_zip,
        "errors": errors,
    }


# ── CLI ───────────────────────────────────────────────────────────────────────
def cli_main():
    parser = argparse.ArgumentParser(description="Single-file NL-16 extractor with NL-12-style architecture.")
    sub = parser.add_subparsers(dest="command")

    p_init = sub.add_parser("init-config", help="Write sample YAML config")
    p_init.add_argument("--config", required=True)

    p_scan = sub.add_parser("scan", help="Phase 1: scan PDFs and generate manifest CSV")
    p_scan.add_argument("--input", "-i", required=True)
    p_scan.add_argument("--manifest", "-m", required=True)

    p_extract = sub.add_parser("extract", help="Phase 2: config-driven extraction pipeline")
    p_extract.add_argument("--config", "-c")
    p_extract.add_argument("--base-path")
    p_extract.add_argument("--master-sheet-path")
    p_extract.add_argument("--processed-log-path")
    p_extract.add_argument("--manifest-csv-path")
    p_extract.add_argument("--organised-output-root")
    p_extract.add_argument("--force", action="store_true")
    p_extract.add_argument("--force-company", action="append")
    p_extract.add_argument("--dry-run", action="store_true")
    p_extract.add_argument("--skip-consolidated", action="store_true")
    p_extract.add_argument("--fiscal-year", action="append", dest="fiscal_years")
    p_extract.add_argument("--quarter", action="append", dest="quarters")

    p_validate = sub.add_parser("validate", help="Run NL-16 validation on an existing master workbook")
    p_validate.add_argument("--workbook", required=True)

    p_reagg = sub.add_parser("reaggregate", help="Rebuild validation tabs / post-check workbook flow")
    p_reagg.add_argument("--workbook", required=True)

    p_test = sub.add_parser("test", help="Run built-in NL-16 self-tests")

    p_run = sub.add_parser("run", help="Run full terminal automation (scan folder + extract + autosave)")
    p_run.add_argument("--input-folder", default=PDF_INPUT_FOLDER)
    p_run.add_argument("--output-folder", default=AUTO_SAVE_OUTPUT_FOLDER)
    p_run.add_argument("--quarter")
    p_run.add_argument("--year", type=int)
    p_run.add_argument("--year-info")

    args = parser.parse_args()

    if args.command == "init-config":
        path = write_sample_pipeline_config(args.config)
        print(json.dumps({"status": "OK", "config_written": path}, indent=2))
        return

    if args.command == "scan":
        count = generate_nl16_manifest(args.input, args.manifest)
        print(json.dumps({"status": "OK", "manifest": args.manifest, "files": count}, indent=2))
        return

    if args.command == "extract":
        overrides = {
            "base_path": args.base_path,
            "master_sheet_path": args.master_sheet_path,
            "processed_log_path": args.processed_log_path,
            "manifest_csv_path": args.manifest_csv_path,
            "organised_output_root": args.organised_output_root,
        }
        cfg = load_pipeline_config(args.config, overrides=overrides)
        if args.fiscal_years:
            cfg["fiscal_years"] = args.fiscal_years
        if args.quarters:
            cfg["quarters"] = args.quarters
        result = run_nl16_pipeline(cfg, force=args.force, force_company=args.force_company, dry_run=args.dry_run, skip_consolidated=args.skip_consolidated)
        print(build_nl16_pipeline_summary_text(result))
        print(json.dumps({
            "stats": result["stats"],
            "master_sheet_path": result.get("master_sheet_path"),
            "validation_report_path": result.get("validation_report_path"),
            "validation_issue_count": len(result.get("validation_issues", [])),
            "errors": result.get("errors", []),
        }, indent=2))
        return

    if args.command == "validate":
        print(json.dumps(generate_nl16_validation_artifacts_from_workbook(args.workbook), indent=2))
        return

    if args.command == "reaggregate":
        print(json.dumps(reaggregate_nl16_workbook(args.workbook), indent=2))
        return

    if args.command == "test":
        print(json.dumps(run_nl16_self_tests(), indent=2))
        return

    if args.command == "run":
        result = run_nl16_terminal_e2e(
            input_folder=args.input_folder,
            output_folder=args.output_folder,
            quarter=args.quarter,
            year=args.year,
            year_info=args.year_info,
            show_progress=True,
        )
        print(json.dumps(result, indent=2))
        return

    parser.print_help()


# ── Terminal entrypoint ───────────────────────────────────────────────────────
def main():
    print(json.dumps(run_nl16_terminal_e2e(show_progress=True), indent=2))


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] in {"scan", "extract", "validate", "test", "reaggregate", "init-config", "run"}:
        cli_main()
    else:
        # Default to terminal automation when script is run directly with no command.
        print(json.dumps(run_nl16_terminal_e2e(show_progress=True), indent=2))