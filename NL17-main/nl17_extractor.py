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
PDF_INPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-17\2025-2026_Q3"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"

NL_CODE = "NL17"

# ── company registry (shared across all NL formatters) ────────────────────────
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

# Column layout (1-based Excel column numbers):
#  Cols 1-10  = META  (A-J)
#  Cols 11-30 = Current Liabilities individual items (K-AD)
#  Col  31    = AE = GRAND TOTAL (computed: K+L+M+N+R+S+T+U+V+W+X+Y+Z+AA+AB+AC+AD)
#  Cols 32-37 = Unclaimed Amount Schedule extracted items (AF-AK)
#  Col  38    = AL = Closing Balance COMPUTED (AF+AG+AH+AI-AJ-AK)
#
# Premiums received in advance sub-columns:
#  N (14) = TOTAL  [computed = O_net + Q]
#  O (15) = (a) For Long term policies - TOTAL (gross, extracted; then O = O - P applied)
#  P (16) = (a) For Long term policies - Less: RI Premium paid (extracted)
#  Q (17) = (b) for Other Policies (extracted)
#
# Others:
#  AA (27) = Others TOTAL [from pool of unrecognised/Others-section sub-items]

COL_DEFS = [
    # (col_number, python_key, section_label, row1_header, row2_sub_header)
    (11, "agents_balances",               "CURRENT LIABILITIES", "Agent's Balances",                                                    None),
    (12, "balances_other_insurance",      "CURRENT LIABILITIES", "Balances due to other insurance companies (including reinsurers)",     None),
    (13, "deposits_reinsurances_ceded",   "CURRENT LIABILITIES", "Deposits held on re-insurance ceded",                                 None),
    (14, "premiums_advance_total",        "CURRENT LIABILITIES", "Premiums received in advance",                                        "TOTAL"),
    (15, "premiums_advance_longterm",     "CURRENT LIABILITIES", "Premiums received in advance",                                        "(a) For Long term policies - TOTAL"),
    (16, "premiums_advance_longterm_ri",  "CURRENT LIABILITIES", "Premiums received in advance",                                        "(a) For Long term policies - Less: RI Premium paid"),
    (17, "premiums_advance_other",        "CURRENT LIABILITIES", "Premiums received in advance",                                        "(b) for Other Policies"),
    (18, "unallocated_premium",           "CURRENT LIABILITIES", "Unallocated premium",                                                 None),
    (19, "sundry_creditors",              "CURRENT LIABILITIES", "Sundry Creditors",                                                    None),
    (20, "due_to_subsidiaries_holding",   "CURRENT LIABILITIES", "Due to Subsidiaries/ holding company",                                None),
    (21, "claims_outstanding",            "CURRENT LIABILITIES", "Claims Outstanding (including IBNR/ IBNER) or Gross",                 None),
    (22, "due_to_officers_directors",     "CURRENT LIABILITIES", "Due to Officers/ Directors or Employees",                             None),
    (23, "unclaimed_amount_ph",           "CURRENT LIABILITIES", "Unclaimed Amount of policyholders",                                   None),
    (24, "income_accrued_unclaimed",      "CURRENT LIABILITIES", "Income accrued on Unclaimed amounts",                                 None),
    (25, "interest_payable_debentures",   "CURRENT LIABILITIES", "Interest payable on Debentures/ Bonds or Subordinated Debt",          None),
    (26, "gst_liabilities",              "CURRENT LIABILITIES", "Goods and Service tax liabilities",                                   None),
    (27, "others_total",                  "CURRENT LIABILITIES", "Others",                                                              "TOTAL"),
    (28, "unrecorded_receipt_bank",       "CURRENT LIABILITIES", "Unrecorded Receipt in Bank",                                         None),
    (29, "current_account_head_office",   "CURRENT LIABILITIES", "Current Account of Head Office",                                      None),
    (30, "former_shareholders_fund",      "CURRENT LIABILITIES", "Former Shareholder's Fund",                                           None),
    (31, "grand_total",                   "GRAND TOTAL",         "TOTAL",                                                               None),
    # Unclaimed Amount Schedule (extracted from PDF; section = "ua")
    (32, "ua_opening_balance",            "UNCLAIMED SCHEDULE",  "Opening Balance",                                                     None),
    (33, "ua_add_transferred",            "UNCLAIMED SCHEDULE",  "Add: Amount transferred to Unclaimed amount",                         None),
    (34, "ua_add_cheques",                "UNCLAIMED SCHEDULE",  "Add: Cheques issued out of the Unclaimed Amount but not encashed by the Policyholders", None),
    (35, "ua_add_investment_income",      "UNCLAIMED SCHEDULE",  "Add: Investment Income",                                              None),
    (36, "ua_less_paid",                  "UNCLAIMED SCHEDULE",  "Less: Amount paid during the year",                                   None),
    (37, "ua_less_scwf",                  "UNCLAIMED SCHEDULE",  "Less: Transferred to SCWF",                                          None),
    (38, "ua_closing_balance",            "UNCLAIMED SCHEDULE",  "Closing balance of Unclaimed Amount",                                 None),
]

COLUMN_BY_KEY = {key: col for col, key, _, _, _ in COL_DEFS}
INDEX_BY_KEY  = {key: idx for idx, (_, key, _, _, _) in enumerate(COL_DEFS)}
NUM_DATA_COLS = len(COL_DEFS)

# Keys that sum into grand_total (col AE):
# Note: N(premiums_advance_total) is included; O,P are sub-components NOT directly summed.
GRAND_TOTAL_KEYS = [
    "agents_balances", "balances_other_insurance", "deposits_reinsurances_ceded",
    "premiums_advance_total", "unallocated_premium", "sundry_creditors",
    "due_to_subsidiaries_holding", "claims_outstanding", "due_to_officers_directors",
    "unclaimed_amount_ph", "income_accrued_unclaimed", "interest_payable_debentures",
    "gst_liabilities", "others_total", "unrecorded_receipt_bank",
    "current_account_head_office", "former_shareholders_fund",
]

# Keys that go to zero when grand_total is known (common baseline)
CL_ZERO_DEFAULT_KEYS = {
    "unrecorded_receipt_bank", "current_account_head_office", "former_shareholders_fund",
}

# ── global Others fold rules ───────────────────────────────────────────────────
# These label patterns are ALWAYS routed to the Others pool regardless of where
# they appear in the PDF, unless a company-specific rule overrides them first.
CL_FORCE_OTHERS_TITLES = {
    "interest accrued but not due",
    "interest accrued and not due",
    "accrued expenses",
    "outstanding expenses",
    "outstanding liabilities",
    "outstanding remuneration",
    "provision for expenses",
    "dividend payable",
    "dividend declared but not paid",
    "tds payable",
    "tax deducted at source payable",
    "tcs payable",
    "service tax payable",
    "advance premium received",
    "advance received",
    "advance from policyholders",
    "advances from policyholders",
    "security deposits received",
    "deposits received from agents",
    "stale cheques",
    "reinsurance balance payable",
    "reinsurance balances payable",
    "payable to vendors",
    "staff related payables",
    "gratuity payable",
    "leave encashment payable",
    "bonus payable",
    "salaries payable",
    "pf payable",
    "esic payable",
    "statutory dues payable",
    "other current liabilities",
    "other liabilities",
    "other payables",
    "miscellaneous liabilities",
    "excess collection from policyholders",
    "excess collection",
    "income tax payable",
    "delayed payment interest",
    "advance premium",
    "net liabilities of share options",
    "provision for wealth tax",
    "provision for fringe benefit tax",
    "other legal dues payable",
    "professional fees payable",
    "audit fees payable",
    "bank charges payable",
    "printing and stationery payable",
    "commission payable",
    "commission payable to agents",
    "brokerage payable",
    "cheques payable",
}

# Company-specific extra Others items (beyond the global set)
COMPANY_CL_OTHERS_EXTRA = {
    "ecgc": {"sundry debtors", "standard asset", "amount recoverable from others"},
    "manipal": {"refund payable", "refund payable - premium", "claims payable"},
    "manipalcigna": {"refund payable", "refund payable - premium", "claims payable"},
}

# ── Galaxy Health: Sundry Creditors sub-labels ────────────────────────────────
# These labels, when found under "Sundry Creditors" context for Galaxy Health,
# accumulate in a pool and sum into sundry_creditors (S) when no direct total exists.
GALAXY_SUNDRY_POOL_LABELS = {
    "payable to msme entities",
    "payable to msme",
    "msme payable",
    "msme entities",
    "payable to others",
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
        v = float(s)
        return -v if neg else v
    except ValueError:
        return None


def _to_calc_number(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    return clean_number(val)


def _sum_non_none(values):
    nums = [_to_calc_number(v) for v in values]
    non_none = [n for n in nums if n is not None]
    if not non_none:
        return None
    return sum(non_none)


def _set_metric(row, key, value):
    idx = INDEX_BY_KEY.get(key)
    if idx is None:
        return
    existing = _to_calc_number(row[idx])
    if existing is None:
        row[idx] = value


def _match_any(t, phrases):
    return any(p in t for p in phrases)


def _is_reinsurance_deposit_line(text):
    """Match deposit-on-reinsurance labels across OCR and hyphen variants."""
    ln = _normalise(text)
    if not ln:
        return False
    ln_flat = ln.replace("-", " ")
    if "deposit" not in ln_flat:
        return False
    return bool(re.search(r"re\s*insurance", ln_flat) or "reinsur" in ln_flat)


# ── date helpers ──────────────────────────────────────────────────────────────
_MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def _parse_date_tokens(text):
    if not text:
        return None, None, None
    t = str(text).lower()
    year_m = re.search(r"\b(20\d{2})\b", t)
    year = int(year_m.group(1)) if year_m else None
    month = None
    for abbr, num in _MONTH_MAP.items():
        if abbr in t:
            month = num
            break
    if month is None:
        m2 = re.search(r"\b(0?[1-9]|1[0-2])\b", t)
        if m2:
            month = int(m2.group(1))
    return year, month, None


_QUARTER_END_META = {
    "Q1": ("June", 30),
    "Q2": ("September", 30),
    "Q3": ("December", 31),
    "Q4": ("March", 31),
}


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


def _normalise_quarter(value):
    q = str(value or "").strip().upper()
    return q if q in {"Q1", "Q2", "Q3", "Q4"} else None


def _safe_int_year(value):
    try:
        y = int(value)
        return y if y > 0 else None
    except Exception:
        return None


def _resolve_period_values(quarter, year, year_info, input_folder, meta=None):
    inferred = infer_period_from_input_folder(input_folder) or (None, None, None)
    inf_q, inf_y, inf_yi = inferred
    meta = meta or {}

    q = _normalise_quarter(quarter) or _normalise_quarter(inf_q) or _normalise_quarter(meta.get("quarter")) or "Q3"
    y = _safe_int_year(year)
    if y is None:
        y = _safe_int_year(inf_y)
    if y is None:
        y = _safe_int_year(meta.get("year"))
    if y is None:
        y = datetime.now().year

    yi = (year_info or "").strip() or (inf_yi or "").strip() or (meta.get("year_info") or "").strip()
    if not yi:
        yi = "Previous Year" if q == "Q4" else "Current Year"

    return q, y, yi


def _build_current_prev_dates(quarter, year_base):
    q = _normalise_quarter(quarter) or "Q3"
    y = _safe_int_year(year_base) or datetime.now().year
    month_name, day = _QUARTER_END_META.get(q, ("December", 31))

    # year_base is the first year of FY (e.g. 2025 in FY 2025-2026)
    current_year = y + 1 if q == "Q4" else y
    prev_year = y if q == "Q4" else y - 1

    current_date = f"{day} {month_name} {current_year}"
    prev_date = f"{day} {month_name} {prev_year}"
    return current_date, prev_date


# ── data container ────────────────────────────────────────────────────────────
def _empty_nl17_data():
    return {
        "meta": {},
        "rows": [
            [None] * NUM_DATA_COLS,   # rows[0] = Current Year
            [None] * NUM_DATA_COLS,   # rows[1] = Previous Year
        ],
        "raw_rows": None,
        "extras": {
            "unmatched_lines": [],
            "cl_others_pool": [0.0, 0.0],           # accumulates → others_total (AA)
            "sundry_creditors_pool": [0.0, 0.0],    # Galaxy Health only → sundry_creditors (S)
            "verification_lines": [],               # raw line-level audit trail in PDF order
        },
    }


def _merge_data(base, new):
    """Merge two nl17 data containers; prefer non-None values from base."""
    for fr in range(2):
        for i in range(NUM_DATA_COLS):
            if _to_calc_number(base["rows"][fr][i]) is None and _to_calc_number(new["rows"][fr][i]) is not None:
                base["rows"][fr][i] = new["rows"][fr][i]
            base_raw = (base.get("raw_rows") or [None, None])[fr] if base.get("raw_rows") else None
            new_raw = (new.get("raw_rows") or [None, None])[fr] if new.get("raw_rows") else None
            if base_raw is not None and new_raw is not None:
                if _to_calc_number(base_raw[i]) is None and _to_calc_number(new_raw[i]) is not None:
                    base_raw[i] = new_raw[i]
        base["extras"]["cl_others_pool"][fr] += new["extras"]["cl_others_pool"][fr]
        base["extras"]["sundry_creditors_pool"][fr] += new["extras"]["sundry_creditors_pool"][fr]
    base["extras"]["unmatched_lines"].extend(new["extras"]["unmatched_lines"])
    base["extras"]["verification_lines"].extend(new["extras"].get("verification_lines", []))
    return base


# ── PDF extraction ────────────────────────────────────────────────────────────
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
                    good = [t for t in tbls if t and len(t) >= 3 and max(len(r) for r in t) >= 3]
                    if len(good) >= len(best):
                        best = good

                # Filter to NL-17 relevant tables
                relevant = []
                for tbl in best:
                    tbl_text = _joined_table_text(tbl, limit_rows=min(len(tbl), 30))
                    has_key = any(kw in tbl_text for kw in (
                        "agent", "premiums received", "sundry creditors", "claims outstanding",
                        "current liabilities", "unallocated premium", "unclaimed amount",
                        "opening balance", "balances due to other insurance",
                        "deposits held on reinsurance", "deposits held on re-insurance",
                    ))
                    if has_key:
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


def _joined_table_text(table, limit_rows=12):
    return " ".join(
        _normalise(cell)
        for row in table[:limit_rows]
        for cell in row
        if not _is_blank_cell(cell)
    )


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
            if t:
                lines.append(_joined_table_text(t, limit_rows=min(len(t), 40)))
    blob = " \n ".join(lines)
    return {
        "has_current_liabilities_section": (
            "current liabilities" in blob
            or "agent" in blob
            or "sundry creditors" in blob
            or "claims outstanding" in blob
        ),
        "has_unclaimed_schedule": (
            "opening balance" in blob
            or "amount transferred to unclaimed" in blob
            or "scwf" in blob
        ),
        "has_premiums_advance_longterm": (
            "long term" in blob or "long-term" in blob or "(a)" in blob
        ),
        "has_gst_liabilities": (
            "goods and service tax" in blob or "gst liabilit" in blob
        ),
    }


# ── header / period detection ─────────────────────────────────────────────────
def _find_header_row(table):
    best_i, best_score = 0, -1
    for i, row in enumerate(table[:12]):
        score = 0
        for c in row:
            cn = _normalise(c)
            if re.search(r"20\d{2}", cn):
                score += 2
            if any(kw in cn for kw in ("particular", "current liab", "agent", "sundry", "premiums")):
                score += 3
            if any(kw in cn for kw in ("amount", "current", "previous")):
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
        "agent", "premiums received", "sundry creditors", "claims outstanding",
        "unallocated", "unclaimed", "opening balance", "balances due",
    ]
    for row in table[header_row_idx + 1: min(len(table), header_row_idx + 20)]:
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

    # Fallback: numeric density voting
    numeric_votes = defaultdict(int)
    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        for j in range(label_col + 1, ncols):
            if clean_number(row[j]) is not None:
                numeric_votes[j] += 1

    if numeric_votes:
        max_vote = max(numeric_votes.values())
        dense_cols = [
            c for c, v in numeric_votes.items()
            if c > label_col and v >= max(2, int(max_vote * 0.6))
        ]
        dense_cols = sorted(dense_cols)
        if len(dense_cols) >= 2:
            return {dense_cols[0]: 0, dense_cols[1]: 1}, header_row_idx
        top = sorted(numeric_votes.items(), key=lambda kv: (-kv[1], kv[0]))
        numeric_cols = sorted([c for c, _ in top[:2]])
        if len(numeric_cols) == 2:
            return {numeric_cols[0]: 0, numeric_cols[1]: 1}, header_row_idx

    return {}, header_row_idx


# ── section detection ─────────────────────────────────────────────────────────
def _is_section_header(text):
    """Detect if a label row is a top-level section header. Returns 'cl', 'ua', or None."""
    ln = _normalise(text)
    if not ln:
        return None
    # Current Liabilities section triggers
    if (
        ("current liabilit" in ln and len(ln) <= 60)
        or re.fullmatch(r"current liabilities(?: and provisions)?", ln)
        or re.fullmatch(r"schedule 14", ln)
        or re.fullmatch(r"form nl-?17", ln)
        or re.fullmatch(r"nl ?17", ln)
    ):
        return "cl"
    # Unclaimed Amount Schedule triggers
    if (
        ("schedule of unclaimed" in ln and len(ln) <= 80)
        or ("unclaimed amount schedule" in ln and len(ln) <= 60)
        or ("details of unclaimed" in ln and len(ln) <= 60)
        or re.fullmatch(r"unclaimed amount of policyholders - schedule", ln)
    ):
        return "ua"
    return None


def _infer_section_from_label(text):
    """Infer current section from a data row label when explicit header is absent."""
    ln = _normalise(text)
    if not ln:
        return None
    if _is_reinsurance_deposit_line(ln):
        return "cl"
    if any(k in ln for k in (
        "agent's balances", "agents balances", "balances due to other insurance",
        "deposits held on reinsurance", "premiums received in advance",
        "unallocated premium", "sundry creditors", "due to subsidiaries",
        "claims outstanding", "due to officers", "due to directors",
        "unclaimed amount of policyholders", "income accrued on unclaimed",
        "interest payable on debentures", "goods and service tax liabilit",
        "unrecorded receipt in bank", "current account of head office",
        "former shareholder",
    )):
        return "cl"
    if any(k in ln for k in (
        "opening balance", "amount transferred to unclaimed",
        "cheques issued", "investment income", "amount paid during",
        "transferred to scwf", "closing balance of unclaimed",
    )):
        return "ua"
    return None


def _section_hint_from_label(label):
    """Return 'cl' or 'ua' based on keyword density in label."""
    ln = _normalise(label)
    cl_hits = sum(1 for k in (
        "agent", "premiums", "sundry", "claims outstanding", "unallocated",
        "due to subsidiaries", "due to officers", "gst liabilit", "unrecorded",
        "current account of head office", "former shareholder",
    ) if k in ln)
    ua_hits = sum(1 for k in (
        "opening balance", "amount transferred to unclaimed", "scwf",
        "closing balance", "cheques issued", "amount paid during",
    ) if k in ln)
    if cl_hits > ua_hits and cl_hits > 0:
        return "cl"
    if ua_hits > cl_hits and ua_hits > 0:
        return "ua"
    return None


# ── path-context tracking ─────────────────────────────────────────────────────
def _update_path_context(section, ln, path1):
    """
    Update path1 context (the current multi-row group we are parsing).
    For CL: tracks 'premiums_advance', 'others', 'sundry_creditors' etc.
    For UA: no sub-groups needed.
    """
    if section == "cl":
        # Deposits held on reinsurances ceded may break across multiple lines.
        if _is_reinsurance_deposit_line(ln):
            return "deposits_reinsurance"
        if path1 == "deposits_reinsurance":
            for top_kw in (
                "premiums received in advance", "unallocated premium", "sundry creditors",
                "due to subsidiaries", "claims outstanding", "due to officers",
                "income accrued on unclaimed", "interest payable on debentures",
                "goods and service tax", "unrecorded receipt", "current account of head office",
                "former shareholder", "agent's balances", "agents balances",
                "balances due to other insurance",
            ):
                if top_kw in ln:
                    return None
            return "deposits_reinsurance"

        # Premiums received in advance group
        if "premiums received in advance" in ln:
            return "premiums_advance"
        # If inside premiums_advance, only explicit sub-keys end it
        if path1 == "premiums_advance":
            if _is_cl_total_label(ln):
                return None
            if re.fullmatch(r"others", ln) or ("others" in ln and "without others" not in ln):
                return "others"
            # Still inside premiums_advance unless we see another top-level item
            for top_kw in (
                "unallocated premium", "sundry creditors", "due to subsidiaries",
                "claims outstanding", "due to officers", "due to directors",
                "unclaimed amount of policyholders", "income accrued on unclaimed",
                "interest payable on debentures", "goods and service tax liabilit",
                "unrecorded receipt", "current account of head office",
                "former shareholder", "agent's balances", "agents balances",
                "balances due to other insurance", "deposits held on reinsurance",
            ):
                if top_kw in ln:
                    return None   # new top-level item; exit premiums_advance context
            return "premiums_advance"

        # Sundry Creditors group context
        if "sundry creditors" in ln and re.fullmatch(r"sundry creditors.*", ln):
            return "sundry_creditors"
        if path1 == "sundry_creditors":
            if _is_cl_total_label(ln):
                return None
            for top_kw in (
                "unallocated premium", "due to subsidiaries", "claims outstanding",
                "due to officers", "income accrued on unclaimed",
                "interest payable on debentures", "goods and service tax",
                "unrecorded receipt", "current account of head office", "former shareholder",
            ):
                if top_kw in ln:
                    return None
            return "sundry_creditors"

        # Others group
        if re.fullmatch(r"others", ln) or re.fullmatch(r"others.*", ln) and "without others" not in ln:
            return "others"
        if path1 == "others":
            if _is_cl_total_label(ln):
                return None
            # Exit others context if we see a named top-level item
            for top_kw in (
                "unrecorded receipt", "current account of head office", "former shareholder",
            ):
                if top_kw in ln:
                    return None
            return "others"

    return path1


def _is_cl_total_label(text):
    """True if label looks like the grand total of the current liabilities table."""
    ln = _normalise(text)
    if "total" in ln and len(ln) <= 25:
        return True
    if "grand total" in ln:
        return True
    return False


# ── canonical mapping ─────────────────────────────────────────────────────────
def _canonical_target(section, path1, label, company_key=""):
    """
    Map a normalised row label + context to a python key from COL_DEFS.
    Returns the python key string, a sentinel pool key, or None (unmatched).
    """
    ln = _normalise(label)
    full = _normalise(" ".join(x for x in [section or "", path1 or "", label] if x))
    key = (company_key or "").lower()

    # ── CURRENT LIABILITIES section ─────────────────────────────────────────
    if section == "cl":

        # If we are inside the deposits-on-reinsurance block, continuation lines
        # may carry only numbers and no descriptive text after number stripping.
        # Keep mapping those lines to M unless a table total is explicitly seen.
        if path1 == "deposits_reinsurance":
            if _is_cl_total_label(ln):
                return None
            return "deposits_reinsurances_ceded"

        # ── Galaxy Health: Sundry Creditors sub-items ──
        if key in {"galaxy", "galaxyhealth", "galaxy_health"}:
            if path1 == "sundry_creditors" or "sundry creditors" in full:
                if _match_any(ln, GALAXY_SUNDRY_POOL_LABELS):
                    return "sundry_creditors_pool"

        # ── Grand Total ──
        if _is_cl_total_label(ln) and section == "cl":
            return "grand_total"

        # ── Agent's Balances ──
        if (
            "agent's balances" in ln
            or "agents' balances" in ln
            or "agents balances" in ln
            or re.fullmatch(r"agents? balances?", ln)
        ):
            return "agents_balances"

        # ── Balances due to other insurance companies ──
        if (
            "balances due to other insurance" in ln
            or ("due to other" in ln and "insurance" in ln and "reinsur" in ln)
            or ("balances due to" in ln and "insurance" in ln)
            or "due to reinsurers" in ln
        ):
            return "balances_other_insurance"

        # ── Deposits held on reinsurances ceded ──
        if path1 == "deposits_reinsurance" and ("ceded" in ln or "reinsur" in ln or "deposit" in ln):
            return "deposits_reinsurances_ceded"
        if _is_reinsurance_deposit_line(ln):
            return "deposits_reinsurances_ceded"

        # ── Premiums received in advance (multi-level) ──
        if path1 == "premiums_advance":
            # Other policies must be mapped before generic premium total logic.
            if "(b)" in ln or "for other policies" in ln or ("other polic" in ln and "all polic" not in ln):
                return "premiums_advance_other"                 # Q

            # Long term → sub-items
            if "long term" in ln or "long-term" in ln or "(a)" in ln:
                if ("less" in ln and ("ri" in ln or "reinsurance" in ln or "premium paid" in ln)):
                    return "premiums_advance_longterm_ri"       # P: Less: RI Premium paid
                if "net" in ln and "less" not in ln:
                    return None  # Derived net; we compute it – skip extraction
                return "premiums_advance_longterm"              # O: gross / total for (a)
            # Less: RI Premium (sometimes on a separate line without "(a)")
            if "less" in ln and ("ri premium" in ln or "reinsurance premium paid" in ln):
                return "premiums_advance_longterm_ri"
            # Short term / non-long-term is same as "other policies"
            if "short term" in ln or "short-term" in ln:
                return "premiums_advance_other"
            # Top-level total of premiums advance
            if re.fullmatch(r"total", ln) or ("total" in ln and "premiums" in ln):
                return "premiums_advance_total"                 # N (may be overwritten by computation)
            # Do not auto-route unknown premium lines to Q; prevents false positives.
            return None

        # Top-level "Premiums received in advance" with a direct value
        if "premiums received in advance" in ln:
            # If a value exists directly on this line, it's the TOTAL (N)
            return "premiums_advance_total"

        # ── Unallocated Premium ──
        if "unallocated premium" in ln:
            return "unallocated_premium"

        # ── Sundry Creditors ──
        if path1 == "sundry_creditors":
            # Within sundry creditors context, the main total line
            if re.fullmatch(r"sundry creditors", ln) or (re.search(r"\btotal\b", ln) and "others" not in ln):
                return "sundry_creditors"
            # Galaxy Health pool items handled above; other sub-items → others pool
            return "cl_others_pool"

        if re.fullmatch(r"sundry creditors", ln) or "sundry creditors" in ln:
            return "sundry_creditors"

        # ── Due to Subsidiaries / holding company ──
        if (
            "due to subsidiaries" in ln
            or "due to holding" in ln
            or "due to subsidiary" in ln
        ):
            return "due_to_subsidiaries_holding"

        # ── Claims Outstanding ──
        if (
            "claims outstanding" in ln
            or ("ibnr" in ln and "outstanding" in ln)
            or ("ibner" in ln and "outstanding" in ln)
        ):
            return "claims_outstanding"

        # ── Due to Officers / Directors / Employees ──
        if (
            "due to officers" in ln
            or "due to directors" in ln
            or "due to employees" in ln
            or "due to officer" in ln
        ):
            return "due_to_officers_directors"

        # ── Unclaimed Amount of Policyholders (balance sheet line) ──
        if "unclaimed amount of policyholders" in ln and "opening" not in ln and "closing" not in ln:
            return "unclaimed_amount_ph"

        # ── Income accrued on Unclaimed amounts ──
        if (
            "income accrued on unclaimed" in ln
            or "income accruing on unclaimed" in ln
            or ("income" in ln and "unclaimed" in ln and "investment" not in ln)
        ):
            return "income_accrued_unclaimed"

        # ── Interest payable on Debentures / Bonds / Subordinated Debt ──
        if (
            "interest payable" in ln
            and ("debenture" in ln or "bond" in ln or "subordinated" in ln)
        ) or "interest on debenture" in ln:
            return "interest_payable_debentures"

        # ── GST Liabilities ──
        if (
            ("goods and service tax" in ln or "goods & service tax" in ln)
            and ("liabilit" in ln or "payable" in ln)
        ) or (
            "gst" in ln and "liabilit" in ln
        ):
            return "gst_liabilities"

        # ── Others (total) – if explicitly on an "Others" header row with value ──
        if re.fullmatch(r"others", ln):
            if path1 == "others":
                return "others_total"
            # If we're not in the "others" path, this may be the section header → route to pool
            return "cl_others_pool"

        if "others total" in ln or ("others" in ln and re.search(r"\btotal\b", ln)):
            return "others_total"

        # ── Unrecorded Receipt in Bank ──
        if (
            "unrecorded receipt in bank" in ln
            or "unrecorded receipt" in ln
            or "unrecorded bank" in ln
        ):
            return "unrecorded_receipt_bank"

        # ── Current Account of Head Office ──
        if (
            "current account of head office" in ln
            or "head office current account" in ln
            or "current a/c head office" in ln
        ):
            return "current_account_head_office"

        # ── Former Shareholder's Fund ──
        if "former shareholder" in ln:
            return "former_shareholders_fund"

        # ── Force-Others pool via global or company rules ──
        if _match_any(ln, CL_FORCE_OTHERS_TITLES | COMPANY_CL_OTHERS_EXTRA.get(key, set())):
            return "cl_others_pool"

        # ── Anything inside the "others" path goes to pool ──
        if path1 == "others":
            return "cl_others_pool"

        # Unknown CL lines should remain unmatched unless explicitly in Others context/rules.
        # This avoids inflating AA/AE with unrelated line items.
        return None

    # ── UNCLAIMED AMOUNT SCHEDULE section ───────────────────────────────────
    if section == "ua":
        if "opening balance" in ln:
            return "ua_opening_balance"
        if (
            "amount transferred to unclaimed" in ln
            or "transferred to unclaimed" in ln
            or ("transferred" in ln and "unclaimed" in ln)
        ):
            return "ua_add_transferred"
        if (
            "cheques issued" in ln
            or ("cheques" in ln and "encashed" in ln)
            or ("cheque" in ln and "not encashed" in ln)
        ):
            return "ua_add_cheques"
        if (
            "investment income" in ln
            or "income on investment" in ln
            or "add: investment" in ln
        ):
            return "ua_add_investment_income"
        if (
            "amount paid during" in ln
            or "paid during the year" in ln
            or "less: amount paid" in ln
        ):
            return "ua_less_paid"
        if (
            "scwf" in ln
            or "transferred to scwf" in ln
            or "senior citizens welfare fund" in ln
        ):
            return "ua_less_scwf"
        if (
            "closing balance" in ln
            or "closing balance of unclaimed" in ln
        ):
            # We extract this but ALSO compute it in _apply_total_rules;
            # extracted value stored here, computed value overwrites at AL.
            return "ua_closing_balance"
        return None

    # ── GRAND TOTAL section ─────────────────────────────────────────────────
    if section == "gt":
        return "grand_total"

    return None


# ── main table parser ─────────────────────────────────────────────────────────
def _parse_main_table(table, current_date, prev_date, company_key="", page_num=None):
    data = _empty_nl17_data()
    header_row_idx = _find_header_row(table)
    label_col = _find_label_col(table, header_row_idx)
    period_col_map, _ = _build_period_col_map(table, current_date, prev_date, label_col)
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

        # Section header detection
        sec = _is_section_header(probe)
        if sec:
            section = sec
            path1 = None
            continue

        # Auto-infer section if not yet set
        inferred = _infer_section_from_label(probe)
        if section is None and inferred:
            section = inferred
            path1 = None
        elif (
            inferred in {"cl", "ua"}
            and section in {"cl", "ua"}
            and inferred != section
            and _section_hint_from_label(probe) == inferred
        ):
            section = inferred
            path1 = None

        # Update path context
        path1 = _update_path_context(section, ln, path1)

        # Extract values for CY and PY columns
        vals = {
            period_idx: clean_number(row[col])
            for col, period_idx in period_col_map.items()
            if col < len(row)
        }

        data["extras"]["verification_lines"].append({
            "source": "table",
            "page": page_num,
            "section": section,
            "path": path1,
            "label": label or row_text,
            "target": None,
            "matched": False,
            "cy": vals.get(0),
            "py": vals.get(1),
        })

        if not any(v is not None for v in vals.values()):
            continue

        target = _canonical_target(section, path1, label or row_text, company_key=company_key)
        if target is None:
            data["extras"]["unmatched_lines"].append({"label": label or row_text, "section": section, "page": None})
            continue

        data["extras"]["verification_lines"][-1]["target"] = target
        data["extras"]["verification_lines"][-1]["matched"] = True

        for fr, v in vals.items():
            if v is None:
                continue
            if target == "cl_others_pool":
                data["extras"]["cl_others_pool"][fr] += float(v)
            elif target == "sundry_creditors_pool":
                data["extras"]["sundry_creditors_pool"][fr] += float(v)
            else:
                _set_metric(data["rows"][fr], target, v)

    return data


# ── text-line parser ──────────────────────────────────────────────────────────
def _extract_last_two_numbers(line):
    nums = re.findall(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|[\d,]+(?:\.\d+)?|-", str(line))
    if len(nums) < 2:
        return None
    last = nums[-2:]
    cleaned = []
    for n in last:
        cleaned.append(0.0 if n.strip() == "-" else clean_number(n))
    return cleaned


def _strip_last_two_numbers(line):
    temp = str(line)
    for _ in range(2):
        temp = re.sub(r"(\(\s*[\d,]+(?:\.\d+)?\s*\)|[\d,]+(?:\.\d+)?|-)\s*$", "", temp).rstrip()
    return _normalise_keep_case(temp)


def _parse_from_text_lines(pages, current_date, prev_date, company_key=""):
    data = _empty_nl17_data()
    section = None
    path1 = None

    for page in pages:
        for raw in page["lines"]:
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
            if section is None and inferred:
                section = inferred
                path1 = None
            elif (
                inferred in {"cl", "ua"}
                and section in {"cl", "ua"}
                and inferred != section
                and _section_hint_from_label(line) == inferred
            ):
                section = inferred
                path1 = None

            if section is None:
                continue

            path1 = _update_path_context(section, ln, path1)
            vals = _extract_last_two_numbers(line)

            data["extras"]["verification_lines"].append({
                "source": "text",
                "page": page.get("page"),
                "section": section,
                "path": path1,
                "label": line,
                "target": None,
                "matched": False,
                "cy": vals[0] if vals is not None and len(vals) > 0 else None,
                "py": vals[1] if vals is not None and len(vals) > 1 else None,
            })

            if vals is None:
                continue

            label = _strip_last_two_numbers(line)
            target = _canonical_target(section, path1, label, company_key=company_key)
            if target is None:
                noisy = _normalise(label or line)
                if bool(re.search(r"[a-z]", noisy)) and len(noisy) >= 5:
                    data["extras"]["unmatched_lines"].append({"label": label or line, "section": section, "page": page.get("page")})
                continue

            data["extras"]["verification_lines"][-1]["target"] = target
            data["extras"]["verification_lines"][-1]["matched"] = True

            for fr, v in enumerate(vals):
                if v is None:
                    continue
                if target == "cl_others_pool":
                    data["extras"]["cl_others_pool"][fr] += float(v)
                elif target == "sundry_creditors_pool":
                    data["extras"]["sundry_creditors_pool"][fr] += float(v)
                else:
                    _set_metric(data["rows"][fr], target, v)

    return data


# ── total derivation rules ────────────────────────────────────────────────────
def _apply_total_rules(data, company_key=""):
    """
    Apply all mathematical derivation rules after extraction and merge.

    Rules (in order):
      1. others_total (AA):  use cl_others_pool if not already extracted
      2. Galaxy Health sundry_creditors (S): use pool if direct value is absent
      3. O = O_gross - P  (premiums_advance_longterm net = gross - RI paid)
      4. N = O_net + Q    (premiums_advance_total = O_net + other_policies)
         If only N was extracted directly (no O or Q), keep it as-is.
      5. grand_total (AE): K+L+M+N+R+S+T+U+V+W+X+Y+Z+AA+AB+AC+AD
      6. ua_closing_balance (AL): AF+AG+AH+AI-AJ-AK (computed)
    """
    key = (company_key or "").lower()

    for fr in range(2):
        row = data["rows"][fr]
        pool = data["extras"]

        # ── Rule 1: Others Total (AA = col 27) ──
        pool_val = pool["cl_others_pool"][fr]
        if pool_val != 0.0:
            # Prefer subtotal pool built from Others sub-lines in PDF order.
            row[INDEX_BY_KEY["others_total"]] = pool_val

        # ── Rule 2: Galaxy Health Sundry Creditors (S = col 19) ──
        if key in {"galaxy", "galaxyhealth", "galaxy_health"}:
            existing_sc = _to_calc_number(row[INDEX_BY_KEY["sundry_creditors"]])
            sc_pool = pool["sundry_creditors_pool"][fr]
            if existing_sc is None and sc_pool != 0.0:
                row[INDEX_BY_KEY["sundry_creditors"]] = sc_pool
            # If both exist, prefer direct value (previous year case)

        # ── Rule 3: O = O_gross - P (Premiums Long Term Net) ──
        o_gross = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_longterm"]])
        p_ri    = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_longterm_ri"]])
        if o_gross is not None and p_ri is not None:
            o_net = o_gross - p_ri
            row[INDEX_BY_KEY["premiums_advance_longterm"]] = o_net   # overwrite with net

        # ── Rule 4: N = O_net + Q (Premiums Advance Total) ──
        o_net = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_longterm"]])
        q_val = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_other"]])
        n_direct = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_total"]])

        # Recover missing Q from extracted N and O when possible.
        if q_val is None and n_direct is not None and o_net is not None:
            q_val = n_direct - o_net
            row[INDEX_BY_KEY["premiums_advance_other"]] = q_val

        if o_net is not None or q_val is not None:
            # We have at least one component; compute N
            parts = [v for v in [o_net, q_val] if v is not None]
            computed_n = sum(parts)
            row[INDEX_BY_KEY["premiums_advance_total"]] = computed_n
        # If only n_direct was extracted (no O or Q), keep it untouched

        # ── Rule 5: Grand Total (AE = col 31) ──
        extracted_grand = _to_calc_number(row[INDEX_BY_KEY["grand_total"]])
        component_vals = [_to_calc_number(row[INDEX_BY_KEY[k]]) for k in GRAND_TOTAL_KEYS]
        grand = _sum_non_none(component_vals)

        if grand is None:
            if extracted_grand is not None:
                row[INDEX_BY_KEY["grand_total"]] = extracted_grand
        else:
            row[INDEX_BY_KEY["grand_total"]] = grand

        # ── Rule 6: Computed Closing Balance of Unclaimed Amount (AL = col 38) ──
        ua_open  = _to_calc_number(row[INDEX_BY_KEY["ua_opening_balance"]])
        ua_add_t = _to_calc_number(row[INDEX_BY_KEY["ua_add_transferred"]])
        ua_add_c = _to_calc_number(row[INDEX_BY_KEY["ua_add_cheques"]])
        ua_add_i = _to_calc_number(row[INDEX_BY_KEY["ua_add_investment_income"]])
        ua_less_p = _to_calc_number(row[INDEX_BY_KEY["ua_less_paid"]])
        ua_less_s = _to_calc_number(row[INDEX_BY_KEY["ua_less_scwf"]])

        ua_parts = [ua_open, ua_add_t, ua_add_c, ua_add_i, ua_less_p, ua_less_s]
        if any(v is not None for v in ua_parts):
            def _safe(v): return v if v is not None else 0.0
            computed_closing = (
                _safe(ua_open) + _safe(ua_add_t) + _safe(ua_add_c) + _safe(ua_add_i)
                - _safe(ua_less_p) - _safe(ua_less_s)
            )
            row[INDEX_BY_KEY["ua_closing_balance"]] = computed_closing

    return data


def _apply_company_post_fixes(data, company_key):
    data = _apply_total_rules(data, company_key=company_key)
    return data


# ── metadata extraction ───────────────────────────────────────────────────────
def extract_nl17_meta(pdf_bytes, filename="", company_key=""):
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

    m = re.search(
        r"(?:as at|date:)\s*([0-9]{1,2}[a-z]{0,2}\s+[A-Za-z]+\s+[0-9]{4}|[A-Za-z]+\s+[0-9]{1,2},?\s+[0-9]{4}|[0-9]{1,2}\s+[A-Za-z]+\s*,?\s*[0-9]{4})",
        first_pages, flags=re.IGNORECASE,
    )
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
def extract_nl17_from_pdf(pdf_bytes, current_date, prev_date, company_key="", filename=""):
    """
    Full extraction pipeline for a single NL-17 PDF.
    Returns the completed data dict (meta + rows + extras).
    """
    meta = extract_nl17_meta(pdf_bytes, filename=filename, company_key=company_key)
    data = _empty_nl17_data()
    data["meta"] = meta

    tables = _collect_tables(pdf_bytes)
    pages  = _extract_text_lines(pdf_bytes)
    data["meta"]["signals"] = _scan_extraction_signals(pages, tables=tables)

    # Table pass
    for item in tables:
        parsed = _parse_main_table(
            item["table"],
            current_date,
            prev_date,
            company_key=meta["company_key"],
            page_num=item.get("page"),
        )
        data = _merge_data(data, parsed)

    # Text-line pass (fills in anything table pass missed)
    text_data = _parse_from_text_lines(pages, current_date, prev_date, company_key=meta["company_key"])
    data = _merge_data(data, text_data)

    # Snapshot before post-processing (for verification sheet)
    data["raw_rows"] = copy.deepcopy(data["rows"])

    # Post-process: totals, Galaxy Health sundry creditors, etc.
    data = _apply_company_post_fixes(data, meta["company_key"])

    return data


# ── coalescing multiple PDFs per company ──────────────────────────────────────
def _coalesce_results_by_company(results):
    """
    Merge results from multiple PDF files that belong to the same company+quarter+year.
    Non-None values from the first file take precedence; subsequent files fill blanks.
    """
    seen = {}
    ordered = []
    for r in results:
        ck = f"{r.get('company_key', '')}|{r.get('quarter', '')}|{r.get('year', '')}"
        if ck not in seen:
            seen[ck] = r
            ordered.append(r)
        else:
            existing = seen[ck]
            for fr in range(2):
                for i in range(NUM_DATA_COLS):
                    if _to_calc_number(existing["nl17_data"]["rows"][fr][i]) is None:
                        v = _to_calc_number(r["nl17_data"]["rows"][fr][i])
                        if v is not None:
                            existing["nl17_data"]["rows"][fr][i] = v

                    # Keep verification extraction as complete as possible across multi-file merges.
                    ex_raw = existing["nl17_data"].get("raw_rows")
                    nw_raw = r["nl17_data"].get("raw_rows")
                    if ex_raw and nw_raw:
                        if _to_calc_number(ex_raw[fr][i]) is None and _to_calc_number(nw_raw[fr][i]) is not None:
                            ex_raw[fr][i] = nw_raw[fr][i]

    def _company_num(result):
        code = str(result.get("company_code") or "")
        m = re.match(r"\s*(\d+)\s*[-_]", code)
        if m:
            return int(m.group(1))
        ckey = result.get("company_key")
        _, fallback_code, _, _, _ = get_company_meta(ckey)
        m2 = re.match(r"\s*(\d+)\s*[-_]", str(fallback_code or ""))
        if m2:
            return int(m2.group(1))
        return 9999

    # Recompute derived fields after merge (critical for multi-file companies).
    for rec in ordered:
        rec["nl17_data"] = _apply_company_post_fixes(rec["nl17_data"], rec.get("company_key") or "")

    return sorted(
        ordered,
        key=lambda r: (
            _company_num(r),
            str(r.get("company_name") or ""),
            str(r.get("filename") or ""),
        ),
    )


# ── validation ────────────────────────────────────────────────────────────────
def _numbers_close(a, b, tol=0.05):
    na = _to_calc_number(a)
    nb = _to_calc_number(b)
    if na is None or nb is None:
        return True
    return abs(na - nb) <= tol


def _append_issue(issues, filename, company_name, company_key, severity, check_name, row_idx, expected, actual, message):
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


def run_nl17_validations(results):
    """Run all cross-checks and return list of validation issues."""
    issues = []
    for r in results:
        data = r["nl17_data"]
        fname = r.get("filename", "")
        cname = r.get("company_name", "")
        ckey  = r.get("company_key", "")
        sigs  = (data.get("meta", {}) or {}).get("signals", {}) or {}

        for fr in range(2):
            row = data["rows"][fr]
            raw_rows = data.get("raw_rows") or data["rows"]
            raw_row = raw_rows[fr]

            # 1. Grand total present
            gt = _to_calc_number(row[INDEX_BY_KEY["grand_total"]])
            if sigs.get("has_current_liabilities_section") and gt is None:
                _append_issue(issues, fname, cname, ckey, "FAIL", "grand_total_missing", fr,
                              "non-blank Grand Total", None, "Grand Total (AE) is blank but CL section found in PDF")

            # 2. Computed grand total matches extracted
            computed_gt = _sum_non_none([row[INDEX_BY_KEY[k]] for k in GRAND_TOTAL_KEYS])
            if computed_gt is not None and gt is not None and not _numbers_close(computed_gt, gt):
                _append_issue(issues, fname, cname, ckey, "FAIL", "grand_total_mismatch", fr,
                              computed_gt, gt, "Grand Total ≠ sum of Current Liabilities components")

            # 3. Premiums advance: N ≈ O_net + Q (when components present)
            o_net = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_longterm"]])
            q_val = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_other"]])
            n_val = _to_calc_number(row[INDEX_BY_KEY["premiums_advance_total"]])
            if o_net is not None or q_val is not None:
                expected_n = (o_net or 0.0) + (q_val or 0.0)
                if n_val is not None and not _numbers_close(n_val, expected_n):
                    _append_issue(issues, fname, cname, ckey, "FAIL", "premiums_advance_total_mismatch", fr,
                                  expected_n, n_val, "N ≠ O_net + Q (Premiums received in advance total mismatch)")

            # 4. Unclaimed closing balance: AL ≈ AF+AG+AH+AI-AJ-AK
            ua_cl  = _to_calc_number(row[INDEX_BY_KEY["ua_closing_balance"]])
            ua_open = _to_calc_number(row[INDEX_BY_KEY["ua_opening_balance"]])
            ua_at  = _to_calc_number(row[INDEX_BY_KEY["ua_add_transferred"]])
            ua_ac  = _to_calc_number(row[INDEX_BY_KEY["ua_add_cheques"]])
            ua_ai  = _to_calc_number(row[INDEX_BY_KEY["ua_add_investment_income"]])
            ua_lp  = _to_calc_number(row[INDEX_BY_KEY["ua_less_paid"]])
            ua_ls  = _to_calc_number(row[INDEX_BY_KEY["ua_less_scwf"]])
            ua_parts = [ua_open, ua_at, ua_ac, ua_ai, ua_lp, ua_ls]
            if any(v is not None for v in ua_parts):
                def _s(v): return v or 0.0
                expected_cl = _s(ua_open) + _s(ua_at) + _s(ua_ac) + _s(ua_ai) - _s(ua_lp) - _s(ua_ls)
                if ua_cl is not None and not _numbers_close(ua_cl, expected_cl, tol=1.0):
                    _append_issue(issues, fname, cname, ckey, "WARN", "ua_closing_balance_mismatch", fr,
                                  expected_cl, ua_cl, "Unclaimed Amount closing balance ≠ computed (AF+AG+AH+AI-AJ-AK)")

            # 5. All rows blank
            if all(v is None for v in row):
                _append_issue(issues, fname, cname, ckey, "WARN", "empty_row", fr,
                              "at least one value", None, "All extracted metric slots are blank")

            # 6. Others pool but column AA is still blank
            pool_val = data["extras"]["cl_others_pool"][fr]
            if pool_val != 0.0 and _to_calc_number(row[INDEX_BY_KEY["others_total"]]) is None:
                _append_issue(issues, fname, cname, ckey, "FAIL", "others_total_blank", fr,
                              pool_val, None, "cl_others_pool has values but AA (Others Total) is still blank")

            # 7. Galaxy Health: sundry creditors check
            ck = (ckey or "").lower()
            if ck in {"galaxy", "galaxyhealth", "galaxy_health"}:
                sc = _to_calc_number(row[INDEX_BY_KEY["sundry_creditors"]])
                if sc is None:
                    _append_issue(issues, fname, cname, ckey, "WARN", "galaxy_sundry_creditors_blank", fr,
                                  "non-blank", None, "Galaxy Health: Sundry Creditors (S) is blank (check sub-item labels)")

            # 8. Strict check: verification (raw extracted) must not conflict with final values.
            for _, key_name, _, _, _ in COL_DEFS:
                if key_name in _COMPUTED_KEYS:
                    continue
                idx = INDEX_BY_KEY[key_name]
                raw_v = _to_calc_number(raw_row[idx])
                fin_v = _to_calc_number(row[idx])
                if raw_v is None:
                    continue
                if fin_v is None:
                    _append_issue(
                        issues, fname, cname, ckey, "FAIL", "verification_final_blank", fr,
                        raw_v, fin_v,
                        f"Verification value present but consolidated value is blank for '{key_name}'",
                    )
                elif not _numbers_close(raw_v, fin_v, tol=0.01):
                    _append_issue(
                        issues, fname, cname, ckey, "FAIL", "verification_mismatch", fr,
                        raw_v, fin_v,
                        f"Verification value does not match consolidated value for '{key_name}'",
                    )

    return issues


def write_nl17_validation_report_csv(issues, report_csv_path):
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["filename", "company_name", "company_key", "severity", "check_name",
                  "row_index", "expected", "actual", "message"]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(issues)


# ── Excel output layer ────────────────────────────────────────────────────────
_THIN     = Side(style="thin", color="000000")
_BORDER   = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="BDD7EE")
_SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
_META_FILL= PatternFill("solid", fgColor="E2EFDA")
_DATA_FILL= PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL = PatternFill("solid", fgColor="EEF4FB")
_WARN_FILL= PatternFill("solid", fgColor="FFF3CD")
_FAIL_FILL= PatternFill("solid", fgColor="F8D7DA")
_COMP_FILL= PatternFill("solid", fgColor="D9E2F3")  # computed column highlight
_F_HDR    = Font(bold=True, name="Aptos Narrow", size=11)
_F_SUB    = Font(bold=False, name="Aptos Narrow", size=11)
_F_DATA   = Font(bold=False, name="Aptos Narrow", size=10)
_AL_C     = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L     = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_AL_R     = Alignment(horizontal="right",  vertical="center", wrap_text=False)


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
    if num_fmt:
        c.number_format = num_fmt


# Columns that are COMPUTED (not directly from PDF); use a different fill in header
_COMPUTED_KEYS = {
    "premiums_advance_total",      # N  = O_net + Q
    "premiums_advance_longterm",   # O  = O_gross - P
    "others_total",                # AA = pool sum
    "grand_total",                 # AE = sum of all CL items
    "ua_closing_balance",          # AL = AF+AG+AH+AI-AJ-AK
}


def _write_nl17_header_rows(ws):
    """Write the 4-row merged-cell column header block (rows 1-4)."""
    # Row 1-4 structure following the IRDAI NL-17 template layout.
    # Meta columns A-J: single merge across all 4 rows.
    meta_labels = META_HEADERS
    for ci, lbl in enumerate(meta_labels, 1):
        ws.merge_cells(start_row=1, start_column=ci, end_row=4, end_column=ci)
        _wc(ws, 1, ci, lbl, _F_HDR, _AL_C, _HDR_FILL)

    # Data columns – using COL_DEFS for structure
    # Build a mapping: col_number → list of (row, label, merge_span_rows)
    col_headers = {}
    for col_num, key, section, row1, row2 in COL_DEFS:
        hdr_fill = _COMP_FILL if key in _COMPUTED_KEYS else _HDR_FILL
        col_headers[col_num] = (section, row1, row2, hdr_fill)

    # Write each column header
    for col_num, key, section, row1, row2 in COL_DEFS:
        hdr_fill = _COMP_FILL if key in _COMPUTED_KEYS else _HDR_FILL
        if col_num == 14:  # N: Premiums Total
            ws.merge_cells(start_row=1, start_column=14, end_row=1, end_column=17)
            _wc(ws, 1, 14, "Premiums received in advance", _F_HDR, _AL_C, hdr_fill)
            ws.merge_cells(start_row=2, start_column=14, end_row=4, end_column=14)
            _wc(ws, 2, 14, "TOTAL\n(Computed = O_net + Q)", _F_SUB, _AL_C, _COMP_FILL)
        elif col_num == 15:  # O
            ws.merge_cells(start_row=2, start_column=15, end_row=2, end_column=16)
            _wc(ws, 2, 15, "(a) For Long term policies", _F_SUB, _AL_C, _HDR_FILL)
            ws.merge_cells(start_row=3, start_column=15, end_row=4, end_column=15)
            _wc(ws, 3, 15, "TOTAL\n(= Gross – RI paid)", _F_SUB, _AL_C, _COMP_FILL)
        elif col_num == 16:  # P
            ws.merge_cells(start_row=3, start_column=16, end_row=4, end_column=16)
            _wc(ws, 3, 16, "Less: RI Premium paid", _F_SUB, _AL_C, _HDR_FILL)
        elif col_num == 17:  # Q
            ws.merge_cells(start_row=2, start_column=17, end_row=4, end_column=17)
            _wc(ws, 2, 17, "(b) for Other Policies", _F_SUB, _AL_C, _HDR_FILL)
        elif col_num == 27:  # AA: Others TOTAL
            ws.merge_cells(start_row=1, start_column=27, end_row=3, end_column=27)
            _wc(ws, 1, 27, "Others", _F_HDR, _AL_C, _HDR_FILL)
            ws.merge_cells(start_row=4, start_column=27, end_row=4, end_column=27)
            _wc(ws, 4, 27, "TOTAL (pool sum)", _F_SUB, _AL_C, _COMP_FILL)
        elif col_num not in {14, 15, 16, 17, 27}:
            ws.merge_cells(start_row=1, start_column=col_num, end_row=4, end_column=col_num)
            suffix = "\n(Computed)" if key in _COMPUTED_KEYS else ""
            label_text = (row1 or "") + (f"\n{row2}" if row2 else "") + suffix
            _wc(ws, 1, col_num, label_text, _F_HDR, _AL_C, hdr_fill)


def _write_nl17_company_rows(
    ws, data, company_name, company_code, quarter, current_date, prev_date,
    year, year_info, sector, industry_competitors, gi_type, start_row, fill,
):
    """Write CY (row 0) and PY (row 1) data rows for one company."""
    periods = [
        (0, current_date, "Current Year"),
        (1, prev_date,    "Previous Year"),
    ]
    for fr, period_date, _ in periods:
        out_row = start_row + fr
        row = data["rows"][fr]

        # Meta columns
        meta_vals = [
            company_name, company_code, NL_CODE, quarter,
            f"As at {period_date}" if period_date else "",
            year, year_info, sector, industry_competitors, gi_type,
        ]
        for ci, val in enumerate(meta_vals, 1):
            _wc(ws, out_row, ci, val, _F_DATA, _AL_L, _META_FILL)

        # Data columns
        for col_num, key, _, _, _ in COL_DEFS:
            v = row[INDEX_BY_KEY[key]]
            num = _to_calc_number(v)
            cell_fill = _COMP_FILL if key in _COMPUTED_KEYS else fill
            _wc(ws, out_row, col_num, num, _F_DATA, _AL_R, cell_fill,
                num_fmt="#,##0.00" if isinstance(num, float) else None)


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


def _write_nl17_verification_sheet(wb, result):
    """Write a per-company verification tab showing raw extracted values."""
    sheet_base = f"{result.get('company_name', 'COMP')}_{result.get('quarter', 'Q')}_{result.get('year', 'Y')}"
    ws = wb.create_sheet(_safe_unique_sheet_name(wb, sheet_base))

    company_name = result.get("company_name", "")
    company_code = result.get("company_code", "")
    quarter      = result.get("quarter", "")
    year         = result.get("year", "")
    source_file  = Path(result.get("filename") or "").name

    ws.merge_cells("A1:D1")
    _wc(ws, 1, 1, f"NL-17 Verification Sheet - {company_name}", _F_HDR, _AL_C, _HDR_FILL)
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

    # Primary verification view: preserve PDF source order and structure.
    # This intentionally avoids the consolidated-sheet schema layout.
    headers = ["Sl. No.", "Page", "Source", "Section", "Path", "Label (as in PDF)", "CY", "PY", "Mapped Key"]
    for ci, hdr in enumerate(headers, 1):
        _wc(ws, 6, ci, hdr, _F_HDR, _AL_C, _HDR_FILL)

    raw_lines = result["nl17_data"].get("extras", {}).get("verification_lines", []) or []
    out_row = 7
    serial2 = 1
    last_section = None
    for ln in raw_lines:
        source = (ln.get("source") or "").strip()
        sec = (ln.get("section") or "").strip()
        path = (ln.get("path") or "").strip()
        label = str(ln.get("label") or "").strip()
        if not label:
            continue
        # Insert section break rows to retain PDF table structure cues.
        if sec and sec != last_section:
            ws.merge_cells(start_row=out_row, start_column=1, end_row=out_row, end_column=9)
            _wc(ws, out_row, 1, sec.upper(), _F_SUB, _AL_L, _ALT_FILL)
            out_row += 1
            last_section = sec
        cy = ln.get("cy")
        py = ln.get("py")
        target = ln.get("target")
        matched = bool(ln.get("matched"))
        fill = _DATA_FILL if matched else _ALT_FILL

        _wc(ws, out_row, 1, serial2, _F_DATA, _AL_C, fill)
        _wc(ws, out_row, 2, ln.get("page"), _F_DATA, _AL_C, fill)
        _wc(ws, out_row, 3, source, _F_DATA, _AL_C, fill)
        _wc(ws, out_row, 4, sec, _F_DATA, _AL_C, fill)
        _wc(ws, out_row, 5, path, _F_DATA, _AL_C, fill)
        _wc(ws, out_row, 6, label, _F_DATA, _AL_L, fill)
        _wc(ws, out_row, 7, cy, _F_DATA, _AL_R, fill, "#,##0.00" if isinstance(cy, (int, float)) else None)
        _wc(ws, out_row, 8, py, _F_DATA, _AL_R, fill, "#,##0.00" if isinstance(py, (int, float)) else None)
        _wc(ws, out_row, 9, target or "", _F_DATA, _AL_L, fill)

        serial2 += 1
        out_row += 1

    ws.freeze_panes = "A7"
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 24
    ws.column_dimensions["F"].width = 70
    ws.column_dimensions["G"].width = 20
    ws.column_dimensions["H"].width = 20
    ws.column_dimensions["I"].width = 32


def _style_validation_sheet(ws, header_rows=(1,)):
    for row in ws.iter_rows():
        for c in row:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row in header_rows:
                c.font = _F_HDR
                c.fill = _HDR_FILL


def append_nl17_validation_sheets(workbook_path, issues, stats=None):
    """Append validation summary and issue sheets to an existing workbook."""
    wb = openpyxl.load_workbook(workbook_path)

    for name in ("Validation_Summary", "Validation_Issues", "Validation_Detail"):
        if name in wb.sheetnames:
            del wb[name]

    # Summary sheet
    ws_sum = wb.create_sheet("Validation_Summary")
    ws_sum.append(["NL-17 Validation Summary"])
    if stats:
        ws_sum.append(["Files processed:", stats.get("files_processed", "")])
        ws_sum.append(["Files succeeded:", stats.get("files_succeeded", "")])
        ws_sum.append(["Files failed:",    stats.get("files_failed", "")])
    ws_sum.append(["Total issues:", len(issues)])
    ws_sum.append(["FAIL count:", sum(1 for i in issues if i["severity"] == "FAIL")])
    ws_sum.append(["WARN count:", sum(1 for i in issues if i["severity"] == "WARN")])

    by_check = defaultdict(int)
    for iss in issues:
        by_check[iss.get("check_name") or "unknown"] += 1
    ws_sum.append([])
    ws_sum.append(["Check Name", "Count"])
    if by_check:
        for chk, cnt in sorted(by_check.items()):
            ws_sum.append([chk, cnt])
    else:
        ws_sum.append(["no_issues", 0])
    _style_validation_sheet(ws_sum)

    # Issues sheet
    ws_iss = wb.create_sheet("Validation_Issues")
    ws_iss.append(["Company", "Company_Key", "Severity", "Check", "Row", "Expected", "Actual", "Message", "Filename"])
    for iss in issues:
        fill = _FAIL_FILL if iss["severity"] == "FAIL" else _WARN_FILL
        ws_iss.append([
            iss["company_name"], iss["company_key"], iss["severity"], iss["check_name"],
            "CY" if iss["row_index"] == 0 else "PY",
            iss["expected"], iss["actual"], iss["message"], iss["filename"],
        ])
        for c in ws_iss[ws_iss.max_row]:
            c.fill = fill
            c.border = _BORDER
            c.font = _F_DATA
    _style_validation_sheet(ws_iss, header_rows=(1,))

    # Detail sheet (3rd validation tab): one-to-one issue rows for strict auditing.
    ws_det = wb.create_sheet("Validation_Detail")
    ws_det.append(["filename", "company_name", "company_key", "severity", "check_name", "row_index", "expected", "actual", "message"])
    if issues:
        for iss in issues:
            ws_det.append([
                iss.get("filename", ""),
                iss.get("company_name", ""),
                iss.get("company_key", ""),
                iss.get("severity", ""),
                iss.get("check_name", ""),
                iss.get("row_index", ""),
                iss.get("expected", ""),
                iss.get("actual", ""),
                iss.get("message", ""),
            ])
            fill = _FAIL_FILL if iss.get("severity") == "FAIL" else _WARN_FILL
            for c in ws_det[ws_det.max_row]:
                c.fill = fill
                c.border = _BORDER
                c.font = _F_DATA
    else:
        ws_det.append(["", "", "", "INFO", "no_issues", "", "", "", "No validation issues found"])
    _style_validation_sheet(ws_det, header_rows=(1,))

    wb.save(workbook_path)


def build_consolidated_nl17_excel(results):
    """Build and return the consolidated multi-company Excel workbook as BytesIO."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL17_Consolidated"

    _write_nl17_header_rows(ws)

    data_row = 5
    for r in results:
        _write_nl17_company_rows(
            ws, r["nl17_data"], r["company_name"], r["company_code"],
            r["quarter"], r["current_date"], r["prev_date"],
            r["year"], r["year_info"],
            r["sector"], r["industry_competitors"], r["gi_companies_type"],
            data_row, _DATA_FILL,
        )
        data_row += 2

    # Auto column widths (approximate)
    ws.column_dimensions["A"].width = 16
    for ci in range(2, 11):
        ws.column_dimensions[_col_letter(ci)].width = 12
    for col_num, key, _, _, _ in COL_DEFS:
        ws.column_dimensions[_col_letter(col_num)].width = 14
    ws.freeze_panes = "A5"

    # Per-company verification sheets
    for r in results:
        _write_nl17_verification_sheet(wb, r)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def build_single_nl17_excel(result):
    """Build and return a single-company Excel workbook as BytesIO."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = (result["company_name"] or "NL17")[:31]
    _write_nl17_header_rows(ws)
    _write_nl17_company_rows(
        ws, result["nl17_data"], result["company_name"], result["company_code"],
        result["quarter"], result["current_date"], result["prev_date"],
        result["year"], result["year_info"],
        result["sector"], result["industry_competitors"], result["gi_companies_type"],
        5, _DATA_FILL,
    )
    ws.freeze_panes = "A5"
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# ── manifest / pipeline helpers ───────────────────────────────────────────────
def _md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def generate_nl17_manifest(input_folder, manifest_csv_path):
    Path(manifest_csv_path).parent.mkdir(parents=True, exist_ok=True)
    rows = []
    for fpath in sorted(glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True)):
        rows.append({
            "file_path": fpath,
            "filename": os.path.basename(fpath),
            "md5": _md5(fpath),
            "size_bytes": os.path.getsize(fpath),
        })
    with open(manifest_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["file_path", "filename", "md5", "size_bytes"])
        writer.writeheader()
        writer.writerows(rows)
    return len(rows)


def auto_save_file(buf, filename, output_folder):
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    out_path = os.path.join(output_folder, filename)
    with open(out_path, "wb") as f:
        f.write(buf.read())
    return out_path


def load_pipeline_config(config_path, overrides=None):
    cfg = {}
    if config_path and os.path.exists(config_path):
        with open(config_path, "r", encoding="utf-8") as f:
            if yaml:
                cfg = yaml.safe_load(f) or {}
            else:
                cfg = json.load(f)
    if overrides:
        for k, v in overrides.items():
            if v is not None:
                cfg[k] = v
    return cfg


def write_sample_pipeline_config(path):
    sample = {
        "base_path": r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent",
        "master_sheet_path": r"outputs\NL17_Master.xlsx",
        "processed_log_path": r"outputs\NL17_processed_log.json",
        "manifest_csv_path": r"outputs\NL17_manifest.csv",
        "organised_output_root": r"outputs\NL17_individual",
        "fiscal_years": ["2025-2026"],
        "quarters": ["Q3"],
    }
    with open(path, "w", encoding="utf-8") as f:
        if yaml:
            yaml.dump(sample, f, default_flow_style=False)
        else:
            json.dump(sample, f, indent=2)
    return path


# ── full terminal end-to-end ──────────────────────────────────────────────────
def run_nl17_terminal_e2e(
    input_folder=None,
    output_folder=None,
    quarter=None,
    year=None,
    year_info=None,
    show_progress=True,
):
    input_folder  = input_folder  or PDF_INPUT_FOLDER
    output_folder = output_folder or AUTO_SAVE_OUTPUT_FOLDER
    Path(output_folder).mkdir(parents=True, exist_ok=True)

    # Scan
    pdf_files = sorted(glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True))
    if show_progress:
        print(f"[NL17] Found {len(pdf_files)} PDFs in {input_folder}")

    # Resolve a run-level period first (CLI args > folder inference > safe defaults).
    run_quarter, run_year, run_year_info = _resolve_period_values(
        quarter=quarter,
        year=year,
        year_info=year_info,
        input_folder=input_folder,
        meta=None,
    )

    results = []
    errors  = []
    for fpath in pdf_files:
        fname = os.path.basename(fpath)
        try:
            with open(fpath, "rb") as f:
                pdf_bytes = f.read()

            company_key = detect_company(fname, pdf_bytes, fpath)
            meta = extract_nl17_meta(pdf_bytes, filename=fname, company_key=company_key)

            eff_quarter, eff_year, eff_year_info = _resolve_period_values(
                quarter=quarter if quarter is not None else run_quarter,
                year=year if year is not None else run_year,
                year_info=year_info if year_info is not None else run_year_info,
                input_folder=fpath,
                meta=meta,
            )

            # Determine current_date and prev_date strings from quarter and year.
            current_date, prev_date = _build_current_prev_dates(eff_quarter, eff_year)

            data = extract_nl17_from_pdf(
                pdf_bytes, current_date, prev_date,
                company_key=company_key, filename=fname,
            )

            cname, ccode, sector, ind_comp, gi_type = get_company_meta(company_key)
            results.append({
                "filename": fname,
                "company_key": company_key,
                "company_name": cname,
                "company_code": ccode,
                "quarter": eff_quarter,
                "year": eff_year,
                "year_info": eff_year_info,
                "current_date": current_date,
                "prev_date": prev_date,
                "sector": sector,
                "industry_competitors": ind_comp,
                "gi_companies_type": gi_type,
                "nl17_data": data,
            })
            if show_progress:
                print(f"[NL17] Extracted: {fname} → {cname}")
        except Exception as e:
            errors.append(f"{fname} - {e}")
            if show_progress:
                print(f"[NL17] ERROR: {fname} - {e}")

    results = _coalesce_results_by_company(results)
    if show_progress:
        print(f"[NL17] Consolidated records: {len(results)}")

    # Build consolidated workbook
    consolidated_buf  = build_consolidated_nl17_excel(results)
    consolidated_name = f"NL17_Consolidated_{run_quarter}_{run_year}.xlsx"
    saved_path = auto_save_file(io.BytesIO(consolidated_buf.getvalue()), consolidated_name, output_folder)
    if show_progress:
        print(f"[NL17] Saved consolidated workbook: {saved_path}")

    # Validation
    issues = run_nl17_validations(results)
    report_csv = str(Path(saved_path).with_name("NL17_validation_report.csv"))
    write_nl17_validation_report_csv(issues, report_csv)
    append_nl17_validation_sheets(saved_path, issues, stats={
        "files_processed": len(results),
        "files_succeeded": len(results),
        "files_failed": len(errors),
    })
    if show_progress:
        print(f"[NL17] Validation issues: {len(issues)}, report: {report_csv}")

    # Individual ZIP
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for r in results:
            one = build_single_nl17_excel(r)
            zf.writestr(f"NL17_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())
    zip_name = f"NL17_Individual_{run_quarter}_{run_year}.zip"
    saved_zip = auto_save_file(io.BytesIO(zip_buf.getvalue()), zip_name, output_folder)
    if show_progress:
        print(f"[NL17] Saved individual workbook zip: {saved_zip}")
        print("[NL17] End-to-end terminal run completed")

    return {
        "status": "OK",
        "input_folder": input_folder,
        "output_folder": output_folder,
        "quarter": run_quarter,
        "year": run_year,
        "files_scanned": len(pdf_files),
        "companies_consolidated": len(results),
        "validation_issue_count": len(issues),
        "consolidated_workbook": saved_path,
        "validation_report": report_csv,
        "individual_zip": saved_zip,
        "errors": errors,
    }


# ── CLI ────────────────────────────────────────────────────────────────────────
def cli_main():
    parser = argparse.ArgumentParser(description="NL-17 (Current Liabilities) extractor.")
    sub = parser.add_subparsers(dest="command")

    p_init = sub.add_parser("init-config", help="Write sample YAML config")
    p_init.add_argument("--config", required=True)

    p_scan = sub.add_parser("scan", help="Phase 1: scan PDFs → manifest CSV")
    p_scan.add_argument("--input", "-i", required=True)
    p_scan.add_argument("--manifest", "-m", required=True)

    p_validate = sub.add_parser("validate", help="Re-run validations on existing workbook")
    p_validate.add_argument("--workbook", required=True)

    p_run = sub.add_parser("run", help="Full end-to-end batch (scan + extract + save + zip)")
    p_run.add_argument("--input-folder",  default=PDF_INPUT_FOLDER)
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
        count = generate_nl17_manifest(args.input, args.manifest)
        print(json.dumps({"status": "OK", "manifest": args.manifest, "files": count}, indent=2))
        return

    if args.command == "run":
        result = run_nl17_terminal_e2e(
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


def main():
    print(json.dumps(run_nl17_terminal_e2e(show_progress=True), indent=2))


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] in {"scan", "validate", "init-config", "run"}:
        cli_main()
    else:
        main()


# ══════════════════════════════════════════════════════════════════
#  PIPELINE BRIDGE FUNCTIONS  (used by pipeline.py)
#  Mirror the contract that pipeline.py expects from nl33_extractor,
#  adapted for NL-17's data shape and API.
# ══════════════════════════════════════════════════════════════════

import re as _re_bridge

_NL_FORM_HEADER_RE = _re_bridge.compile(r"FORM\s+NL-(\d+)", _re_bridge.IGNORECASE)


def _count_vals(nl17_data) -> int:
    """Count non-None values across CY and PY rows in an nl17_data container."""
    if not nl17_data:
        return 0
    count = 0
    for row in (nl17_data.get("rows") or []):
        count += sum(1 for v in row if v is not None)
    return count


def _load_processed_log(log_path: str) -> dict:
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def _save_processed_log(log_path: str, log: dict) -> None:
    Path(log_path).parent.mkdir(parents=True, exist_ok=True)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, indent=2, default=str)


def _results_from_log(log: dict, quarter: str, year: int,
                      quarter_info: str, year_info: str) -> list:
    """
    Reconstruct full result dicts from every successful/partial log entry
    that matches the current quarter+year.  Used to rebuild the Excel from
    the log without re-reading any PDFs.
    """
    results = []
    for _key, entry in log.items():
        if (entry.get("status") in ("success", "partial") and
                entry.get("quarter") == quarter and
                entry.get("year") == year and
                entry.get("nl17_data")):
            current_date, prev_date = _build_current_prev_dates(quarter, year)
            results.append({
                "filename":             entry.get("filename", ""),
                "nl17_data":            entry["nl17_data"],
                "company_name":         entry.get("company_name", ""),
                "company_code":         entry.get("company_code", ""),
                "quarter":              quarter,
                "quarter_info":         quarter_info,
                "year":                 year,
                "year_info":            year_info,
                "current_date":         current_date,
                "prev_date":            prev_date,
                "sector":               entry.get("sector", ""),
                "industry_competitors": entry.get("industry_competitors", ""),
                "gi_companies_type":    entry.get("gi_companies_type", ""),
            })
    return results


def extract_from_pdf(pdf_bytes: bytes, company_key: str = "",
                     quarter: str = "Q3", year: int = 2025):
    """
    Unified extraction entry-point called by pipeline.py.
    Derives current/prev dates from quarter+year and delegates to
    extract_nl17_from_pdf().  Returns an nl17_data container or None.
    """
    current_date, prev_date = _build_current_prev_dates(quarter, year)
    return extract_nl17_from_pdf(
        pdf_bytes, current_date, prev_date,
        company_key=company_key,
    )


def _write_master_excel(master_path: str, all_results: list,
                        quarter: str, year: int, stats: dict = None) -> None:
    """
    Build a fresh master Excel from all_results and save to master_path.
    Overwrites any existing file.  Appends validation sheets automatically.
    """
    buf = build_consolidated_nl17_excel(all_results)
    buf.seek(0)
    with open(master_path, "wb") as f:
        f.write(buf.read())
    # Append validation sheets
    issues = run_nl17_validations(all_results)
    append_nl17_validation_sheets(master_path, issues, stats=stats)


# ── consolidated PDF support ──────────────────────────────────────────────────

def _is_toc_page_bridge(text: str) -> bool:
    """Return True if this page looks like a table-of-contents page."""
    toc_indicators = ["TABLE OF CONTENTS", "INDEX OF CONTENTS", "CONTENTS"]
    text_upper = text.upper()
    if any(ind in text_upper for ind in toc_indicators):
        lines = [l.strip() for l in text_upper.split("\n") if l.strip()]
        if len(lines) < 20:
            return True
    return False


def _find_nl17_section_pages(
    pdf_bytes: bytes,
    keywords: list,
    min_matches: int,
):
    """
    Scan a consolidated PDF and return (start_page, end_page) 0-indexed for
    the NL-17 section.  Returns None if the section cannot be located.

    Start detection:
      - Skips TOC pages.
      - First page with ≥ min_matches keyword hits is the start page.

    End detection:
      - Advances from start_page+1; stops when a different NL form header
        (e.g. 'FORM NL-18') is found on a subsequent page.
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as _pdf:
            pages_text = [
                (i, _pdf.pages[i].extract_text() or "")
                for i in range(len(_pdf.pages))
            ]
    except Exception:
        return None

    if not pages_text:
        return None

    # Phase 1: find start page
    start_page = None
    kws_upper = [kw.upper() for kw in keywords]

    for i, text in pages_text:
        if _is_toc_page_bridge(text):
            continue
        text_upper = text.upper()
        matches = sum(1 for kw in kws_upper if kw in text_upper)
        if matches >= min_matches:
            start_page = i
            break

    if start_page is None:
        return None

    # Phase 2: find end page
    end_page = len(pages_text) - 1

    for i, text in pages_text[start_page + 1:]:
        for m in _NL_FORM_HEADER_RE.finditer(text):
            form_num = m.group(1).strip()
            if form_num != "17":
                end_page = i - 1
                break
        else:
            continue
        break

    return (start_page, end_page)


def _slice_pdf_bytes(pdf_bytes: bytes, start_page: int, end_page: int) -> bytes:
    """
    Extract pages [start_page, end_page] (0-indexed, inclusive) from a PDF
    and return the result as bytes.  Falls back to the original bytes on error.
    """
    try:
        try:
            from pypdf import PdfReader, PdfWriter
        except ImportError:
            try:
                from PyPDF2 import PdfReader, PdfWriter
            except ImportError:
                return pdf_bytes

        reader = PdfReader(io.BytesIO(pdf_bytes))
        writer = PdfWriter()
        total_pages = len(reader.pages)
        s = max(0, start_page)
        e = min(end_page, total_pages - 1)
        for pi in range(s, e + 1):
            writer.add_page(reader.pages[pi])
        out = io.BytesIO()
        writer.write(out)
        out.seek(0)
        sliced = out.read()
        return sliced if sliced else pdf_bytes
    except Exception:
        return pdf_bytes

# ══════════════════════════════════════════════════════════════════
#  END PIPELINE BRIDGE FUNCTIONS
# ══════════════════════════════════════════════════════════════════
