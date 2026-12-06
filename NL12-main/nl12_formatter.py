import argparse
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
import yaml
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from datetime import datetime

import openpyxl
import pdfplumber
try:
    import streamlit as st
except Exception:
    st = None
from dateutil import parser as dtparser
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ── defaults ──────────────────────────────────────────────────────────────────
PDF_INPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-12\2025-2026_Q3"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"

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
    "aic": ("AIC", "26-AIC", "Specialized Insurers", "Others", "Others"),
    "kshema": ("KSHEMA", "27-KSHEMA", "Private Sector Insurers", "Others", "GI Company"),
    "shriram": ("SHRIRAM", "28-SHRIRAM", "Private Sector Insurers", "Others", "GI Company"),
    "acko": ("ACKO", "29-ACKO", "Private Sector Insurers", "Others", "GI Company"),
    "ecgc": ("ECGC", "30-ECGC", "Specialized Insurers", "Others", "Others"),
    "future": ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others", "GI Company"),
    "futuregenerali": ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others", "GI Company"),
    "reliance": ("RELIANCE", "32-RELIANCE", "Private Sector Insurers", "Others", "GI Company"),
    "navi": ("NAVI", "31-NAVI", "Private Sector Insurers", "Others", "GI Company"),
    "galaxy": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "galaxyhealth": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "galaxy health": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "narayana": ("NARAYANA_HEALTH", "33-NARAYANA_HEALTH", "SAHI", "Others", "Others"),
    "narayanahealth": ("NARAYANA_HEALTH", "33-NARAYANA_HEALTH", "SAHI", "Others", "Others"),
    "narayana health": ("NARAYANA_HEALTH", "33-NARAYANA_HEALTH", "SAHI", "Others", "Others"),
}

COMPANY_DISPLAY_NAMES = [
    "Bajaj (BGIL)", "ICICI Lombard", "TATA AIG", "HDFC ERGO", "GO DIGIT",
    "SBI General", "Star Health", "Generali Central", "New India Assurance",
    "Oriental Insurance", "IndusInd", "NIC (National Insurance)", "United India",
    "Care Health", "Chola MS", "Niva Bupa", "IFFCO Tokio", "Aditya Birla Health",
    "Universal Sompo", "Royal Sundaram", "Magma HDI", "Liberty General",
    "Manipal Cigna", "Kotak General", "Zuno", "Raheja QBE", "AIC",
    "Kshema", "Shriram General", "Acko", "ECGC", "Future Generali", "Reliance General",
    "Navi", "Galaxy Health", "Narayana Health",
]

DISPLAY_TO_KEY = {
    "Bajaj (BGIL)": "bajaj", "ICICI Lombard": "icici", "TATA AIG": "tata", "HDFC ERGO": "hdfc",
    "GO DIGIT": "digit", "SBI General": "sbi", "Star Health": "star", "Generali Central": "generali",
    "New India Assurance": "newindia", "Oriental Insurance": "oriental", "IndusInd": "indusind",
    "NIC (National Insurance)": "nic", "United India": "unitedindia", "Care Health": "care",
    "Chola MS": "chola", "Niva Bupa": "nivabupa", "IFFCO Tokio": "iffco", "Aditya Birla Health": "aditya",
    "Universal Sompo": "universal", "Royal Sundaram": "royal", "Magma HDI": "magma",
    "Liberty General": "liberty", "Manipal Cigna": "manipal", "Kotak General": "kotak",
    "Zuno": "zuno", "Raheja QBE": "raheja", "AIC": "aic", "Kshema": "kshema",
    "Shriram General": "shriram", "Acko": "acko", "ECGC": "ecgc", "Future Generali": "future",
    "Reliance General": "reliance", "Navi": "navi", "Galaxy Health": "galaxy",
    "Narayana Health": "narayana",
}

PDF_TEXT_KEYWORDS = {
    "bajaj allianz": "bajaj", "bajaj": "bajaj", "bgil": "bgil",
    "icici lombard": "icici", "tata aig": "tata", "hdfc ergo": "hdfc",
    "go digit": "digit", "godigit": "digit", "sbi general": "sbi", "star health": "star",
    "future generali": "future", "generali": "generali", "new india": "newindia",
    "oriental": "oriental", "indusind": "indusind", "national insurance": "nic",
    "united india": "unitedindia", "care health": "care", "cholamandalam": "chola",
    "chola ms": "chola", "niva bupa": "nivabupa", "iffco tokio": "iffco",
    "aditya birla": "aditya", "universal sompo": "universal", "royal sundaram": "royal",
    "magma hdi": "magma", "liberty": "liberty", "manipal cigna": "manipal",
    "kotak": "kotak", "zuno": "zuno", "raheja qbe": "raheja", "raheja": "raheja",
    "kshema": "kshema", "shriram": "shriram", "acko": "acko", "ecgc": "ecgc",
    "reliance": "reliance", "agricultural insurance company": "aic",
    "agriculture insurance": "aic", "navi": "navi", "galaxy health": "galaxy",
    "narayana health": "narayana",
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
    "galaxy_health": "galaxy",
    "narayana health": "narayana",
    "narayana_health": "narayana",
}


def _canonical_company_key(key: str | None):
    if not key:
        return None
    k = str(key).strip().lower()
    if not k:
        return None
    k = _COMPANY_KEY_ALIASES.get(k, k)

    valid = set(DISPLAY_TO_KEY.values())
    if k in valid:
        return k

    if k in COMPANY_MAP:
        code = COMPANY_MAP[k][1]
        for cand in valid:
            if cand in COMPANY_MAP and COMPANY_MAP[cand][1] == code:
                return cand
    return k

# ── NL-12 schema constants ────────────────────────────────────────────────────
NUM_FUND_ROWS = 6
# Each company gets 6 output rows: (SH CY, SH PY, PH CY, PH PY, TOT CY, TOT PY)
FUND_ROW_META = [
    (0, "SHAREHOLDERS",  "NL12"),
    (1, "SHAREHOLDERS",  "NL12"),
    (2, "POLICYHOLDERS", "NL12A"),
    (3, "POLICYHOLDERS", "NL12A"),
    (4, "TOTAL",         "NL12 & NL12A"),
    (5, "TOTAL",         "NL12 & NL12A"),
]
PERIOD_IS_CURRENT = {0: True, 1: False, 2: True, 3: False, 4: True, 5: False}

# Long-Term Investment columns — (excel_col_1based, data_idx, r2_hdr, r3_hdr, r4_hdr)
LT_COL_DEFS = [
    (12,  0,  "Government Securities and Government Guaranteed Bonds including Tresury Bills", None, None),
    (13,  1,  "Other Approved Securities", None, None),
    (14,  2,  "Other Investments", "TOTAL", None),
    (15,  3,  "Other Investments", "(a) Shares", None),
    (16,  4,  "Other Investments", "(aa) Equity", None),
    (17,  5,  "Other Investments", "(bb) Preference", None),
    (18,  6,  "Other Investments", "(b) Mutual Funds", None),
    (19,  7,  "Other Investments", "(c) Derivative Instruments", None),
    (20,  8,  "Other Investments", "(d) Debentures / Bonds", None),
    (21,  9,  "Other Investments", "(e) Other Securities ", "TOTAL"),
    (22, 10,  "Other Investments", "(e) Other Securities ", "(i) Fixed Deposits / Tri party repo  (TREP's)"),
    (23, 11,  "Other Investments", "(e) Other Securities ", "(ii) Certificate of Deposits / CCIL Deposit"),
    (24, 12,  "Other Investments", "(e) Other Securities ", "(iii) Commercial Papers / Alternative Investment Fund"),
    (25, 13,  "Other Investments", "(e) Other Securities ", "(iv) ETF - Exchange Traded Funds"),
    (26, 14,  "Other Investments", "(f) Subsidiaries", None),
    (27, 15,  "Other Investments", "(g) Investment Properties-Real Estate", None),
    (28, 16,  "Other Investments", "(h) Real Estate Investment Trusts (REIT's)", None),
    (29, 17,  "Other Investments", "(i) Assocoates", None),
    (30, 18,  "Investments in Infrastructure and Housing / Social Sector", "TOTAL", None),
    (31, 19,  "Investments in Infrastructure and Housing / Social Sector", "(a) Equity Shares / Infrastructure Equity", None),
    (32, 20,  "Investments in Infrastructure and Housing / Social Sector", "(b) Debenture / Bonds / Infrastructure Bonds", None),
    (33, 21,  "Investments in Infrastructure and Housing / Social Sector", "(c) Housing Bonds", None),
    (34, 22,  "Other than Approved Investements", "TOTAL", None),
    (35, 23,  "Other than Approved Investements", "(a) Equity Shares ", None),
    (36, 24,  "Other than Approved Investements", "(b) Debenture / Bonds / Debt", None),
    (37, 25,  "Other than Approved Investements", "(c) Alternative Investments Fund ( AIF)", None),
    (38, 26,  "Other than Approved Investements", "(d) Exchange Traded Funds", None),
    (39, 27,  "Other than Approved Investements", "Less -  Provision for diminution in the value of investment", None),
    (40, 28,  "Other than Approved Investements", "Other Investments", None),
    (41, 29,  "Investments in Alternate Investment Fund", None, None),
    (42, 30,  "Other Securities ", None, None),
    (43, 31,  "TOTAL", None, None),
]

# Short-Term Investment columns — (excel_col_1based, data_idx, r2_hdr, r3_hdr, r4_hdr)
ST_COL_DEFS = [
    (44,  0,  "Government Securities and Government Guaranteed Bonds including Tresury Bills", None, None),
    (45,  1,  "Other Approved Securities", None, None),
    (46,  2,  "Other Investments", "TOTAL", None),
    (47,  3,  "Other Investments", "(a) Shares", None),
    (48,  4,  "Other Investments", "(aa) Equity", None),
    (49,  5,  "Other Investments", "(bb) Preference", None),
    (50,  6,  "Other Investments", "(b) Mutual Funds", None),
    (51,  7,  "Other Investments", "(c) Derivative Instruments", None),
    (52,  8,  "Other Investments", "(d) Debentures / Bonds", None),
    (53,  9,  "Other Investments", "(e) Other Securities", "TOTAL"),
    (54, 10,  "Other Investments", "(e) Other Securities", "(i) Tri-party repo (TREP's)"),
    (55, 11,  "Other Investments", "(e) Other Securities", "(ii) AT1 Bonds / Commercial Papers"),
    (56, 12,  "Other Investments", "(e) Other Securities ", "(iii) Fixed Deposits (FDs)"),
    (57, 13,  "Other Investments", "(e) Other Securities ", "(I) Certificate of Deposits"),
    (58, 14,  "Other Investments", "(e) Other Securities ", "(II) ETF - (Exchange Traded Funds)"),
    (59, 15,  "Other Investments", "(e) Other Securities ", "(III) AIF - Alternative Investment Funds"),
    (60, 16,  "Other Investments", "(e) Other Securities ", "Reverse Repo"),
    (61, 17,  "Other Investments", "(f) Subsidiaries", None),
    (62, 18,  "Other Investments", "(g) Investment Properties-Real Estate", None),
    (63, 19,  "Other Investments", "(h) Reverse Repo in Government Securities", None),
    (64, 20,  "Investments in Infrastructure and Housing / Social Sector", "TOTAL", None),
    (65, 21,  "Investments in Infrastructure and Housing / Social Sector", "(a) Equity Shares / Infrastructure Equity", None),
    (66, 22,  "Investments in Infrastructure and Housing / Social Sector", "(b) Debenture / Bonds / Infrastructure Bonds", None),
    (67, 23,  "Investments in Infrastructure and Housing / Social Sector", "(c) Housing Bonds", None),
    (68, 24,  "Other than Approved Investements", "TOTAL", None),
    (69, 25,  "Other than Approved Investements", "(a) Equity Shares ", None),
    (70, 26,  "Other than Approved Investements", "(b) Debenture / Bonds", None),
    (71, 27,  "Other than Approved Investements", "(c) Mutual Funds / ETF", None),
    (72, 28,  "Other than Approved Investements", "Less -  Provision for diminution in the value of investment", None),
    (73, 29,  "Other than Approved Investements", "Other Investments", None),
    (74, 30,  "TOTAL", None, None),
]

NUM_LT_COLS = 32
NUM_ST_COLS = 31

META_HEADERS_NL12 = [
    "LOB_PARTICULARS", "Company_Name", "Company", "NL",
    "Quarter", "Quarter_info", "Year", "Year_Info",
    "Sector", "Industry Competitors", "GI Company",
]

# Aggregate columns — (excel_col_1based, data_idx, _r1_label, r2_hdr, r3_hdr)
AGG_COL_DEFS = [
    (76, 0, "AGGREGATE VALUE OF INVESTMENTS", "LONG TERM INVESTMENTS",  "TOTAL"),
    (77, 1, "AGGREGATE VALUE OF INVESTMENTS", "LONG TERM INVESTMENTS",  "Book Value"),
    (78, 2, "AGGREGATE VALUE OF INVESTMENTS", "LONG TERM INVESTMENTS",  "Market Value"),
    (79, 3, "AGGREGATE VALUE OF INVESTMENTS", "SHORT TERM INVESTMENTS", "TOTAL"),
    (80, 4, "AGGREGATE VALUE OF INVESTMENTS", "SHORT TERM INVESTMENTS", "Book Value"),
    (81, 5, "AGGREGATE VALUE OF INVESTMENTS", "SHORT TERM INVESTMENTS", "Market Value"),
]
NUM_AGG_COLS = 6

# ── helpers ───────────────────────────────────────────────────────────────────

def _normalise(text: str) -> str:
    text = "" if text is None else str(text)
    text = text.replace("\n", " ")
    text = re.sub(r"[^a-z0-9./()&' -]+", " ", text.lower())
    return re.sub(r"\s+", " ", text).strip()

def _is_blank_cell(val) -> bool:
    return val is None or str(val).strip() == ""

def clean_number(val):
    if val is None:
        return None
    s = str(val).strip().replace(",", "").replace("\u2013", "-").replace("\u2014", "-")
    if s in ("", "-", "--", "N/A", "NA", "nil", "NIL", "Nil"):
        return None
    bracket_token = None
    if s.startswith("(") and s.endswith(")"):
        bracket_token = s
        s = s[1:-1]
    # Strip stray leading text (e.g. PDF artefacts like "t\n3,78,997")
    s = re.sub(r"^[^\d\-.(]+", "", s)
    # Repair space-broken numbers: "3 4,193" → "34193"
    s = re.sub(r"(\d)\s+(\d)", r"\1\2", s)
    s = re.sub(r"(\d)\s+\.", r"\1.", s)
    s = re.sub(r"[^\d.\-]", "", s)
    if s in ("", "-", ".", "-."):
        return None
    try:
        v = float(s)
        # Keep source bracket notation as-is in output cells.
        if bracket_token is not None:
            return f"({s})"
        return v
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
            inner = s[1:-1].replace(",", "")
            return -float(inner)
        return float(s.replace(",", ""))
    except Exception:
        return None

# BUG-9 FIX: use dayfirst=True for Indian date strings
def _parse_date_tokens(text: str):
    text = "" if text is None else str(text).replace("\n", " ")
    try:
        dt = dtparser.parse(text, fuzzy=True, dayfirst=True)
        return dt.year, dt.month, dt.day
    except Exception:
        pass
    # Fallback regex — handles dd.mm.yyyy and dd/mm/yyyy
    m = re.search(r"(\d{1,2})[./ -](\d{1,2})[./ -](20\d{2})", text)
    if m:
        a, b, y = map(int, m.groups())
        d, mo = (a, b) if a > 12 else (b, a)
        return y, mo, d
    return None, None, None

def _detect_period_from_header(header_text: str, current_date: str, prev_date: str):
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

# ── company detection ─────────────────────────────────────────────────────────

def detect_company_from_filename(filename: str):
    name_clean = re.sub(r"[^a-z0-9 ]", " ", filename.lower())
    for key in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        clean_key = re.sub(r"[^a-z0-9]", "", key)
        clean_name = re.sub(r"[^a-z0-9]", "", name_clean)
        if clean_key in clean_name:
            return _canonical_company_key(key)
    return None

def detect_company_from_pdf_text(pdf_bytes: bytes):
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text_blob = " ".join(
                (page.extract_text() or "").lower() for page in pdf.pages[:3]
            )
    except Exception:
        return None
    for kw in sorted(PDF_TEXT_KEYWORDS.keys(), key=len, reverse=True):
        if kw in text_blob:
            return _canonical_company_key(PDF_TEXT_KEYWORDS[kw])
    return None


def detect_company_from_path_text(path_text: str):
    if not path_text:
        return None
    txt = re.sub(r"[^a-z0-9 ]", " ", str(path_text).lower())
    for key in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        ck = re.sub(r"[^a-z0-9]", "", key)
        ct = re.sub(r"[^a-z0-9]", "", txt)
        if ck in ct:
            return _canonical_company_key(key)
    return None

def detect_company(filename: str, pdf_bytes: bytes, file_path: str = ""):
    return (
        detect_company_from_filename(filename)
        or detect_company_from_path_text(file_path)
        or detect_company_from_pdf_text(pdf_bytes)
    )

def get_company_meta(key: str):
    ck = _canonical_company_key(key)
    return COMPANY_MAP.get(ck, ("", "", "Private Sector Insurers", "Others", "GI Company"))

# ── date helpers ──────────────────────────────────────────────────────────────

_QUARTER_END_MONTHS = {
    "Q1": ("June",      6),
    "Q2": ("September", 9),
    "Q3": ("December",  12),
    "Q4": ("March",     3),
}

def build_quarter_info_date(quarter: str, year: int) -> str:
    month_name, month_num = _QUARTER_END_MONTHS.get(quarter, ("March", 3))
    effective_year = year + 1 if quarter == "Q4" else year
    day = 31 if month_num in (1, 3, 5, 7, 8, 10, 12) else 30
    return f"As at {day} {month_name} {effective_year}"

def build_prev_quarter_info_date(quarter: str, year: int) -> str:
    month_name, month_num = _QUARTER_END_MONTHS.get(quarter, ("March", 3))
    effective_year = year if quarter == "Q4" else year - 1
    day = 31 if month_num in (1, 3, 5, 7, 8, 10, 12) else 30
    return f"As at {day} {month_name} {effective_year}"


def infer_period_from_input_folder(folder_path: str):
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

    # Requested behavior:
    # 2024-2025_Q4 => Q4, 2024, Previous Year
    # 2025-2026_Q3 => Q3, 2025, Current Year
    yi = "Previous Year" if q == "Q4" else "Current Year"
    return q, y0, yi

# ── data structures ───────────────────────────────────────────────────────────

def _empty_nl12_data():
    return {
        "lt":  [[None] * NUM_LT_COLS  for _ in range(NUM_FUND_ROWS)],
        "st":  [[None] * NUM_ST_COLS  for _ in range(NUM_FUND_ROWS)],
        "gt":  [None] * NUM_FUND_ROWS,
        "agg": [[None] * NUM_AGG_COLS for _ in range(NUM_FUND_ROWS)],
    }


ZUNO_FUND_ROW_META = [
    (0, "SHAREHOLDERS", "NL12"),
    (1, "SHAREHOLDERS", "NL12"),
    (2, "SHAREHOLDERS", "NL12"),
    (3, "POLICYHOLDERS", "NL12A"),
    (4, "POLICYHOLDERS", "NL12A"),
    (5, "POLICYHOLDERS", "NL12A"),
    (6, "TOTAL", "NL12 & NL12A"),
    (7, "TOTAL", "NL12 & NL12A"),
    (8, "TOTAL", "NL12 & NL12A"),
]


def _empty_nl12_data_zuno():
    rows = len(ZUNO_FUND_ROW_META)
    return {
        "lt": [[None] * NUM_LT_COLS for _ in range(rows)],
        "st": [[None] * NUM_ST_COLS for _ in range(rows)],
        "gt": [None] * rows,
        "agg": [[None] * NUM_AGG_COLS for _ in range(rows)],
        "__fund_row_meta__": ZUNO_FUND_ROW_META,
        "__quarter_info_list__": [None] * rows,
    }

# ── PDF table collection ──────────────────────────────────────────────────────

def _collect_tables(pdf_bytes: bytes):
    """Try multiple pdfplumber extraction settings; keep the best result per page."""
    settings_list = [
        {"vertical_strategy": "lines",  "horizontal_strategy": "lines",
         "snap_tolerance": 4, "join_tolerance": 4, "min_words_vertical": 1},
        {"vertical_strategy": "lines",  "horizontal_strategy": "text",
         "snap_tolerance": 3, "join_tolerance": 3,
         "min_words_vertical": 1, "min_words_horizontal": 1},
        None,  # pdfplumber defaults
    ]
    all_tables = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                best = []
                for settings in settings_list:
                    try:
                        tbls = (
                            page.extract_tables(table_settings=settings)
                            if settings else page.extract_tables()
                        )
                    except Exception:
                        tbls = []
                    good = [
                        t for t in tbls
                        if t and len(t) >= 4 and max(len(r) for r in t) >= 6
                    ]
                    if good and len(good) >= len(best):
                        best = good
                all_tables.extend(best)
    except Exception:
        return []
    return all_tables

def _joined_table_text(table, limit_rows=10):
    return " ".join(
        _normalise(cell)
        for row in table[:limit_rows]
        for cell in row
        if not _is_blank_cell(cell)
    )

# ── header / column detection ─────────────────────────────────────────────────

def _find_header_row(table):
    """Return the row index most likely to be the column-header row."""
    best_i, best_score = 0, -1
    for i, row in enumerate(table[:10]):
        score = 0
        for c in row:
            cn = _normalise(c)
            if re.search(r"20\d{2}", cn):
                score += 2
            # BUG-11 FIX: use re.search (not re.fullmatch) for "total"
            if "shareholder" in cn or "policyholder" in cn or re.search(r"\btotal\b", cn):
                score += 3
            if "particular" in cn:
                score += 3
        if score > best_score:
            best_i, best_score = i, score
    return best_i

def _build_filled_header_grid(table, header_row_idx):
    """Carry forward merged-cell values horizontally across each header row."""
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
    """Find which column holds row-label text (Particulars)."""
    row = list(table[header_row_idx])
    for j, c in enumerate(row):
        if not _is_blank_cell(c) and "particular" in _normalise(c):
            return j
    votes = defaultdict(int)
    ncols = max(len(r) for r in table)
    keywords = [
        "government", "approved", "investments", "equity",
        "debentures", "housing", "other securities",
    ]
    for row in table[header_row_idx + 1: min(len(table), header_row_idx + 16)]:
        row = list(row) + [""] * (ncols - len(row))
        for j, cell in enumerate(row[:4]):
            txt = _normalise(cell)
            if not txt:
                continue
            if any(k in txt for k in keywords):
                votes[j] += 3
            if clean_number(cell) is None:
                votes[j] += 1
    return max(votes, key=votes.get) if votes else 1


def _build_fund_col_map(table, current_date, prev_date, label_col, min_distinct=2):
    """
    Map PDF column indices → fund-row indices (0=SH-CY … 5=TOT-PY).

    Strategy
    --------
    1. For each column, concatenate all header-row cells and look for:
       - Fund type: "shareholder" / "policyholder" / isolated "total"
         (BUG-5 FIX: not "grand total" or "total investments")
       - Period:    date match against current_date / prev_date
    2. If we get at least 2 distinct fund-row mappings → use them (BUG-7 FIX: was 4).
    3. Fallback: take the first 6 numeric data columns in document order
       and assign them as [SH-CY, SH-PY, PH-CY, PH-PY, TOT-CY, TOT-PY].
       (BUG-6 FIX: original code picked non-sequential indices for ≥9 cols.)
    """
    header_row_idx = _find_header_row(table)
    grid = _build_filled_header_grid(table, header_row_idx)
    ncols = max(len(r) for r in table)
    base = {"SH": 0, "PH": 2, "TOT": 4}
    col_map = {}

    for j in range(ncols):
        header_text = " | ".join(
            grid[i][j] for i in range(header_row_idx + 1) if grid[i][j]
        )
        hn = _normalise(header_text)

        fund = None
        if "shareholder" in hn:
            fund = "SH"
        elif "policyholder" in hn:
            fund = "PH"
        # BUG-5 FIX: only match "total" as a standalone fund label —
        # exclude "grand total" and "total investments / long term / short term"
        elif (re.search(r"\btotal\b", hn)
              and "grand" not in hn
              and "investment" not in hn
              and "long" not in hn
              and "short" not in hn):
            fund = "TOT"

        period = _detect_period_from_header(header_text, current_date, prev_date)
        if fund and period:
            col_map[j] = base[fund] + (0 if period == "CY" else 1)

    header_candidate = {}
    if len(set(col_map.values())) >= min_distinct:
        # Accept header-derived mapping only when it spans at least two fund groups
        # (SH/PH/TOT). Some merged headers (e.g., ECGC) can incorrectly propagate a
        # single group across multiple columns and would otherwise pass min_distinct.
        fund_groups = {v // 2 for v in col_map.values()}
        if len(fund_groups) >= 2:
            # If Shareholder columns are missing in header-derived mapping,
            # prefer numeric-order fallback when possible. This avoids dropping
            # first two output rows in layouts where SH headers are not extracted.
            if 0 in fund_groups:
                return col_map, header_row_idx
            header_candidate = dict(col_map)

    # ── Fallback: positional assignment ──────────────────────────────────────
    numeric_votes = defaultdict(int)
    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        for j in range(label_col + 1, ncols):
            if clean_number(row[j]) is not None:
                numeric_votes[j] += 1

    if not numeric_votes:
        return (header_candidate if header_candidate else {}), header_row_idx

    threshold = max(numeric_votes.values()) * 0.3
    numeric_cols = sorted(j for j, v in numeric_votes.items() if v >= threshold)

    # BUG-6 FIX: always take the first 6 numeric columns in document order
    ordered = numeric_cols[:6]
    if len(ordered) == 6:
        return {col: idx for idx, col in enumerate(ordered)}, header_row_idx
    return (header_candidate if header_candidate else {}), header_row_idx


def _build_fund_col_map_force_first6_numeric(table, current_date, prev_date, label_col):
    """Company-rescue variant: always use first six numeric columns in order."""
    header_row_idx = _find_header_row(table)
    ncols = max(len(r) for r in table)

    numeric_votes = defaultdict(int)
    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        for j in range(label_col + 1, ncols):
            if clean_number(row[j]) is not None:
                numeric_votes[j] += 1

    if not numeric_votes:
        return {}, header_row_idx

    ordered = sorted(numeric_votes.keys())[:6]
    return {col: idx for idx, col in enumerate(ordered)}, header_row_idx


# ── canonical investment-category mapper ─────────────────────────────────────

def _canonical_target(section, path1, path2, label):
    """
    Map (section, path context, row label) → (section_key, data_index).

    Returns ("gt", None) for grand-total rows, or (None, None) when unrecognised.
    """
    ln   = _normalise(label)
    full = _normalise(" ".join(x for x in [path1, path2, label] if x))

    # ── Grand total ───────────────────────────────────────────────────────────
    if "grand total" in ln or "grnad total" in ln:
        return "gt", None

    # ── Section totals ────────────────────────────────────────────────────────
    if re.fullmatch(
        r"total|total long term investments|total short term investments", ln
    ):
        return ("lt", 31) if section == "lt" else ("st", 30)

    # ── Top-level section headers (with or without numeric data) ──────────────
    if ln.startswith("investments in infrastructure") or ln.startswith("investment in infrastructure"):
        if "other" not in ln:            # guard against "other" variants
            return ("lt", 18) if section == "lt" else ("st", 20)

    if ln.startswith("other than approved"):
        return ("lt", 22) if section == "lt" else ("st", 24)

    if ln == "other investments":
        return ("lt", 2) if section == "lt" else ("st", 2)

    # ── Government / approved ─────────────────────────────────────────────────
    if re.search(r"government securities|government guaranteed|treasury bills", ln):
        return ("lt", 0) if section == "lt" else ("st", 0)

    if "other approved securities" in ln:
        return ("lt", 1) if section == "lt" else ("st", 1)

    # BUG-2 FIX: standalone "Investments in Alternate Investment Fund" (lt[29])
    # This top-level LT entry had no handler — it fell through and returned (None,None).
    if section == "lt" and (
        "alternate investment fund" in ln or
        (re.search(r"\baif\b", ln) and "other than approved" not in full and "other securities" not in full)
    ) and "other than approved" not in full:
        return "lt", 29

    # ── LT section ───────────────────────────────────────────────────────────
    if section == "lt":
        if "equity" in ln and "other than approved" in full:
            return "lt", 23
        if "debt" in full and "other than approved" in full:
            return "lt", 24
        if "equity" in full and "other investments" in full:
            return "lt", 4
        if "preference" in full and "other investments" in full:
            return "lt", 5
        if "mutual fund" in full and "other investments" in full:
            return "lt", 6
        if "derivative" in full:
            return "lt", 7
        if ("debenture" in ln or "bond" in ln) and "other than approved" in full:
            return "lt", 24
        if ("debenture" in ln or "bond" in ln) and "infrastructure" in full:
            return "lt", 20
        if "debenture" in ln or "bond" in ln:
            return "lt", 8
        if "investment properties" in full or (
            "real estate" in full and "trust" not in full
        ):
            return "lt", 15
        if "subsidiaries" in full:
            return "lt", 14
        if "associate" in full or "assocoate" in full:
            return "lt", 17
        if "other securities" in full and any(x in full for x in ["fixed deposit", "trep", "tri party"]):
            return "lt", 10
        if "other securities" in full and any(x in full for x in ["certificate of deposit", "ccil"]):
            return "lt", 11
        if "other securities" in full and any(
            x in full for x in ["commercial paper", "alternative investment fund", " aif "]
        ):
            return "lt", 12
        if "other securities" in full and any(x in full for x in ["etf", "exchange traded"]):
            return "lt", 13
        if "other securities" in full:
            return "lt", 30 if ln == "other securities" else 9
        if "real estate investment trust" in full or "reit" in full:
            return "lt", 16
        if "equity" in ln and "infrastructure" in full:
            return "lt", 19
        if "housing bond" in full:
            return "lt", 21
        if (
            "alternative investment fund" in full or re.search(r"\baif\b", full)
        ) and "other than approved" in full:
            return "lt", 25
        if any(x in full for x in ["exchange traded", "etf"]) and "other than approved" in full:
            return "lt", 26
        if "provision" in full and "diminution" in full:
            return "lt", 27
        if "provision" in full and "doubtful" in full:
            return "lt", 27
        if "other investments" in ln and "other than approved" in full:
            return "lt", 28

    # ── ST section ───────────────────────────────────────────────────────────
    if section == "st":
        if "equity" in ln and "other than approved" in full:
            return "st", 25
        if "debt" in full and "other than approved" in full:
            return "st", 26
        if "equity" in full and "other investments" in full:
            return "st", 4
        if "preference" in full and "other investments" in full:
            return "st", 5
        if "mutual fund" in full and "other than approved" not in full:
            return "st", 6
        if "derivative" in full:
            return "st", 7
        if ("debenture" in ln or "bond" in ln) and "other than approved" in full:
            return "st", 26
        if ("debenture" in ln or "bond" in ln) and "infrastructure" in full:
            return "st", 22
        if "debenture" in ln or "bond" in ln:
            return "st", 8
        _os_cond = "other securities" in full or "other approved securities" in full
        if _os_cond and any(x in full for x in ["trep", "tri party"]):
            return "st", 10
        if _os_cond and any(x in full for x in ["at1", "commercial paper", " cp "]):
            return "st", 11
        if _os_cond and (
            "fixed deposit" in full
            or re.search(r"\bfd\b", full)
            or re.search(r"\bfds\b", full)
        ):
            return "st", 12
        if _os_cond and any(x in full for x in ["certificate of deposit", " cd "]):
            return "st", 13
        if _os_cond and any(x in full for x in ["etf", "exchange traded"]):
            return "st", 14
        if (
            _os_cond or "other than approved" in full
        ) and any(x in full for x in ["alternative investment fund", " aif "]):
            return "st", 15
        if ln == "reverse repo" or (
            "other securities" in full and "reverse repo" in full and "government" not in full
        ):
            return "st", 16
        if "subsidiaries" in full:
            return "st", 17
        if "investment properties" in full or (
            "real estate" in full and "trust" not in full
        ):
            return "st", 18
        if "reverse repo" in full and "government" in full:
            return "st", 19
        if "equity" in ln and "infrastructure" in full:
            return "st", 21
        if "housing bond" in full:
            return "st", 23
        if any(x in full for x in ["mutual fund", "etf"]) and "other than approved" in full:
            return "st", 27
        if "provision" in full and "diminution" in full:
            return "st", 28
        if "provision" in full and "doubtful" in full:
            return "st", 28
        if "other investments" in ln and "other than approved" in full:
            return "st", 29
        if "other securities" in full:
            return "st", 9

    return None, None


# ── main-table parser ─────────────────────────────────────────────────────────

def _update_path_context(ln, path1, path2, section):
    """
    BUG-4 FIX: always update path1/path2 when we encounter a known section header,
    regardless of whether the row also carries numeric data.  The original code only
    updated paths in the non-numeric branch, so section headers that had a TOTAL value
    would not advance path1, causing all subsequent sub-items to miss their targets.
    """
    if _is_long_term_header(ln) or _is_short_term_header(ln):
        # Section switches are handled by the caller; don't change path here.
        return path1, path2

    if (ln.startswith("other investments")
            and "other than approved" not in ln
            and "alternate" not in ln):
        return "other investments", None

    if (ln.startswith("investments in infrastructure")
            or ln.startswith("investment in infrastructure")):
        return "investments in infrastructure and housing", None

    if ln.startswith("other than approved"):
        return "other than approved investments", None

    # Sub-section context within Other Investments
    if "(e) other securities" in ln or ln == "other securities":
        return path1, "other securities"

    if "(a) shares" in ln or ln == "shares":
        return path1, "shares"

    return path1, path2


def _parse_main_investment_table(
    table,
    current_date,
    prev_date,
    min_distinct=2,
    force_first6_numeric=False,
    use_full_row_for_section=False,
):
    data = _empty_nl12_data()
    header_row_idx = _find_header_row(table)
    label_col = _find_label_col(table, header_row_idx)
    if force_first6_numeric:
        fund_col_map, _ = _build_fund_col_map_force_first6_numeric(table, current_date, prev_date, label_col)
    else:
        fund_col_map, _ = _build_fund_col_map(table, current_date, prev_date, label_col, min_distinct=min_distinct)
    if not fund_col_map:
        return data

    ncols    = max(len(r) for r in table)
    section  = None
    path1    = None
    path2    = None

    for row in table[header_row_idx + 1:]:
        row   = list(row) + [""] * (ncols - len(row))
        label = (
            "" if label_col >= len(row) or row[label_col] is None
            else str(row[label_col]).strip()
        )
        row_text = " ".join(str(c).strip() for c in row if c is not None and str(c).strip())
        row_ln = _normalise(row_text)
        ln = _normalise(label)
        if not ln and not use_full_row_for_section:
            continue

        # ── Section switches ──────────────────────────────────────────────────
        section_probe = row_ln if use_full_row_for_section else ln
        if _is_long_term_header(section_probe):
            section, path1, path2 = "lt", None, None
            continue
        if _is_short_term_header(section_probe):
            section, path1, path2 = "st", None, None
            continue

        if not ln:
            continue

        # BUG-4 FIX: update path context BEFORE checking for numeric data
        path1, path2 = _update_path_context(ln, path1, path2, section)

        vals = {
            fr: clean_number(row[col])
            for col, fr in fund_col_map.items()
            if col < len(row)
        }
        has_numeric = any(v is not None for v in vals.values())

        if not has_numeric:
            continue

        # BUG-10 FIX: keep path2 for all sub-items, not just those starting with "(".
        # path2 was already updated above; pass it through unconditionally.
        sec, idx = _canonical_target(section, path1, path2, label)

        if sec == "gt":
            for fr, v in vals.items():
                if v is not None:
                    data["gt"][fr] = v
            continue

        if sec in ("lt", "st") and idx is not None:
            target = data[sec]
            for fr, v in vals.items():
                if v is not None and idx < len(target[fr]):
                    target[fr][idx] = v

    return data


def _parse_ecgc_compact_tables(tables):
    """
    ECGC PDFs can embed all LT/ST item labels and values as newline-separated text
    inside one table row. This parser expands those multiline cells and maps values
    by line order for each fund column.
    """
    data = _empty_nl12_data()

    for table in tables:
        if not table:
            continue

        header_row_idx = _find_header_row(table)
        label_col = _find_label_col(table, header_row_idx)
        ncols = max(len(r) for r in table)

        # Use first six numeric columns to represent SH-CY, SH-PY, PH-CY, PH-PY, TOT-CY, TOT-PY.
        numeric_cols = []
        for j in range(label_col + 1, ncols):
            score = 0
            for row in table[header_row_idx + 1:]:
                if j < len(row):
                    txt = "" if row[j] is None else str(row[j])
                    if re.search(r"\d", txt):
                        score += 1
            if score > 0:
                numeric_cols.append(j)

        numeric_cols = sorted(numeric_cols)[:6]
        if len(numeric_cols) < 6:
            continue

        fund_col_map = {col: idx for idx, col in enumerate(numeric_cols)}
        section = None
        path1 = None
        path2 = None

        for row in table[header_row_idx + 1:]:
            row = list(row) + [""] * (ncols - len(row))
            label = "" if label_col >= len(row) or row[label_col] is None else str(row[label_col]).strip()
            ln = _normalise(label)
            if not ln:
                continue

            # Handle single-line totals rows.
            if "total (a" in ln:
                for col, fr in fund_col_map.items():
                    v = clean_number(row[col]) if col < len(row) else None
                    if v is not None:
                        data["lt"][fr][31] = v
                continue
            if "total (b" in ln:
                for col, fr in fund_col_map.items():
                    v = clean_number(row[col]) if col < len(row) else None
                    if v is not None:
                        data["st"][fr][30] = v
                continue
            if "grand total" in ln or "grnad total" in ln:
                for col, fr in fund_col_map.items():
                    v = clean_number(row[col]) if col < len(row) else None
                    if v is not None:
                        data["gt"][fr] = v
                continue

            if "\n" not in label:
                continue

            labels = [x.strip() for x in str(label).splitlines() if str(x).strip()]
            value_lines_by_fr = {}
            for col, fr in fund_col_map.items():
                raw = "" if col >= len(row) or row[col] is None else str(row[col])
                value_lines_by_fr[fr] = [x.strip() for x in raw.splitlines() if x.strip()]

            value_idx = 0
            for raw_label in labels:
                one = raw_label.strip()
                one_n = _normalise(one)
                if not one_n:
                    continue
                if re.fullmatch(r"\d+[.)]?", one_n):
                    continue

                if _is_long_term_header(one):
                    section, path1, path2 = "lt", None, None
                    continue
                if _is_short_term_header(one):
                    section, path1, path2 = "st", None, None
                    continue

                path1, path2 = _update_path_context(one_n, path1, path2, section)
                sec, idx = _canonical_target(section, path1, path2, one)

                vals = {}
                for fr in range(NUM_FUND_ROWS):
                    arr = value_lines_by_fr.get(fr, [])
                    vals[fr] = clean_number(arr[value_idx]) if value_idx < len(arr) else None

                if sec == "gt":
                    for fr, v in vals.items():
                        if v is not None:
                            data["gt"][fr] = v
                elif sec in ("lt", "st") and idx is not None:
                    target = data[sec]
                    for fr, v in vals.items():
                        if v is not None and idx < len(target[fr]):
                            target[fr][idx] = v

                value_idx += 1

    return data


def _zuno_mid_period_date(current_date: str, prev_date: str) -> str:
    cy, _, _ = _parse_date_tokens(current_date)
    py, _, _ = _parse_date_tokens(prev_date)
    y = cy or py
    if y is None:
        return "As at 31 March 2025"
    return f"As at 31 March {y}"


def _build_fund_col_map_zuno(table, current_date, prev_date, label_col):
    header_row_idx = _find_header_row(table)
    grid = _build_filled_header_grid(table, header_row_idx)
    ncols = max(len(r) for r in table)

    mid_date = _zuno_mid_period_date(current_date, prev_date)
    cy = _normalise(current_date)
    my = _normalise(mid_date)
    py = _normalise(prev_date)

    base = {"SH": 0, "PH": 3, "TOT": 6}
    period_idx = {"CY": 0, "MY": 1, "PY": 2}
    cyy, _, _ = _parse_date_tokens(current_date)
    pyy, _, _ = _parse_date_tokens(prev_date)

    col_map = {}
    for j in range(ncols):
        header_text = " | ".join(grid[i][j] for i in range(header_row_idx + 1) if grid[i][j])
        hn = _normalise(header_text)
        if not hn:
            continue

        fund = None
        if "shareholder" in hn:
            fund = "SH"
        elif "policyholder" in hn:
            fund = "PH"
        elif re.search(r"\btotal\b", hn) and "grand" not in hn and "investment" not in hn:
            fund = "TOT"

        period = None
        if cy and cy in hn:
            period = "CY"
        elif my and my in hn:
            period = "MY"
        elif py and py in hn:
            period = "PY"
        else:
            # Handle month-first PDF headers like "December 31, 2025" robustly.
            if ("march 31" in hn or "31 march" in hn) and cyy is not None and str(cyy) in hn:
                period = "MY"
            elif "december 31" in hn or "31 december" in hn:
                if cyy is not None and str(cyy) in hn:
                    period = "CY"
                elif pyy is not None and str(pyy) in hn:
                    period = "PY"
                else:
                    y, _, _ = _parse_date_tokens(header_text)
                    if y is not None and cyy is not None and y == cyy:
                        period = "CY"
                    elif y is not None and pyy is not None and y == pyy:
                        period = "PY"

        if fund and period:
            col_map[j] = base[fund] + period_idx[period]

    if len(set(col_map.values())) >= 6:
        return col_map, header_row_idx

    # fallback: first 9 numeric cols in document order
    numeric_votes = defaultdict(int)
    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        for j in range(label_col + 1, ncols):
            if clean_number(row[j]) is not None:
                numeric_votes[j] += 1
    ordered = sorted(numeric_votes.keys())[:9]
    return {col: idx for idx, col in enumerate(ordered)}, header_row_idx


def _parse_main_investment_table_zuno(table, current_date, prev_date):
    data = _empty_nl12_data_zuno()
    header_row_idx = _find_header_row(table)
    label_col = _find_label_col(table, header_row_idx)
    fund_col_map, _ = _build_fund_col_map_zuno(table, current_date, prev_date, label_col)
    if not fund_col_map:
        return data

    # explicit quarter info sequence requested for zuno
    zq = [current_date, _zuno_mid_period_date(current_date, prev_date), prev_date]
    data["__quarter_info_list__"] = zq + zq + zq

    ncols = max(len(r) for r in table)
    section = None
    path1 = None
    path2 = None

    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        label = "" if label_col >= len(row) or row[label_col] is None else str(row[label_col]).strip()
        ln = _normalise(label)
        if not ln:
            continue

        if _is_long_term_header(ln):
            section, path1, path2 = "lt", None, None
            continue
        if _is_short_term_header(ln):
            section, path1, path2 = "st", None, None
            continue

        path1, path2 = _update_path_context(ln, path1, path2, section)

        vals = {
            fr: clean_number(row[col])
            for col, fr in fund_col_map.items()
            if col < len(row)
        }
        if not any(v is not None for v in vals.values()):
            continue

        sec, idx = _canonical_target(section, path1, path2, label)
        if sec == "gt":
            for fr, v in vals.items():
                if v is not None and fr < len(data["gt"]):
                    data["gt"][fr] = v
            continue

        if sec in ("lt", "st") and idx is not None:
            for fr, v in vals.items():
                if v is not None and fr < len(data[sec]) and idx < len(data[sec][fr]):
                    data[sec][fr][idx] = v

    return data


def _parse_aggregate_table_zuno(table, current_date, prev_date, data):
    header_row_idx = _find_header_row(table)
    label_col = _find_label_col(table, header_row_idx)
    fund_col_map, _ = _build_fund_col_map_zuno(table, current_date, prev_date, label_col)
    if not fund_col_map:
        return data

    # ZUNO aggregate tables can miss explicit "Total" headers in extracted cells,
    # even though total values exist in trailing numeric columns. Ensure all 9 fund
    # columns (SH/PH/TOT x CY/MY/PY) are mapped in document order.
    if len(set(fund_col_map.values())) < 9:
        ncols = max(len(r) for r in table)
        numeric_votes = defaultdict(int)
        for row in table[header_row_idx + 1:]:
            row = list(row) + [""] * (ncols - len(row))
            for j in range(label_col + 1, ncols):
                if clean_number(row[j]) is not None:
                    numeric_votes[j] += 1
        ordered = sorted(numeric_votes.keys())[:9]
        if len(ordered) == 9:
            fund_col_map = {col: idx for idx, col in enumerate(ordered)}

    ncols = max(len(r) for r in table)
    section = None
    for row in table[header_row_idx + 1:]:
        row = list(row) + [""] * (ncols - len(row))
        label = "" if label_col >= len(row) or row[label_col] is None else str(row[label_col]).strip()
        ln = _normalise(label)
        if not ln:
            continue

        if _is_long_term_header(ln):
            section = "lt"
            continue
        if _is_short_term_header(ln):
            section = "st"
            continue

        if "book value" in ln or "market value" in ln or re.fullmatch(r"total", ln):
            for col, fr in fund_col_map.items():
                if fr >= len(data["agg"]):
                    continue
                v = clean_number(row[col]) if col < len(row) else None
                if v is None:
                    continue
                if section == "lt":
                    if "book" in ln:
                        data["agg"][fr][1] = v
                    elif "market" in ln:
                        data["agg"][fr][2] = v
                    else:
                        data["agg"][fr][0] = v
                elif section == "st":
                    if "book" in ln:
                        data["agg"][fr][4] = v
                    elif "market" in ln:
                        data["agg"][fr][5] = v
                    else:
                        data["agg"][fr][3] = v
    return data


# ── aggregate-table parser ────────────────────────────────────────────────────

def _parse_aggregate_table(
    table,
    current_date,
    prev_date,
    data,
    min_distinct=2,
    force_first6_numeric=False,
    use_full_row_for_section=False,
):
    header_row_idx = _find_header_row(table)
    label_col = _find_label_col(table, header_row_idx)
    if force_first6_numeric:
        fund_col_map, _ = _build_fund_col_map_force_first6_numeric(table, current_date, prev_date, label_col)
    else:
        fund_col_map, _ = _build_fund_col_map(table, current_date, prev_date, label_col, min_distinct=min_distinct)
    if not fund_col_map:
        return data

    ncols   = max(len(r) for r in table)
    section = None

    for row in table[header_row_idx + 1:]:
        row   = list(row) + [""] * (ncols - len(row))
        label = (
            "" if label_col >= len(row) or row[label_col] is None
            else str(row[label_col]).strip()
        )
        row_text = " ".join(str(c).strip() for c in row if c is not None and str(c).strip())
        row_ln = _normalise(row_text)
        ln = _normalise(label)
        if not ln and not use_full_row_for_section:
            continue

        section_probe = row_ln if use_full_row_for_section else ln
        if _is_long_term_header(section_probe):
            section = "lt"
            continue
        if _is_short_term_header(section_probe):
            section = "st"
            continue

        if not ln:
            continue

        if "book value" in ln or "market value" in ln or re.fullmatch(r"total", ln):
            for col, fr in fund_col_map.items():
                v = clean_number(row[col]) if col < len(row) else None
                if v is None:
                    continue
                if section == "lt":
                    if "book" in ln:
                        data["agg"][fr][1] = v
                    elif "market" in ln:
                        data["agg"][fr][2] = v
                    else:
                        data["agg"][fr][0] = v
                elif section == "st":
                    if "book" in ln:
                        data["agg"][fr][4] = v
                    elif "market" in ln:
                        data["agg"][fr][5] = v
                    else:
                        data["agg"][fr][3] = v

    return data


# ── total resolution ──────────────────────────────────────────────────────────

def _sum_non_none(values):
    valid = []
    for v in values:
        n = _to_calc_number(v)
        if n is not None:
            valid.append(n)
    return sum(valid) if valid else None

def _resolve_total(main_value, child_values):
    """
    If any child is present, return sum(children); otherwise keep main_value.
    This honours reported source values while computing derived totals when children
    provide a more granular breakdown.
    """
    child_sum = _sum_non_none(child_values)
    return child_sum if child_sum is not None else main_value




def _reconcile_parent_with_adjustment(parent_value, adjustment_value, explicit_children=None):
    """
    Dynamic reconciliation helper.
    When a parent row is reported gross in source and a signed adjustment row
    (for example, provision for diminution) is extracted separately, the final
    displayed total should be parent + adjustment if no full child breakdown is
    available. If a proper child breakdown exists, prefer the breakdown sum.
    """
    explicit_children = explicit_children or []
    child_sum = _sum_non_none(explicit_children)
    parent_num = _to_calc_number(parent_value)
    adj_num = _to_calc_number(adjustment_value)

    meaningful_children = [v for v in explicit_children if _to_calc_number(v) is not None]
    if len(meaningful_children) >= 2 and child_sum is not None:
        return child_sum

    if parent_num is not None and adj_num is not None:
        return parent_num + adj_num

    if child_sum is not None:
        return child_sum
    return parent_value

def _is_blank_val(v):
    return v is None or str(v).strip() == ""


def _data_nonblank_score(d):
    lt = sum(1 for fr in d.get("lt", []) for v in fr if not _is_blank_val(v))
    st = sum(1 for fr in d.get("st", []) for v in fr if not _is_blank_val(v))
    agg = sum(1 for fr in d.get("agg", []) for v in fr if not _is_blank_val(v))
    gt = sum(1 for v in d.get("gt", []) if not _is_blank_val(v))
    return lt + st + agg + gt


def _is_long_term_header(text: str) -> bool:
    ln = _normalise(text)
    return bool(re.search(r"\blong[ -]?term\b", ln)) and "investment" in ln


def _is_short_term_header(text: str) -> bool:
    ln = _normalise(text)
    return bool(re.search(r"\bshort[ -]?term\b", ln)) and "investment" in ln


def _copy_if_blank(vec, dst, src):
    if src >= len(vec) or dst >= len(vec):
        return
    if _is_blank_val(vec[dst]) and not _is_blank_val(vec[src]):
        vec[dst] = vec[src]


def _copy_all_funds_if_blank(nl12_data, sec, dst, src):
    rows = len(nl12_data.get(sec, []))
    for fr in range(rows):
        _copy_if_blank(nl12_data[sec][fr], dst, src)


def _extract_tail_six_values(line_text: str):
    tokens = re.findall(r"\(\s*[\d,]+(?:\.\d+)?\s*\)|[\d,]+(?:\.\d+)?|-", str(line_text or ""))
    if len(tokens) < 6:
        return None
    return [clean_number(tok) for tok in tokens[-6:]]


def _apply_aditya_pdf_target_overrides(pdf_bytes: bytes, nl12_data):
    """
    Aditya Birla PDFs can route a few rows to wrong LT/ST buckets due to repeated
    bond terminology. Read the exact source lines and force-map only requested
    target rows:
    - LT Infrastructure Bonds -> idx 20 (Column AF)
    - LT Housing Bonds        -> idx 21 (Column AG)
    - LT Other-than-approved Debt -> idx 24 (Column AJ)
    - ST Infrastructure Bonds -> idx 22 (Column BN)
    - ST Housing Bonds        -> idx 23 (Column BO)
    """
    rows = len(nl12_data.get("lt", []))
    if rows == 0:
        return nl12_data

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            lines = []
            for page in pdf.pages:
                lines.extend((page.extract_text() or "").splitlines())
    except Exception:
        return nl12_data

    section = None
    in_other_than_approved = False
    extracted = {
        ("lt", 20): None,
        ("lt", 21): None,
        ("lt", 24): None,
        ("st", 22): None,
        ("st", 23): None,
    }

    for raw_line in lines:
        ln = _normalise(raw_line)
        if not ln:
            continue

        if _is_long_term_header(ln):
            section = "lt"
            in_other_than_approved = False
            continue
        if _is_short_term_header(ln):
            section = "st"
            in_other_than_approved = False
            continue

        if "other than approved" in ln:
            in_other_than_approved = True
        elif re.match(r"^\d+\s+", ln):
            in_other_than_approved = False

        vals = _extract_tail_six_values(raw_line)
        if vals is None:
            continue

        if "infrastructure bond" in ln:
            if section == "lt":
                extracted[("lt", 20)] = vals
            elif section == "st":
                extracted[("st", 22)] = vals
            continue

        if "housing bond" in ln:
            if section == "lt":
                extracted[("lt", 21)] = vals
            elif section == "st":
                extracted[("st", 23)] = vals
            continue

        if section == "lt" and in_other_than_approved and re.search(r"\bdebt\b", ln):
            extracted[("lt", 24)] = vals

    for (sec, idx), vals in extracted.items():
        if vals is None:
            continue
        max_rows = min(len(nl12_data.get(sec, [])), len(vals))
        for fr in range(max_rows):
            if idx < len(nl12_data[sec][fr]):
                nl12_data[sec][fr][idx] = vals[fr]

    return nl12_data


def _apply_aggregate_from_text_lines(pdf_bytes: bytes, nl12_data):
    """
    Parse aggregate Book/Market rows from raw page text for layouts where table
    extraction misses aggregate columns (observed in ECGC/NAVI).
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            lines = []
            for page in pdf.pages:
                lines.extend((page.extract_text() or "").splitlines())
    except Exception:
        return nl12_data

    agg_section = None
    for raw_line in lines:
        ln = _normalise(raw_line)
        if not ln:
            continue

        if "long term investments" in ln:
            agg_section = "lt"
            continue
        if "short term investments" in ln:
            agg_section = "st"
            continue

        vals = _extract_tail_six_values(raw_line)
        if vals is None:
            continue

        if "book value" in ln:
            for fr in range(min(NUM_FUND_ROWS, len(vals))):
                if agg_section == "lt":
                    nl12_data["agg"][fr][1] = vals[fr]
                elif agg_section == "st":
                    nl12_data["agg"][fr][4] = vals[fr]
            continue

        if "market value" in ln:
            for fr in range(min(NUM_FUND_ROWS, len(vals))):
                if agg_section == "lt":
                    nl12_data["agg"][fr][2] = vals[fr]
                elif agg_section == "st":
                    nl12_data["agg"][fr][5] = vals[fr]
            continue

    return nl12_data


def _set_section_values(nl12_data, sec, idx, vals):
    max_rows = min(NUM_FUND_ROWS, len(vals), len(nl12_data.get(sec, [])))
    for fr in range(max_rows):
        if idx < len(nl12_data[sec][fr]) and vals[fr] is not None:
            nl12_data[sec][fr][idx] = vals[fr]


def _row_label_from_table_row(row):
    row = list(row or [])
    for idx in (1, 0):
        if idx < len(row) and row[idx] is not None and str(row[idx]).strip():
            return str(row[idx]).strip()
    return ""


def _table_row_six_values(row):
    row = list(row or [])
    vals = []
    for c in row[2:]:
        if c is None:
            continue
        s = str(c).strip()
        if not s:
            continue
        n = clean_number(s)
        if n is not None:
            vals.append(n)
        elif s in {"-", "--"}:
            vals.append(None)
    if len(vals) >= 6:
        return vals[:6]
    return None


def _table_row_numeric_values(row):
    row = list(row or [])
    vals = []
    for c in row[2:]:
        if c is None:
            continue
        s = str(c).strip()
        if not s:
            continue
        if s in {"-", "--"}:
            vals.append(None)
            continue
        n = clean_number(s)
        if n is not None:
            vals.append(n)
    return vals


def _apply_newindia_lt_other_securities_override(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)
    for table in tables:
        in_lt = False
        for row in table:
            label = _row_label_from_table_row(row)
            ln = _normalise(label)
            if not ln:
                continue
            if _is_long_term_header(ln):
                in_lt = True
                continue
            if _is_short_term_header(ln):
                in_lt = False
                continue
            if not in_lt:
                continue
            if "(e) other securities" in ln:
                vals = _table_row_six_values(row)
                if vals:
                    _set_section_values(nl12_data, "lt", 9, vals)
                    return nl12_data
    return nl12_data


def _apply_nic_aggregate_override(pdf_bytes: bytes, nl12_data):
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            lines = []
            for page in pdf.pages:
                lines.extend((page.extract_text() or "").splitlines())
    except Exception:
        return nl12_data

    in_agg = False
    agg_section = None
    for raw_line in lines:
        ln = _normalise(raw_line)
        if not ln:
            continue
        if "aggregate value of investments" in ln:
            in_agg = True
            agg_section = None
            continue
        if not in_agg:
            continue
        if "long term investments" in ln:
            agg_section = "lt"
            continue
        if "short term investments" in ln:
            agg_section = "st"
            continue

        vals = _extract_tail_six_values(raw_line)
        if vals is None:
            continue

        if "book value" in ln:
            for fr in range(min(NUM_FUND_ROWS, len(vals))):
                if agg_section == "lt":
                    nl12_data["agg"][fr][1] = vals[fr]
                elif agg_section == "st":
                    nl12_data["agg"][fr][4] = vals[fr]
        elif "market value" in ln:
            for fr in range(min(NUM_FUND_ROWS, len(vals))):
                if agg_section == "lt":
                    nl12_data["agg"][fr][2] = vals[fr]
                elif agg_section == "st":
                    nl12_data["agg"][fr][5] = vals[fr]

    # NIC requirement: first two aggregate rows must remain blank.
    for fr in (0, 1):
        if fr < len(nl12_data.get("agg", [])):
            for i in range(NUM_AGG_COLS):
                nl12_data["agg"][fr][i] = None
    return nl12_data


def _apply_unitedindia_aggregate_override(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)
    for table in tables:
        has_book = any("book value" in _normalise(_row_label_from_table_row(r)) for r in table)
        has_market = any("market value" in _normalise(_row_label_from_table_row(r)) for r in table)
        if not (has_book and has_market):
            continue

        agg_section = None
        for row in table:
            ln = _normalise(_row_label_from_table_row(row))
            if not ln:
                continue
            if "long term investments" in ln:
                agg_section = "lt"
                continue
            if "short term investments" in ln:
                agg_section = "st"
                continue

            vals = _table_row_numeric_values(row)
            if not vals:
                continue

            def _assign_agg(col_idx):
                if len(vals) >= 6:
                    for fr in range(min(NUM_FUND_ROWS, len(vals))):
                        nl12_data["agg"][fr][col_idx] = vals[fr]
                elif len(vals) >= 4:
                    for fr, v in zip((2, 3, 4, 5), vals[:4]):
                        nl12_data["agg"][fr][col_idx] = v

            if "book value" in ln:
                if agg_section == "lt":
                    _assign_agg(1)
                elif agg_section == "st":
                    _assign_agg(4)
            elif "market value" in ln:
                if agg_section == "lt":
                    _assign_agg(2)
                elif agg_section == "st":
                    _assign_agg(5)

    # United India requirement: first two aggregate rows are blank.
    for fr in (0, 1):
        if fr < len(nl12_data.get("agg", [])):
            for i in range(NUM_AGG_COLS):
                nl12_data["agg"][fr][i] = None
    return nl12_data


def _apply_godigit_short_other_investments_override(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)
    standalone = [None] * NUM_FUND_ROWS

    for table in tables:
        in_st = False
        for row in table:
            ln = _normalise(_row_label_from_table_row(row))
            if not ln:
                continue
            if _is_short_term_header(ln):
                in_st = True
                continue
            if "grand total" in ln or "aggregate value of investments" in ln:
                in_st = False
            if not in_st:
                continue
            if "other investments" in ln and "other than approved" not in ln:
                vals = _table_row_six_values(row)
                if vals:
                    standalone = vals
                    break

    if not any(v is not None for v in standalone):
        return nl12_data

    for fr in range(min(NUM_FUND_ROWS, len(nl12_data.get("st", [])))):
        main = standalone[fr]
        if main is None:
            continue
        st = nl12_data["st"][fr]
        child_sum = _sum_non_none([st[3], st[6], st[7], st[8], st[9], st[17], st[18], st[19]])
        st[2] = (child_sum or 0.0) + float(main)
        st[30] = _resolve_total(st[30], [st[0], st[1], st[2], st[20], st[24]])
        if fr < len(nl12_data.get("lt", [])) and fr < len(nl12_data.get("gt", [])):
            nl12_data["gt"][fr] = _resolve_total(nl12_data["gt"][fr], [nl12_data["lt"][fr][31], st[30]])
    return nl12_data


def _apply_kshema_short_term_override(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)
    for table in tables:
        in_st = False
        for row in table:
            ln = _normalise(_row_label_from_table_row(row))
            if not ln:
                continue
            if _is_short_term_header(ln):
                in_st = True
                continue
            if "grand total" in ln or "aggregate value of investments" in ln:
                in_st = False
            if not in_st:
                continue

            vals = _table_row_six_values(row)
            if vals is None:
                continue

            if "debentures" in ln and "bond" in ln:
                _set_section_values(nl12_data, "st", 8, vals)
            elif "ati bonds/fd" in ln or ("fixed deposit" in ln and "other securities" not in ln):
                _set_section_values(nl12_data, "st", 12, vals)
    return nl12_data


def _parse_oriental_from_tables(pdf_bytes: bytes):
    data = _empty_nl12_data()
    tables = _collect_tables(pdf_bytes)

    for table in tables:
        labels_blob = " ".join(_normalise(_row_label_from_table_row(r)) for r in table)
        if "particulars" in labels_blob and "long term investments" in labels_blob and "short term investments" in labels_blob:
            section = None
            for row in table:
                ln = _normalise(_row_label_from_table_row(row))
                if not ln:
                    continue
                if "long term investments" in ln and "total" not in ln:
                    section = "lt"
                    continue
                if "short term investments" in ln and "total" not in ln:
                    section = "st"
                    continue

                vals = _table_row_six_values(row)
                if vals is None:
                    continue

                if section == "lt":
                    if "government securities" in ln and "treasury" in ln:
                        _set_section_values(data, "lt", 0, vals)
                    elif "other approved securities" in ln:
                        _set_section_values(data, "lt", 1, vals)
                    elif "(aa) equity" in ln:
                        _set_section_values(data, "lt", 4, vals)
                    elif "(bb) preference" in ln:
                        _set_section_values(data, "lt", 5, vals)
                    elif re.search(r"\bb\)\s*mutual", ln):
                        _set_section_values(data, "lt", 6, vals)
                    elif "derivative" in ln:
                        _set_section_values(data, "lt", 7, vals)
                    elif "debentures" in ln and "bond" in ln:
                        _set_section_values(data, "lt", 8, vals)
                    elif "other securities" in ln:
                        _set_section_values(data, "lt", 9, vals)
                    elif "long term fds" in ln:
                        _set_section_values(data, "lt", 10, vals)
                    elif "subsidiaries" in ln:
                        _set_section_values(data, "lt", 14, vals)
                    elif "investment properties" in ln:
                        _set_section_values(data, "lt", 15, vals)
                    elif "infrastructure" in ln and "housing" in ln:
                        _set_section_values(data, "lt", 18, vals)
                    elif "other than approved" in ln:
                        _set_section_values(data, "lt", 22, vals)
                    elif "total long term investments" in ln:
                        _set_section_values(data, "lt", 31, vals)

                elif section == "st":
                    if "government securities" in ln and "treasury" in ln:
                        _set_section_values(data, "st", 0, vals)
                    elif "other approved securities" in ln:
                        _set_section_values(data, "st", 1, vals)
                    elif "(aa) equity" in ln:
                        _set_section_values(data, "st", 4, vals)
                    elif "(bb) preference" in ln:
                        _set_section_values(data, "st", 5, vals)
                    elif re.search(r"\bb\)\s*mutual", ln):
                        _set_section_values(data, "st", 6, vals)
                    elif "derivative" in ln:
                        _set_section_values(data, "st", 7, vals)
                    elif "debentures" in ln and "bond" in ln:
                        _set_section_values(data, "st", 8, vals)
                    elif "other securities" in ln:
                        _set_section_values(data, "st", 9, vals)
                    elif "subsidiaries" in ln:
                        _set_section_values(data, "st", 17, vals)
                    elif "investment properties" in ln:
                        _set_section_values(data, "st", 18, vals)
                    elif "infrastructure" in ln and "housing" in ln:
                        _set_section_values(data, "st", 20, vals)
                    elif "other than approved" in ln:
                        _set_section_values(data, "st", 24, vals)
                    elif "total short term investments" in ln:
                        _set_section_values(data, "st", 30, vals)
                    elif "grand total" in ln:
                        for fr in range(min(NUM_FUND_ROWS, len(vals))):
                            data["gt"][fr] = vals[fr]

        has_book = any("book value" in _normalise(_row_label_from_table_row(r)) for r in table)
        has_market = any("market value" in _normalise(_row_label_from_table_row(r)) for r in table)
        if has_book and has_market:
            agg_section = None
            for row in table:
                ln = _normalise(_row_label_from_table_row(row))
                if "long term" in ln:
                    agg_section = "lt"
                    continue
                if "short term" in ln:
                    agg_section = "st"
                    continue
                vals = _table_row_six_values(row)
                if vals is None:
                    continue
                if "book value" in ln:
                    if agg_section == "lt":
                        _set_section_values({"lt": data["agg"]}, "lt", 1, vals)
                    elif agg_section == "st":
                        _set_section_values({"lt": data["agg"]}, "lt", 4, vals)
                elif "market value" in ln:
                    if agg_section == "lt":
                        _set_section_values({"lt": data["agg"]}, "lt", 2, vals)
                    elif agg_section == "st":
                        _set_section_values({"lt": data["agg"]}, "lt", 5, vals)

    return data


def _apply_royal_other_than_approved_override(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)
    for table in tables:
        section = None
        for row in table:
            ln = _normalise(_row_label_from_table_row(row))
            if not ln:
                continue
            if "long term investments" in ln and "total" not in ln:
                section = "lt"
                continue
            if "short term investments" in ln and "total" not in ln:
                section = "st"
                continue
            vals = _table_row_six_values(row)
            if vals is None:
                continue
            if "other than approved investments" in ln:
                if section == "lt":
                    _set_section_values(nl12_data, "lt", 22, vals)
                elif section == "st":
                    _set_section_values(nl12_data, "st", 24, vals)
    return nl12_data


def _apply_royal_explicit_totals_override(pdf_bytes: bytes, nl12_data):
    """
    Royal Sundaram carries explicit Total and Grand Total rows in the source PDF.
    Keep those row totals as authoritative for AQ (LT total), BV (ST total), BW (GT).
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            lines = []
            for page in pdf.pages:
                lines.extend((page.extract_text() or "").splitlines())
    except Exception:
        return nl12_data

    section = None
    for raw_line in lines:
        ln = _normalise(raw_line)
        if not ln:
            continue

        if _is_long_term_header(ln):
            section = "lt"
            continue
        if _is_short_term_header(ln):
            section = "st"
            continue

        vals = _extract_tail_six_values(raw_line)
        if vals is None:
            continue

        if "grand total" in ln:
            for fr in range(min(NUM_FUND_ROWS, len(vals), len(nl12_data.get("gt", [])))):
                if vals[fr] is not None:
                    nl12_data["gt"][fr] = vals[fr]
            continue

        if re.match(r"^total\b", ln) and "grand total" not in ln:
            if section == "lt":
                _set_section_values(nl12_data, "lt", 31, vals)
            elif section == "st":
                _set_section_values(nl12_data, "st", 30, vals)

    return nl12_data


def _apply_oriental_aggregate_override(pdf_bytes: bytes, nl12_data):
    """
    Oriental aggregate block often lists Book/Market rows without repeating
    explicit LT/ST section labels inside the extracted table/text.
    Parse from text and assign sequentially: LT(Book,Market), ST(Book,Market).
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            lines = []
            for page in pdf.pages:
                lines.extend((page.extract_text() or "").splitlines())
    except Exception:
        return nl12_data

    in_agg = False
    agg_section = None
    pending = []

    for raw_line in lines:
        ln = _normalise(raw_line)
        if not ln:
            continue

        if "aggregate value of investments" in ln:
            in_agg = True
            agg_section = None
            continue

        if not in_agg:
            continue

        if "long term investments" in ln:
            agg_section = "lt"
            continue
        if "short term investments" in ln:
            agg_section = "st"
            continue

        vals = _extract_tail_six_values(raw_line)
        if vals is None:
            continue

        if "book value" in ln:
            if agg_section == "lt":
                _set_section_values({"lt": nl12_data["agg"]}, "lt", 1, vals)
            elif agg_section == "st":
                _set_section_values({"lt": nl12_data["agg"]}, "lt", 4, vals)
            else:
                pending.append(("book", vals))
            continue

        if "market value" in ln:
            if agg_section == "lt":
                _set_section_values({"lt": nl12_data["agg"]}, "lt", 2, vals)
            elif agg_section == "st":
                _set_section_values({"lt": nl12_data["agg"]}, "lt", 5, vals)
            else:
                pending.append(("market", vals))
            continue

    # Fallback for layouts that do not repeat LT/ST section labels in aggregate block.
    # Expected order is LT Book, LT Market, ST Book, ST Market.
    if pending:
        ordered = pending[:4]
        if len(ordered) >= 1 and ordered[0][0] == "book":
            _set_section_values({"lt": nl12_data["agg"]}, "lt", 1, ordered[0][1])
        if len(ordered) >= 2 and ordered[1][0] == "market":
            _set_section_values({"lt": nl12_data["agg"]}, "lt", 2, ordered[1][1])
        if len(ordered) >= 3 and ordered[2][0] == "book":
            _set_section_values({"lt": nl12_data["agg"]}, "lt", 4, ordered[2][1])
        if len(ordered) >= 4 and ordered[3][0] == "market":
            _set_section_values({"lt": nl12_data["agg"]}, "lt", 5, ordered[3][1])

    return nl12_data


def _apply_universal_aif_override(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)
    for table in tables:
        in_lt = False
        for row in table:
            ln = _normalise(_row_label_from_table_row(row))
            if not ln:
                continue
            if _is_long_term_header(ln):
                in_lt = True
                continue
            if _is_short_term_header(ln):
                in_lt = False
                continue
            if not in_lt:
                continue
            if "investments in alternate investment fund" in ln:
                vals = _table_row_six_values(row)
                if vals:
                    _set_section_values(nl12_data, "lt", 29, vals)
                    return nl12_data
    return nl12_data


def _apply_zuno_positive_brackets_override(nl12_data):
    rows = min(len(nl12_data.get("lt", [])), len(nl12_data.get("st", [])), len(nl12_data.get("gt", [])))
    for fr in range(rows):
        lt = nl12_data["lt"][fr]
        st = nl12_data["st"][fr]

        for vec in (lt, st):
            for i, v in enumerate(vec):
                n = _to_calc_number(v)
                if n is not None and n < 0:
                    vec[i] = abs(n)

        lt[31] = _resolve_total(lt[31], [lt[0], lt[1], lt[2], lt[18], lt[22], lt[29], lt[30]])
        st[24] = _resolve_total(st[24], [st[25], st[26], st[27], st[28], st[29]])
        st[30] = _resolve_total(st[30], [st[0], st[1], st[2], st[20], st[24]])
        nl12_data["gt"][fr] = _resolve_total(nl12_data["gt"][fr], [lt[31], st[30]])
    return nl12_data


def _apply_zuno_lt_other_approved_override(pdf_bytes: bytes, nl12_data):
    """
    ZUNO LT AH (Other than Approved Investments) must use:
      independent LT row value + LT sub-column values (e.g., provision row in brackets).
    Read those rows directly from source PDF so AQ/BW are driven by correct AH values.
    """
    tables = _collect_tables(pdf_bytes)
    lt_other_vals = None
    lt_less_vals = None

    for table in tables:
        section = None
        for row in table:
            ln = _normalise(_row_label_from_table_row(row))
            if not ln:
                continue

            if _is_long_term_header(ln):
                section = "lt"
                continue
            if _is_short_term_header(ln):
                section = "st"
                continue

            if section != "lt":
                continue

            vals = _table_row_numeric_values(row)
            if not vals:
                continue

            # Keep first 9 fund values in SH/PH/TOT x CY/MY/PY order.
            vals9 = (vals + [None] * 9)[:9]

            if "other than approved investments" in ln and lt_other_vals is None:
                lt_other_vals = vals9
                continue

            if "provision" in ln and "diminution" in ln and lt_less_vals is None:
                lt_less_vals = vals9

    if lt_other_vals is None and lt_less_vals is None:
        return nl12_data

    rows = min(len(nl12_data.get("lt", [])), len(nl12_data.get("st", [])), len(nl12_data.get("gt", [])))
    for fr in range(rows):
        base = None if lt_other_vals is None else _to_calc_number(lt_other_vals[fr])
        addn = None if lt_less_vals is None else _to_calc_number(lt_less_vals[fr])

        if addn is not None:
            addn = abs(addn)
            if fr < len(nl12_data["lt"]) and 27 < len(nl12_data["lt"][fr]):
                nl12_data["lt"][fr][27] = addn

        if base is not None or addn is not None:
            nl12_data["lt"][fr][22] = (base or 0.0) + (addn or 0.0)

        lt = nl12_data["lt"][fr]
        st = nl12_data["st"][fr]
        lt[31] = _resolve_total(lt[31], [lt[0], lt[1], lt[2], lt[18], lt[22], lt[29], lt[30]])
        st[30] = _resolve_total(st[30], [st[0], st[1], st[2], st[20], st[24]])
        nl12_data["gt"][fr] = _resolve_total(nl12_data["gt"][fr], [lt[31], st[30]])

    return nl12_data


def _apply_navi_short_term_override(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)
    for table in tables:
        table_labels = " ".join(_normalise(_row_label_from_table_row(r)) for r in table)
        table_is_st = ("sub total (b)" in table_labels) or ("reverse repo" in table_labels)
        in_st = table_is_st
        for row in table:
            label = _row_label_from_table_row(row)
            ln = _normalise(label)
            if not ln:
                continue

            if _is_short_term_header(ln):
                in_st = True
                continue
            if "aggregate value of investments" in ln:
                in_st = False
                continue
            if not in_st:
                continue

            vals = _table_row_six_values(row)
            if vals is None:
                continue

            if "government securities" in ln and "treasury bills" in ln:
                _set_section_values(nl12_data, "st", 0, vals)
            elif "other approved securities" in ln:
                _set_section_values(nl12_data, "st", 1, vals)
            elif re.search(r"\(i\)\s*equity|\(aa\)\s*equity", ln):
                _set_section_values(nl12_data, "st", 4, vals)
            elif re.search(r"\(ii\)\s*preference|\(bb\)\s*preference", ln):
                _set_section_values(nl12_data, "st", 5, vals)
            elif re.search(r"\(b\)\s*mutual funds", ln):
                _set_section_values(nl12_data, "st", 6, vals)
            elif "derivative instruments" in ln:
                _set_section_values(nl12_data, "st", 7, vals)
            elif "debentures" in ln and "bond" in ln:
                _set_section_values(nl12_data, "st", 8, vals)
            elif re.search(r"\(e\)\s*other securities", ln):
                _set_section_values(nl12_data, "st", 9, vals)
            elif re.search(r"\(i\)\s*fixed deposit", ln):
                _set_section_values(nl12_data, "st", 12, vals)
            elif re.search(r"\(ii\)\s*reverse repo", ln):
                _set_section_values(nl12_data, "st", 16, vals)
            elif "subsidiaries" in ln:
                _set_section_values(nl12_data, "st", 17, vals)
            elif "investment properties" in ln:
                _set_section_values(nl12_data, "st", 18, vals)
            elif "investments in infrastructure and housing" in ln:
                _set_section_values(nl12_data, "st", 20, vals)
            elif "other than approved investments" in ln:
                _set_section_values(nl12_data, "st", 24, vals)
            elif "commercial paper" in ln:
                _set_section_values(nl12_data, "st", 26, vals)
            elif "less: provision" in ln:
                _set_section_values(nl12_data, "st", 28, vals)
            elif re.search(r"\(b\)\s*other investments", ln):
                _set_section_values(nl12_data, "st", 29, vals)
            elif "sub total (b)" in ln:
                _set_section_values(nl12_data, "st", 30, vals)
    return nl12_data


def _apply_sbi_overrides(pdf_bytes: bytes, nl12_data):
    tables = _collect_tables(pdf_bytes)

    # Short-term AR/BK mapping from table rows.
    for table in tables:
        in_st = False
        for row in table:
            label = _row_label_from_table_row(row)
            ln = _normalise(label)
            if not ln:
                continue
            if _is_short_term_header(ln):
                in_st = True
                continue
            if "grand total" in ln or "aggregate value of investments" in ln:
                in_st = False
            if not in_st:
                continue

            vals = _table_row_six_values(row)
            if vals is None:
                continue

            if "government securities" in ln and "treasury bills" in ln:
                _set_section_values(nl12_data, "st", 0, vals)
            elif "reverse repo in government" in ln:
                _set_section_values(nl12_data, "st", 19, vals)

    # Aggregate values from SBI aggregate table.
    for table in tables:
        has_book = any("book value" in _normalise(_row_label_from_table_row(r)) for r in table)
        has_market = any("market value" in _normalise(_row_label_from_table_row(r)) for r in table)
        if not (has_book and has_market):
            continue

        agg_section = None
        for row in table:
            label = _row_label_from_table_row(row)
            ln = _normalise(label)
            if not ln:
                continue
            if "long term investments" in ln:
                agg_section = "lt"
                continue
            if "short term investments" in ln:
                agg_section = "st"
                continue

            vals = _table_row_six_values(row)
            if vals is None:
                continue
            if "book value" in ln:
                for fr in range(min(NUM_FUND_ROWS, len(vals))):
                    if agg_section == "lt":
                        nl12_data["agg"][fr][1] = vals[fr]
                    elif agg_section == "st":
                        nl12_data["agg"][fr][4] = vals[fr]
            elif "market value" in ln:
                for fr in range(min(NUM_FUND_ROWS, len(vals))):
                    if agg_section == "lt":
                        nl12_data["agg"][fr][2] = vals[fr]
                    elif agg_section == "st":
                        nl12_data["agg"][fr][5] = vals[fr]
    return nl12_data


def _parse_ecgc_from_text_lines(pdf_bytes: bytes):
    """ECGC-specific parser using line text to avoid table layout misalignment."""
    data = _empty_nl12_data()

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            lines = []
            for page in pdf.pages:
                lines.extend((page.extract_text() or "").splitlines())
    except Exception:
        return data

    section = None
    in_aggregate = False
    agg_section = None

    for raw_line in lines:
        ln = _normalise(raw_line)
        if not ln:
            continue

        if "aggregate value of investments" in ln:
            in_aggregate = True
            agg_section = None
            continue

        if _is_long_term_header(ln):
            if in_aggregate:
                agg_section = "lt"
            else:
                section = "lt"
            continue

        if _is_short_term_header(ln):
            if in_aggregate:
                agg_section = "st"
            else:
                section = "st"
            continue

        vals = _extract_tail_six_values(raw_line)
        if vals is None:
            continue

        if in_aggregate:
            if "book value" in ln:
                for fr in range(min(NUM_FUND_ROWS, len(vals))):
                    if agg_section == "lt":
                        data["agg"][fr][1] = vals[fr]
                    elif agg_section == "st":
                        data["agg"][fr][4] = vals[fr]
                continue
            if "market value" in ln:
                for fr in range(min(NUM_FUND_ROWS, len(vals))):
                    if agg_section == "lt":
                        data["agg"][fr][2] = vals[fr]
                    elif agg_section == "st":
                        data["agg"][fr][5] = vals[fr]
                continue
            continue

        if "grand total" in ln or "grnad total" in ln:
            for fr in range(min(NUM_FUND_ROWS, len(vals))):
                if vals[fr] is not None:
                    data["gt"][fr] = vals[fr]
            continue

        if section == "lt":
            if re.search(r"^1\s+government securities", ln):
                _set_section_values(data, "lt", 0, vals)
            elif "other approved securities" in ln:
                _set_section_values(data, "lt", 1, vals)
            elif "aa. equity" in ln:
                _set_section_values(data, "lt", 4, vals)
            elif "bb. preference" in ln:
                _set_section_values(data, "lt", 5, vals)
            elif re.search(r"\bb\.\s*mutual funds", ln):
                _set_section_values(data, "lt", 6, vals)
            elif "derivative instruments" in ln:
                _set_section_values(data, "lt", 7, vals)
            elif "debentures" in ln and "bond" in ln:
                _set_section_values(data, "lt", 8, vals)
            elif "other securities" in ln:
                _set_section_values(data, "lt", 9, vals)
            elif "fixed deposit due beyond" in ln:
                _set_section_values(data, "lt", 10, vals)
            elif "subsidiaries" in ln:
                _set_section_values(data, "lt", 14, vals)
            elif "investment properties" in ln:
                _set_section_values(data, "lt", 15, vals)
            elif "investments in infrastructure and housing" in ln:
                _set_section_values(data, "lt", 18, vals)
            elif "other than approved investments" in ln:
                _set_section_values(data, "lt", 22, vals)
            elif re.search(r"^total\s*\(a\)", ln):
                _set_section_values(data, "lt", 31, vals)

        elif section == "st":
            if re.search(r"^1\s+government securities", ln):
                _set_section_values(data, "st", 0, vals)
            elif "other approved securities" in ln:
                _set_section_values(data, "st", 1, vals)
            elif "aa. equity" in ln:
                _set_section_values(data, "st", 4, vals)
            elif "bb. preference" in ln:
                _set_section_values(data, "st", 5, vals)
            elif re.search(r"\bb\.\s*mutual funds", ln):
                _set_section_values(data, "st", 6, vals)
            elif "derivative instruments" in ln:
                _set_section_values(data, "st", 7, vals)
            elif "debentures" in ln and "bond" in ln:
                _set_section_values(data, "st", 8, vals)
            elif "other securities" in ln:
                _set_section_values(data, "st", 9, vals)
            elif "subsidiaries" in ln:
                _set_section_values(data, "st", 17, vals)
            elif "investment properties" in ln:
                _set_section_values(data, "st", 18, vals)
            elif "investments in infrastructure and housing" in ln:
                _set_section_values(data, "st", 20, vals)
            elif "other than approved investments" in ln:
                _set_section_values(data, "st", 24, vals)
            elif re.search(r"^total\s*\(b\)", ln):
                _set_section_values(data, "st", 30, vals)

    return data



def _reconcile_parent_with_signed_adjustment(vec, parent_idx: int, adjustment_idx: int, child_indexes):
    """
    Dynamic reconciliation helper:
    when a PDF exposes a parent total plus a signed adjustment row
    (for example, a provision row in brackets) but does not expose a
    full positive child breakdown, net the parent with the adjustment.

    This avoids keeping a gross parent value that later breaks total identities.
    """
    if parent_idx >= len(vec) or adjustment_idx >= len(vec):
        return

    parent_num = _to_calc_number(vec[parent_idx])
    adjustment_num = _to_calc_number(vec[adjustment_idx])

    if parent_num is None or adjustment_num is None:
        return

    other_child_nums = []
    for idx in child_indexes:
        if idx in (parent_idx, adjustment_idx) or idx >= len(vec):
            continue
        n = _to_calc_number(vec[idx])
        if n is not None and abs(n) > 1e-9:
            other_child_nums.append(n)

    # If a real positive child breakdown exists, keep the regular roll-up logic.
    if other_child_nums:
        return

    vec[parent_idx] = parent_num + adjustment_num


def _apply_company_post_fixes(company_key: str, nl12_data):
    key = (company_key or "").strip().lower()
    rows = min(len(nl12_data.get("lt", [])), len(nl12_data.get("st", [])), len(nl12_data.get("gt", [])), len(nl12_data.get("agg", [])))

    # Requested long-term U -> AA shifts.
    u_to_aa_keys = {
        "care", "carehealth", "digit", "godigit", "go digit", "tata", "tataaig"
    }
    if key in u_to_aa_keys:
        _copy_all_funds_if_blank(nl12_data, "lt", 15, 9)

    # Specific LT column recoveries requested by company.
    if key in {"chola", "cholams", "nic", "national", "newindia", "new india", "star", "starhealth"}:
        _copy_all_funds_if_blank(nl12_data, "lt", 15, 9)
    if key in {"newindia", "new india", "shriram"}:
        _copy_all_funds_if_blank(nl12_data, "lt", 14, 9)
    if key in {"newindia", "new india"}:
        _copy_all_funds_if_blank(nl12_data, "lt", 17, 9)
        _copy_all_funds_if_blank(nl12_data, "lt", 9, 15)
        _copy_all_funds_if_blank(nl12_data, "lt", 14, 30)
    if key in {"unitedindia", "united india"}:
        _copy_all_funds_if_blank(nl12_data, "lt", 9, 15)
        _copy_all_funds_if_blank(nl12_data, "lt", 9, 30)

    # FD placement fixes (BD / LT-FD).
    if key in {"acko", "kshema"}:
        _copy_all_funds_if_blank(nl12_data, "st", 12, 9)
        _copy_all_funds_if_blank(nl12_data, "st", 12, 10)
        _copy_all_funds_if_blank(nl12_data, "st", 12, 11)
        _copy_all_funds_if_blank(nl12_data, "st", 12, 13)
    if key in {"tata", "tataaig"}:
        _copy_all_funds_if_blank(nl12_data, "lt", 10, 9)

    if key in {"chola", "cholams"}:
        _copy_all_funds_if_blank(nl12_data, "lt", 9, 30)

    if key in {"care", "carehealth"}:
        for fr in range(rows):
            lt = nl12_data["lt"][fr]
            st = nl12_data["st"][fr]
            if not _is_blank_val(lt[9]):
                lt[15] = lt[9]
            # Care layouts sometimes collapse one section: mirror nonblank side.
            if not any(not _is_blank_val(v) for v in lt) and any(not _is_blank_val(v) for v in st):
                for i in range(min(NUM_LT_COLS - 1, NUM_ST_COLS)):
                    if _is_blank_val(lt[i]) and not _is_blank_val(st[i]):
                        lt[i] = st[i]
            if not any(not _is_blank_val(v) for v in st) and any(not _is_blank_val(v) for v in lt):
                for i in range(min(NUM_ST_COLS, NUM_LT_COLS - 1)):
                    if _is_blank_val(st[i]) and not _is_blank_val(lt[i]):
                        st[i] = lt[i]

    # Rescue profiles where one section is blank due source structure/layout differences.
    if key in {"ecgc", "navi"}:
        for fr in range(rows):
            lt = nl12_data["lt"][fr]
            st = nl12_data["st"][fr]
            lt_has = any(not _is_blank_val(v) for v in lt)
            st_has = any(not _is_blank_val(v) for v in st)

            if not lt_has and st_has:
                for i in range(min(NUM_LT_COLS - 1, NUM_ST_COLS)):
                    _copy_if_blank(lt, i, i)
                    if i < len(st) and not _is_blank_val(st[i]):
                        lt[i] = st[i]
            if not st_has and lt_has:
                for i in range(min(NUM_ST_COLS, NUM_LT_COLS - 1)):
                    if _is_blank_val(st[i]) and not _is_blank_val(lt[i]):
                        st[i] = lt[i]

            if not any(not _is_blank_val(v) for v in lt) and not any(not _is_blank_val(v) for v in st):
                gtv = nl12_data["gt"][fr]
                if not _is_blank_val(gtv):
                    lt[31] = gtv
                    st[30] = gtv

    if key in {"acko", "kshema"}:
        for fr in range(rows):
            st = nl12_data["st"][fr]
            st[9] = _resolve_total(st[9], [st[10], st[11], st[12], st[13], st[14], st[15], st[16]])
            _copy_if_blank(st, 8, 22)
            _copy_if_blank(st, 8, 26)

    if key in {"aditya", "adityabirla"}:
        for fr in range(rows):
            lt = nl12_data["lt"][fr]
            st = nl12_data["st"][fr]
            lt[18] = _resolve_total(lt[18], [lt[19], lt[20], lt[21]])
            lt[22] = _resolve_total(lt[22], [lt[23], lt[24], lt[25], lt[26], lt[27], lt[28]])
            st[20] = _resolve_total(st[20], [st[21], st[22], st[23]])

    if key in {"ecgc", "navi"}:
        for fr in range(rows):
            lt = nl12_data["lt"][fr]
            st = nl12_data["st"][fr]
            lt[3] = _resolve_total(lt[3], [lt[4], lt[5]])
            lt[9] = _resolve_total(lt[9], [lt[10], lt[11], lt[12], lt[13]])
            lt[18] = _resolve_total(lt[18], [lt[19], lt[20], lt[21]])
            lt[22] = _resolve_total(lt[22], [lt[23], lt[24], lt[25], lt[26], lt[27], lt[28]])
            lt[2] = _resolve_total(lt[2], [lt[3], lt[6], lt[7], lt[8], lt[9], lt[14], lt[15], lt[16], lt[17]])
            lt[31] = _resolve_total(lt[31], [lt[0], lt[1], lt[2], lt[18], lt[22], lt[29], lt[30]])

            st[3] = _resolve_total(st[3], [st[4], st[5]])
            st[9] = _resolve_total(st[9], [st[10], st[11], st[12], st[13], st[14], st[15], st[16]])
            st[20] = _resolve_total(st[20], [st[21], st[22], st[23]])
            st[24] = _resolve_total(st[24], [st[25], st[26], st[27], st[28], st[29]])
            st[2] = _resolve_total(st[2], [st[3], st[6], st[7], st[8], st[9], st[17], st[18], st[19]])
            st[30] = _resolve_total(st[30], [st[0], st[1], st[2], st[20], st[24]])

            nl12_data["gt"][fr] = _resolve_total(nl12_data["gt"][fr], [lt[31], st[30]])

    if key in {"nic", "national", "sbi", "sbigeneral", "sbi general", "navi"}:
        for fr in range(rows):
            lt = nl12_data["lt"][fr]
            st = nl12_data["st"][fr]
            agg = nl12_data["agg"][fr]
            # Backfill aggregate totals from section totals when parser misses aggregate table.
            if _is_blank_val(agg[0]) and not _is_blank_val(lt[31]):
                agg[0] = lt[31]
            if _is_blank_val(agg[3]) and not _is_blank_val(st[30]):
                agg[3] = st[30]
            agg[0] = _resolve_total(agg[0], [agg[1], agg[2]])
            agg[3] = _resolve_total(agg[3], [agg[4], agg[5]])



    if key in {"nic", "national"}:
        # Some NIC files only carry Policyholders and Total rows in source;
        # Shareholder rows are structurally absent, which should resolve to zeros
        # instead of remaining fully blank and triggering completeness warnings.
        if rows >= 6:
            shareholder_rows = (0, 1)
            policyholder_rows = (2, 3)
            total_rows = (4, 5)
            for sh_fr, ph_fr, tot_fr in zip(shareholder_rows, policyholder_rows, total_rows):
                sh_lt = nl12_data["lt"][sh_fr]
                sh_st = nl12_data["st"][sh_fr]
                sh_gt = nl12_data["gt"][sh_fr]
                ph_lt = nl12_data["lt"][ph_fr]
                ph_st = nl12_data["st"][ph_fr]
                tot_lt = nl12_data["lt"][tot_fr]
                tot_st = nl12_data["st"][tot_fr]
                tot_gt = nl12_data["gt"][tot_fr]
                sh_blank = all(_is_blank_val(v) for v in sh_lt) and all(_is_blank_val(v) for v in sh_st) and _is_blank_val(sh_gt)
                tot_matches_ph = (
                    all((_to_calc_number(a) == _to_calc_number(b)) or (_is_blank_val(a) and _is_blank_val(b)) for a, b in zip(tot_lt, ph_lt)) and
                    all((_to_calc_number(a) == _to_calc_number(b)) or (_is_blank_val(a) and _is_blank_val(b)) for a, b in zip(tot_st, ph_st)) and
                    ((_to_calc_number(tot_gt) == _to_calc_number(nl12_data["gt"][ph_fr])) or (_is_blank_val(tot_gt) and _is_blank_val(nl12_data["gt"][ph_fr])))
                )
                if sh_blank and tot_matches_ph:
                    for i in range(len(sh_lt)):
                        sh_lt[i] = 0.0
                    for i in range(len(sh_st)):
                        sh_st[i] = 0.0
                    nl12_data["gt"][sh_fr] = 0.0
                    if sh_fr < len(nl12_data.get("agg", [])):
                        for i in range(len(nl12_data["agg"][sh_fr])):
                            nl12_data["agg"][sh_fr][i] = 0.0

    if key in {"bajaj", "bgil"}:
        for fr in range(rows):
            lt = nl12_data["lt"][fr]
            if _is_blank_val(lt[16]) and not _is_blank_val(lt[9]):
                lt[16] = lt[9]
                lt[9] = None

    if key in {"royal", "royalsundaram", "royal sundaram"}:
        if rows >= 6:
            # Fill TOTAL rows when provision lines are present only in SH/PH rows.
            lt_cy = _sum_non_none([nl12_data["lt"][0][27], nl12_data["lt"][2][27]])
            lt_py = _sum_non_none([nl12_data["lt"][1][27], nl12_data["lt"][3][27]])
            st_cy = _sum_non_none([nl12_data["st"][0][28], nl12_data["st"][2][28]])
            st_py = _sum_non_none([nl12_data["st"][1][28], nl12_data["st"][3][28]])
            if _is_blank_val(nl12_data["lt"][4][27]) and lt_cy is not None:
                nl12_data["lt"][4][27] = lt_cy
            if _is_blank_val(nl12_data["lt"][5][27]) and lt_py is not None:
                nl12_data["lt"][5][27] = lt_py
            if _is_blank_val(nl12_data["st"][4][28]) and st_cy is not None:
                nl12_data["st"][4][28] = st_cy
            if _is_blank_val(nl12_data["st"][5][28]) and st_py is not None:
                nl12_data["st"][5][28] = st_py

        for fr in range(rows):
            lt = nl12_data["lt"][fr]
            st = nl12_data["st"][fr]
            for vec, idx in ((lt, 27), (st, 28)):
                n = _to_calc_number(vec[idx])
                if n is not None and abs(n) > 0:
                    vec[idx] = f"({abs(n)})"

    # Dynamic parent/adjustment reconciliation for schedules where a parent row
    # is reported gross and the provision line is extracted separately.
    for fr in range(rows):
        lt = nl12_data["lt"][fr]
        st = nl12_data["st"][fr]
        lt[22] = _reconcile_parent_with_adjustment(lt[22], lt[27], [lt[23], lt[24], lt[25], lt[26], lt[28]])
        st[24] = _reconcile_parent_with_adjustment(st[24], st[28], [st[25], st[26], st[27], st[29]])
        lt[31] = _resolve_total(lt[31], [lt[0], lt[1], lt[2], lt[18], lt[22], lt[29], lt[30]])
        st[30] = _resolve_total(st[30], [st[0], st[1], st[2], st[20], st[24]])
        nl12_data["gt"][fr] = _resolve_total(nl12_data["gt"][fr], [lt[31], st[30]])

    return nl12_data

def _apply_total_rules(nl12_data):
    """
    Derive parent totals from children where the PDF provides sub-item breakdowns.

    BUG-3 FIX: the original code summed lt[2] as [lt[3], lt[4], lt[5], lt[6], ...]
    which double-counted Shares: lt[3] IS the sub-total of lt[4]+lt[5], so including
    all three causes double-counting.  Fix: resolve lt[3] = f(lt[4], lt[5]) FIRST,
    then use lt[3] (only) in the lt[2] roll-up.  Same fix applied to st[2]/st[3].
    """
    rows = min(len(nl12_data.get("lt", [])), len(nl12_data.get("st", [])), len(nl12_data.get("gt", [])), len(nl12_data.get("agg", [])))
    for fr in range(rows):
        lt  = nl12_data["lt"][fr]
        st  = nl12_data["st"][fr]
        agg = nl12_data["agg"][fr]

        # ── LT ────────────────────────────────────────────────────────────────
        # BUG-3 FIX: resolve Shares sub-total before using in Other Investments
        lt[3]  = _resolve_total(lt[3],  [lt[4],  lt[5]])            # (a) = aa + bb
        lt[9]  = _resolve_total(lt[9],  [lt[10], lt[11], lt[12], lt[13]])  # (e) = i+ii+iii+iv
        lt[18] = _resolve_total(lt[18], [lt[19], lt[20], lt[21]])   # Infra = a+b+c
        lt[22] = _resolve_total(lt[22], [lt[23], lt[24], lt[25], lt[26], lt[27], lt[28]])
        # Other Investments TOTAL — BUG-3 FIX: use lt[3] (not lt[3]+lt[4]+lt[5])
        lt[2]  = _resolve_total(
            lt[2],
            [lt[3], lt[6], lt[7], lt[8], lt[9], lt[14], lt[15], lt[16], lt[17]],
        )
        lt[31] = _resolve_total(
            lt[31],
            [lt[0], lt[1], lt[2], lt[18], lt[22], lt[29], lt[30]],
        )

        # ── ST ────────────────────────────────────────────────────────────────
        # BUG-3 FIX: same Shares double-counting fix for ST
        st[3]  = _resolve_total(st[3],  [st[4],  st[5]])
        st[9]  = _resolve_total(st[9],  [st[10], st[11], st[12], st[13], st[14], st[15], st[16]])
        st[20] = _resolve_total(st[20], [st[21], st[22], st[23]])
        st[24] = _resolve_total(st[24], [st[25], st[26], st[27], st[28], st[29]])
        # Other Investments TOTAL — BUG-3 FIX: use st[3] (not st[3]+st[4]+st[5])
        st[2]  = _resolve_total(
            st[2],
            [st[3], st[6], st[7], st[8], st[9], st[17], st[18], st[19]],
        )
        st[30] = _resolve_total(
            st[30],
            [st[0], st[1], st[2], st[20], st[24]],
        )

        # ── Grand total ───────────────────────────────────────────────────────
        nl12_data["gt"][fr] = _resolve_total(nl12_data["gt"][fr], [lt[31], st[30]])

        # ── Aggregate ─────────────────────────────────────────────────────────
        # Enforce requested formula:
        # BX = BY + BZ and CA = CB + CC (sum of present values).
        agg[0] = _resolve_total(agg[0], [agg[1], agg[2]])
        agg[3] = _resolve_total(agg[3], [agg[4], agg[5]])

    return nl12_data


# ── top-level extraction ──────────────────────────────────────────────────────

def extract_nl12_from_pdf(pdf_bytes: bytes, current_date: str, prev_date: str, company_key: str = ""):
    """
    Extract NL-12 investment data from a PDF.

    BUG-8 FIX: original code used elif for table classification, so a main
    investment table that also happened to mention "book value" / "market value"
    (aggregate section at page bottom) was misclassified as an aggregate table.
    Fixed: classify main tables FIRST (particulars + long term), THEN classify
    remaining tables as aggregate if they contain book/market value.
    """
    tables = _collect_tables(pdf_bytes)
    key = (company_key or "").strip().lower()
    data = _empty_nl12_data_zuno() if key in {"zuno"} else _empty_nl12_data()
    if not tables:
        return data

    if key in {"zuno"}:
        main_tables = []
        agg_tables = []
        for table in tables:
            text = _joined_table_text(table)
            has_long = bool(re.search(r"\blong[ -]?term\b", text))
            if "particular" in text and has_long:
                main_tables.append(table)
            elif ("book value" in text and "market value" in text) or ("aggregate value of investments" in text):
                agg_tables.append(table)

        if main_tables:
            for main_table in sorted(main_tables, key=len, reverse=True):
                parsed = _parse_main_investment_table_zuno(main_table, current_date, prev_date)
                for fr in range(min(len(data["lt"]), len(parsed["lt"]))):
                    for i in range(NUM_LT_COLS):
                        if _is_blank_val(data["lt"][fr][i]) and not _is_blank_val(parsed["lt"][fr][i]):
                            data["lt"][fr][i] = parsed["lt"][fr][i]
                    for i in range(NUM_ST_COLS):
                        if _is_blank_val(data["st"][fr][i]) and not _is_blank_val(parsed["st"][fr][i]):
                            data["st"][fr][i] = parsed["st"][fr][i]
                    if _is_blank_val(data["gt"][fr]) and not _is_blank_val(parsed["gt"][fr]):
                        data["gt"][fr] = parsed["gt"][fr]
                data = _parse_aggregate_table_zuno(main_table, current_date, prev_date, data)
                if "__quarter_info_list__" in parsed and "__quarter_info_list__" in data:
                    data["__quarter_info_list__"] = parsed["__quarter_info_list__"]
        elif tables:
            main_table = max(tables, key=len)
            data = _parse_main_investment_table_zuno(main_table, current_date, prev_date)
            data = _parse_aggregate_table_zuno(main_table, current_date, prev_date, data)

        for agg_table in agg_tables:
            data = _parse_aggregate_table_zuno(agg_table, current_date, prev_date, data)

        data = _apply_total_rules(data)
        data = _apply_company_post_fixes(key, data)
        data = _apply_zuno_positive_brackets_override(data)
        data = _apply_zuno_lt_other_approved_override(pdf_bytes, data)
        return data

    main_tables = []
    agg_tables  = []
    strict_fund_map_keys = {
        "aditya", "adityabirla", "hdfc", "hdfcergo", "icici", "lombard", "icicilombard",
        "iffco", "iffcotokio", "indusind", "manipal", "manipalcigna", "raheja", "royalsundaram",
        "royal", "zuno", "bgil", "bajaj", "oriental", "generali", "liberty",
        "kotak", "kshema", "sbi", "sbigeneral", "tata", "tataaig",
    }
    min_distinct = 6 if key in strict_fund_map_keys else 2

    for table in tables:
        text = _joined_table_text(table)
        has_long = bool(re.search(r"\blong[ -]?term\b", text))
        # BUG-8 FIX: check main-table markers first
        if "particular" in text and has_long:
            main_tables.append(table)
        elif ("book value" in text and "market value" in text) or ("aggregate value of investments" in text):
            agg_tables.append(table)

    if main_tables:
        # Merge values from all qualifying main tables; this is safer for split PDFs.
        for main_table in sorted(main_tables, key=len, reverse=True):
            parsed = _parse_main_investment_table(main_table, current_date, prev_date, min_distinct=min_distinct)
            for fr in range(NUM_FUND_ROWS):
                for i in range(NUM_LT_COLS):
                    if _is_blank_val(data["lt"][fr][i]) and not _is_blank_val(parsed["lt"][fr][i]):
                        data["lt"][fr][i] = parsed["lt"][fr][i]
                for i in range(NUM_ST_COLS):
                    if _is_blank_val(data["st"][fr][i]) and not _is_blank_val(parsed["st"][fr][i]):
                        data["st"][fr][i] = parsed["st"][fr][i]
                if _is_blank_val(data["gt"][fr]) and not _is_blank_val(parsed["gt"][fr]):
                    data["gt"][fr] = parsed["gt"][fr]

            # Many companies carry aggregate rows in the same large main table.
            data = _parse_aggregate_table(main_table, current_date, prev_date, data, min_distinct=min_distinct)
    elif tables:
        # Last-resort: try the largest table regardless of keyword match
        main_table = max(tables, key=len)
        data = _parse_main_investment_table(main_table, current_date, prev_date, min_distinct=min_distinct)
        data = _parse_aggregate_table(main_table, current_date, prev_date, data, min_distinct=min_distinct)

    for agg_table in agg_tables:
        data = _parse_aggregate_table(agg_table, current_date, prev_date, data, min_distinct=min_distinct)

    if key in {"care", "carehealth", "ecgc", "navi"} and tables:
        rescue_company = _empty_nl12_data()
        for tbl in sorted(tables, key=len, reverse=True):
            p = _parse_main_investment_table(
                tbl,
                current_date,
                prev_date,
                min_distinct=2,
                force_first6_numeric=True,
                use_full_row_for_section=True,
            )
            for fr in range(NUM_FUND_ROWS):
                for i in range(NUM_LT_COLS):
                    if _is_blank_val(rescue_company["lt"][fr][i]) and not _is_blank_val(p["lt"][fr][i]):
                        rescue_company["lt"][fr][i] = p["lt"][fr][i]
                for i in range(NUM_ST_COLS):
                    if _is_blank_val(rescue_company["st"][fr][i]) and not _is_blank_val(p["st"][fr][i]):
                        rescue_company["st"][fr][i] = p["st"][fr][i]
                if _is_blank_val(rescue_company["gt"][fr]) and not _is_blank_val(p["gt"][fr]):
                    rescue_company["gt"][fr] = p["gt"][fr]

            rescue_company = _parse_aggregate_table(
                tbl,
                current_date,
                prev_date,
                rescue_company,
                min_distinct=2,
                force_first6_numeric=True,
                use_full_row_for_section=True,
            )

        if _data_nonblank_score(rescue_company) > _data_nonblank_score(data):
            data = rescue_company

    # Rescue pass for low-data outputs (observed in a few layouts like ECGC).
    lt_nonblank = sum(1 for fr in data["lt"] for v in fr if not _is_blank_val(v))
    st_nonblank = sum(1 for fr in data["st"] for v in fr if not _is_blank_val(v))
    if (lt_nonblank + st_nonblank) < 8 and tables:
        rescue = _empty_nl12_data()
        for tbl in sorted(tables, key=len, reverse=True):
            p = _parse_main_investment_table(tbl, current_date, prev_date, min_distinct=2)
            for fr in range(NUM_FUND_ROWS):
                for i in range(NUM_LT_COLS):
                    if _is_blank_val(rescue["lt"][fr][i]) and not _is_blank_val(p["lt"][fr][i]):
                        rescue["lt"][fr][i] = p["lt"][fr][i]
                for i in range(NUM_ST_COLS):
                    if _is_blank_val(rescue["st"][fr][i]) and not _is_blank_val(p["st"][fr][i]):
                        rescue["st"][fr][i] = p["st"][fr][i]
                if _is_blank_val(rescue["gt"][fr]) and not _is_blank_val(p["gt"][fr]):
                    rescue["gt"][fr] = p["gt"][fr]
            rescue = _parse_aggregate_table(tbl, current_date, prev_date, rescue, min_distinct=2)

        rescue_lt = sum(1 for fr in rescue["lt"] for v in fr if not _is_blank_val(v))
        rescue_st = sum(1 for fr in rescue["st"] for v in fr if not _is_blank_val(v))
        if (rescue_lt + rescue_st) > (lt_nonblank + st_nonblank):
            data = rescue

    # ECGC-specific parser for compact multiline row layouts.
    if key in {"ecgc"}:
        ecgc_data = _parse_ecgc_compact_tables(tables)
        if _data_nonblank_score(ecgc_data) > _data_nonblank_score(data):
            data = ecgc_data
        ecgc_text_data = _parse_ecgc_from_text_lines(pdf_bytes)
        if _data_nonblank_score(ecgc_text_data) > 0:
            data = ecgc_text_data

    if key in {"ecgc", "navi"}:
        data = _apply_aggregate_from_text_lines(pdf_bytes, data)

    if key in {"navi"}:
        data = _apply_navi_short_term_override(pdf_bytes, data)

    if key in {"godigit", "digit", "go digit"}:
        data = _apply_godigit_short_other_investments_override(pdf_bytes, data)

    if key in {"kshema"}:
        data = _apply_kshema_short_term_override(pdf_bytes, data)

    if key in {"newindia", "new india"}:
        data = _apply_newindia_lt_other_securities_override(pdf_bytes, data)

    if key in {"nic", "national"}:
        data = _apply_nic_aggregate_override(pdf_bytes, data)

    if key in {"unitedindia", "united india"}:
        data = _apply_unitedindia_aggregate_override(pdf_bytes, data)

    if key in {"sbi", "sbigeneral", "sbi general"}:
        data = _apply_sbi_overrides(pdf_bytes, data)

    if key in {"oriental"}:
        oriental_data = _parse_oriental_from_tables(pdf_bytes)
        if _data_nonblank_score(oriental_data) > 0:
            data = oriental_data
        data = _apply_oriental_aggregate_override(pdf_bytes, data)

    if key in {"royal", "royalsundaram", "royal sundaram"}:
        data = _apply_royal_other_than_approved_override(pdf_bytes, data)

    if key in {"universal", "universalsompo", "universal sompo"}:
        data = _apply_universal_aif_override(pdf_bytes, data)

    if key in {"zuno"}:
        data = _apply_zuno_positive_brackets_override(data)

    if key in {"aditya", "adityabirla"}:
        data = _apply_aditya_pdf_target_overrides(pdf_bytes, data)

    data = _apply_total_rules(data)
    data = _apply_company_post_fixes(key, data)
    if key in {"royal", "royalsundaram", "royal sundaram"}:
        data = _apply_royal_other_than_approved_override(pdf_bytes, data)
        data = _apply_royal_explicit_totals_override(pdf_bytes, data)

        # Royal Sundaram: the source can carry gross parent values for
        # "Other than Approved Investments" and separate signed provision rows.
        # Re-net those parents dynamically after the final source overrides,
        # then rebuild LT/ST/GT identities.
        rows = min(len(data.get("lt", [])), len(data.get("st", [])), len(data.get("gt", [])))
        for fr in range(rows):
            lt = data["lt"][fr]
            st = data["st"][fr]

            _reconcile_parent_with_signed_adjustment(lt, 22, 27, [23, 24, 25, 26, 27, 28])
            _reconcile_parent_with_signed_adjustment(st, 24, 28, [25, 26, 27, 28, 29])

            lt[31] = _resolve_total(lt[31], [lt[0], lt[1], lt[2], lt[18], lt[22], lt[29], lt[30]])
            st[30] = _resolve_total(st[30], [st[0], st[1], st[2], st[20], st[24]])
            data["gt"][fr] = _resolve_total(data["gt"][fr], [lt[31], st[30]])
    if key in {"godigit", "digit", "go digit"}:
        data = _apply_godigit_short_other_investments_override(pdf_bytes, data)
    return data


# ── Excel styling constants ───────────────────────────────────────────────────

_THIN   = Side(style="thin", color="000000")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL  = PatternFill("solid", fgColor="BDD7EE")
_SUB_FILL  = PatternFill("solid", fgColor="DDEBF7")
_META_FILL = PatternFill("solid", fgColor="E2EFDA")
_DATA_FILL = PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL  = PatternFill("solid", fgColor="EEF4FB")
_F_HDR  = Font(bold=True,  name="Aptos Narrow", size=11)
_F_SUB  = Font(bold=False, name="Aptos Narrow", size=11)
_F_DATA = Font(bold=False, name="Aptos Narrow", size=10)
_AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_AL_R = Alignment(horizontal="right",  vertical="center", wrap_text=False)

_META_WIDTHS  = {"A": 16, "B": 16, "C": 16, "D": 14, "E": 8,
                 "F": 26, "G": 8,  "H": 14, "I": 20, "J": 22, "K": 14}
_DATA_COL_WIDTH = 14


def _col_letter(col_1based: int) -> str:
    col_0, letters = col_1based - 1, ""
    while col_0 >= 0:
        letters = chr(col_0 % 26 + ord("A")) + letters
        col_0   = col_0 // 26 - 1
    return letters

def _wc(ws, row, col, value, font, align, fill, num_fmt=None):
    c = ws.cell(row=row, column=col)
    c.value      = value
    c.font       = font
    c.alignment  = align
    c.fill       = fill
    c.border     = _BORDER
    if num_fmt and isinstance(value, (int, float)):
        c.number_format = num_fmt


def _write_nl12_header_rows(ws):
    """
    Write 4 header rows matching the target Excel format exactly.

    BUG-1 FIX: meta-column headers (LOB_PARTICULARS etc.) now written to row 1.
    The original code wrote them to row 3, leaving row 1 blank for those columns
    and mismatching the reference Excel format.

    Row layout:
      Row 1 — Meta headers (cols 1-11)  +  section banners (LT / ST / GT / AGG)
      Row 2 — category headers for data cols  (meta cols blank)
      Row 3 — sub-category headers            (meta cols blank)
      Row 4 — sub-sub-category headers        (meta cols blank)
    """
    # Column widths
    for ltr, w in _META_WIDTHS.items():
        ws.column_dimensions[ltr].width = w
    for col_1b in range(12, 82):
        ws.column_dimensions[_col_letter(col_1b)].width = _DATA_COL_WIDTH

    # Row heights for header rows
    for r in [1, 2, 3, 4]:
        ws.row_dimensions[r].height = 36

    # ── Row 1 ──────────────────────────────────────────────────────────────────
    # BUG-1 FIX: write META headers in row 1 (not row 3)
    for col_idx, hdr in enumerate(META_HEADERS_NL12, start=1):
        _wc(ws, 1, col_idx, hdr, _F_HDR, _AL_C, _META_FILL)

    for col_1b in range(12, 44):
        _wc(ws, 1, col_1b, "LONG TERM INVESTMENTS",         _F_HDR, _AL_C, _HDR_FILL)
    for col_1b in range(44, 75):
        _wc(ws, 1, col_1b, "SHORT TERM INVESTMENTS",        _F_HDR, _AL_C, _SUB_FILL)
    _wc(ws, 1, 75, "GRAND TOTAL",                           _F_HDR, _AL_C, _HDR_FILL)
    for col_1b in range(76, 82):
        _wc(ws, 1, col_1b, "AGGREGATE VALUE OF INVESTMENTS", _F_HDR, _AL_C, _META_FILL)

    # ── Row 2 ──────────────────────────────────────────────────────────────────
    for col_idx in range(1, 12):
        _wc(ws, 2, col_idx, None, _F_SUB, _AL_C, _META_FILL)
    for excel_col, _, r2, _, _ in LT_COL_DEFS:
        _wc(ws, 2, excel_col, r2, _F_SUB, _AL_L, _HDR_FILL)
    for excel_col, _, r2, _, _ in ST_COL_DEFS:
        _wc(ws, 2, excel_col, r2, _F_SUB, _AL_L, _SUB_FILL)
    _wc(ws, 2, 75, None, _F_SUB, _AL_C, _HDR_FILL)
    for excel_col, _, _, r2, _ in AGG_COL_DEFS:      # index-3 = r2_hdr
        _wc(ws, 2, excel_col, r2, _F_SUB, _AL_L, _META_FILL)

    # ── Row 3 ──────────────────────────────────────────────────────────────────
    for col_idx in range(1, 12):
        _wc(ws, 3, col_idx, None, _F_SUB, _AL_C, _META_FILL)
    for excel_col, _, _, r3, _ in LT_COL_DEFS:
        _wc(ws, 3, excel_col, r3, _F_SUB, _AL_L, _HDR_FILL)
    for excel_col, _, _, r3, _ in ST_COL_DEFS:
        _wc(ws, 3, excel_col, r3, _F_SUB, _AL_L, _SUB_FILL)
    _wc(ws, 3, 75, None, _F_SUB, _AL_C, _HDR_FILL)
    for excel_col, _, _, _, r3 in AGG_COL_DEFS:      # index-4 = r3_hdr
        _wc(ws, 3, excel_col, r3, _F_SUB, _AL_L, _META_FILL)

    # ── Row 4 ──────────────────────────────────────────────────────────────────
    for col_idx in range(1, 12):
        _wc(ws, 4, col_idx, None, _F_SUB, _AL_C, _META_FILL)
    for excel_col, _, _, _, r4 in LT_COL_DEFS:
        _wc(ws, 4, excel_col, r4, _F_SUB, _AL_L, _HDR_FILL)
    for excel_col, _, _, _, r4 in ST_COL_DEFS:
        _wc(ws, 4, excel_col, r4, _F_SUB, _AL_L, _SUB_FILL)
    _wc(ws, 4, 75, None, _F_SUB, _AL_C, _HDR_FILL)
    for excel_col, _, _, _, _ in AGG_COL_DEFS:
        _wc(ws, 4, excel_col, None, _F_SUB, _AL_C, _META_FILL)


def _write_nl12_company_rows(
    ws, nl12_data, company_name, company_code, quarter,
    current_date, prev_date, year, year_info,
    sector, industry_competitors, gi_companies_type,
    start_row, row_fill,
):
    cur_row = start_row
    fund_row_meta = nl12_data.get("__fund_row_meta__", FUND_ROW_META)
    quarter_info_list = nl12_data.get("__quarter_info_list__")

    for fund_row_idx, lob_particulars, nl_code in fund_row_meta:
        ws.row_dimensions[cur_row].height = 14.5
        if isinstance(quarter_info_list, list) and fund_row_idx < len(quarter_info_list) and quarter_info_list[fund_row_idx]:
            qtr_info = quarter_info_list[fund_row_idx]
        else:
            is_current = PERIOD_IS_CURRENT.get(fund_row_idx, False)
            qtr_info = current_date if is_current else prev_date

        meta_vals = [
            lob_particulars, company_name, company_code, nl_code,
            quarter, qtr_info,
            int(year) if year else None, year_info,
            sector, industry_competitors, gi_companies_type,
        ]
        for col_idx, val in enumerate(meta_vals, start=1):
            _wc(ws, cur_row, col_idx, val, _F_DATA, _AL_L, row_fill)

        for excel_col, lt_idx, _, _, _ in LT_COL_DEFS:
            val = nl12_data["lt"][fund_row_idx][lt_idx]
            _wc(ws, cur_row, excel_col, val, _F_DATA, _AL_R, row_fill,
                "#,##0.00" if val is not None else None)

        for excel_col, st_idx, _, _, _ in ST_COL_DEFS:
            val = nl12_data["st"][fund_row_idx][st_idx]
            _wc(ws, cur_row, excel_col, val, _F_DATA, _AL_R, row_fill,
                "#,##0.00" if val is not None else None)

        gt_val = nl12_data["gt"][fund_row_idx]
        _wc(ws, cur_row, 75, gt_val, _F_DATA, _AL_R, row_fill,
            "#,##0.00" if gt_val is not None else None)

        for excel_col, agg_idx, _, _, _ in AGG_COL_DEFS:
            val = nl12_data["agg"][fund_row_idx][agg_idx]
            _wc(ws, cur_row, excel_col, val, _F_DATA, _AL_R, row_fill,
                "#,##0.00" if val is not None else None)

        cur_row += 1
    return cur_row


# ── file utilities ────────────────────────────────────────────────────────────

def scan_pdf_folder(folder_path: str):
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

def auto_save_file(buf: io.BytesIO, filename: str, folder_path: str) -> str:
    out_dir = Path(folder_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / filename
    with open(out_path, "wb") as f:
        f.write(buf.read())
    return str(out_path)



# ── integrated NL-6-style batch pipeline helpers (single-file NL-12) ─────────

PIPELINE_CONFIG_DEFAULTS = {
    "base_path": str(Path(PDF_INPUT_FOLDER).parents[1]) if len(Path(PDF_INPUT_FOLDER).parents) >= 2 else str(Path(PDF_INPUT_FOLDER).parent),
    "fiscal_years": ["FY2026"],
    "quarters": ["Q3"],
    "year_selection": "both",
    "master_sheet_path": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / "NL12_Master.xlsx"),
    "processed_log_path": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / ".NL12_processed_log.json"),
    "manifest_csv_path": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / "NL12_manifest.csv"),
    "organised_output_root": str(Path(AUTO_SAVE_OUTPUT_FOLDER) / "organised"),
    "consolidated_mode": "dynamic",
}

NL12_PIPELINE_CONFIG_YAML = """# ============================================================
# NL-12 Investment Schedule Extraction Pipeline Configuration
# Single-file version, but structured like the NL-6 project pipeline.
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


def load_pipeline_config(config_path: str | None = None, overrides: dict | None = None):
    cfg = dict(PIPELINE_CONFIG_DEFAULTS)
    if config_path:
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


def write_sample_pipeline_config(config_path: str):
    out = Path(config_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(NL12_PIPELINE_CONFIG_YAML, encoding="utf-8")
    return str(out)

logger = logging.getLogger("nl12_formatter")

@dataclass
class NL12ScanResult:
    pdf_path: str
    company_key: str
    company_raw: str
    quarter: str
    fiscal_year: str
    year_code: str
    source_type: str
    file_hash: str


def _setup_logging(level=logging.INFO):
    if logger.handlers:
        return
    logger.setLevel(level)
    handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)-5s | %(message)s", "%Y-%m-%d %H:%M:%S"))
    logger.addHandler(handler)


def _compute_md5(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _fy_to_year_code_nl12(fiscal_year: str) -> str:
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


def _extract_company_key_from_any_filename(filename: str):
    name = Path(filename).stem.lower()
    clean_name = re.sub(r"[^a-z0-9]", "", name)
    valid = set(DISPLAY_TO_KEY.values())
    for alias in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        alias_clean = re.sub(r"[^a-z0-9]", "", alias.lower())
        if alias_clean and alias_clean in clean_name:
            canon = _canonical_company_key(alias)
            if canon in valid:
                return canon, alias
    return None


def _derive_year_base_from_scan(scan_result: NL12ScanResult) -> int:
    inferred = infer_period_from_input_folder(scan_result.pdf_path)
    if inferred and inferred[1]:
        return int(inferred[1])
    yc = str(scan_result.year_code or "")
    if len(yc) >= 4 and yc[:4].isdigit():
        return int(yc[:4])
    return 2025


def _build_dates_for_scan(scan_result: NL12ScanResult):
    year_base = _derive_year_base_from_scan(scan_result)
    return build_quarter_info_date(scan_result.quarter, year_base), build_prev_quarter_info_date(scan_result.quarter, year_base), year_base


def _detect_form_type_from_pdf_bytes(pdf_bytes: bytes):
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = " ".join((page.extract_text() or "") for page in pdf.pages[:3]).lower()
    except Exception:
        return None
    if "nl-12" in text or "nl 12" in text or "form nl-12" in text:
        return "NL12"
    return None


def detect_nl12_all(pdf_path: str):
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


def compute_nl12_confidence(form_type, company_key, quarter, year_code):
    score = int(form_type == "NL12") + int(bool(company_key)) + int(bool(quarter)) + int(bool(year_code))
    return {4: "HIGH", 3: "MEDIUM", 2: "LOW"}.get(score, "UNKNOWN")


def get_nl12_proposed_name(company_key, quarter, year_code):
    company_name = get_company_meta(company_key)[0] or (company_key or "UNKNOWN")
    return f"NL12_{quarter or 'Qx'}_{year_code or 'xxxxxx'}_{company_name}.pdf"


def generate_nl12_manifest(input_dir, output_csv):
    input_path = Path(input_dir)
    output_path = Path(output_csv)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    rows = []
    for pdf in sorted(input_path.glob("*.pdf")):
        form, company, quarter, year = detect_nl12_all(str(pdf))
        confidence = compute_nl12_confidence(form, company, quarter, year)
        rows.append({
            "filename": pdf.name,
            "detected_form": form or "-",
            "detected_company": company or "unknown",
            "detected_quarter": quarter or "-",
            "detected_year": year or "-",
            "confidence": confidence,
            "proposed_name": get_nl12_proposed_name(company, quarter, year) if confidence in {"HIGH", "MEDIUM"} and company else "-",
            "action": "proceed" if form == "NL12" and confidence != "UNKNOWN" else "uncategorised",
        })
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["filename", "detected_form", "detected_company", "detected_quarter", "detected_year", "confidence", "proposed_name", "action"])
        writer.writeheader()
        writer.writerows(rows)
    return len(rows)


def read_nl12_manifest(manifest_csv):
    with open(manifest_csv, "r", encoding="utf-8") as f:
        return [row for row in csv.DictReader(f) if row.get("action", "").lower() != "skip"]


def load_processed_log(log_path: str):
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


def save_processed_log(log_path: str, log_data):
    Path(log_path).parent.mkdir(parents=True, exist_ok=True)
    serializable_log = _make_json_serializable(log_data)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(serializable_log, f, indent=2)


def update_processed_log(log_data, scan_result, record=None):
    year_code = getattr(scan_result, "year_code", None)
    if not year_code and getattr(scan_result, "fiscal_year", None):
        year_code = _fy_to_year_code_nl12(scan_result.fiscal_year)
    entry = {
        "file_hash": scan_result.file_hash,
        "company_key": scan_result.company_key,
        "quarter": scan_result.quarter,
        "fiscal_year": scan_result.fiscal_year,
        "year_code": year_code or "",
        "source_type": scan_result.source_type,
    }
    if record:
        entry.update({
            "filename":             record.get("filename"),
            "source_pdf":           record.get("source_pdf"),
            "nl12_data":            record.get("nl12_data"),
            "company_name":         record.get("company_name"),
            "company_code":         record.get("company_code"),
            "current_date":         record.get("current_date"),
            "prev_date":            record.get("prev_date"),
            "year":                 record.get("year"),
            "year_info":            record.get("year_info"),
            "sector":               record.get("sector"),
            "industry_competitors": record.get("industry_competitors"),
            "gi_companies_type":    record.get("gi_companies_type"),
        })
    log_data.setdefault("processed", {})[scan_result.pdf_path] = entry
    return log_data


def filter_unprocessed_nl12(scan_results, log_data, force=False, force_company=None):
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
            "nl12_data" in entry
        )
        should_force = force or (force_set and r.company_key in force_set)
        if should_force or not is_fresh:
            to_process.append(r)
        else:
            cached_results.append({
                "filename":             entry.get("filename", r.fname),
                "source_pdf":           entry.get("source_pdf", r.pdf_path),
                "nl12_data":            entry["nl12_data"],
                "company_name":         entry.get("company_name"),
                "company_code":         entry.get("company_code"),
                "company_key":          entry.get("company_key", r.company_key),
                "quarter":              entry.get("quarter", r.quarter),
                "current_date":         entry.get("current_date"),
                "prev_date":            entry.get("prev_date"),
                "year":                 entry.get("year", r.year_code),  # Note: year_code or year
                "year_info":            entry.get("year_info"),
                "sector":               entry.get("sector"),
                "industry_competitors": entry.get("industry_competitors"),
                "gi_companies_type":    entry.get("gi_companies_type"),
            })
    return to_process, cached_results


def scan_nl12_pipeline(config):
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
        year_code = _fy_to_year_code_nl12(str(fy))
        for quarter in quarters:
            q_path = os.path.join(fy_path, quarter)
            if not os.path.isdir(q_path):
                continue
            direct_companies = set()
            for direct_name in ["NL-12", "NL12"]:
                nl12_path = os.path.join(q_path, direct_name)
                if not os.path.isdir(nl12_path):
                    continue
                for fname in sorted(os.listdir(nl12_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    comp = _extract_company_key_from_any_filename(fname)
                    if not comp:
                        continue
                    company_key, company_raw = comp
                    pdf_path = os.path.join(nl12_path, fname)
                    results.append(NL12ScanResult(os.path.abspath(pdf_path), company_key, company_raw, quarter, str(fy), year_code, "direct", _compute_md5(pdf_path)))
                    direct_companies.add(company_key)
            if config.get("consolidated_mode", "dynamic") != "skip":
                for cons_name in ["NL-12_Consolidated", "NL12_Consolidated"]:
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
                        results.append(NL12ScanResult(os.path.abspath(pdf_path), company_key, company_raw, quarter, str(fy), year_code, "consolidated", _compute_md5(pdf_path)))
    return results


def organise_nl12_pdfs(input_dir: str, output_root: str):
    input_path = Path(input_dir)
    output_path = Path(output_root)
    if not input_path.exists():
        return {"NL12": 0, "uncategorised": 0, "errors": 0}
    stats = {"NL12": 0, "uncategorised": 0, "errors": 0}
    for pdf in sorted(input_path.glob("*.pdf")):
        form_type, company_key, quarter, year_code = detect_nl12_all(str(pdf))
        confidence = compute_nl12_confidence(form_type, company_key, quarter, year_code)
        if form_type != "NL12":
            dest_dir = output_path / "uncategorised"
            dest_name = pdf.name
            stats["uncategorised"] += 1
        elif confidence == "UNKNOWN" or not (company_key and quarter and year_code):
            dest_dir = output_path / "errors"
            dest_name = pdf.name
            stats["errors"] += 1
        else:
            dest_dir = output_path / "NL12" / str(year_code) / str(quarter) / company_key
            dest_name = get_nl12_proposed_name(company_key, quarter, year_code)
            stats["NL12"] += 1
        dest_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(pdf, dest_dir / dest_name)
    return stats


def _result_to_pipeline_record(scan_result: NL12ScanResult, nl12_data):
    current_date, prev_date, year_base = _build_dates_for_scan(scan_result)
    _, _, year_info = infer_period_from_input_folder(scan_result.pdf_path) or (scan_result.quarter, year_base, "Current Year")
    company_name, company_code, sector, industry_competitors, gi_companies_type = get_company_meta(scan_result.company_key)
    return {
        "filename": Path(scan_result.pdf_path).name,
        "nl12_data": nl12_data,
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


def run_nl12_pipeline(config=None, force=False, force_company=None, dry_run=False, skip_consolidated=False):
    _setup_logging()
    cfg = dict(PIPELINE_CONFIG_DEFAULTS)
    if config:
        cfg.update(config)
    if skip_consolidated:
        cfg["consolidated_mode"] = "skip"
    scan_results = scan_nl12_pipeline(cfg)
    if dry_run:
        return {"scan_results": scan_results, "to_process": scan_results, "results": [], "stats": {"files_found": len(scan_results)}}
    log_data = load_processed_log(cfg["processed_log_path"])
    to_process, cached_results = reconstruct_results_from_log(scan_results, log_data, force=force, force_company=force_company)
    stats = {"files_found": len(scan_results), "files_to_process": len(to_process), "files_processed": 0, "files_succeeded": 0, "files_failed": 0}
    results, errors = [], []
    for scan_result in to_process:
        stats["files_processed"] += 1
        try:
            pdf_bytes = Path(scan_result.pdf_path).read_bytes()
            current_date, prev_date, _ = _build_dates_for_scan(scan_result)
            nl12_data = extract_nl12_from_pdf(pdf_bytes, current_date, prev_date, scan_result.company_key)
            record = _result_to_pipeline_record(scan_result, nl12_data)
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
            generate_nl12_manifest(cfg.get("base_path", ""), manifest_csv_path)
        except Exception:
            pass
    master_path = Path(cfg["master_sheet_path"])
    master_path.parent.mkdir(parents=True, exist_ok=True)
    validation_issues = []
    report_path = str(master_path.with_name("validation_report.csv"))
    all_results = cached_results + results
    if all_results:
        consolidated = build_consolidated_nl12_excel(all_results)
        master_path.write_bytes(consolidated.getvalue())
        validation_issues = run_nl12_validations(all_results)
        write_nl12_validation_report_csv(validation_issues, report_path)
        append_nl12_validation_sheets_from_csv(str(master_path), report_path, stats=stats)
        zip_path = master_path.with_name(master_path.stem + "_individual.zip")
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in all_results:
                one = build_single_nl12_excel(r["nl12_data"], r["company_name"], r["company_code"], r["quarter"], r["current_date"], r["prev_date"], r["year"], r["year_info"], r["sector"], r["industry_competitors"], r["gi_companies_type"])
                zf.writestr(f"NL12_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())
        try:
            organise_nl12_pdfs(cfg.get("base_path", ""), cfg.get("organised_output_root", ""))
        except Exception:
            pass
    return {"scan_results": scan_results, "to_process": to_process, "results": all_results, "errors": errors, "stats": stats, "master_sheet_path": str(master_path), "processed_log_path": cfg["processed_log_path"], "validation_report_path": report_path, "validation_issues": validation_issues}


def run_nl12_terminal_e2e(
    input_folder=None,
    output_folder=None,
    quarter=None,
    year=None,
    year_info=None,
    show_progress=True,
):
    """Terminal-first NL-12 batch runner, aligned with NL-16/NL-17 flow."""
    input_folder = input_folder or PDF_INPUT_FOLDER
    output_folder = output_folder or AUTO_SAVE_OUTPUT_FOLDER
    Path(output_folder).mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True))
    if show_progress:
        print(f"[NL12] Found {len(pdf_files)} PDFs in {input_folder}")

    inferred_q, inferred_y, inferred_yi = infer_period_from_input_folder(input_folder) or (None, None, None)
    run_quarter = quarter or inferred_q or "Q3"
    run_year = int(year) if year is not None else (int(inferred_y) if inferred_y else datetime.now().year)
    run_year_info = year_info or inferred_yi or ("Previous Year" if str(run_quarter).upper() == "Q4" else "Current Year")

    current_date = build_quarter_info_date(run_quarter, run_year)
    prev_date = build_prev_quarter_info_date(run_quarter, run_year)

    results = []
    errors = []

    for fpath in pdf_files:
        fname = os.path.basename(fpath)
        try:
            with open(fpath, "rb") as f:
                pdf_bytes = f.read()

            company_key = detect_company(fname, pdf_bytes, fpath)
            company_name, company_code, sector, industry_competitors, gi_companies_type = get_company_meta(company_key)
            nl12_data = extract_nl12_from_pdf(pdf_bytes, current_date, prev_date, company_key)

            results.append({
                "filename": fname,
                "source_pdf": fpath,
                "nl12_data": nl12_data,
                "company_name": company_name,
                "company_code": company_code,
                "company_key": company_key or "",
                "quarter": run_quarter,
                "current_date": current_date,
                "prev_date": prev_date,
                "year": int(run_year),
                "year_info": run_year_info,
                "sector": sector,
                "industry_competitors": industry_competitors,
                "gi_companies_type": gi_companies_type,
            })
            if show_progress:
                print(f"[NL12] Extracted: {fname} -> {company_name}")
        except Exception as e:
            errors.append(f"{fname} - {e}")
            if show_progress:
                print(f"[NL12] ERROR: {fname} - {e}")

    stats = {
        "files_found": len(pdf_files),
        "files_processed": len(results),
        "files_succeeded": len(results),
        "files_failed": len(errors),
    }

    consolidated_buf = build_consolidated_nl12_excel(results, stats=stats)
    consolidated_name = f"NL12_Consolidated_{run_quarter}_{run_year}.xlsx"
    saved_path = auto_save_file(io.BytesIO(consolidated_buf.getvalue()), consolidated_name, output_folder)
    if show_progress:
        print(f"[NL12] Saved consolidated workbook: {saved_path}")

    validation_rows = run_nl12_validations(results)
    report_csv = str(Path(saved_path).with_name("NL12_validation_report.csv"))
    write_nl12_validation_report_csv(validation_rows, report_csv)
    append_nl12_validation_sheets_from_csv(saved_path, report_csv, stats=stats)
    if show_progress:
        print(f"[NL12] Validation issues: {len([r for r in validation_rows if r.get('status') in {'FAIL', 'WARN'}])}, report: {report_csv}")

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for r in results:
            one = build_single_nl12_excel(
                r["nl12_data"], r["company_name"], r["company_code"], r["quarter"],
                r["current_date"], r["prev_date"], r["year"], r["year_info"],
                r["sector"], r["industry_competitors"], r["gi_companies_type"],
            )
            zf.writestr(f"NL12_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx", one.getvalue())

    zip_name = f"NL12_Individual_{run_quarter}_{run_year}.zip"
    saved_zip = auto_save_file(io.BytesIO(zip_buf.getvalue()), zip_name, output_folder)
    if show_progress:
        print(f"[NL12] Saved individual workbook zip: {saved_zip}")
        print("[NL12] End-to-end terminal run completed")

    return {
        "status": "OK",
        "input_folder": input_folder,
        "output_folder": output_folder,
        "quarter": run_quarter,
        "year": run_year,
        "year_info": run_year_info,
        "files_scanned": len(pdf_files),
        "files_succeeded": len(results),
        "files_failed": len(errors),
        "validation_row_count": len(validation_rows),
        "consolidated_workbook": saved_path,
        "validation_report": report_csv,
        "individual_zip": saved_zip,
        "errors": errors,
    }


def build_nl12_pipeline_summary_text(result):
    stats = result.get("stats", {})
    lines = [
        "=" * 60,
        "NL-12 Pipeline Summary",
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


def reaggregate_nl12_workbook(workbook_path: str):
    # NL-6-style post-workbook regeneration flow for validation artifacts.
    return generate_nl12_validation_artifacts_from_workbook(workbook_path, str(Path(workbook_path).with_name('validation_report_reagg.csv')))


def cli_main():
    parser = argparse.ArgumentParser(description="Single-file NL-12 extractor with NL-6-style code structure.")
    sub = parser.add_subparsers(dest="command")

    p_init = sub.add_parser("init-config", help="Write sample YAML config, like the NL-6 pipeline project")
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

    p_validate = sub.add_parser("validate", help="Run NL-12 validation on an existing master workbook")
    p_validate.add_argument("--workbook", required=True)

    p_reagg = sub.add_parser("reaggregate", help="Rebuild validation tabs / post-check workbook flow")
    p_reagg.add_argument("--workbook", required=True)

    p_test = sub.add_parser("test", help="Run built-in NL-12 self-tests")

    p_run = sub.add_parser("run", help="Full end-to-end terminal batch run (NL-16/NL-17 style)")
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
        count = generate_nl12_manifest(args.input, args.manifest)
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
        result = run_nl12_pipeline(cfg, force=args.force, force_company=args.force_company, dry_run=args.dry_run, skip_consolidated=args.skip_consolidated)
        print(build_nl12_pipeline_summary_text(result))
        print(json.dumps({
            "stats": result["stats"],
            "master_sheet_path": result.get("master_sheet_path"),
            "validation_report_path": result.get("validation_report_path"),
            "validation_issue_count": len(result.get("validation_issues", [])),
            "errors": result.get("errors", []),
        }, indent=2))
        return

    if args.command == "validate":
        print(json.dumps(generate_nl12_validation_artifacts_from_workbook(args.workbook), indent=2))
        return

    if args.command == "reaggregate":
        print(json.dumps(reaggregate_nl12_workbook(args.workbook), indent=2))
        return

    if args.command == "test":
        print(json.dumps(run_nl12_self_tests(), indent=2))
        return

    if args.command == "run":
        result = run_nl12_terminal_e2e(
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

# ── Streamlit UI ──────────────────────────────────────────────────────────────

def main():
    if st is None:
        raise RuntimeError("streamlit is not installed; UI mode is unavailable in this environment")
    st.set_page_config(
        page_title="NL-12 Batch Processor", page_icon="📈", layout="wide"
    )
    st.title("📈 NL-12 Batch Investment Statement Processor")
    st.caption(
        "Dynamic extractor for NL-12 / NL-12A schedules "
        "across current and previous-year comparison columns."
    )

    if "input_folder_presets_nl12" not in st.session_state:
        st.session_state["input_folder_presets_nl12"] = [PDF_INPUT_FOLDER]
    if "selected_input_folder_nl12" not in st.session_state:
        st.session_state["selected_input_folder_nl12"] = PDF_INPUT_FOLDER
    if "quarter_nl12" not in st.session_state:
        st.session_state["quarter_nl12"] = "Q3"
    if "year_nl12" not in st.session_state:
        st.session_state["year_nl12"] = 2025
    if "year_info_nl12" not in st.session_state:
        st.session_state["year_info_nl12"] = "Current Year"
    if "last_period_input_folder_nl12" not in st.session_state:
        st.session_state["last_period_input_folder_nl12"] = ""

    col_path, col_out = st.columns(2)
    with col_path:
        st.markdown("**📂 PDF Input Folder Library**")
        input_folder = st.selectbox(
            "Select Input Folder",
            options=st.session_state["input_folder_presets_nl12"],
            index=max(
                0,
                st.session_state["input_folder_presets_nl12"].index(st.session_state["selected_input_folder_nl12"])
                if st.session_state["selected_input_folder_nl12"] in st.session_state["input_folder_presets_nl12"] else 0,
            ),
            key="selected_input_folder_nl12",
        )
        new_folder = st.text_input("Add New Input Folder", value=input_folder, key="new_input_folder_nl12")
        if st.button("➕ Add Input Folder", use_container_width=True):
            nf = (new_folder or "").strip()
            if nf:
                if nf not in st.session_state["input_folder_presets_nl12"]:
                    st.session_state["input_folder_presets_nl12"].append(nf)
                st.session_state["selected_input_folder_nl12"] = nf
                st.success("Input folder added to list.")
            else:
                st.warning("Please enter a valid folder path.")

    with col_out:
        output_folder = st.text_input("💾 Output Save Folder", value=AUTO_SAVE_OUTPUT_FOLDER)

    if input_folder != st.session_state.get("last_period_input_folder_nl12", ""):
        inferred = infer_period_from_input_folder(input_folder)
        if inferred:
            q, y, yi = inferred
            st.session_state["quarter_nl12"] = q
            st.session_state["year_nl12"] = y
            st.session_state["year_info_nl12"] = yi
        st.session_state["last_period_input_folder_nl12"] = input_folder

    c1, c2, c3 = st.columns(3)
    with c1:
        quarter = st.selectbox("Quarter", ["Q1", "Q2", "Q3", "Q4"], key="quarter_nl12")
    with c2:
        year = st.number_input("Year", min_value=2000, max_value=2100, step=1, key="year_nl12")
    with c3:
        year_info = st.selectbox("Year Info", ["Current Year", "Previous Year", "YTD"], key="year_info_nl12")

    auto_current_date = build_quarter_info_date(quarter, int(year))
    auto_prev_date    = build_prev_quarter_info_date(quarter, int(year))

    current_date = st.text_input("Current period date", value=auto_current_date)
    prev_date    = st.text_input("Previous period date", value=auto_prev_date)

    if not current_date.strip():
        current_date = auto_current_date
    if not prev_date.strip():
        prev_date = auto_prev_date

    use_manual_upload = st.checkbox(
        "📤 Use manual file upload instead of folder scan", value=False
    )
    pdf_file_list = []

    if use_manual_upload:
        uploaded_files = st.file_uploader(
            "Drop NL-12 PDFs here", type=["pdf"], accept_multiple_files=True
        )
        if uploaded_files:
            for uf in uploaded_files:
                pdf_file_list.append((None, uf.name, uf.read()))
    else:
        if st.button("🔍 Scan Folder for PDFs", use_container_width=True):
            scanned, err = scan_pdf_folder(input_folder)
            if err:
                st.error(err)
            else:
                st.session_state["scanned_files_nl12"] = scanned
                st.success(f"✅ Found {len(scanned)} PDF file(s) in `{input_folder}`")

        if "scanned_files_nl12" in st.session_state:
            pdf_file_list = st.session_state["scanned_files_nl12"]

    if not pdf_file_list:
        st.info("Scan the folder or upload PDFs to continue.")
        return

    st.subheader("Company Assignment")
    file_configs = []

    for i, (fpath, fname, fbytes) in enumerate(pdf_file_list):
        detected_key     = _canonical_company_key(detect_company(fname, fbytes, fpath or ""))
        detected_display = next(
            (d for d, k in DISPLAY_TO_KEY.items() if k == detected_key),
            COMPANY_DISPLAY_NAMES[0],
        )
        default_idx = (
            COMPANY_DISPLAY_NAMES.index(detected_display)
            if detected_display in COMPANY_DISPLAY_NAMES else 0
        )

        selected_display = st.selectbox(
            f"{fname}", COMPANY_DISPLAY_NAMES,
            index=default_idx, key=f"co_nl12_{i}",
        )
        selected_meta = get_company_meta(DISPLAY_TO_KEY[selected_display])

        file_configs.append({
            "fname":           fname,
            "fbytes":          fbytes,
            "company_key":     DISPLAY_TO_KEY[selected_display],
            "company_name":    selected_meta[0],
            "company_code":    selected_meta[1],
            "sector":          selected_meta[2],
            "industry_competitors": selected_meta[3],
            "gi_companies_type":    selected_meta[4],
        })

    if st.button("🚀 Extract All Files & Auto-Save", type="primary", use_container_width=True):
        results  = []
        errors   = []
        progress = st.progress(0, text="Starting extraction…")

        for i, cfg in enumerate(file_configs):
            progress.progress(
                i / len(file_configs),
                text=f"Processing {i+1}/{len(file_configs)}: {cfg['fname']}",
            )
            try:
                nl12_data = extract_nl12_from_pdf(
                    cfg["fbytes"], current_date, prev_date, cfg.get("company_key", "")
                )
                results.append({
                    "filename":             cfg["fname"],
                    "nl12_data":            nl12_data,
                    "company_name":         cfg["company_name"],
                    "company_code":         cfg["company_code"],
                    "quarter":              quarter,
                    "current_date":         current_date,
                    "prev_date":            prev_date,
                    "year":                 int(year),
                    "year_info":            year_info,
                    "sector":               cfg["sector"],
                    "industry_competitors": cfg["industry_competitors"],
                    "gi_companies_type":    cfg["gi_companies_type"],
                })
            except Exception as e:
                errors.append(f"❌ {cfg['fname']} — {e}")

        progress.progress(1.0, text="Extraction complete!")

        # ── Consolidated workbook ─────────────────────────────────────────────
        consolidated_buf  = build_consolidated_nl12_excel(results)
        consolidated_name = f"NL12_Consolidated_{quarter}_{int(year)}.xlsx"
        saved_path = auto_save_file(
            io.BytesIO(consolidated_buf.getvalue()), consolidated_name, output_folder
        )
        st.success(f"Saved consolidated file: {saved_path}")

        # ── Individual workbooks ZIP ──────────────────────────────────────────
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in results:
                one = build_single_nl12_excel(
                    r["nl12_data"], r["company_name"], r["company_code"],
                    r["quarter"], r["current_date"], r["prev_date"],
                    r["year"], r["year_info"],
                    r["sector"], r["industry_competitors"], r["gi_companies_type"],
                )
                zf.writestr(
                    f"NL12_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx",
                    one.getvalue(),
                )

        zip_name = f"NL12_Individual_{quarter}_{int(year)}.zip"
        saved_zip = auto_save_file(
            io.BytesIO(zip_buf.getvalue()), zip_name, output_folder
        )
        st.success(f"Saved individual ZIP: {saved_zip}")

        st.download_button(
            "📥 Download Consolidated Excel",
            data=consolidated_buf.getvalue(),
            file_name=consolidated_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.download_button(
            "📦 Download Individual ZIP",
            data=zip_buf.getvalue(),
            file_name=zip_name,
            mime="application/zip",
        )

        if errors:
            st.warning("Some files failed:")
            for err in errors:
                st.write(err)





# ================= Corrected workbook/output patch for NL-12 =================

# Keep the attached NL-12 consolidated look for the main sheet, while adding
# NL-6-style validation tabs and company verification sheets.

_NL12_VALIDATION_FILL = {
    "FAIL": PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid"),
    "WARN": PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid"),
}

def _nl12_year_token(year_val):
    try:
        y = int(year_val)
        return int(f"{y}{str(y + 1)[-2:]}")
    except Exception:
        return year_val

def _nl12_company_sheet_name(result):
    company_name = result.get("company_name") or "NL12Company"
    quarter = result.get("quarter") or "Qx"
    year_token = _nl12_year_token(result.get("year"))
    base = f"{_nl12_company_pascal(company_name)}_{quarter}_{year_token}"
    return base[:31]

def _nl12_metric_value_from_data(nl12_data, metric_key, row_index):
    if metric_key in NL12_LT_METRIC_KEYS:
        return nl12_data["lt"][row_index][NL12_LT_METRIC_KEYS.index(metric_key)]
    if metric_key in NL12_ST_METRIC_KEYS:
        return nl12_data["st"][row_index][NL12_ST_METRIC_KEYS.index(metric_key)]
    if metric_key == "grand_total":
        return nl12_data["gt"][row_index]
    if metric_key in NL12_AGG_METRIC_KEYS:
        return nl12_data["agg"][row_index][NL12_AGG_METRIC_KEYS.index(metric_key)]
    return None

NL12_LT_METRIC_KEYS = [
    "lt_government_securities", "lt_other_approved_securities", "lt_other_investments_total",
    "lt_shares_total", "lt_shares_equity", "lt_shares_preference", "lt_mutual_funds",
    "lt_derivative_instruments", "lt_debentures_bonds", "lt_other_securities_total",
    "lt_other_securities_fixed_deposits_treps", "lt_other_securities_certificate_of_deposits_ccil",
    "lt_other_securities_commercial_papers_aif", "lt_other_securities_etf",
    "lt_subsidiaries", "lt_investment_properties_real_estate", "lt_reits", "lt_associates",
    "lt_infrastructure_housing_total", "lt_infrastructure_equity", "lt_infrastructure_bonds", "lt_housing_bonds",
    "lt_other_than_approved_total", "lt_other_than_approved_equity", "lt_other_than_approved_debt",
    "lt_other_than_approved_aif", "lt_other_than_approved_etf",
    "lt_less_provision_diminution", "lt_other_than_approved_other_investments",
    "lt_investments_in_alternate_investment_fund", "lt_other_securities", "lt_total"
]
NL12_ST_METRIC_KEYS = [
    "st_government_securities", "st_other_approved_securities", "st_other_investments_total",
    "st_shares_total", "st_shares_equity", "st_shares_preference", "st_mutual_funds",
    "st_derivative_instruments", "st_debentures_bonds", "st_other_securities_total",
    "st_other_securities_treps", "st_other_securities_at1_bonds_commercial_papers",
    "st_other_securities_fixed_deposits", "st_other_securities_certificate_of_deposits",
    "st_other_securities_etf", "st_other_securities_aif", "st_other_securities_reverse_repo",
    "st_subsidiaries", "st_investment_properties_real_estate", "st_reverse_repo_in_government_securities",
    "st_infrastructure_housing_total", "st_infrastructure_equity", "st_infrastructure_bonds", "st_housing_bonds",
    "st_other_than_approved_total", "st_other_than_approved_equity", "st_other_than_approved_debt",
    "st_other_than_approved_mutual_funds_etf", "st_less_provision_diminution",
    "st_other_than_approved_other_investments", "st_total"
]
NL12_AGG_METRIC_KEYS = [
    "agg_long_term_total", "agg_long_term_book_value", "agg_long_term_market_value",
    "agg_short_term_total", "agg_short_term_book_value", "agg_short_term_market_value"
]

NL12_ROW_META_BY_INDEX = {
    0: ("SHAREHOLDERS", "shareholders", "Current"),
    1: ("SHAREHOLDERS", "shareholders", "Previous"),
    2: ("POLICYHOLDERS", "policyholders", "Current"),
    3: ("POLICYHOLDERS", "policyholders", "Previous"),
    4: ("TOTAL", "total", "Current"),
    5: ("TOTAL", "total", "Previous"),
    6: ("TOTAL", "total", "Current"),
    7: ("TOTAL", "total", "Mid"),
    8: ("TOTAL", "total", "Previous"),
}

def _nl12_display_label(text):
    s = str(text or "")
    s = s.replace("Tresury", "Treasury")
    s = re.sub(r"\s+", " ", s).strip()
    return s

def _nl12_deepest_display_label(header_tuple):
    # header_tuple from LT_COL_DEFS/ST_COL_DEFS = (excel_col, idx, r2, r3, r4)
    candidates = [header_tuple[4], header_tuple[3], header_tuple[2]]
    for item in candidates:
        if item and str(item).strip():
            return _nl12_display_label(item)
    return ""

NL12_VERIFICATION_ROWS = [
    ("SECTION", "LONG TERM INVESTMENTS", None),
    *[("LT", k, _nl12_deepest_display_label(h)) for k, h in zip(NL12_LT_METRIC_KEYS, LT_COL_DEFS)],
    ("SECTION", "SHORT TERM INVESTMENTS", None),
    *[("ST", k, _nl12_deepest_display_label(h)) for k, h in zip(NL12_ST_METRIC_KEYS, ST_COL_DEFS)],
    ("SECTION", "GRAND TOTAL", None),
    ("GT", "grand_total", "Grand Total"),
    ("SECTION", "AGGREGATE VALUE OF INVESTMENTS", None),
    ("AGG", "agg_long_term_total", "Total"),
    ("AGG", "agg_long_term_book_value", "Book Value"),
    ("AGG", "agg_long_term_market_value", "Market Value"),
    ("AGG", "agg_short_term_total", "Total"),
    ("AGG", "agg_short_term_book_value", "Book Value"),
    ("AGG", "agg_short_term_market_value", "Market Value"),
]

def _nl12_company_pascal(name: str) -> str:
    txt = re.sub(r"[^A-Za-z0-9]+", " ", str(name or "")).title().replace(" ", "")
    return txt[:31] or "NL12Company"

def _style_validation_sheet(ws, header_rows=(1,)):
    for row in ws.iter_rows():
        for c in row:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row in header_rows:
                c.font = _F_HDR
                c.fill = _HDR_FILL

def _write_nl12_verification_table(ws, result, start_row: int, title: str, row_indexes):
    ws.cell(row=start_row, column=1, value=title).font = Font(bold=True)
    header_row = start_row + 1
    sub_row = start_row + 2

    ws.cell(row=header_row, column=1, value="Particulars").fill = _HDR_FILL
    ws.cell(row=header_row, column=1).font = _F_HDR
    ws.cell(row=header_row, column=1).alignment = _AL_C
    ws.merge_cells(start_row=header_row, start_column=2, end_row=header_row, end_column=3)
    ws.merge_cells(start_row=header_row, start_column=4, end_row=header_row, end_column=5)
    ws.merge_cells(start_row=header_row, start_column=6, end_row=header_row, end_column=7)
    for title_txt, col_start in [("Shareholders", 2), ("Policyholders", 4), ("Total", 6)]:
        cell = ws.cell(row=header_row, column=col_start, value=title_txt)
        cell.fill = _HDR_FILL
        cell.font = _F_HDR
        cell.alignment = _AL_C
    for col_start in [2, 4, 6]:
        for offset, sub in enumerate(["Value", "As per Row"]):
            c = ws.cell(row=sub_row, column=col_start + offset, value=sub)
            c.fill = _META_FILL
            c.font = Font(bold=True)
            c.alignment = _AL_C
            c.border = _BORDER
    ws.cell(row=sub_row, column=1, value=None).border = _BORDER

    current_sheet_row = sub_row + 1
    nl12_data = result["nl12_data"]
    for kind, key, display in NL12_VERIFICATION_ROWS:
        if kind == "SECTION":
            c = ws.cell(row=current_sheet_row, column=1, value=display)
            c.font = Font(bold=True)
            c.fill = _META_FILL
            c.border = _BORDER
            for col in range(2, 8):
                ws.cell(row=current_sheet_row, column=col).border = _BORDER
            current_sheet_row += 1
            continue
        ws.cell(row=current_sheet_row, column=1, value=_nl12_display_label(display)).border = _BORDER
        values = [_nl12_metric_value_from_data(nl12_data, key, ridx) for ridx in row_indexes]
        col = 2
        for val in values:
            for _ in range(2):
                c = ws.cell(row=current_sheet_row, column=col, value=val)
                c.border = _BORDER
                if isinstance(val, (int, float)):
                    c.number_format = "#,##0.00"
                col += 1
        current_sheet_row += 1
    return current_sheet_row

def _write_nl12_verification_sheet(ws, result):
    """Write a single wide company sheet in the exact PDF-style 3-level header layout.

    Dynamic for all companies:
    - 6-column layouts: 2 dates each for Shareholders / Policyholders / Total
    - 9-column layouts: 3 dates each for Shareholders / Policyholders / Total
    """
    company_name = result["company_name"]
    year_token = _nl12_year_token(result.get("year"))
    source_file = Path(result.get("source_pdf") or result.get("filename") or "").name
    nl12_data = result["nl12_data"]
    fund_meta = nl12_data.get("__fund_row_meta__", FUND_ROW_META)
    qinfo_list = nl12_data.get("__quarter_info_list__") if isinstance(nl12_data.get("__quarter_info_list__"), list) else None

    ws.cell(row=1, column=1, value=f"VERIFICATION SHEET: {company_name}").font = Font(bold=True, size=14)
    ws.cell(row=2, column=1, value=f"Quarter: {result['quarter']} | Year: {year_token} | Source: {source_file}")

    logical_groups = [
        {"key": "SHAREHOLDERS", "top": "NL -12", "mid": "Shareholders", "items": []},
        {"key": "POLICYHOLDERS", "top": "NL -12A", "mid": "Policyholders", "items": []},
        {"key": "TOTAL", "top": "(Amount in Rs. Lakhs)", "mid": "Total", "items": []},
    ]
    group_lookup = {g["key"]: g for g in logical_groups}

    for ridx, meta in enumerate(fund_meta):
        # fund metadata rows are (row_index, lob_particulars, nl_code)
        # so group matching must use index 1, not the numeric row index at 0.
        lob = str(meta[1] if len(meta) > 1 else "").strip().upper()
        grp = group_lookup.get(lob)
        if grp is None:
            continue
        if qinfo_list and ridx < len(qinfo_list) and qinfo_list[ridx]:
            date_label = str(qinfo_list[ridx]).strip()
        else:
            date_label = result.get("current_date") if PERIOD_IS_CURRENT.get(ridx, False) else result.get("prev_date")
        grp["items"].append({"row_index": ridx, "date": date_label})

    if not any(g["items"] for g in logical_groups):
        logical_groups[0]["items"] = [{"row_index": 0, "date": result.get("current_date")}, {"row_index": 1, "date": result.get("prev_date")}]
        logical_groups[1]["items"] = [{"row_index": 2, "date": result.get("current_date")}, {"row_index": 3, "date": result.get("prev_date")}]
        logical_groups[2]["items"] = [{"row_index": 4, "date": result.get("current_date")}, {"row_index": 5, "date": result.get("prev_date")}]

    start_row = 4
    top_row = start_row
    mid_row = start_row + 1
    date_row = start_row + 2
    data_row = start_row + 3

    total_data_cols = sum(max(1, len(g["items"])) for g in logical_groups)

    # Blank block above Particulars
    _wc(ws, top_row, 1, None, _F_HDR, _AL_C, _HDR_FILL)
    _wc(ws, mid_row, 1, "Particulars", _F_HDR, _AL_C, _HDR_FILL)
    _wc(ws, date_row, 1, None, _F_SUB, _AL_C, _META_FILL)
    ws.merge_cells(start_row=mid_row, start_column=1, end_row=date_row, end_column=1)

    col = 2
    for grp in logical_groups:
        span = max(1, len(grp["items"]))

        if span > 1:
            ws.merge_cells(start_row=top_row, start_column=col, end_row=top_row, end_column=col + span - 1)
        _wc(ws, top_row, col, grp["top"], _F_HDR, _AL_C, _HDR_FILL)

        if span > 1:
            ws.merge_cells(start_row=mid_row, start_column=col, end_row=mid_row, end_column=col + span - 1)
        _wc(ws, mid_row, col, grp["mid"], _F_HDR, _AL_C, _HDR_FILL)

        for offset, item in enumerate(grp["items"]):
            _wc(ws, date_row, col + offset, item["date"], Font(bold=True, name="Aptos Narrow", size=10), _AL_C, _META_FILL)

        col += span

    current_sheet_row = data_row
    for kind, key, display in NL12_VERIFICATION_ROWS:
        if kind == "SECTION":
            end_col = 1 + total_data_cols
            ws.merge_cells(start_row=current_sheet_row, start_column=1, end_row=current_sheet_row, end_column=end_col)
            _wc(ws, current_sheet_row, 1, _nl12_display_label(key), Font(bold=True, size=11), _AL_L, _META_FILL)
            current_sheet_row += 1
            continue

        _wc(ws, current_sheet_row, 1, _nl12_display_label(display), _F_DATA, _AL_L, _DATA_FILL)
        col = 2
        for grp in logical_groups:
            for item in grp["items"]:
                ridx = item["row_index"]
                val = _nl12_metric_value_from_data(nl12_data, key, ridx)
                num_fmt = "#,##0.00" if isinstance(val, (int, float)) else None
                _wc(ws, current_sheet_row, col, val, _F_DATA, _AL_R if num_fmt else _AL_L, _DATA_FILL, num_fmt)
                col += 1
        current_sheet_row += 1

    # Cosmetics
    for c in range(1, 2 + total_data_cols):
        ws.column_dimensions[_col_letter(c)].width = 20 if c == 1 else 18
    for r in (top_row, mid_row, date_row):
        ws.row_dimensions[r].height = 34
    ws.freeze_panes = "B7"

def _write_nl12_meta_sheet(ws_meta, results, stats=None):
    """Write run metadata into the hidden/support _meta sheet."""
    stats = stats or {}
    meta_rows = [
        ["Key", "Value"],
        ["extraction_date", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["files_processed", stats.get("files_processed", len(results))],
        ["files_succeeded", stats.get("files_succeeded", len(results))],
        ["files_failed", stats.get("files_failed", 0)],
        ["sheet_name", "NL12_Consolidated"],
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

def build_consolidated_nl12_excel(results, stats=None):
    # Main sheet must keep the attached NL-12 wide styled look.
    if stats is None:
        stats = {}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL12_Consolidated"
    _write_nl12_header_rows(ws)
    next_row = 5
    for idx, r in enumerate(results):
        row_fill = _DATA_FILL if idx % 2 == 0 else _ALT_FILL
        next_row = _write_nl12_company_rows(
            ws, r["nl12_data"], r["company_name"], r["company_code"], r["quarter"],
            r["current_date"], r["prev_date"], r["year"], r["year_info"],
            r["sector"], r["industry_competitors"], r["gi_companies_type"], next_row, row_fill,
        )
    ws.freeze_panes = "A5"
    ws_vs = wb.create_sheet("Validation_Report")
    ws_vs.append(["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"])
    ws_vsum = wb.create_sheet("Validation_Summary")
    ws_vsum.append(["Company", "Quarter", "Year", "Files_Processed", "Total_Checks", "PASS", "SKIP", "WARN", "FAIL"])
    ws_vdet = wb.create_sheet("Validation_Detail")
    ws_vdet.append(["Company", "Quarter", "Year", "LOB", "Period", "Check_Name", "Status", "Expected", "Actual", "Delta", "Note"])
    for result in results:
        ws_ver = wb.create_sheet(title=_nl12_company_sheet_name(result))
        _write_nl12_verification_sheet(ws_ver, result)
    ws_meta = wb.create_sheet("_meta")
    _write_nl12_meta_sheet(ws_meta, results, stats)
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio

def build_single_nl12_excel(
    nl12_data, company_name, company_code, quarter,
    current_date, prev_date, year, year_info,
    sector, industry_competitors, gi_companies_type,
):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL12_Consolidated"
    _write_nl12_header_rows(ws)
    _write_nl12_company_rows(
        ws, nl12_data, company_name, company_code, quarter,
        current_date, prev_date, year, year_info, sector, industry_competitors, gi_companies_type,
        5, _DATA_FILL,
    )
    ws.freeze_panes = "A5"
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio

def _numbers_close(a, b, tol=0.05):
    na = _to_calc_number(a)
    nb = _to_calc_number(b)
    if na is None or nb is None:
        return True
    return abs(na - nb) <= tol

def _check_lt_total_identity(nl12_data, fr):
    lt = nl12_data["lt"][fr]
    expected = _sum_non_none([lt[0], lt[1], lt[2], lt[18], lt[22], lt[29], lt[30]])
    actual = lt[31]
    delta = None if expected is None or actual is None else abs((_to_calc_number(actual) or 0) - (_to_calc_number(expected) or 0))
    return expected, actual, delta

def _check_st_total_identity(nl12_data, fr):
    st = nl12_data["st"][fr]
    expected = _sum_non_none([st[0], st[1], st[2], st[20], st[24]])
    actual = st[30]
    delta = None if expected is None or actual is None else abs((_to_calc_number(actual) or 0) - (_to_calc_number(expected) or 0))
    return expected, actual, delta

def _check_grand_total_identity(nl12_data, fr):
    expected = _sum_non_none([nl12_data["lt"][fr][31], nl12_data["st"][fr][30]])
    actual = nl12_data["gt"][fr]
    delta = None if expected is None or actual is None else abs((_to_calc_number(actual) or 0) - (_to_calc_number(expected) or 0))
    return expected, actual, delta

def _check_lt_aggregate_identity(nl12_data, fr):
    expected = _sum_non_none([nl12_data["agg"][fr][1], nl12_data["agg"][fr][2]])
    actual = nl12_data["agg"][fr][0]
    delta = None if expected is None or actual is None else abs((_to_calc_number(actual) or 0) - (_to_calc_number(expected) or 0))
    return expected, actual, delta

def _check_st_aggregate_identity(nl12_data, fr):
    expected = _sum_non_none([nl12_data["agg"][fr][4], nl12_data["agg"][fr][5]])
    actual = nl12_data["agg"][fr][3]
    delta = None if expected is None or actual is None else abs((_to_calc_number(actual) or 0) - (_to_calc_number(expected) or 0))
    return expected, actual, delta

def _check_row_completeness(nl12_data, fr):
    return any(not _is_blank_val(v) for v in (nl12_data["lt"][fr][31], nl12_data["st"][fr][30], nl12_data["gt"][fr]))

def run_nl12_validations(results):
    rows = []
    for r in results:
        data = r["nl12_data"]
        year_token = _nl12_year_token(r.get("year"))
        row_count = min(len(data.get("lt", [])), len(data.get("st", [])), len(data.get("gt", [])), len(data.get("agg", [])))
        for fr in range(row_count):
            lob = NL12_ROW_META_BY_INDEX.get(fr, ("ROW", f"row_{fr}", ""))[1].lower()
            period = "current" if fr in (0, 2, 4, 6) else "prior"
            checks = [
                ("LT_TOTAL_IDENTITY", _check_lt_total_identity, "FAIL"),
                ("ST_TOTAL_IDENTITY", _check_st_total_identity, "FAIL"),
                ("GRAND_TOTAL_IDENTITY", _check_grand_total_identity, "FAIL"),
                ("LT_AGGREGATE_IDENTITY", _check_lt_aggregate_identity, "WARN"),
                ("ST_AGGREGATE_IDENTITY", _check_st_aggregate_identity, "WARN"),
            ]
            for check_name, func, fail_status in checks:
                expected, actual, delta = func(data, fr)
                if expected is None and actual is None:
                    status = "SKIP"
                else:
                    status = "PASS" if _numbers_close(expected, actual) else fail_status
                rows.append({
                    "company": r["company_name"],
                    "quarter": r["quarter"],
                    "year": year_token,
                    "lob": lob,
                    "period": period,
                    "check_name": check_name,
                    "status": status,
                    "expected": expected,
                    "actual": actual,
                    "delta": delta,
                    "note": None,
                    "source_file": Path(r.get("source_pdf") or r.get("filename") or "").name,
                })
            complete = _check_row_completeness(data, fr)
            rows.append({
                "company": r["company_name"],
                "quarter": r["quarter"],
                "year": year_token,
                "lob": lob,
                "period": period,
                "check_name": "ROW_COMPLETENESS",
                "status": "PASS" if complete else "WARN",
                "expected": "one of LT total / ST total / GT should be present",
                "actual": "present" if complete else "blank",
                "delta": None,
                "note": None if complete else "All top totals blank",
                "source_file": Path(r.get("source_pdf") or r.get("filename") or "").name,
            })
    return rows

def write_nl12_validation_report_csv(validation_rows, report_csv_path):
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(validation_rows)

def write_nl12_validation_report_sheet(report_csv_path: str, master_path: str):
    import pandas as pd
    df = pd.read_csv(report_csv_path)
    with pd.ExcelWriter(master_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        df.to_excel(writer, sheet_name="Validation_Report", index=False)
    wb = openpyxl.load_workbook(master_path)
    ws = wb["Validation_Report"]
    _style_validation_sheet(ws)
    wb.save(master_path)

def write_nl12_validation_summary_sheet(report_csv_path: str, master_path: str, stats=None):
    import pandas as pd
    df = pd.read_csv(report_csv_path)
    if df.empty:
        summary = pd.DataFrame(columns=["Company", "Quarter", "Year", "Files_Processed", "Total_Checks", "PASS", "SKIP", "WARN", "FAIL"])
    else:
        summary = df.pivot_table(index=["company", "quarter", "year"], columns="status", aggfunc="size", fill_value=0).reset_index()
        for col in ["PASS", "SKIP", "WARN", "FAIL"]:
            if col not in summary.columns:
                summary[col] = 0
        summary["Files_Processed"] = 1
        summary["Total_Checks"] = summary[["PASS", "SKIP", "WARN", "FAIL"]].sum(axis=1)
        summary = summary.rename(columns={"company": "Company", "quarter": "Quarter", "year": "Year"})
        summary = summary[["Company", "Quarter", "Year", "Files_Processed", "Total_Checks", "PASS", "SKIP", "WARN", "FAIL"]]
    with pd.ExcelWriter(master_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        summary.to_excel(writer, sheet_name="Validation_Summary", index=False)
    wb = openpyxl.load_workbook(master_path)
    ws = wb["Validation_Summary"]
    _style_validation_sheet(ws)
    wb.save(master_path)

def write_nl12_validation_detail_sheet(report_csv_path: str, master_path: str):
    import pandas as pd
    df = pd.read_csv(report_csv_path)
    cols_map = {
        "company": "Company", "quarter": "Quarter", "year": "Year",
        "lob": "LOB", "period": "Period", "check_name": "Check_Name",
        "status": "Status", "expected": "Expected", "actual": "Actual",
        "delta": "Delta", "note": "Note"
    }
    detail = df[df["status"].isin(["FAIL", "WARN"])].copy()
    if detail.empty:
        detail = pd.DataFrame(columns=list(cols_map.values()))
    else:
        detail = detail.rename(columns=cols_map)[list(cols_map.values())]
        detail = detail.sort_values(by=["Company", "Status", "Check_Name", "LOB", "Period"], ascending=[True, True, True, True, True]).reset_index(drop=True)
    with pd.ExcelWriter(master_path, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        detail.to_excel(writer, sheet_name="Validation_Detail", index=False)
    wb = openpyxl.load_workbook(master_path)
    ws = wb["Validation_Detail"]
    _style_validation_sheet(ws)
    status_col = 7
    for row_idx in range(2, ws.max_row + 1):
        sev = str(ws.cell(row=row_idx, column=status_col).value or "").upper()
        fill = _NL12_VALIDATION_FILL.get(sev)
        if fill:
            for col_idx in range(1, ws.max_column + 1):
                ws.cell(row=row_idx, column=col_idx).fill = fill
    wb.save(master_path)

def append_nl12_validation_sheets_from_csv(workbook_path, report_csv_path, stats=None):
    write_nl12_validation_report_sheet(report_csv_path, workbook_path)
    write_nl12_validation_summary_sheet(report_csv_path, workbook_path, stats=stats)
    write_nl12_validation_detail_sheet(report_csv_path, workbook_path)

def _read_master_workbook_as_results(workbook_path: str):
    # Read the wide attached-NL12-style sheet dynamically.
    wb = openpyxl.load_workbook(workbook_path, data_only=True)
    sheet = None
    for name in wb.sheetnames:
        if name not in {"Validation_Report", "Validation_Summary", "Validation_Detail", "_meta"}:
            sheet = wb[name]
            break
    if sheet is None:
        return []
    if sheet.max_row < 5:
        return []
    results = []
    row = 5
    while row <= sheet.max_row:
        company_name = sheet.cell(row=row, column=2).value
        if company_name is None:
            row += 1
            continue
        company_code = sheet.cell(row=row, column=3).value
        quarter = sheet.cell(row=row, column=5).value
        year_val = sheet.cell(row=row, column=7).value
        sector = sheet.cell(row=row, column=9).value
        industry_competitors = sheet.cell(row=row, column=10).value
        gi_companies_type = sheet.cell(row=row, column=11).value
        block_rows = []
        r = row
        while r <= sheet.max_row and sheet.cell(row=r, column=2).value == company_name and sheet.cell(row=r, column=5).value == quarter:
            block_rows.append(r)
            r += 1
        row_count = len(block_rows)
        data = _empty_nl12_data_zuno() if row_count == 9 else _empty_nl12_data()
        qinfo_list = []
        for idx, rr in enumerate(block_rows[:len(data["lt"])]):
            qinfo_list.append(sheet.cell(row=rr, column=6).value)
            for excel_col, lt_idx, _, _, _ in LT_COL_DEFS:
                data["lt"][idx][lt_idx] = sheet.cell(row=rr, column=excel_col).value
            for excel_col, st_idx, _, _, _ in ST_COL_DEFS:
                data["st"][idx][st_idx] = sheet.cell(row=rr, column=excel_col).value
            data["gt"][idx] = sheet.cell(row=rr, column=75).value
            for excel_col, agg_idx, _, _, _ in AGG_COL_DEFS:
                data["agg"][idx][agg_idx] = sheet.cell(row=rr, column=excel_col).value
        if "__quarter_info_list__" in data:
            qfilled = qinfo_list + [None] * max(0, len(data["__quarter_info_list__"]) - len(qinfo_list))
            data["__quarter_info_list__"] = qfilled
        year_base = int(year_val) if str(year_val).isdigit() else 2025
        current_date = build_quarter_info_date(quarter, year_base)
        prev_date = build_prev_quarter_info_date(quarter, year_base)
        company_key = None
        for k, v in COMPANY_MAP.items():
            if v[0] == company_name or v[1] == company_code:
                company_key = _canonical_company_key(k)
                break
        results.append({
            "filename": f"{company_name}_{quarter}_{year_val}.pdf",
            "source_pdf": f"{company_name}_{quarter}_{year_val}.pdf",
            "nl12_data": data,
            "company_name": company_name,
            "company_code": company_code,
            "company_key": company_key or "",
            "quarter": quarter,
            "current_date": current_date,
            "prev_date": prev_date,
            "year": year_base,
            "year_info": "Current Year",
            "sector": sector,
            "industry_competitors": industry_competitors,
            "gi_companies_type": gi_companies_type,
        })
        row = r
    return results

def generate_nl12_validation_artifacts_from_workbook(workbook_path: str, report_csv_path: str | None = None):
    results = _read_master_workbook_as_results(workbook_path)
    if report_csv_path is None:
        report_csv_path = str(Path(workbook_path).with_name("validation_report.csv"))
    validation_rows = run_nl12_validations(results)
    write_nl12_validation_report_csv(validation_rows, report_csv_path)
    stats = {"files_processed": len(results), "files_succeeded": len(results), "files_failed": 0}
    append_nl12_validation_sheets_from_csv(workbook_path, report_csv_path, stats=stats)
    return {
        "status": "OK",
        "workbook": workbook_path,
        "validation_report_path": report_csv_path,
        "validation_row_count": len(validation_rows),
        "has_validation_report": True,
        "has_validation_summary": True,
        "has_validation_detail": True,
        "companies_parsed": len(results),
    }

def run_nl12_self_tests():
    d = _empty_nl12_data()
    for fr in range(NUM_FUND_ROWS):
        d["lt"][fr][0] = 10
        d["lt"][fr][1] = 5
        d["lt"][fr][2] = 20
        d["lt"][fr][18] = 7
        d["lt"][fr][22] = 8
        d["lt"][fr][29] = 2
        d["lt"][fr][30] = 3
        d["lt"][fr][31] = 55
        d["st"][fr][0] = 7
        d["st"][fr][1] = 8
        d["st"][fr][2] = 9
        d["st"][fr][20] = 6
        d["st"][fr][24] = 5
        d["st"][fr][30] = 35
        d["gt"][fr] = 90
        d["agg"][fr][1] = 100
        d["agg"][fr][2] = 50
        d["agg"][fr][0] = 150
        d["agg"][fr][4] = 60
        d["agg"][fr][5] = 30
        d["agg"][fr][3] = 90
    results = [{
        "filename": "dummy.pdf",
        "source_pdf": "dummy.pdf",
        "company_name": "Dummy Insurance",
        "company_code": "00-DUMMY",
        "company_key": "dummy",
        "quarter": "Q3",
        "current_date": build_quarter_info_date("Q3", 2025),
        "prev_date": build_prev_quarter_info_date("Q3", 2025),
        "year": 2025,
        "year_info": "Current Year",
        "sector": "Private Sector Insurers",
        "industry_competitors": "Others",
        "gi_companies_type": "GI Company",
        "nl12_data": d,
    }]
    rows = run_nl12_validations(results)
    assert rows
    assert sum(1 for r in rows if r["status"] == "FAIL") == 0
    bio = build_consolidated_nl12_excel(results, stats={"files_processed": 1, "files_succeeded": 1, "files_failed": 0})
    tmp = Path("_nl12_test_master.xlsx")
    tmp.write_bytes(bio.getvalue())
    rep = Path("_nl12_test_validation.csv")
    try:
        write_nl12_validation_report_csv(rows, str(rep))
        append_nl12_validation_sheets_from_csv(str(tmp), str(rep), stats={"files_processed": 1})
        wb = openpyxl.load_workbook(tmp)
        for s in ["NL12_Consolidated", "Validation_Report", "Validation_Summary", "Validation_Detail", "DummyInsurance_Q3_202526", "_meta"]:
            assert s in wb.sheetnames
    finally:
        try:
            if tmp.exists():
                tmp.unlink()
            if rep.exists():
                rep.unlink()
        except Exception:
            pass
    return {"status": "PASS", "tests": 8, "validation_rows": len(rows)}

def terminal_main():
    print(json.dumps(run_nl12_terminal_e2e(show_progress=True), indent=2))

if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] in {"scan", "extract", "validate", "test", "reaggregate", "run", "init-config"}:
        cli_main()
    else:
        terminal_main()
