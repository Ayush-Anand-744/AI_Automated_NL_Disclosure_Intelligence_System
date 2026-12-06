import csv

try:
    import streamlit as st
except Exception:
    st = None
import pandas as pd
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import io
import re
import zipfile
import os
import glob
import datetime
from pathlib import Path

# ══════════════════════════════════════════════════════════════════
#  CONFIGURATION — SET YOUR PDF INPUT FOLDER HERE
# ══════════════════════════════════════════════════════════════════

PDF_INPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-37\2025-2026_Q3"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"

# ══════════════════════════════════════════════════════════════════
#  COMPANY METADATA MAPPING
# ══════════════════════════════════════════════════════════════════

COMPANY_MAP = {
    "bajaj":           ("BGIL",             "00-BGIL",             "Private Sector Insurers",  "BGIL",                  "GI Company"),
    "bgil":            ("BGIL",             "00-BGIL",             "Private Sector Insurers",  "BGIL",                  "GI Company"),
    "icici":           ("ICICILombard",      "01-ICICILombard",     "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "lombard":         ("ICICILombard",      "01-ICICILombard",     "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "icicilombard":    ("ICICILombard",      "01-ICICILombard",     "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tata":            ("TATAAIG",           "02-TATAAIG",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tataaig":         ("TATAAIG",           "02-TATAAIG",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tata aig":        ("TATAAIG",           "02-TATAAIG",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfc":            ("HDFCERGO",          "03-HDFCERGO",         "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfcergo":        ("HDFCERGO",          "03-HDFCERGO",         "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfc ergo":       ("HDFCERGO",          "03-HDFCERGO",         "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "digit":           ("GODIGIT",           "04-GODIGIT",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "godigit":         ("GODIGIT",           "04-GODIGIT",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "go digit":        ("GODIGIT",           "04-GODIGIT",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbi":             ("SBI",               "05-SBI",              "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbigeneral":      ("SBI",               "05-SBI",              "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbi general":     ("SBI",               "05-SBI",              "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "star":            ("STAR",              "06-STAR",             "SAHI",                     "Others",                "Others"),
    "starhealth":      ("STAR",              "06-STAR",             "SAHI",                     "Others",                "Others"),
    "star health":     ("STAR",              "06-STAR",             "SAHI",                     "Others",                "Others"),
    "generali":        ("GeneraliCentral",   "07-GenraliCentral",   "Private Sector Insurers",  "Others",                "GI Company"),
    "generalicantal":  ("GeneraliCentral",   "07-GenraliCentral",   "Private Sector Insurers",  "Others",                "GI Company"),
    "generalicenter":  ("GeneraliCentral",   "07-GenraliCentral",   "Private Sector Insurers",  "Others",                "GI Company"),
    "newindia":        ("NEWINDIA",          "08-NEWINDIA",         "Public Sector Insurers",   "Others",                "GI Company"),
    "new india":       ("NEWINDIA",          "08-NEWINDIA",         "Public Sector Insurers",   "Others",                "GI Company"),
    "niac":            ("NEWINDIA",          "08-NEWINDIA",         "Public Sector Insurers",   "Others",                "GI Company"),
    "oriental":        ("ORIENTAL",          "09-ORIENTAL",         "Public Sector Insurers",   "Others",                "GI Company"),
    "indusind":        ("INDUSIND",          "10-INDUSIND",         "Private Sector Insurers",  "Others",                "GI Company"),
    "induslnd":        ("INDUSIND",          "10-INDUSIND",         "Private Sector Insurers",  "Others",                "GI Company"),
    "nic":             ("NIC",               "11-NIC",              "Public Sector Insurers",   "Others",                "GI Company"),
    "national":        ("NIC",               "11-NIC",              "Public Sector Insurers",   "Others",                "GI Company"),
    "unitedindia":     ("UNITEDINDIA",       "12-UNITEDINDIA",      "Public Sector Insurers",   "Others",                "GI Company"),
    "united india":    ("UNITEDINDIA",       "12-UNITEDINDIA",      "Public Sector Insurers",   "Others",                "GI Company"),
    "care":            ("CARE_HEALTH",       "13-CARE_HEALTH",      "SAHI",                     "Others",                "Others"),
    "carehealth":      ("CARE_HEALTH",       "13-CARE_HEALTH",      "SAHI",                     "Others",                "Others"),
    "care health":     ("CARE_HEALTH",       "13-CARE_HEALTH",      "SAHI",                     "Others",                "Others"),
    "chola":           ("CHOLA_MS",          "14-CHOLA_MS",         "Private Sector Insurers",  "Others",                "GI Company"),
    "cholams":         ("CHOLA_MS",          "14-CHOLA_MS",         "Private Sector Insurers",  "Others",                "GI Company"),
    "cholamandalam":   ("CHOLA_MS",          "14-CHOLA_MS",         "Private Sector Insurers",  "Others",                "GI Company"),
    "nivabupa":        ("NIVABUPA",          "15-NIVABUPA",         "SAHI",                     "Others",                "Others"),
    "niva":            ("NIVABUPA",          "15-NIVABUPA",         "SAHI",                     "Others",                "Others"),
    "niva bupa":       ("NIVABUPA",          "15-NIVABUPA",         "SAHI",                     "Others",                "Others"),
    "iffco":           ("IFFCOTokio",        "16-IFFCOTokio",       "Private Sector Insurers",  "Others",                "GI Company"),
    "iffcotokio":      ("IFFCOTokio",        "16-IFFCOTokio",       "Private Sector Insurers",  "Others",                "GI Company"),
    "iffco tokio":     ("IFFCOTokio",        "16-IFFCOTokio",       "Private Sector Insurers",  "Others",                "GI Company"),
    "aditya":          ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",     "SAHI",                     "Others",                "Others"),
    "adityabirla":     ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",     "SAHI",                     "Others",                "Others"),
    "aditya birla":    ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",     "SAHI",                     "Others",                "Others"),
    "abhi":            ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",     "SAHI",                     "Others",                "Others"),
    "universal":       ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",  "Private Sector Insurers",  "Others",                "GI Company"),
    "universalsompo":  ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",  "Private Sector Insurers",  "Others",                "GI Company"),
    "universal sompo": ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",  "Private Sector Insurers",  "Others",                "GI Company"),
    "royal":           ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",   "Private Sector Insurers",  "Others",                "GI Company"),
    "royalsundaram":   ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",   "Private Sector Insurers",  "Others",                "GI Company"),
    "royal sundaram":  ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",   "Private Sector Insurers",  "Others",                "GI Company"),
    "magma":           ("MAGMA_HDI",         "20-MAGMA_HDI",        "Private Sector Insurers",  "Others",                "GI Company"),
    "magmahdi":        ("MAGMA_HDI",         "20-MAGMA_HDI",        "Private Sector Insurers",  "Others",                "GI Company"),
    "magma hdi":       ("MAGMA_HDI",         "20-MAGMA_HDI",        "Private Sector Insurers",  "Others",                "GI Company"),
    "liberty":         ("LIBERTY",           "21-LIBERTY",          "Private Sector Insurers",  "Others",                "GI Company"),
    "manipal":         ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",    "SAHI",                     "Others",                "Others"),
    "manipalcigna":    ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",    "SAHI",                     "Others",                "Others"),
    "manipal cigna":   ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",    "SAHI",                     "Others",                "Others"),
    "kotak":           ("KOTAK",             "23-KOTAK",            "Private Sector Insurers",  "Others",                "GI Company"),
    "zuno":            ("ZUNO",              "24-ZUNO",             "Private Sector Insurers",  "Others",                "GI Company"),
    "raheja":          ("RAHEJA_QBE",        "25-RAHEJA_QBE",       "Private Sector Insurers",  "Others",                "GI Company"),
    "rahejaqbe":       ("RAHEJA_QBE",        "25-RAHEJA_QBE",       "Private Sector Insurers",  "Others",                "GI Company"),
    "raheja qbe":      ("RAHEJA_QBE",        "25-RAHEJA_QBE",       "Private Sector Insurers",  "Others",                "GI Company"),
    "aic":             ("AIC",               "26-AIC",              "Specialized Insurers",     "Others",                "Others"),
    "kshema":          ("KSHEMA",            "27-KSHEMA",           "Private Sector Insurers",  "Others",                "GI Company"),
    "shriram":         ("SHRIRAM",           "28-SHRIRAM",          "Private Sector Insurers",  "Others",                "GI Company"),
    "acko":            ("ACKO",              "29-ACKO",             "Private Sector Insurers",  "Others",                "GI Company"),
    "ecgc":            ("ECGC",              "30-ECGC",             "Specialized Insurers",     "Others",                "Others"),
    "future":          ("FUTURE_GENERALI",   "31-FUTURE_GENERALI",  "Private Sector Insurers",  "Others",                "GI Company"),
    "futuregenerali":  ("FUTURE_GENERALI",   "31-FUTURE_GENERALI",  "Private Sector Insurers",  "Others",                "GI Company"),
    "reliance":        ("RELIANCE",          "32-RELIANCE",         "Private Sector Insurers",  "Others",                "GI Company"),
    "galaxy":          ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",    "SAHI",                     "Others",                "Others"),
    "galaxy health":   ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",    "SAHI",                     "Others",                "Others"),
    "galaxy_health":   ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",    "SAHI",                     "Others",                "Others"),
    "narayana":        ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",  "SAHI",                     "Others",                "Others"),
    "narayana health": ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",  "SAHI",                     "Others",                "Others"),
    "narayana_health": ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",  "SAHI",                     "Others",                "Others"),
    "navi":            ("NAVI",              "31-NAVI",             "Private Sector Insurers",  "Others",                "GI Company"),  # ← ADDED
}

COMPANY_DISPLAY_NAMES = [
    "Bajaj (BGIL)", "ICICI Lombard", "TATA AIG", "HDFC ERGO", "GO DIGIT",
    "SBI General", "Star Health", "Generali Central", "New India Assurance",
    "Oriental Insurance", "IndusInd", "NIC (National Insurance)", "United India",
    "Care Health", "Chola MS", "Niva Bupa", "IFFCO Tokio", "Aditya Birla Health",
    "Universal Sompo", "Royal Sundaram", "Magma HDI", "Liberty General",
    "Manipal Cigna", "Kotak General", "Zuno", "Raheja QBE", "AIC",
    "Kshema", "Shriram General", "Acko", "ECGC", "Future Generali", "Reliance General",
    "Galaxy Health", "Narayana Health",
    "Navi",  # ← ADDED
]

DISPLAY_TO_KEY = {
    "Bajaj (BGIL)":            "bajaj",       "ICICI Lombard":          "icici",
    "TATA AIG":                "tata",        "HDFC ERGO":              "hdfc",
    "GO DIGIT":                "digit",       "SBI General":            "sbi",
    "Star Health":             "star",        "Generali Central":       "generali",
    "New India Assurance":     "newindia",    "Oriental Insurance":     "oriental",
    "IndusInd":                "indusind",    "NIC (National Insurance)":"nic",
    "United India":            "unitedindia", "Care Health":            "care",
    "Chola MS":                "chola",       "Niva Bupa":              "nivabupa",
    "IFFCO Tokio":             "iffco",       "Aditya Birla Health":    "aditya",
    "Universal Sompo":         "universal",   "Royal Sundaram":         "royal",
    "Magma HDI":               "magma",       "Liberty General":        "liberty",
    "Manipal Cigna":           "manipal",     "Kotak General":          "kotak",
    "Zuno":                    "zuno",        "Raheja QBE":             "raheja",
    "AIC":                     "aic",         "Kshema":                 "kshema",
    "Shriram General":         "shriram",     "Acko":                   "acko",
    "ECGC":                    "ecgc",        "Future Generali":        "future",
    "Reliance General":        "reliance",
    "Galaxy Health":           "galaxy",      "Narayana Health":        "narayana",
    "Navi":                    "navi",        # ← ADDED
}

PDF_TEXT_KEYWORDS = {
    "bajaj allianz":      "bajaj",
    "bajaj":              "bajaj",
    "bgil":               "bgil",
    "icici lombard":      "icici",
    "tata aig":           "tata",
    "hdfc ergo":          "hdfc",
    "go digit":           "digit",
    "godigit":            "digit",
    "sbi general":        "sbi",
    "star health":        "star",
    "future generali":    "future",
    "generali":           "generali",
    "new india":          "newindia",
    "oriental":           "oriental",
    "indusind":           "indusind",
    "national insurance": "nic",
    "united india":       "unitedindia",
    "care health":        "care",
    "cholamandalam":      "chola",
    "chola ms":           "chola",
    "niva bupa":          "nivabupa",
    "iffco tokio":        "iffco",
    "aditya birla":       "aditya",
    "universal sompo":    "universal",
    "royal sundaram":     "royal",
    "magma hdi":          "magma",
    "liberty":            "liberty",
    "manipal cigna":      "manipal",
    "kotak":              "kotak",
    "zuno":               "zuno",
    "raheja qbe":         "raheja",
    "raheja":             "raheja",
    "kshema":             "kshema",
    "shriram":            "shriram",
    "acko":               "acko",
    "ecgc":               "ecgc",
    "reliance":           "reliance",
    "galaxy health":      "galaxy",
    "galaxy":             "galaxy",
    "narayana health":    "narayana",
    "narayana":           "narayana",
    "agricultural insurance company": "aic",
    "agriculture insurance":          "aic",
    "navi":                           "navi",  # ← ADDED
}


def _canonical_company_key(key: str | None) -> str | None:
    if not key:
        return None

    k = str(key).strip().lower()
    if not k:
        return None

    canonical_values = set(DISPLAY_TO_KEY.values())
    if k in canonical_values:
        return k

    if k in COMPANY_MAP:
        code = COMPANY_MAP[k][1]
        for cand in canonical_values:
            if cand in COMPANY_MAP and COMPANY_MAP[cand][1] == code:
                return cand

    return k

# ══════════════════════════════════════════════════════════════════
#  SEGMENT / LOB CONSTANTS — NEW FORMAT (15 LOBs, 31 columns)
# ══════════════════════════════════════════════════════════════════

SEGMENT_COLUMNS = [
    "Fire", "Marine Cargo", "Marine Hull",
    "Motor OD", "Motor TP",
    "Health", "Personal Accident", "Travel",
    "Workmen's Compensation/ Employer's Liability",
    "Public/ Product Liability",
    "Engineering", "Aviation", "Credit Insurance",
    "Crop Insurance", "Others", "Miscellaneous",
]

SEGMENT_ALIASES = {
    "Others": [
        "others", "other segments", "other segment", "23-other_segments",
        "other - segments", "others segment",
    ],
    "Miscellaneous": [
        "miscellaneous", "misc", "misc.", "miscellanous", "miscelleneous",
        "miscellenous", "miscellaneou", "miscellaneaous", "miscellaneous.",
        "22-miscellaneous_segment", "miscellaneous segment",
        "miscellanu", "miscellaneo", "miscellanes", "miscl", "miscll",
        "miscel", "miscelln", "miscellan", "miscellany",
        "other miscellaneous", "misc segment", "miscellaneous (22)",
    ],
    "Workmen's Compensation/ Employer's Liability": [
        "workmen s compensation employer s liability",
        "workmens compensation employers liability",
        "workmen compensation employer liability",
        "wc el", "wc/el", "workmen's comp", "employer's liability",
        "13-wc", "wc", "workmen compensation", "workers compensation",
    ],
    "Public/ Product Liability": [
        "public product liability", "public/product liability",
        "public liability", "product liability", "14-public_product_liability",
        "public product liab",
    ],
    "Marine Cargo": ["marine cargo", "cargo", "09-marine_cargo", "marine - cargo"],
    "Marine Hull":  ["marine hull", "hull", "10-marine_hull", "marine - hull"],
    "Motor OD":     ["motor od", "own damage", "od", "01-motor_od", "motor own damage"],
    "Motor TP":     ["motor tp", "third party", "tp", "02-motor_tp", "motor third party"],
    "Personal Accident": [
        "personal accident", "pa", "personal acc", "personal acciden",
        "05-personal_accident", "personal accident insurance",
    ],
    "Crop Insurance": [
        "crop insurance", "crop", "agriculture", "crop/weather",
        "21-crop_insurance", "crop & weather", "crop weather",
    ],
    "Credit Insurance": [
        "credit insurance", "credit", "17-credit_insurance", "credit ins",
        "trade credit",
    ],
    "Health":      ["health", "04-health", "health insurance"],
    "Fire":        ["fire", "08-fire", "fire insurance"],
    "Engineering": ["engineering", "12-engineering", "engineering insurance"],
    "Aviation":    ["aviation", "16-aviation", "aviation insurance"],
    "Travel":      ["travel", "travel insurance", "06-travel_insurance"],
}

LOB_VALIDATOR_KEYWORDS = {
    "fire", "marine", "motor", "health", "crop", "aviation",
    "engineering", "travel", "credit", "miscellaneous",
}

NEW_CLAIM_COL_DEFS = [
    (13,  0,  "Claims O/S at the beginning of the period",    None),
    (14,  1,  "Claims reported during the period",            None),
    (15,  2,  "Claims reported during the period",            "(a) Booked During the period"),
    (16,  3,  "Claims reported during the period",            "(b) Reopened during the Period"),
    (17,  4,  "Claims reported during the period",            "(c) Other Adjustment (to be specified)"),
    (18,  5,  "Claims Settled during the period",             None),
    (19,  6,  "Claims Settled during the period",             "(a) paid during the period\n_____"),
    (20,  7,  "Claims Settled during the period",             "(b) Other Adjustment ( to be specified)\n(i)_Partial Payments\n(ii)_______"),
    (21,  8,  "Claims Repudiated during the period",          None),
    (22,  9,  "Claims Repudiated during the period",          "Claims Repudiated during the period"),
    (23, 10,  "Claims Repudiated during the period",          "Repudation"),
    (24, 11,  "Claims Repudiated during the period",          "Other Adjustment ( to be specified)\n(i) Other than Repudiated Claims\n(ii) Closure"),
    (25, 12,  "Claims Repudiated during the period",          "Claims Closed / Closure"),
    (26, 13,  "Unclaimed (Pending claims which are\ntransferred to Unclaimed A/c. after the\nmandatory period as prescribed by the\nAuthority)", None),
    (27, 14,  "Claims O/S at End of the period",              None),
    (28, 15,  "Claims O/S at End of the period",              "Less than 3months"),
    (29, 16,  "Claims O/S at End of the period",              "3 months to 6 months"),
    (30, 17,  "Claims O/S at End of the period",              "6months to 1 year"),
    (31, 18,  "Claims O/S at End of the period",              "1year and above"),
]

NUM_DATA_ROWS = 19

ERIDX_TO_EXCEL_TITLE: dict[int, str] = {}
for _col_num, _er_idx, _r1, _r2 in NEW_CLAIM_COL_DEFS:
    ERIDX_TO_EXCEL_TITLE[_er_idx] = (_r2 if _r2 else _r1) or ""

SECTIONS = [
    {"parent": 0,  "slots": [0]},
    {"parent": 1,  "slots": [1, 2, 3, 4]},
    {"parent": 5,  "slots": [5, 6, 7]},
    {"parent": 8,  "slots": [8, 9, 10, 11, 12]},
    {"parent": 13, "slots": [13]},
    {"parent": 14, "slots": [14, 15, 16, 17, 18]},
]

ERIDX_TO_SECTION: dict[int, dict] = {}
for _sec in SECTIONS:
    for _slot in _sec["slots"]:
        ERIDX_TO_SECTION[_slot] = _sec

COMPANY_ERIDX_REMAP: dict[str, dict] = {
    "aic": {"count": {11: 15, 12: 16, 13: 17, 14: 18}, "amount": {11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "acko": {"count": {10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "aditya": {"count": {7: 8, 8: 11, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    # CARE_HEALTH: amount-table labels map to parent rows in source; remap to final output slots.
    "care": {"count": {12: 15}, "amount": {9: 8, 14: 15}, "blank": set()},
    "chola": {"count": {9: 10, 10: 12, 12: 13, 13: 14, 14: 15, 15: 16, 16: 17, 17: 18}, "amount": {9: 10, 10: 12, 12: 13, 13: 14, 14: 15, 15: 16, 16: 17, 17: 18}, "blank": {9}},
    "ecgc": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "iffco": {"count": {9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "liberty": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "magma": {"count": {11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "amount": {11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "blank": set()},
    "manipal": {"count": {7: 8, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "nivabupa": {"count": {11: 14, 12: 15}, "amount": {9: 11, 11: 14, 12: 15}, "blank": set()},
    "shriram": {"count": {11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "amount": {11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "blank": set()},
    "bajaj": {"count": {10: 11, 13: 15, 14: 16, 15: 17, 16: 18}, "amount": {10: 11, 13: 15, 14: 16, 15: 17, 16: 18}, "blank": set()},
    "bgil": {"count": {10: 11, 13: 15, 14: 16, 15: 17, 16: 18}, "amount": {10: 11, 13: 15, 14: 16, 15: 17, 16: 18}, "blank": set()},
    "hdfc": {"count": {9: 11, 10: 13, 11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "amount": {9: 11, 10: 13, 11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "blank": set()},
    "hdfcergo": {"count": {9: 11, 10: 13, 11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "amount": {9: 11, 10: 13, 11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "blank": set()},
    "kotak": {"count": {11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "amount": {10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "kshema": {"count": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "oriental": {"count": {3: 2, 4: 3, 6: 5, 11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "amount": {3: 2, 4: 3, 6: 5, 11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "blank": {6, 7, 9, 10, 11, 12, 13}},
    "raheja": {"count": {6: 5, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {6: 5, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "rahejaqbe": {"count": {6: 5, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {6: 5, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "royal": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": {6, 7}},
    "royalsundaram": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": {6, 7}},
    "sbi": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "sbigeneral": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "tata": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "tataaig": {"count": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 9: 13, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "universal": {"count": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "universalsompo": {"count": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "star": {"count": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "starhealth": {"count": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    "star health": {"count": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    # UNITEDINDIA: requested output-column shifts (T->U, U->X, X..AA->AB..AE).
    "unitedindia": {"count": {7: 8, 8: 11, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {7: 8, 8: 11, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    # INDUSIND: amount-table shifts (U->V, V->X, W..AB->Z..AE).
    "indusind": {"count": {}, "amount": {8: 9, 9: 11, 10: 13, 11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "blank": set()},
    "zuno": {"count": {10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "amount": {10: 14, 11: 15, 12: 16, 13: 17, 14: 18}, "blank": set()},
    # GODIGIT: extraction is handled in dedicated branch; keep remap neutral to avoid global misplacement.
    "digit": {"count": {}, "amount": {}, "blank": set()},
    "godigit": {"count": {}, "amount": {}, "blank": set()},
    # NAVI: "Sl. No." header causes label column to be misidentified as serial-number column,
    # so all rows fall to sequential fallback. Three blank rows (c-Other-Adj, b-Other-Adj,
    # Unclaimed) consume er_idx slots 4, 7, 10, pushing Claims O/S at End from its correct
    # position (14-18) down to (11-15). This remap corrects that 3-slot shift.
    "navi": {"count": {11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "amount": {11: 14, 12: 15, 13: 16, 14: 17, 15: 18}, "blank": set()},
}

_REMAP_ALIASES = {
    "tata aig": "tata", "hdfc ergo": "hdfcergo", "go digit": "digit", "godigit": "digit",
    "sbi general": "sbigeneral", "star health": "star", "starhealth": "star",
    "niva bupa": "nivabupa", "niva": "nivabupa", "iffco tokio": "iffco", "iffcotokio": "iffco",
    "aditya birla": "aditya", "adityabirla": "aditya", "abhi": "aditya",
    "universal sompo": "universal", "royal sundaram": "royal", "magma hdi": "magma",
    "magmahdi": "magma", "manipal cigna": "manipal", "manipalcigna": "manipal",
    "raheja qbe": "raheja", "cholams": "chola", "chola ms": "chola",
    "care health": "care", "carehealth": "care", "induslnd": "indusind",
    "liberty": "liberty", "lombard": "icici", "icicilombard": "icici",
    "icici lombard": "icici", "bgil": "bajaj",
}
for _alias, _canonical in _REMAP_ALIASES.items():
    if _canonical in COMPANY_ERIDX_REMAP and _alias not in COMPANY_ERIDX_REMAP:
        COMPANY_ERIDX_REMAP[_alias] = COMPANY_ERIDX_REMAP[_canonical]


def apply_eridx_remap(df: pd.DataFrame, remap: dict, blank_slots: set) -> pd.DataFrame:
    if not remap:
        return df
    new_df = df.copy()
    src_vals: dict[int, dict] = {}
    for src, dst in remap.items():
        row_data = {}
        for seg in SEGMENT_COLUMNS:
            if seg in new_df.columns and src < len(new_df):
                row_data[seg] = new_df.iloc[src][seg]
        src_vals[src] = row_data

    dst_set = set(remap.values())
    for src in remap:
        if src not in dst_set:
            for seg in SEGMENT_COLUMNS:
                if seg in new_df.columns and src < len(new_df):
                    new_df.at[src, seg] = None

    for src, dst in remap.items():
        for seg in SEGMENT_COLUMNS:
            if seg in new_df.columns and dst < len(new_df):
                new_df.at[dst, seg] = src_vals[src].get(seg)

    for slot in blank_slots:
        if slot < len(new_df):
            for seg in SEGMENT_COLUMNS:
                if seg in new_df.columns:
                    new_df.at[slot, seg] = None

    new_df.attrs = dict(df.attrs)
    return new_df


def _is_present(v) -> bool:
    return not (v is None or (isinstance(v, float) and pd.isna(v)))


def _force_move_eridx_rows(df: pd.DataFrame, mapping: dict[int, int]) -> pd.DataFrame:
    if not mapping:
        return df
    new_df = df.copy()
    new_df.attrs = dict(df.attrs)

    # Snapshot source rows first to avoid cascading overwrite when mappings overlap.
    src_snapshot: dict[int, dict] = {}
    for src in mapping:
        if src >= len(new_df):
            continue
        row_data = {}
        for seg in SEGMENT_COLUMNS:
            if seg in new_df.columns:
                row_data[seg] = new_df.iloc[src][seg]
        src_snapshot[src] = row_data

    dst_set = set(mapping.values())

    for src in mapping:
        if src >= len(new_df):
            continue
        if src in dst_set:
            continue
        for seg in SEGMENT_COLUMNS:
            if seg in new_df.columns:
                new_df.at[src, seg] = None

    for src, dst in mapping.items():
        if src >= len(new_df) or dst >= len(new_df):
            continue
        for seg in SEGMENT_COLUMNS:
            if seg not in new_df.columns:
                continue
            sv = src_snapshot.get(src, {}).get(seg)
            if _is_present(sv):
                new_df.at[dst, seg] = sv
    return new_df


def _row_nonblank_segment_count(df: pd.DataFrame, er_idx: int) -> int:
    if df is None or er_idx >= len(df):
        return 0
    cnt = 0
    for seg in SEGMENT_COLUMNS:
        if seg in df.columns:
            v = df.iloc[er_idx][seg]
            if _is_present(v):
                cnt += 1
    return cnt


def _godigit_layout_score(df: pd.DataFrame) -> int:
    # Positive for rows that should hold values, negative for rows that should be empty.
    must_have = (6, 15, 16, 17, 18)
    must_empty = (1, 4, 8)

    score = 0
    for idx in must_have:
        score += 4 * _row_nonblank_segment_count(df, idx)
    for idx in must_empty:
        score -= 6 * _row_nonblank_segment_count(df, idx)
    return score


def _extract_tables_care(pdf_bytes: bytes, ck: str):
    def _candidate(raw_tables: list):
        lob_tables = [t for t in raw_tables if _is_lob_table(t)]
        if len(lob_tables) < 2:
            lob_tables = raw_tables
        if len(lob_tables) < 2:
            return None

        lob_tables = _split_merged_cells_pipeline(lob_tables, ck)
        df_count = _parse_nl37_table(lob_tables[0])
        df_amount = _parse_nl37_table(lob_tables[1])

        remap_cfg = COMPANY_ERIDX_REMAP.get(ck)
        if remap_cfg:
            df_count = apply_eridx_remap(df_count, remap_cfg.get("count", {}), remap_cfg.get("blank", set()))
            df_amount = apply_eridx_remap(df_amount, remap_cfg.get("amount", {}), remap_cfg.get("blank", set()))

        df_count, df_amount = _apply_company_post_fixes(ck, df_count, df_amount, pdf_bytes)

        v_count = validate_placement_pre_write(df_count, label="Count")
        v_amount = validate_placement_pre_write(df_amount, label="Amount")
        df_count.attrs["validation"] = v_count
        df_amount.attrs["validation"] = v_amount

        # Prefer candidate that actually populates requested Amount targets:
        # U(parent repudiated=er_idx 8) and AB(<3 months=er_idx 15).
        target_score = 25 * _row_nonblank_segment_count(df_amount, 8) + 25 * _row_nonblank_segment_count(df_amount, 15)
        score = _count_valid_values(df_count) + _count_valid_values(df_amount) + target_score
        score -= 25 * (v_count.get("failed", 0) + v_amount.get("failed", 0))
        return score, df_count, df_amount

    candidates = []
    for raw_tables in (_collect_raw_tables(pdf_bytes), _collect_raw_tables_text_strategy(pdf_bytes)):
        cand = _candidate(raw_tables)
        if cand is not None:
            candidates.append(cand)

    if not candidates:
        return None, None

    _, best_count, best_amount = max(candidates, key=lambda x: x[0])
    return best_count, best_amount


def _apply_care_amount_fix(df_amount: pd.DataFrame) -> pd.DataFrame:
    # CARE_HEALTH amount table: ensure
    # - Claims Repudiated during period lands in Column U (er_idx 8)
    # - Less than 3 months lands in Column AB (er_idx 15)
    new_df = _force_move_eridx_rows(df_amount, {9: 8, 14: 15})

    # Some CARE files place these values one section earlier (T/X paths).
    # If targets are still blank, promote fallback rows into the right slots.
    fallback = new_df.copy()
    fallback.attrs = dict(new_df.attrs)

    for seg in SEGMENT_COLUMNS:
        if seg not in fallback.columns:
            continue

        tgt_u = fallback.iloc[8][seg] if 8 < len(fallback) else None
        src_t = fallback.iloc[7][seg] if 7 < len(fallback) else None
        if (not _is_present(tgt_u)) and _is_present(src_t):
            fallback.at[8, seg] = src_t
            fallback.at[7, seg] = None

        tgt_ab = fallback.iloc[15][seg] if 15 < len(fallback) else None
        src_x = fallback.iloc[11][seg] if 11 < len(fallback) else None
        if (not _is_present(tgt_ab)) and _is_present(src_x):
            fallback.at[15, seg] = src_x
            fallback.at[11, seg] = None

    return fallback


def _apply_indusind_amount_fix(df_amount: pd.DataFrame) -> pd.DataFrame:
    # INDUSIND amount-table rules:
    # T->U, V->Y (V empty), and Unclaimed..End rows to Z..AE.
    out = _force_move_eridx_rows(df_amount, {
        7: 8,
        9: 12,
        10: 13,
        11: 14,
        12: 15,
        13: 16,
        14: 17,
        15: 18,
    })

    # Some INDUSIND amount files carry Unclaimed..End one slot earlier.
    # Fill Z..AE from V..AA only when targets are still blank.
    fallback_pairs = ((9, 13), (10, 14), (11, 15), (12, 16), (13, 17), (14, 18))
    for src, dst in fallback_pairs:
        if src >= len(out) or dst >= len(out):
            continue
        for seg in SEGMENT_COLUMNS:
            if seg not in out.columns:
                continue
            sv = out.iloc[src][seg]
            dv = out.iloc[dst][seg]
            if _is_present(sv) and not _is_present(dv):
                out.at[dst, seg] = sv

    # Keep V explicitly empty after V->Y move.
    for seg in SEGMENT_COLUMNS:
        if seg in out.columns and 9 < len(out):
            out.at[9, seg] = None
    return out


def _apply_indusind_count_fix(df_count: pd.DataFrame) -> pd.DataFrame:
    # INDUSIND count-table rules:
    # V->Y (V empty) and W..AB should be placed at Z..AE.
    return _force_move_eridx_rows(df_count, {
        9: 12,
        10: 13,
        11: 14,
        12: 15,
        13: 16,
        14: 17,
        15: 18,
    })


def _apply_godigit_table_fix(df: pd.DataFrame) -> pd.DataFrame:
    # GODIGIT rules requested:
    # - N and Q empty
    # - U->S and U empty
    # - AA..AD -> AB..AE
    out = _force_move_eridx_rows(df, {8: 6})

    def _promote_row(src: int, dst: int):
        if src >= len(out) or dst >= len(out):
            return
        for seg in SEGMENT_COLUMNS:
            if seg not in out.columns:
                continue
            sv = out.iloc[src][seg]
            dv = out.iloc[dst][seg]
            if _is_present(sv) and not _is_present(dv):
                out.at[dst, seg] = sv
                out.at[src, seg] = None
            elif _is_present(sv) and _is_present(dv):
                # Prefer destination for GoDigit correction and clear mis-slotted source.
                out.at[src, seg] = None

    # Keep opening/booked/reopened values in M/O/P and leave N/Q empty.
    _promote_row(1, 0)
    _promote_row(3, 2)
    _promote_row(4, 3)

    # GoDigit correction: values landing in W should be at Y.
    _promote_row(10, 12)

    # Apply AA..AD -> AB..AE only when AA row carries source data.
    # This avoids creating duplicate AB/AC when AA is absent in extracted layout.
    if _row_nonblank_segment_count(out, 14) > 0:
        out = _force_move_eridx_rows(out, {
            14: 15,
            15: 16,
            16: 17,
            17: 18,
        })

    for seg in SEGMENT_COLUMNS:
        if seg not in out.columns:
            continue
        if 1 < len(out):
            out.at[1, seg] = None
        if 4 < len(out):
            out.at[4, seg] = None
        if 8 < len(out):
            out.at[8, seg] = None

    return out


def _is_godigit_q3_pdf(pdf_bytes: bytes) -> bool:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages[:2]).lower()
    except Exception:
        return False

    # Dec-25 quarter wording used in GoDigit Q3 files.
    return (
        "quarter ending dec 25" in text
        or "as at december 31, 2025" in text
        or "as at december 31 2025" in text
    )


def _is_godigit_fy_2024_2025_pdf(pdf_bytes: bytes) -> bool:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages[:2]).lower()
    except Exception:
        return False

    # GoDigit FY 2024-2025 files generally carry 2024 quarter markers or Mar-25 close.
    return (
        "quarter ending mar 25" in text
        or "as at march 31, 2025" in text
        or "as at march 31 2025" in text
        or "quarter ending jun 24" in text
        or "quarter ending sep 24" in text
        or "quarter ending dec 24" in text
        or "as at june 30, 2024" in text
        or "as at september 30, 2024" in text
        or "as at december 31, 2024" in text
    )


def _apply_company_post_fixes(ck: str, df_count: pd.DataFrame, df_amount: pd.DataFrame, pdf_bytes: bytes | None = None):
    key = (ck or "").strip().lower()

    if key in {"care", "care health", "carehealth"}:
        df_amount = _apply_care_amount_fix(df_amount)

    if key in {"indusind", "induslnd"}:
        df_count = _apply_indusind_count_fix(df_count)
        df_amount = _apply_indusind_amount_fix(df_amount)

    if key in _GODIGIT_KEYS and pdf_bytes is not None:
        df_count = _apply_godigit_table_fix(df_count)
        df_amount = _apply_godigit_table_fix(df_amount)

    return df_count, df_amount


LOB_MAPPING = {
    "Motor OD":                                     ("01-MOTOR_OD",                 "Total MOTOR"),
    "Motor TP":                                     ("02-MOTOR_TP",                 "Total MOTOR"),
    "Health":                                       ("04-HEALTH",                   "HEALTH"),
    "Personal Accident":                            ("05-PERSONAL_ACCIDENT",        "PERSONAL ACCIDENT"),
    "Travel":                                       ("06-TRAVEL_INSURANCE",         "TRAVEL INSURANCE"),
    "Fire":                                         ("08-FIRE",                     "FIRE"),
    "Marine Cargo":                                 ("09-MARINE_CARGO",             "MARINE CARGO"),
    "Marine Hull":                                  ("10-MARINE_HULL",              "MARINE HULL"),
    "Engineering":                                  ("12-ENGINEERING",              "ENGINEERING"),
    "Workmen's Compensation/ Employer's Liability": ("13-WC",                       "WC"),
    "Public/ Product Liability":                    ("14-PUBLIC_PRODUCT_LIABILITY", "PUBLIC/PRODUCT LIABILITY"),
    "Aviation":                                     ("16-AVIATION",                 "AVIATION"),
    "Credit Insurance":                             ("17-CREDIT_INSURANCE",         "CREDIT INSURANCE"),
    "Crop Insurance":                               ("21-CROP_INSURANCE",           "CROP INSURANCE"),
    "Others":                                       ("23-OTHER_SEGMENTS",           "OTHER SEGMENTS"),
    "Miscellaneous":                                ("22-MISCELLANEOUS_SEGMENT",    "MISCELLANEOUS"),
}

META_HEADERS = [
    "LOB_PARTICULARS", "Grouped LOB", "Company_Name", "Company",
    "NL", "Quarter", "Year", "Year_Info",
    "Claim_INFO", "Sector", "Industry Competitors", "GI Companies",
]

ROW_LABEL_PATTERNS = [
    (12, ["claims closed closure", "claims closed", "closed closure", "claims closed / closure"], False),
    (11, ["other than repudiated", "ii closure", "other adjustment.*closure", "other adjustment.*repudiat"], True),
    (11, ["claim closed without payment"], False),
    (10, ["repudat", "repudiation"], False),
    (8,  ["4 claims repudiated", "4  claims repudiated", "no 4 claims repudiated"], False),
    (9,  ["claims repudiated during the period"], False),
    (7,  ["partial payment", "b other adjustment", "b other adj"], False),
    (6,  ["a paid during the period", "paid during the period", "a  paid"], False),
    (5,  ["3 claims settled", "claims settled during", "settled during the period", "no 3 claims settled"], False),
    (4,  ["c other adjustment", "c  other adjustment", "c other adj", "adjustments due to surveyors", "surveyors court"], False),
    (3,  ["b reopened during", "reopened during the period", "b  reopened"], False),
    (2,  ["a booked during the period", "booked during the period", "a  booked", "booked claims"], False),
    (1,  ["2 claims reported during", "2 claims reported", "claims reported during", "no 2 claims reported"], False),
    (18, ["1 year and above", "1year and above", "1 year above", "above 1 year", "more than 1 year", "1yr above", "above one year"], False),
    (17, ["6 month.*1 year", "6months to 1", "6 months to 1 year", "6 12 month", "6m to 1"], True),
    (16, ["3 month.*6 month", "3 to 6 month", "3 months to 6 months", "three to six"], True),
    (15, ["less than 3 month", "less than 3months", "below 3 month", "0 to 3 month", "upto 3 month"], False),
    (14, ["claims o s at end", "claims outstanding at end", "closing claims", "claims o s at the end", "outstanding at the end", "6 claims o s", "claims os at end"], False),
    (13, ["unclaimed", "pending claims.*unclaimed"], True),
    (0,  ["claims o s at the beginning", "claims outstanding at beginning", "claims o s at beginning", "outstanding at the beginning", "1 claims o s", "opening claims outstanding", "claims os at the beginning"], False),
]


def _normalise(text: str) -> str:
    t = re.sub(r"[^a-z0-9]", " ", str(text).lower())
    return re.sub(r"\s+", " ", t).strip()


def _is_blank_cell(val) -> bool:
    if val is None:
        return True
    return str(val).strip() == ""


def match_row_label(label_text) -> int | None:
    if _is_blank_cell(label_text):
        return None
    norm = _normalise(str(label_text))
    for er_idx, patterns, use_regex in ROW_LABEL_PATTERNS:
        for pat in patterns:
            if use_regex:
                if re.search(pat, norm):
                    return er_idx
            else:
                if pat in norm:
                    return er_idx
    return None


def _find_label_column(headers: list, data_rows: list) -> int | None:
    for i, h in enumerate(headers):
        if _is_blank_cell(h):
            continue
        norm = _normalise(str(h))
        if any(kw in norm for kw in ["particular", "description", "serial", "s no", "sr no", "sl no", "label", "sr", "sno", "items"]):
            return i

    label_col_votes: dict[int, int] = {}
    for row in data_rows[:10]:
        for ci, cell in enumerate(row):
            if _is_blank_cell(cell):
                continue
            if match_row_label(cell) is not None:
                label_col_votes[ci] = label_col_votes.get(ci, 0) + 1

    if label_col_votes:
        return max(label_col_votes, key=label_col_votes.get)
    return None


def detect_company_from_filename(filename: str):
    name_clean = re.sub(r"[^a-z0-9 ]", " ", filename.lower())
    for key in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        clean_key  = re.sub(r"[^a-z0-9]", "", key)
        clean_name = re.sub(r"[^a-z0-9]", "", name_clean)
        if clean_key in clean_name:
            return _canonical_company_key(key)
    return None


def detect_company_from_pdf_text(pdf_bytes: bytes):
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text_blob = ""
            for page in pdf.pages[:3]:
                t = page.extract_text() or ""
                text_blob += t.lower() + " "
    except Exception:
        return None
    for kw in sorted(PDF_TEXT_KEYWORDS.keys(), key=len, reverse=True):
        if kw in text_blob:
            return _canonical_company_key(PDF_TEXT_KEYWORDS[kw])
    return None


def detect_company(filename: str, pdf_bytes: bytes):
    key = detect_company_from_filename(filename)
    if key:
        return _canonical_company_key(key)
    return _canonical_company_key(detect_company_from_pdf_text(pdf_bytes))


def infer_period_from_input_folder(folder_path: str):
    if not folder_path:
        return None

    norm = str(folder_path).replace("\\", "/")
    m = re.search(r"(20\d{2})[-_](20\d{2})[_-]?Q([1-4])", norm, flags=re.I)
    if not m:
        return None

    start_year = int(m.group(1))
    end_year = int(m.group(2))
    quarter = f"Q{m.group(3)}"

    today = datetime.date.today()
    if start_year == (today.year - 1) and end_year == today.year:
        year_info = "Current Year"
    elif end_year < today.year:
        year_info = "Previous Year"
    else:
        year_info = "Current Year"

    return quarter, start_year, year_info


def get_company_meta(key: str):
    return COMPANY_MAP.get(key, ("", "", "Private Sector Insurers", "Others", "GI Company"))


def clean_number(val):
    if val is None:
        return None

    s = str(val).strip()
    s = s.replace(",", "").replace("\u2013", "-").replace("\u2014", "-").replace(" ", "")

    if s in ("", "-", "N/A", "NA", "nil", "NIL"):
        return None

    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]

    s = re.sub(r"[^\d.\-]", "", s)
    if not s or s in (".", "-"):
        return None

    try:
        v = float(s)
        return -v if neg else v
    except ValueError:
        return None


def _is_serial_number_text(val) -> bool:
    if val is None:
        return False
    s = str(val).strip().lower().replace(".", "")
    return s in {"1", "2", "3", "4", "5", "6", "(a)", "(b)", "(c)", "a", "b", "c"}


# ══════════════════════════════════════════════════════════════════
#  GENERALI CENTRAL — FIXED COLUMN PLACEMENT PARSER
# ══════════════════════════════════════════════════════════════════

_GENERALI_KEYS = {"generali", "generalicantal", "generalicenter"}

_GENERALI_SEG_COL_MAP = {
    "Fire": 2,
    "Marine Cargo": 3,
    "Marine Hull": 4,
    "Motor OD": 6,
    "Motor TP": 7,
    "Health": 9,
    "Personal Accident": 10,
    "Travel": 11,
    "Workmen's Compensation/ Employer's Liability": 13,
    "Public/ Product Liability": 14,
    "Engineering": 15,
    "Aviation": 16,
    "Crop Insurance": 17,
    "Others": 18,
    "Miscellaneous": 19,
}

_GENERALI_TEXT_NUM_PAT = re.compile(r"^-?[\d,]+(?:\.\d+)?$")

_GENERALI_AMOUNT_TEXT_POSITIONS = {
    "Fire": 0,
    "Marine Cargo": 1,
    "Marine Hull": 2,
    "Motor OD": 4,
    "Motor TP": 5,
    "Health": 7,
    "Personal Accident": 8,
    "Travel": 9,
    "Workmen's Compensation/ Employer's Liability": 11,
    "Public/ Product Liability": 12,
    "Engineering": 13,
    "Aviation": 14,
    "Crop Insurance": 15,
    "Others": 16,
    "Miscellaneous": 17,
}


def _clean_generali_cell(val):
    if val is None:
        return None
    s = str(val).strip()
    s = re.sub(r"(?<=\d)\s+(?=,)", "", s)
    s = re.sub(r"(?<=,)\s+(?=\d)", "", s)
    prev = None
    while prev != s:
        prev = s
        s = re.sub(r"(?<=\d)\s+(?=\d)", "", s)
    return s.strip()


def _extract_generali_numeric_row_bundle(rows: list, start_idx: int, seg_col_map: dict) -> tuple[dict, int]:
    row = rows[start_idx]

    def _row_vals(r):
        vals = {}
        for seg, col_idx in seg_col_map.items():
            raw = None
            if col_idx < len(r):
                raw = clean_number(_clean_generali_cell(r[col_idx]))
            vals[seg] = raw
        return vals

    vals = _row_vals(row)
    has_any = any(v is not None for v in vals.values())
    if has_any:
        return vals, 1

    if start_idx + 1 < len(rows):
        nxt = rows[start_idx + 1]
        nxt_vals = _row_vals(nxt)
        nxt_has_any = any(v is not None for v in nxt_vals.values())
        if nxt_has_any:
            return nxt_vals, 2

    return vals, 1


def _extract_generali_amount_opening_row_from_text(pdf_bytes: bytes) -> dict:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    except Exception:
        return {}

    lines = [ln.strip() for ln in text.splitlines() if ln and ln.strip()]
    in_amount_block = False

    for line in lines:
        low = line.lower().strip()

        if "(amount in rs. lakhs)" in low:
            in_amount_block = True
            continue

        if not in_amount_block:
            continue

        if "claims o/s at the beginning of the period" not in low and \
           "claims o s at the beginning of the period" not in low:
            continue

        m = re.search(
            r"claims\s*o\s*/?\s*s\s*at\s*the\s*beginning\s*of\s*the\s*period\s*(.*)$",
            line,
            flags=re.I,
        )
        if not m:
            continue

        tail = m.group(1).strip()
        if not tail:
            continue

        num_tokens = [tok.strip() for tok in tail.split() if tok.strip()]
        num_tokens = [tok for tok in num_tokens if _GENERALI_TEXT_NUM_PAT.match(tok) or tok == "-"]

        if len(num_tokens) < 19:
            continue

        vals = {}
        for seg, pos in _GENERALI_AMOUNT_TEXT_POSITIONS.items():
            raw = num_tokens[pos] if pos < len(num_tokens) else None
            vals[seg] = clean_number(raw) if raw is not None else None

        return vals

    return {}


def _looks_like_generali_header_repeat(row: list) -> bool:
    txt = " ".join(str(c).strip().lower() for c in row if not _is_blank_cell(c))
    return ("claims experience" in txt and "fire" in txt and "miscellaneous" in txt)


def _empty_df() -> pd.DataFrame:
    return pd.DataFrame(
        {seg: [None] * NUM_DATA_ROWS for seg in SEGMENT_COLUMNS},
        index=list(range(NUM_DATA_ROWS)),
    )


def _parse_nl37_table_generali(raw_table: list) -> pd.DataFrame:
    if not raw_table:
        return _empty_df()

    header_row_idx, headers = _find_header_row(raw_table)

    include_header_as_data = False
    if header_row_idx < len(raw_table):
        hdr_row = raw_table[header_row_idx]
        hdr_label = hdr_row[1] if len(hdr_row) > 1 else None
        if match_row_label(hdr_label) == 0:
            include_header_as_data = True

    if include_header_as_data:
        data_rows = raw_table[header_row_idx:]
    else:
        data_rows = raw_table[header_row_idx + 1:]

    data_rows = [r for r in data_rows if any(not _is_blank_cell(c) for c in r)]

    if not data_rows:
        return _empty_df()

    result = {seg: [None] * NUM_DATA_ROWS for seg in SEGMENT_COLUMNS}
    filled_slots: set = set()
    deferred_rows = []
    label_registry: dict[int, str] = {}

    label_col = 1

    i = 0
    while i < len(data_rows):
        row = data_rows[i]

        if _is_notes_row(row) or _looks_like_generali_header_repeat(row):
            i += 1
            continue

        label_text = row[label_col] if label_col < len(row) else None
        label_norm = _normalise(label_text) if not _is_blank_cell(label_text) else ""

        if label_norm in {"i", "ii", "i closed without payment"}:
            i += 1
            continue

        row_vals, consumed = _extract_generali_numeric_row_bundle(data_rows, i, _GENERALI_SEG_COL_MAP)
        has_any_val = any(v is not None for v in row_vals.values())

        if not has_any_val:
            i += consumed
            continue

        er_idx = match_row_label(label_text)

        if er_idx is None and "closed without payment" in label_norm:
            er_idx = 7

        if er_idx is not None:
            for seg, val in row_vals.items():
                if val is not None:
                    result[seg][er_idx] = val
            filled_slots.add(er_idx)
            label_registry[er_idx] = str(label_text).strip() if not _is_blank_cell(label_text) else ""
        else:
            deferred_rows.append((label_text, row_vals))

        i += consumed

    available = sorted(i for i in range(NUM_DATA_ROWS) if i not in filled_slots)
    seq_ptr = 0

    for label_text, row_vals in deferred_rows:
        if seq_ptr >= len(available):
            break

        er_idx = available[seq_ptr]
        for seg, val in row_vals.items():
            if val is not None:
                result[seg][er_idx] = val

        # This row was mapped by sequence, not by a confirmed label match.
        # Keep a fallback marker so validator checks section consistency only.
        label_registry[er_idx] = "<sequential-fallback>"
        seq_ptr += 1

    df = pd.DataFrame(result, index=list(range(NUM_DATA_ROWS)))
    df.attrs["label_registry"] = label_registry
    return df


def _fix_generali_first_row_and_settled_other_adjustment(
    df_count: pd.DataFrame,
    df_amount: pd.DataFrame,
    pdf_bytes: bytes | None = None
) -> tuple[pd.DataFrame, pd.DataFrame]:
    c = df_count.copy()
    a = df_amount.copy()
    c.attrs = dict(df_count.attrs)
    a.attrs = dict(df_amount.attrs)

    if len(a) > 0 and pdf_bytes is not None:
        opening_from_text = _extract_generali_amount_opening_row_from_text(pdf_bytes)

        if opening_from_text:
            row0_has_gap = False
            for seg in opening_from_text:
                cur = a.iloc[0][seg] if seg in a.columns else None
                if cur is None or (isinstance(cur, float) and pd.isna(cur)):
                    row0_has_gap = True
                    break

            if row0_has_gap:
                for seg, val in opening_from_text.items():
                    if seg in a.columns and val is not None:
                        a.at[0, seg] = val

                label_registry = dict(a.attrs.get("label_registry", {}))
                if 0 not in label_registry or not str(label_registry.get(0, "")).strip():
                    label_registry[0] = "Claims O/S at the beginning of the period"
                a.attrs["label_registry"] = label_registry

    if len(c) > 7:
        for seg in SEGMENT_COLUMNS:
            if seg not in c.columns:
                continue
            v7c = c.iloc[7][seg]
            if v7c is not None and not (isinstance(v7c, float) and pd.isna(v7c)):
                c.at[7, seg] = v7c

    if len(a) > 7:
        for seg in SEGMENT_COLUMNS:
            if seg not in a.columns:
                continue
            v7a = a.iloc[7][seg]
            if v7a is not None and not (isinstance(v7a, float) and pd.isna(v7a)):
                a.at[7, seg] = v7a

    return c, a


# ══════════════════════════════════════════════════════════════════
#  NEW INDIA — FIXED COLUMN PLACEMENT PARSER
# ══════════════════════════════════════════════════════════════════

_NEWINDIA_KEYS = {"newindia", "new india", "niac"}

_NEWINDIA_SEG_COL_MAP = {
    "Fire": 2,
    "Marine Cargo": 3,
    "Marine Hull": 4,
    "Motor OD": 6,
    "Motor TP": 7,
    "Health": 9,
    "Personal Accident": 10,
    "Travel": 11,
    "Workmen's Compensation/ Employer's Liability": 13,
    "Public/ Product Liability": 14,
    "Engineering": 15,
    "Aviation": 16,
    "Crop Insurance": 17,
    "Miscellaneous": 18,
}

_NEWINDIA_TEXT_SEG_POSITIONS = {
    "Fire": 0,
    "Marine Cargo": 1,
    "Marine Hull": 2,
    "Motor OD": 4,
    "Motor TP": 5,
    "Health": 7,
    "Personal Accident": 8,
    "Travel": 9,
    "Workmen's Compensation/ Employer's Liability": 11,
    "Public/ Product Liability": 12,
    "Engineering": 13,
    "Aviation": 14,
    "Crop Insurance": 15,
    "Miscellaneous": 16,
}

_NEWINDIA_TARGET_TEXT_ROWS = {0, 2, 3, 5, 8, 14, 15, 16, 17, 18}
_NEWINDIA_FORCE_TEXT_ROWS_COUNT  = {0, 17}
_NEWINDIA_FORCE_TEXT_ROWS_AMOUNT = {0, 15, 17}
_NEWINDIA_TEXT_NUM_PAT = re.compile(r"^-?[\d,]+(?:\.\d+)?$")


def _clean_newindia_cell(val):
    if val is None:
        return None
    return str(val).strip()


def _split_newindia_numeric_lines(val) -> list[str]:
    if val is None:
        return []
    parts = [p.strip() for p in re.split(r"[\r\n]+", str(val)) if p and str(p).strip()]
    nums = []
    for p in parts:
        if clean_number(p) is not None or p.strip() in {"0", "0.0", "0.00"}:
            nums.append(p.strip())
    return nums


def _split_newindia_label_lines(val) -> list[str]:
    if val is None:
        return []

    raw_parts = [p.strip() for p in re.split(r"[\r\n]+", str(val)) if p and str(p).strip()]
    cleaned = []

    for p in raw_parts:
        pn = _normalise(p)
        if pn in {"claims experience", "sl no", "sl no.", "s l no", "no of claims only", "upto the quarter ending", "notes", "notes "}:
            continue
        if pn in {"i", "ii", "i _______", "ii _______", "i __________", "ii __________"}:
            continue
        if pn.startswith("i ") or pn.startswith("ii "):
            continue
        if pn in {
            "unclaimed a c after the mandatory period as prescribed", "by the authority",
            "other adjustment to be specified", "b other adjustment to be specified",
            "a paid during the period", "c other adjustment to be specified",
        }:
            continue
        cleaned.append(p.strip())

    return cleaned


def _looks_like_newindia_header_repeat(row: list) -> bool:
    txt = " ".join(str(c).strip().lower() for c in row if not _is_blank_cell(c))
    return ("claims experience" in txt and "fire" in txt and "miscellaneous" in txt)


def _extract_newindia_row_groups(row: list, seg_col_map: dict) -> list[tuple[str, dict]]:
    if not row:
        return []

    label_cell = row[1] if len(row) > 1 else None
    label_lines = _split_newindia_label_lines(label_cell)
    matched_labels = [lbl for lbl in label_lines if match_row_label(lbl) is not None]

    seg_splits = {}
    max_numeric_splits = 0
    for seg, col_idx in seg_col_map.items():
        parts = _split_newindia_numeric_lines(row[col_idx] if col_idx < len(row) else None)
        seg_splits[seg] = parts
        max_numeric_splits = max(max_numeric_splits, len(parts))

    if max_numeric_splits == 0:
        return []

    if not matched_labels:
        matched_labels = label_lines

    if len(matched_labels) > max_numeric_splits:
        first_er = match_row_label(matched_labels[0]) if matched_labels else None
        if first_er == 13:
            chosen_labels = matched_labels[-max_numeric_splits:]
        else:
            chosen_labels = matched_labels[:max_numeric_splits]
    elif len(matched_labels) == 1 and max_numeric_splits > 1:
        chosen_labels = matched_labels * max_numeric_splits
    else:
        chosen_labels = matched_labels[:]
        while len(chosen_labels) < max_numeric_splits:
            chosen_labels.append(chosen_labels[-1] if chosen_labels else "<sequential-fallback>")

    logical_rows = []
    for idx in range(max_numeric_splits):
        vals = {}
        has_any = False
        for seg in SEGMENT_COLUMNS:
            if seg not in seg_col_map:
                vals[seg] = None
                continue

            parts = seg_splits.get(seg, [])
            raw = parts[idx] if idx < len(parts) else None
            val = clean_number(raw) if raw is not None else None
            vals[seg] = val
            if val is not None:
                has_any = True

        if has_any:
            logical_rows.append((chosen_labels[idx] if idx < len(chosen_labels) else "<sequential-fallback>", vals))

    return logical_rows


def _split_newindia_merged_marine_token(raw_token: str, marine_cargo_token: str) -> tuple[str, str] | None:
    prev_val = clean_number(marine_cargo_token)
    if prev_val is None:
        return None

    best = None
    raw = str(raw_token).strip()

    for i in range(1, len(raw)):
        left = raw[:i].strip()
        right = raw[i:].strip()

        if left.count(".") > 1 or right.count(".") > 1:
            continue

        lv = clean_number(left)
        rv = clean_number(right)
        if lv is None or rv is None:
            continue

        diff = abs((prev_val + lv) - rv)
        score = (round(diff, 6), abs(len(left) - len(right)))

        if best is None or score < best[0]:
            best = (score, left, right)

    if best and best[0][0] <= 5:
        return best[1], best[2]

    return None


def _extract_newindia_lines_from_text(pdf_bytes: bytes, is_amount: bool) -> list[tuple[int, dict, str]]:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    except Exception:
        return []

    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    out = []
    in_amount = False

    row_prefix_patterns = [
        (0,  [r"(?:\d+\s+)?claims o/s at the beginning of the period",
              r"(?:\d+\s+)?claims o s at the beginning of the period",
              r"(?:\d+\s+)?claims outstanding at the beginning of the period"]),
        (2,  [r"\(a\)\s*booked during the period",
              r"a booked during the period"]),
        (3,  [r"\(b\)\s*reopened during the period",
              r"b reopened during the period"]),
        (5,  [r"(?:\d+\s+)?claims settled during the period"]),
        (8,  [r"(?:\d+\s+)?claims repudiated during the period"]),
        (14, [r"(?:\d+\s+)?claims o/s at end of the period",
              r"(?:\d+\s+)?claims o/s at the end of the period",
              r"(?:\d+\s+)?claims o s at end of the period",
              r"(?:\d+\s+)?claims o s at the end of the period"]),
        (15, [r"less than 3months", r"less than 3 months"]),
        (16, [r"3 months to 6 months"]),
        (17, [r"6months to 1 year", r"6 months to 1 year"]),
        (18, [r"1year and above", r"1 year and above"]),
    ]

    for line in lines:
        low = line.lower().strip()

        if low.startswith("upto the quarter ending"):
            in_amount = True
            continue

        if low.startswith("notes"):
            continue

        if is_amount != in_amount:
            continue

        matched = False

        for er_idx, patterns in row_prefix_patterns:
            for pat in patterns:
                m = re.match(pat, low)
                if not m:
                    continue

                tail = line[m.end():].strip()
                if not tail:
                    matched = True
                    break

                num_tokens = [tok.strip() for tok in tail.split() if tok.strip()]
                if not num_tokens:
                    matched = True
                    break

                if is_amount and len(num_tokens) == 17:
                    merged = _split_newindia_merged_marine_token(num_tokens[2], num_tokens[1])
                    if merged:
                        num_tokens = num_tokens[:2] + [merged[0], merged[1]] + num_tokens[3:]

                if len(num_tokens) < 17:
                    matched = True
                    break

                vals = {}
                has_any = False

                for seg, pos in _NEWINDIA_TEXT_SEG_POSITIONS.items():
                    raw = num_tokens[pos] if pos < len(num_tokens) else None
                    val = clean_number(raw) if raw is not None else None
                    vals[seg] = val
                    if val is not None:
                        has_any = True

                if has_any:
                    label_clean = line[:m.end()].strip()
                    out.append((er_idx, vals, label_clean))

                matched = True
                break

            if matched:
                break

    return out


def _supplement_newindia_from_text(df: pd.DataFrame, pdf_bytes: bytes, is_amount: bool) -> pd.DataFrame:
    new_df = df.copy()
    new_df.attrs = dict(df.attrs)
    label_registry = dict(new_df.attrs.get("label_registry", {}))

    text_rows = _extract_newindia_lines_from_text(pdf_bytes, is_amount=is_amount)
    for er_idx, vals, label in text_rows:
        for seg, val in vals.items():
            if seg not in new_df.columns or er_idx >= len(new_df):
                continue
            cur = new_df.iloc[er_idx][seg]
            cur_blank = (cur is None or (isinstance(cur, float) and pd.isna(cur)))
            if cur_blank and val is not None:
                new_df.at[er_idx, seg] = val

        if er_idx not in label_registry:
            label_registry[er_idx] = label

    new_df.attrs["label_registry"] = label_registry
    return new_df


def _force_write_newindia_row_from_text(
    df: pd.DataFrame,
    pdf_bytes: bytes,
    is_amount: bool,
    er_idx: int
) -> pd.DataFrame:
    new_df = df.copy()
    new_df.attrs = dict(df.attrs)
    label_registry = dict(new_df.attrs.get("label_registry", {}))

    text_rows = _extract_newindia_lines_from_text(pdf_bytes, is_amount=is_amount)
    match_row = None

    for txt_er_idx, vals, label in text_rows:
        if txt_er_idx == er_idx:
            match_row = (vals, label)
            break

    if match_row is None:
        return new_df

    vals, label = match_row

    if er_idx < len(new_df):
        for seg in SEGMENT_COLUMNS:
            if seg in new_df.columns:
                new_df.at[er_idx, seg] = None

    for seg, val in vals.items():
        if seg in new_df.columns and er_idx < len(new_df):
            new_df.at[er_idx, seg] = val

    label_registry[er_idx] = label
    new_df.attrs["label_registry"] = label_registry
    return new_df


def _fix_newindia_critical_rows(
    df_count: pd.DataFrame,
    df_amount: pd.DataFrame,
    pdf_bytes: bytes
) -> tuple[pd.DataFrame, pd.DataFrame]:
    c = df_count.copy()
    a = df_amount.copy()
    c.attrs = dict(df_count.attrs)
    a.attrs = dict(df_amount.attrs)

    for er_idx in _NEWINDIA_FORCE_TEXT_ROWS_COUNT:
        c = _force_write_newindia_row_from_text(c, pdf_bytes, is_amount=False, er_idx=er_idx)

    for er_idx in _NEWINDIA_FORCE_TEXT_ROWS_AMOUNT:
        a = _force_write_newindia_row_from_text(a, pdf_bytes, is_amount=True, er_idx=er_idx)

    return c, a


def _parse_nl37_table_newindia(raw_table: list, pdf_bytes: bytes, is_amount: bool = False) -> pd.DataFrame:
    if not raw_table:
        return _empty_df()

    header_row_idx, headers = _find_header_row(raw_table)
    data_rows = raw_table[header_row_idx + 1:]
    data_rows = [r for r in data_rows if any(not _is_blank_cell(c) for c in r)]

    if not data_rows:
        return _empty_df()

    result = {seg: [None] * NUM_DATA_ROWS for seg in SEGMENT_COLUMNS}
    filled_slots: set[int] = set()
    label_registry: dict[int, str] = {}
    deferred_rows: list[tuple[str, dict]] = []

    for row in data_rows:
        if _is_notes_row(row) or _looks_like_newindia_header_repeat(row):
            continue

        logical_rows = _extract_newindia_row_groups(row, _NEWINDIA_SEG_COL_MAP)
        if not logical_rows:
            continue

        for label_text, row_vals in logical_rows:
            er_idx = match_row_label(label_text)

            if er_idx is not None:
                for seg, val in row_vals.items():
                    if seg in result and val is not None:
                        result[seg][er_idx] = val
                filled_slots.add(er_idx)
                label_registry[er_idx] = str(label_text).strip()
            else:
                deferred_rows.append((label_text, row_vals))

    available = sorted(i for i in range(NUM_DATA_ROWS) if i not in filled_slots)
    seq_ptr = 0

    for label_text, row_vals in deferred_rows:
        if seq_ptr >= len(available):
            break

        er_idx = available[seq_ptr]
        for seg, val in row_vals.items():
            if seg in result and val is not None:
                result[seg][er_idx] = val
        label_registry[er_idx] = str(label_text).strip() if str(label_text).strip() else "<sequential-fallback>"
        seq_ptr += 1

    df = pd.DataFrame(result, index=list(range(NUM_DATA_ROWS)))
    df.attrs["label_registry"] = label_registry

    df = _supplement_newindia_from_text(df, pdf_bytes, is_amount=is_amount)

    force_rows = _NEWINDIA_FORCE_TEXT_ROWS_AMOUNT if is_amount else _NEWINDIA_FORCE_TEXT_ROWS_COUNT
    for er_idx in force_rows:
        df = _force_write_newindia_row_from_text(df, pdf_bytes, is_amount=is_amount, er_idx=er_idx)

    return df


# ══════════════════════════════════════════════════════════════════
#  ICICI LOMBARD — PAGE-1 TABLE PARSER
#  NL-37 COLUMN X BUG FIX APPLIED (patch ref: NL-37 / er_idx=11)
# ══════════════════════════════════════════════════════════════════

_ICICI_KEYS = {"icici", "lombard", "icicilombard", "icici lombard"}

_ICICI_SEG_COL_MAP = {
    "Fire": 2,
    "Marine Cargo": 3,
    "Marine Hull": 4,
    "Motor OD": 6,
    "Motor TP": 7,
    "Health": 9,
    "Personal Accident": 10,
    "Travel": 11,
    "Workmen's Compensation/ Employer's Liability": 13,
    "Public/ Product Liability": 14,
    "Engineering": 15,
    "Aviation": 16,
    "Crop Insurance": 17,
    "Others": 18,
    "Miscellaneous": 19,
}


def _clean_icici_cell(val):
    if val is None:
        return None

    s = str(val).strip()
    if not s:
        return None

    s = s.replace("\u2013", "-").replace("\u2014", "-")

    s = re.sub(r"(?<=\d)\s+(?=,)", "", s)
    s = re.sub(r"(?<=,)\s+(?=\d)", "", s)
    s = re.sub(r"(?<=\()\s+(?=\d)", "", s)
    s = re.sub(r"(?<=\d)\s+(?=\))", "", s)

    prev = None
    while prev != s:
        prev = s
        s = re.sub(r"(?<=\d)\s+(?=\d)", "", s)

    s = re.sub(r"\s+", " ", s).strip()
    return s


def _looks_like_icici_header_repeat(row: list) -> bool:
    txt = " ".join(str(c).strip().lower() for c in row if not _is_blank_cell(c))
    return ("claims experience" in txt and "fire" in txt and "miscellaneous" in txt)


def _extract_icici_numeric_row(row: list, seg_col_map: dict) -> dict:
    vals = {}
    for seg in SEGMENT_COLUMNS:
        if seg not in seg_col_map:
            vals[seg] = None
            continue

        col_idx = seg_col_map[seg]
        raw = row[col_idx] if col_idx < len(row) else None
        vals[seg] = clean_number(_clean_icici_cell(raw))
    return vals


def _merge_icici_multiline_labels(data_rows: list) -> list:
    merged = []
    i = 0

    while i < len(data_rows):
        row = list(data_rows[i])

        label = row[1] if len(row) > 1 else None
        label_norm = _normalise(label) if not _is_blank_cell(label) else ""

        if label_norm == "awards":
            i += 1
            continue

        if "unclaimed" in label_norm:
            full_label_parts = [str(label).strip()]

            j = i + 1
            while j < len(data_rows):
                nxt_label = data_rows[j][1] if len(data_rows[j]) > 1 else None
                nxt_norm = _normalise(nxt_label) if not _is_blank_cell(nxt_label) else ""

                if nxt_norm in {"authority", "authority)", "mandatory period as prescribed by the"}:
                    full_label_parts.append(str(nxt_label).strip())
                    if len(row) < len(data_rows[j]):
                        row = row + [None] * (len(data_rows[j]) - len(row))

                    for c in range(len(data_rows[j])):
                        if _is_blank_cell(row[c]) and not _is_blank_cell(data_rows[j][c]):
                            row[c] = data_rows[j][c]
                    j += 1
                    continue
                break

            row[1] = " ".join(full_label_parts).strip()
            merged.append(row)
            i = j
            continue

        merged.append(row)
        i += 1

    return merged


def _parse_nl37_table_icici(raw_table: list) -> pd.DataFrame:
    if not raw_table:
        return _empty_df()

    data_rows = [list(r) for r in raw_table if any(not _is_blank_cell(c) for c in r)]
    if not data_rows:
        return _empty_df()

    data_rows = _merge_icici_multiline_labels(data_rows)

    result = {seg: [None] * NUM_DATA_ROWS for seg in SEGMENT_COLUMNS}
    label_registry: dict[int, str] = {}
    filled_slots: set[int] = set()
    deferred_rows: list[tuple[str, dict]] = []

    for row in data_rows:
        if _is_notes_row(row) or _looks_like_icici_header_repeat(row):
            continue

        label_text = row[1] if len(row) > 1 else None
        label_norm = _normalise(label_text) if not _is_blank_cell(label_text) else ""

        if label_norm in {"awards", "authority", "authority)"}:
            continue

        row_vals = _extract_icici_numeric_row(row, _ICICI_SEG_COL_MAP)
        has_any = any(v is not None for v in row_vals.values())

        if not has_any:
            continue

        er_idx = match_row_label(label_text)

        # ── COLUMN X BUG FIX (NL-37) ─────────────────────────────────────────
        # "Other Adjustment (i) Claim closed without payment" appears under the
        # Claims Repudiated section in ICICI's PDF → must map to er_idx=11
        # (Column X: Claims Repudiated - Other Adjustment / Closure).
        #
        # This override MUST NOT be guarded by "if er_idx is None:" because
        # match_row_label() returns er_idx=7 for this label (it matches the
        # "closed without payment" pattern listed under Settled Other Adj).
        # Removing the guard ensures the correct column X assignment every time.
        # ─────────────────────────────────────────────────────────────────────
        if "claim closed without payment" in label_norm:
            er_idx = 11
        elif er_idx is None and "paid during the period" in label_norm:
            er_idx = 6

        if er_idx is not None:
            for seg, val in row_vals.items():
                if val is not None:
                    result[seg][er_idx] = val
            filled_slots.add(er_idx)
            label_registry[er_idx] = str(label_text).strip()
        else:
            deferred_rows.append((str(label_text).strip() if label_text else "", row_vals))

    available = sorted(i for i in range(NUM_DATA_ROWS) if i not in filled_slots)
    seq_ptr = 0

    for label_text, row_vals in deferred_rows:
        if seq_ptr >= len(available):
            break

        er_idx = available[seq_ptr]
        for seg, val in row_vals.items():
            if val is not None:
                result[seg][er_idx] = val
        label_registry[er_idx] = "<sequential-fallback>"
        seq_ptr += 1

    df = pd.DataFrame(result, index=list(range(NUM_DATA_ROWS)))
    df.attrs["label_registry"] = label_registry
    return df


def _extract_icici_page1_tables(pdf_bytes: bytes) -> tuple[list | None, list | None]:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            if not pdf.pages:
                return None, None

            page = pdf.pages[0]
            tbls = _extract_tables_safe(page, table_settings={
                "vertical_strategy": "lines",
                "horizontal_strategy": "text",
                "snap_tolerance": 3,
                "join_tolerance": 3,
                "min_words_vertical": 1,
                "min_words_horizontal": 1,
            })
    except Exception:
        return None, None

    if not tbls:
        return None, None

    big = tbls[0]
    count_rows = []
    amount_rows = []

    in_amount = False
    for row in big:
        joined = " ".join(str(c).strip().lower() for c in row if not _is_blank_cell(c))

        if "( ₹ in lakhs)" in joined or "(₹ in lakhs)" in joined or "in lakhs" in joined:
            in_amount = True
            continue

        if not in_amount:
            count_rows.append(row)
        else:
            amount_rows.append(row)

    def _trim_rows(rows):
        out = []
        started = False
        for r in rows:
            joined = " ".join(str(c).strip().lower() for c in r if not _is_blank_cell(c))

            if "sl. no." in joined and "claims experience" in joined:
                started = True
                continue

            if not started:
                continue

            if joined.startswith("notes"):
                break

            out.append(r)
        return out

    return _trim_rows(count_rows), _trim_rows(amount_rows)


# ══════════════════════════════════════════════════════════════════
#  NIC (NATIONAL INSURANCE) — FIXED COLUMN PARSER
#  Fixes split values like:
#  2 ,570 / 1 88 / 2 9,501 / 1 ,530,841 etc.
#  Also fixes multiline repudiated Other Adjustment row.
# ══════════════════════════════════════════════════════════════════

_NIC_KEYS = {"nic", "national", "national insurance"}

_NIC_SEG_COL_MAP = {
    "Fire": 2,
    "Marine Cargo": 3,
    "Marine Hull": 4,
    "Motor OD": 6,
    "Motor TP": 7,
    "Health": 9,
    "Personal Accident": 10,
    "Travel": 11,
    "Workmen's Compensation/ Employer's Liability": 13,
    "Public/ Product Liability": 14,
    "Engineering": 15,
    "Aviation": 16,
    "Crop Insurance": 17,
    "Others": 18,
    "Miscellaneous": 19,
}


def _clean_nic_cell(val):
    if val is None:
        return None

    s = str(val).strip()
    if not s:
        return None

    s = s.replace("\u2013", "-").replace("\u2014", "-")

    # Fix broken tokens like:
    # "2 ,570" -> "2,570"
    # "1 ,530,841" -> "1,530,841"
    # "1 88" -> "188"
    # "2 9,501" -> "29,501"
    s = re.sub(r"(?<=\d)\s+(?=,)", "", s)
    s = re.sub(r"(?<=,)\s+(?=\d)", "", s)

    prev = None
    while prev != s:
        prev = s
        s = re.sub(r"(?<=\d)\s+(?=\d)", "", s)

    s = re.sub(r"\s+", " ", s).strip()
    return s


def _looks_like_nic_header_repeat(row: list) -> bool:
    txt = " ".join(str(c).strip().lower() for c in row if not _is_blank_cell(c))
    return ("claims experience" in txt and "fire" in txt and "miscellaneous" in txt)


def _extract_nic_numeric_row(row: list, seg_col_map: dict) -> dict:
    vals = {}
    for seg in SEGMENT_COLUMNS:
        if seg not in seg_col_map:
            vals[seg] = None
            continue

        col_idx = seg_col_map[seg]
        raw = row[col_idx] if col_idx < len(row) else None
        vals[seg] = clean_number(_clean_nic_cell(raw))
    return vals


def _merge_nic_multiline_labels(data_rows: list) -> list:
    """
    NIC has multiline labels in these places:
    1) Unclaimed row
    2) Repudiated -> Other Adjustment -> Claims closed during the period
    We merge those labels so placement stays correct.
    """
    merged = []
    i = 0

    while i < len(data_rows):
        row = list(data_rows[i])

        label = row[1] if len(row) > 1 else None
        label_norm = _normalise(label) if not _is_blank_cell(label) else ""

        if "unclaimed" in label_norm and "pending claims" in label_norm:
            # Merge Unclaimed label:
            # row 1: "Unclaimed (Pending claims which are transferred to"
            # row 2: "Unclaimed A/c. after the mandatory period as prescribed by the Authority)"
            full_label_parts = [str(label).strip()]
            j = i + 1

            while j < len(data_rows):
                nxt_label = data_rows[j][1] if len(data_rows[j]) > 1 else None
                nxt_norm = _normalise(nxt_label) if not _is_blank_cell(nxt_label) else ""

                if ("mandatory period" in nxt_norm) or ("prescribed by the authority" in nxt_norm) or ("unclaimed a c" in nxt_norm):
                    full_label_parts.append(str(nxt_label).strip())

                    if len(row) < len(data_rows[j]):
                        row = row + [None] * (len(data_rows[j]) - len(row))

                    for c in range(len(data_rows[j])):
                        if _is_blank_cell(row[c]) and not _is_blank_cell(data_rows[j][c]):
                            row[c] = data_rows[j][c]
                    j += 1
                    continue
                break

            row[1] = " ".join(full_label_parts).strip()
            merged.append(row)
            i = j
            continue

        # Merge repudiated Other Adjustment multiline label:
        # "Other Adjustment ( to be specified)"
        # "(i)_Claims closed during the period)_____________"
        # and copy numeric cells from the second line into the base row.
        if label_norm == "other adjustment to be specified":
            full_label_parts = [str(label).strip()]
            j = i + 1

            while j < len(data_rows):
                nxt_label = data_rows[j][1] if len(data_rows[j]) > 1 else None
                nxt_norm = _normalise(nxt_label) if not _is_blank_cell(nxt_label) else ""

                if ("claims closed during the period" in nxt_norm) or ("claim closed during the period" in nxt_norm):
                    full_label_parts.append(str(nxt_label).strip())

                    if len(row) < len(data_rows[j]):
                        row = row + [None] * (len(data_rows[j]) - len(row))

                    for c in range(len(data_rows[j])):
                        if _is_blank_cell(row[c]) and not _is_blank_cell(data_rows[j][c]):
                            row[c] = data_rows[j][c]
                    j += 1
                    continue

                if nxt_norm.startswith("ii"):
                    full_label_parts.append(str(nxt_label).strip())
                    j += 1
                    continue

                break

            row[1] = " ".join(full_label_parts).strip()
            merged.append(row)
            i = j
            continue

        merged.append(row)
        i += 1

    return merged


def _extract_nic_page_tables(pdf_bytes: bytes) -> tuple[list | None, list | None]:
    """
    NIC is usually a single-page PDF with:
    - a small title table
    - count table
    - amount table
    We pick the two LOB tables directly from page text-strategy extraction.
    """
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            if not pdf.pages:
                return None, None

            page = pdf.pages[0]
            tbls = _extract_tables_safe(page, table_settings={
                "vertical_strategy": "lines",
                "horizontal_strategy": "text",
                "snap_tolerance": 3,
                "join_tolerance": 3,
                "min_words_vertical": 1,
                "min_words_horizontal": 1,
            })
    except Exception:
        return None, None

    if not tbls:
        return None, None

    lob_tables = [t for t in tbls if t and len(t) > 5 and _is_lob_table(t)]

    if len(lob_tables) >= 2:
        return lob_tables[0], lob_tables[1]

    # fallback
    all_tables = _collect_raw_tables_text_strategy(pdf_bytes)
    lob_tables = [t for t in all_tables if _is_lob_table(t)]
    if len(lob_tables) >= 2:
        return lob_tables[0], lob_tables[1]

    return None, None


def _parse_nl37_table_nic(raw_table: list) -> pd.DataFrame:
    if not raw_table:
        return _empty_df()

    header_row_idx, headers = _find_header_row(raw_table)
    data_rows = raw_table[header_row_idx + 1:]
    data_rows = [list(r) for r in data_rows if any(not _is_blank_cell(c) for c in r)]

    if not data_rows:
        return _empty_df()

    data_rows = _merge_nic_multiline_labels(data_rows)

    result = {seg: [None] * NUM_DATA_ROWS for seg in SEGMENT_COLUMNS}
    label_registry: dict[int, str] = {}
    filled_slots: set[int] = set()
    deferred_rows: list[tuple[str, dict]] = []

    for row in data_rows:
        if _is_notes_row(row) or _looks_like_nic_header_repeat(row):
            continue

        label_text = row[1] if len(row) > 1 else None
        label_norm = _normalise(label_text) if not _is_blank_cell(label_text) else ""

        if label_norm in {
            "i", "ii",
            "i _______", "ii _______",
            "i __________", "ii __________",
            "i ___________", "ii ___________",
        }:
            continue

        row_vals = _extract_nic_numeric_row(row, _NIC_SEG_COL_MAP)
        has_any = any(v is not None for v in row_vals.values())

        if not has_any:
            continue

        er_idx = match_row_label(label_text)

        # NIC specific explicit bind:
        # Repudiated section's "Other Adjustment ... Claims closed during the period"
        # must go to row-slot 11 (Column X in final output)
        if er_idx is None:
            if ("other adjustment" in label_norm and "claims closed during the period" in label_norm) or \
               ("other adjustment" in label_norm and "claim closed during the period" in label_norm):
                er_idx = 11

        if er_idx is not None:
            for seg, val in row_vals.items():
                if val is not None:
                    result[seg][er_idx] = val
            filled_slots.add(er_idx)
            label_registry[er_idx] = str(label_text).strip() if label_text else ""
        else:
            deferred_rows.append((str(label_text).strip() if label_text else "", row_vals))

    # sequential fallback only for leftover numeric rows
    available = sorted(i for i in range(NUM_DATA_ROWS) if i not in filled_slots)
    seq_ptr = 0

    for label_text, row_vals in deferred_rows:
        if seq_ptr >= len(available):
            break

        er_idx = available[seq_ptr]
        for seg, val in row_vals.items():
            if val is not None:
                result[seg][er_idx] = val
        label_registry[er_idx] = label_text if label_text else "<sequential-fallback>"
        seq_ptr += 1

    df = pd.DataFrame(result, index=list(range(NUM_DATA_ROWS)))
    df.attrs["label_registry"] = label_registry
    return df


def _is_notes_row(row) -> bool:
    non_empty = [str(c).strip() for c in row if not _is_blank_cell(c)]
    if not non_empty:
        return False
    first = non_empty[0].lower()
    return first.startswith("note") and len(non_empty) <= 3


def _split_on_notes(raw_table: list) -> list:
    split_idx = None
    for i, row in enumerate(raw_table):
        if _is_notes_row(row):
            split_idx = i
            break
    if split_idx is None or split_idx < 3:
        return [raw_table]
    part1 = raw_table[:split_idx]
    part2 = raw_table[split_idx + 1:]
    if len(part2) >= 3:
        return [part1, part2]
    return [raw_table]


def _find_header_row(raw_table: list) -> tuple:
    best_idx, best_count = 0, 0
    for i, row in enumerate(raw_table[:6]):
        row_text = " ".join(str(c).lower() for c in row if c)
        count = sum(1 for kw in LOB_VALIDATOR_KEYWORDS if kw in row_text)
        if count > best_count:
            best_count, best_idx = count, i

    headers = list(raw_table[best_idx])

    if best_idx + 1 < len(raw_table):
        next_row = raw_table[best_idx + 1]
        next_text = " ".join(str(c).lower() for c in next_row if c)
        next_lob_count = sum(1 for kw in LOB_VALIDATOR_KEYWORDS if kw in next_text)
        has_numeric = any(clean_number(c) is not None for c in next_row)
        if next_lob_count > 0 and not has_numeric:
            for j, val in enumerate(next_row):
                if j < len(headers):
                    if _is_blank_cell(headers[j]) and not _is_blank_cell(val):
                        headers[j] = val
                else:
                    headers.append(val)
            best_idx += 1

    return best_idx, headers


def _prefix_jaccard(seg_words, h_words, min_len=4):
    used_h, matched = set(), 0
    for sw in seg_words:
        if sw in h_words:
            matched += 1
            used_h.add(sw)
            continue
        for hw in h_words:
            if hw in used_h:
                continue
            pre_len = min(len(sw), len(hw), 5)
            if pre_len >= min_len and sw[:pre_len] == hw[:pre_len]:
                matched += 1
                used_h.add(hw)
                break
    union = len(seg_words | h_words)
    return matched / union if union else 0.0


def _substring_score(seg_norm, h_norm):
    if not seg_norm or not h_norm:
        return 0.0
    if seg_norm in h_norm or h_norm in seg_norm:
        return min(len(seg_norm), len(h_norm)) / max(len(seg_norm), len(h_norm))
    common = sum(1 for a, b in zip(seg_norm, h_norm) if a == b)
    longer = max(len(seg_norm), len(h_norm))
    shorter = min(len(seg_norm), len(h_norm))
    ratio = common / longer if longer else 0.0
    return ratio if shorter > 0 and common / shorter >= 0.80 else 0.0


def _build_valid_col_map(headers: list, data_rows: list) -> dict:
    numeric_cols = set()
    for row in data_rows[:20]:
        for ci, cell in enumerate(row):
            if clean_number(cell) is not None:
                numeric_cols.add(ci)

    seg_scores: dict = {}
    for seg in SEGMENT_COLUMNS:
        seg_norm  = _normalise(seg)
        seg_words = set(seg_norm.split())
        aliases   = {_normalise(a) for a in SEGMENT_ALIASES.get(seg, [])}
        best_score, best_idx = 0.0, None

        for i, h in enumerate(headers):
            if _is_blank_cell(h):
                continue
            h_norm  = _normalise(h)
            h_words = set(h_norm.split())

            score = 0.0
            if h_norm in aliases or seg_norm == h_norm:
                score = 1.0
            else:
                for alias in aliases:
                    if h_norm.startswith(alias) or alias.startswith(h_norm):
                        if h_norm and alias and min(len(h_norm), len(alias)) / max(len(h_norm), len(alias)) >= 0.80:
                            score = 0.95
                            break

            if score == 0.0:
                h_collapsed   = h_norm.replace(" ", "")
                seg_collapsed = seg_norm.replace(" ", "")
                aliases_collapsed = {a.replace(" ", "") for a in aliases}
                if h_collapsed and (h_collapsed == seg_collapsed or h_collapsed in aliases_collapsed):
                    score = 0.90

            if score == 0.0 and seg_words and h_words:
                jac  = len(seg_words & h_words) / len(seg_words | h_words)
                pjac = _prefix_jaccard(seg_words, h_words)
                subs = _substring_score(seg_norm, h_norm)
                score = max(jac, pjac * 0.9, subs * 0.85)

            if score > best_score:
                best_score, best_idx = score, i

        if best_score >= 0.30 and best_idx is not None:
            seg_scores[seg] = (best_score, best_idx)

    col_to_segs: dict = {}
    for seg, (score, idx) in seg_scores.items():
        col_to_segs.setdefault(idx, []).append((score, seg))

    col_map: dict = {}
    for idx, contestants in col_to_segs.items():
        contestants.sort(reverse=True)
        col_map[contestants[0][1]] = idx

    return {seg: ci for seg, ci in col_map.items() if ci in numeric_cols or len(data_rows) < 3}


def _parse_nl37_table(raw_table: list) -> pd.DataFrame:
    if not raw_table:
        return _empty_df()

    header_row_idx, headers = _find_header_row(raw_table)
    data_rows = raw_table[header_row_idx + 1:]
    data_rows = [r for r in data_rows if any(not _is_blank_cell(c) for c in r)]

    if not data_rows:
        return _empty_df()

    seg_col_map = _build_valid_col_map(headers, data_rows)
    label_col   = _find_label_column(headers, data_rows)

    result = {seg: [None] * NUM_DATA_ROWS for seg in SEGMENT_COLUMNS}
    filled_slots: set = set()
    deferred_rows = []
    label_registry: dict[int, str] = {}

    for row in data_rows:
        if _is_notes_row(row):
            continue

        label_text = row[label_col] if (label_col is not None and label_col < len(row)) else None
        er_idx     = match_row_label(label_text)

        if er_idx is not None:
            for seg, col_idx in seg_col_map.items():
                if col_idx < len(row):
                    val = clean_number(row[col_idx])
                    if val is not None:
                        result[seg][er_idx] = val
            filled_slots.add(er_idx)
            label_registry[er_idx] = str(label_text).strip() if not _is_blank_cell(label_text) else ""
        else:
            deferred_rows.append(row)

    available = sorted(i for i in range(NUM_DATA_ROWS) if i not in filled_slots)
    seq_ptr   = 0

    for row in deferred_rows:
        if seq_ptr >= len(available):
            break

        has_any_number = any(clean_number(c) is not None for c in row)
        if not has_any_number:
            seq_ptr += 1
            continue

        er_idx = available[seq_ptr]
        for seg, col_idx in seg_col_map.items():
            if col_idx < len(row):
                val = clean_number(row[col_idx])
                if val is not None:
                    result[seg][er_idx] = val
        label_registry[er_idx] = "<sequential-fallback>"
        seq_ptr += 1

    df = pd.DataFrame(result, index=list(range(NUM_DATA_ROWS)))
    df.attrs["label_registry"] = label_registry
    return df


def _extract_tables_safe(page, table_settings=None):
    """Best-effort wrapper around pdfplumber table extraction.

    Some PDFs fail on specific pages with memory-related errors such as
    "Unable to allocate output buffer". In such cases we skip only that page
    and keep extracting from remaining pages.
    """
    try:
        if table_settings is None:
            return page.extract_tables() or []
        return page.extract_tables(table_settings=table_settings) or []
    except Exception:
        return []


def _collect_raw_tables(pdf_bytes: bytes) -> list:
    raw_tables = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            for tbl in _extract_tables_safe(page, table_settings={
                "vertical_strategy": "lines",
                "horizontal_strategy": "lines",
                "snap_tolerance": 4,
                "join_tolerance": 4,
                "min_words_vertical": 1,
            }):
                if tbl and len(tbl) > 2:
                    raw_tables.append(tbl)

    if len(raw_tables) < 2:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                for tbl in _extract_tables_safe(page):
                    if tbl and len(tbl) > 2:
                        raw_tables.append(tbl)

    split_tables = []
    for tbl in raw_tables:
        split_tables.extend(_split_on_notes(tbl))

    return split_tables


def _collect_raw_tables_text_strategy(pdf_bytes: bytes) -> list:
    raw_tables = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            for tbl in _extract_tables_safe(page, table_settings={
                "vertical_strategy":   "lines",
                "horizontal_strategy": "text",
                "snap_tolerance":      3,
                "join_tolerance":      3,
                "min_words_vertical":  1,
                "min_words_horizontal": 1,
            }):
                if tbl and len(tbl) > 2:
                    raw_tables.append(tbl)

    if len(raw_tables) < 2:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                for tbl in _extract_tables_safe(page, table_settings={
                    "vertical_strategy":   "text",
                    "horizontal_strategy": "text",
                    "snap_tolerance":      3,
                    "join_tolerance":      3,
                    "min_words_vertical":  1,
                    "min_words_horizontal": 1,
                }):
                    if tbl and len(tbl) > 2:
                        raw_tables.append(tbl)

    split_tables = []
    for tbl in raw_tables:
        split_tables.extend(_split_on_notes(tbl))

    return split_tables


def _collect_raw_tables_with_pages(pdf_bytes: bytes, use_text_strategy: bool = False):
    tables = []

    if use_text_strategy:
        settings_primary = {
            "vertical_strategy": "lines",
            "horizontal_strategy": "text",
            "snap_tolerance": 3,
            "join_tolerance": 3,
            "min_words_vertical": 1,
            "min_words_horizontal": 1,
        }
        settings_fallback = {
            "vertical_strategy": "text",
            "horizontal_strategy": "text",
            "snap_tolerance": 3,
            "join_tolerance": 3,
            "min_words_vertical": 1,
            "min_words_horizontal": 1,
        }
    else:
        settings_primary = {
            "vertical_strategy": "lines",
            "horizontal_strategy": "lines",
            "snap_tolerance": 4,
            "join_tolerance": 4,
            "min_words_vertical": 1,
        }
        settings_fallback = None

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for pi, page in enumerate(pdf.pages):
            tbls = _extract_tables_safe(page, table_settings=settings_primary) if settings_primary else _extract_tables_safe(page)
            for t in (tbls or []):
                if t and len(t) > 2:
                    tables.append((pi, t))

    if len(tables) < 2:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pi, page in enumerate(pdf.pages):
                if settings_fallback:
                    tbls = _extract_tables_safe(page, table_settings=settings_fallback)
                else:
                    tbls = _extract_tables_safe(page)
                for t in (tbls or []):
                    if t and len(t) > 2:
                        tables.append((pi, t))

    split_tables = []
    for pi, t in tables:
        parts = _split_on_notes(t)
        for part in parts:
            split_tables.append((pi, part))

    return split_tables


def _is_lob_table(raw_table: list) -> bool:
    header_text = " ".join(str(c).lower() for row in raw_table[:6] for c in row if c)
    return sum(1 for kw in LOB_VALIDATOR_KEYWORDS if kw in header_text) >= 2


def _count_valid_values(df: pd.DataFrame) -> int:
    count = 0
    for seg in SEGMENT_COLUMNS:
        if seg not in df.columns:
            continue
        for i in range(len(df)):
            v = df.iloc[i][seg]
            if v is not None and not (isinstance(v, float) and pd.isna(v)):
                count += 1
    return count


def _has_implausibly_large_values(df: pd.DataFrame, threshold: float = 1e7) -> bool:
    for seg in SEGMENT_COLUMNS:
        if seg not in df.columns:
            continue
        for i in range(len(df)):
            v = df.iloc[i][seg]
            if v is not None and not (isinstance(v, float) and pd.isna(v)):
                if abs(v) >= threshold:
                    return True
    return False


def _fix_icici_repeated_value(df: pd.DataFrame) -> pd.DataFrame:
    new_df = df.copy()
    new_df.attrs = dict(df.attrs)

    for seg in SEGMENT_COLUMNS:
        if seg not in new_df.columns:
            continue
        for i in range(NUM_DATA_ROWS):
            v = new_df.iloc[i][seg]
            if v is None or (isinstance(v, float) and pd.isna(v)):
                continue
            if isinstance(v, float) and v % 1 != 0:
                continue
            s = str(int(abs(v)))
            if len(s) >= 2 and len(s) % 2 == 0:
                half = len(s) // 2
                if s[:half] == s[half:]:
                    corrected = int(s[:half])
                    if v < 0:
                        corrected = -corrected
                    new_df.at[i, seg] = float(corrected)

    return new_df


_SPLIT_NUM_PAT = re.compile(r"^-?[\d,]+(?:\.\d+)?$")


def _split_merged_cells(raw_table: list) -> list:
    if not raw_table:
        return raw_table

    def _get_numeric_tokens(s: str):
        if not s.strip():
            return None
        raw_parts = re.split(r"[\n\r]+", s.strip())
        if len(raw_parts) > 1:
            tokens = [t.strip() for t in raw_parts if t.strip()]
        else:
            tokens = [t for t in s.strip().split(" ") if t.strip()]
        if len(tokens) < 2:
            return None
        nums = [t for t in tokens if _SPLIT_NUM_PAT.match(t)]
        if len(nums) == len(tokens):
            clean_nums = [t.replace(",", "") for t in nums]
            if (len(clean_nums) == 2 and clean_nums[0].lstrip("-").isdigit() and clean_nums[1].isdigit()
                    and len(clean_nums[1]) == 3 and 1 <= len(clean_nums[0].lstrip("-")) <= 4
                    and "\n" not in s and "\r" not in s):
                return None
            return nums
        return None

    new_table: list = []
    for row in raw_table:
        max_splits = 1
        for cell in row:
            if cell is None:
                continue
            toks = _get_numeric_tokens(str(cell))
            if toks:
                max_splits = max(max_splits, len(toks))

        if max_splits <= 1:
            new_table.append(row)
            continue

        expanded = [[] for _ in range(max_splits)]
        for cell in row:
            if cell is None:
                for sub in expanded:
                    sub.append(None)
                continue
            toks = _get_numeric_tokens(str(cell))
            if toks and len(toks) == max_splits:
                for i, sub in enumerate(expanded):
                    sub.append(toks[i])
            else:
                expanded[0].append(cell)
                for sub in expanded[1:]:
                    sub.append(None)
        new_table.extend(expanded)

    return new_table


def _split_no_sep_by_label(raw_table: list) -> list:
    if not raw_table:
        return raw_table

    def _label_sub_count(cell_val) -> int:
        if cell_val is None:
            return 0
        s = str(cell_val).strip()
        if not s:
            return 0
        if _SPLIT_NUM_PAT.match(s):
            return 0
        parts = re.split(r"[\n\r]+", s)
        parts = [p.strip() for p in parts if p.strip()]
        return len(parts) if len(parts) >= 2 else 1

    def _try_equal_digit_split(num_str: str, n: int):
        negative = num_str.startswith("-")
        clean = num_str.lstrip("-").replace(",", "")
        if not clean.isdigit():
            return None
        total_len = len(clean)
        if total_len < n or total_len % n != 0:
            return None
        chunk_size = total_len // n
        if chunk_size < 3:
            return None
        chunks = [clean[i: i + chunk_size] for i in range(0, total_len, chunk_size)]
        result = []
        for ci, c in enumerate(chunks):
            prefix = "-" if (negative and ci == 0) else ""
            result.append(prefix + c)
        return result

    new_table = []
    for row in raw_table:
        n_sub = 0
        for cell in row:
            c = _label_sub_count(cell)
            if c >= 2:
                n_sub = c
                break

        if n_sub < 2:
            new_table.append(row)
            continue

        needs_split = False
        for cell in row:
            if cell is None:
                continue
            s = str(cell).strip()
            if _SPLIT_NUM_PAT.match(s):
                clean = s.lstrip("-").replace(",", "")
                if (clean.isdigit() and len(clean) >= n_sub and len(clean) % n_sub == 0
                        and " " not in s and "\n" not in s and "\r" not in s):
                    chunk_size = len(clean) // n_sub
                    if chunk_size >= 3:
                        needs_split = True
                        break

        if not needs_split:
            new_table.append(row)
            continue

        expanded = [[] for _ in range(n_sub)]
        for ci, cell in enumerate(row):
            if cell is None:
                for sub in expanded:
                    sub.append(None)
                continue

            s = str(cell).strip()

            if _label_sub_count(cell) >= 2:
                label_parts = [p.strip() for p in re.split(r"[\n\r]+", s) if p.strip()]
                for si, sub in enumerate(expanded):
                    sub.append(label_parts[si] if si < len(label_parts) else None)
                continue

            if _SPLIT_NUM_PAT.match(s):
                chunks = _try_equal_digit_split(s, n_sub)
                if chunks:
                    for si, sub in enumerate(expanded):
                        sub.append(chunks[si] if si < len(chunks) else None)
                else:
                    expanded[0].append(cell)
                    for sub in expanded[1:]:
                        sub.append(None)
                continue

            expanded[0].append(cell)
            for sub in expanded[1:]:
                sub.append(None)

        new_table.extend(expanded)

    return new_table


def _fix_comma_split_values(df: pd.DataFrame) -> pd.DataFrame:
    new_df = df.copy()
    new_df.attrs = dict(df.attrs)

    for seg in SEGMENT_COLUMNS:
        if seg not in new_df.columns:
            continue
        i = 0
        while i < NUM_DATA_ROWS - 1:
            v1 = new_df.iloc[i][seg]
            v2 = new_df.iloc[i + 1][seg]

            if (v1 is None or (isinstance(v1, float) and pd.isna(v1))
                    or v2 is None or (isinstance(v2, float) and pd.isna(v2))):
                i += 1
                continue

            v1_int = int(abs(v1)) if v1 % 1 == 0 else None
            v2_int = int(abs(v2)) if v2 % 1 == 0 else None

            if (v1_int is not None and v2_int is not None
                    and 1 <= v1_int <= 9999
                    and 100 <= v2_int <= 999
                    and v1 >= 0 and v2 >= 0):
                combined = v1_int * 1000 + v2_int
                new_df.at[i, seg] = float(combined)
                new_df.at[i + 1, seg] = None
                i += 2
                continue

            i += 1

    return new_df


_TEXT_STRATEGY_COMPANIES = frozenset({
    "generali", "generalicantal", "generalicenter",
    "nic", "national", "national insurance",
    "digit", "godigit", "go digit",
    "icici", "lombard", "icicilombard", "icici lombard",
})

_GODIGIT_KEYS = frozenset({"godigit", "digit", "go digit"})

_SPLIT_CELL_COMPANIES = frozenset({
    "newindia", "new india", "niac",
    "tata", "tataaig", "tata aig",
    "nic", "national", "national insurance",
    "digit", "godigit", "go digit",
    "icici", "lombard", "icicilombard", "icici lombard",
})

_NO_SEP_SPLIT_COMPANIES = frozenset({})
_COMMA_SPLIT_FIX_COMPANIES = frozenset({})


def _fix_godigit_decimal_split(df: pd.DataFrame) -> pd.DataFrame:
    new_df = df.copy()
    new_df.attrs = dict(df.attrs)

    for seg in SEGMENT_COLUMNS:
        if seg not in new_df.columns:
            continue
        i = 0
        while i < NUM_DATA_ROWS - 1:
            v1 = new_df.iloc[i][seg]
            v2 = new_df.iloc[i + 1][seg]
            if (v1 is not None and not (isinstance(v1, float) and pd.isna(v1))
                    and v2 is not None and not (isinstance(v2, float) and pd.isna(v2))):
                f1 = v1 % 1
                f2 = v2 % 1
                if f1 > 1e-9 and f2 > 1e-9 and abs(f1 + f2 - 1.0) < 0.01:
                    combined = round(v1 + v2)
                    new_df.at[i, seg] = float(combined)
                    new_df.at[i + 1, seg] = None
                    i += 2
                    continue
            i += 1

    return new_df


def validate_placement_pre_write(df: pd.DataFrame, label: str = "") -> dict:
    registry = df.attrs.get("label_registry", {})
    issues: list[str] = []
    blocked: set = set()
    total = passed = failed = 0

    for er_idx in range(NUM_DATA_ROWS):
        if er_idx not in ERIDX_TO_EXCEL_TITLE:
            continue

        excel_col_title = ERIDX_TO_EXCEL_TITLE[er_idx]

        for seg in SEGMENT_COLUMNS:
            if seg not in df.columns:
                continue
            try:
                raw = df.iloc[er_idx][seg]
            except (IndexError, KeyError):
                continue
            if raw is None or (isinstance(raw, float) and pd.isna(raw)):
                continue

            total += 1
            cell_ok = True
            pdf_label = registry.get(er_idx)

            if pdf_label is not None and pdf_label != "<sequential-fallback>":
                confirmed_idx = match_row_label(pdf_label)
                if confirmed_idx != er_idx:
                    issues.append(
                        f"[{label}] TITLE MISMATCH — er_idx={er_idx} seg='{seg}' val={raw}: PDF label "
                        f"'{pdf_label[:50]}' re-maps to er_idx={confirmed_idx}, not {er_idx}. "
                        f"Excel col='{excel_col_title[:40]}'. Cell blocked."
                    )
                    blocked.add((er_idx, seg))
                    cell_ok = False

            elif pdf_label == "<sequential-fallback>":
                sec = ERIDX_TO_SECTION.get(er_idx)
                if sec is None or er_idx not in sec["slots"]:
                    issues.append(
                        f"[{label}] SECTION VIOLATION — er_idx={er_idx} seg='{seg}' val={raw}: "
                        f"sequential-fallback cell is outside any valid section. Cell blocked."
                    )
                    blocked.add((er_idx, seg))
                    cell_ok = False

            if cell_ok:
                passed += 1
            else:
                failed += 1

    return {
        "ok": failed == 0,
        "total": total,
        "passed": passed,
        "failed": failed,
        "issues": issues,
        "blocked_cells": blocked,
    }


def _df_is_blank(df: pd.DataFrame) -> bool:
    for seg in SEGMENT_COLUMNS:
        if seg not in df.columns:
            continue
        for i in range(len(df)):
            v = df.iloc[i][seg]
            if v is not None and not (isinstance(v, float) and pd.isna(v)):
                return False
    return True


def _merge_segment_data(dfs: list) -> pd.DataFrame:
    if not dfs:
        return _empty_df()
    base = dfs[0].copy()
    base.attrs = dict(dfs[0].attrs)

    for extra in dfs[1:]:
        for seg in SEGMENT_COLUMNS:
            if seg not in base.columns or seg not in extra.columns:
                continue
            for i in range(NUM_DATA_ROWS):
                cur = base.iloc[i][seg]
                cur_blank = (cur is None or (isinstance(cur, float) and pd.isna(cur)))
                if cur_blank:
                    val = extra.iloc[i][seg]
                    val_present = (val is not None and not (isinstance(val, float) and pd.isna(val)))
                    if val_present:
                        base.at[i, seg] = val
    return base


def _df_seg_is_blank(df: pd.DataFrame, seg: str) -> bool:
    if seg not in df.columns:
        return True
    for i in range(len(df)):
        v = df.iloc[i][seg]
        if v is not None and not (isinstance(v, float) and pd.isna(v)):
            return False
    return True


def _copy_others_to_misc_if_blank(df: pd.DataFrame) -> pd.DataFrame:
    if "Others" not in df.columns or "Miscellaneous" not in df.columns:
        return df
    if not _df_seg_is_blank(df, "Miscellaneous"):
        return df

    new_df = df.copy()
    new_df.attrs = dict(df.attrs)
    for i in range(NUM_DATA_ROWS):
        others_val = new_df.iloc[i]["Others"]
        if others_val is not None and not (isinstance(others_val, float) and pd.isna(others_val)):
            new_df.at[i, "Miscellaneous"] = others_val
    return new_df


def _copy_others_to_misc_and_clear_others(df: pd.DataFrame) -> pd.DataFrame:
    if "Others" not in df.columns or "Miscellaneous" not in df.columns:
        return df
    if not _df_seg_is_blank(df, "Miscellaneous"):
        return df

    new_df = df.copy()
    new_df.attrs = dict(df.attrs)
    for i in range(NUM_DATA_ROWS):
        others_val = new_df.iloc[i]["Others"]
        if others_val is not None and not (isinstance(others_val, float) and pd.isna(others_val)):
            new_df.at[i, "Miscellaneous"] = others_val
            new_df.at[i, "Others"] = None
    return new_df


def _split_merged_cells_pipeline(raw_tables: list, company_key: str) -> list:
    ck = company_key.lower().strip()
    if ck not in _SPLIT_CELL_COMPANIES:
        return raw_tables

    result = [_split_merged_cells(t) for t in raw_tables]

    if ck in _NO_SEP_SPLIT_COMPANIES:
        result = [_split_no_sep_by_label(t) for t in result]

    return result


def _extract_tables_godigit(pdf_bytes: bytes, ck: str):
    def _candidate_from_tables(raw_tables: list):
        lob_tables = [t for t in raw_tables if _is_lob_table(t)]
        if len(lob_tables) < 2:
            lob_tables = raw_tables
        if len(lob_tables) < 2:
            return None

        lob_tables = _split_merged_cells_pipeline(lob_tables, ck)
        df_count = _parse_nl37_table(lob_tables[0])
        df_amount = _parse_nl37_table(lob_tables[1])

        df_count = _fix_godigit_decimal_split(df_count)
        df_amount = _fix_godigit_decimal_split(df_amount)

        remap_cfg = COMPANY_ERIDX_REMAP.get(ck)
        if remap_cfg:
            df_count = apply_eridx_remap(df_count, remap_cfg.get("count", {}), remap_cfg.get("blank", set()))
            df_amount = apply_eridx_remap(df_amount, remap_cfg.get("amount", {}), remap_cfg.get("blank", set()))

        df_count, df_amount = _apply_company_post_fixes(ck, df_count, df_amount, pdf_bytes)

        v_count = validate_placement_pre_write(df_count, label="Count")
        v_amount = validate_placement_pre_write(df_amount, label="Amount")
        df_count.attrs["validation"] = v_count
        df_amount.attrs["validation"] = v_amount

        score = _count_valid_values(df_count) + _count_valid_values(df_amount)
        score += _godigit_layout_score(df_count) + _godigit_layout_score(df_amount)
        score -= 25 * (v_count.get("failed", 0) + v_amount.get("failed", 0))
        if _has_implausibly_large_values(df_count) or _has_implausibly_large_values(df_amount):
            score -= 1000

        return score, df_count, df_amount

    candidates = []
    for raw_tables in (_collect_raw_tables(pdf_bytes), _collect_raw_tables_text_strategy(pdf_bytes)):
        cand = _candidate_from_tables(raw_tables)
        if cand is not None:
            candidates.append(cand)

    if not candidates:
        return None, None

    _, best_count, best_amount = max(candidates, key=lambda x: x[0])
    return best_count, best_amount


def extract_tables_from_pdf(pdf_bytes: bytes, company_key: str = ""):
    ck = company_key.lower().strip()

    _CARE_KEYS = {"care", "care health", "carehealth"}

    _MAGMA_KEYS = {"magma", "magmahdi", "magma hdi"}
    if ck in _MAGMA_KEYS:
        use_text = (ck in _TEXT_STRATEGY_COMPANIES)
        tables_with_pages = _collect_raw_tables_with_pages(pdf_bytes, use_text_strategy=use_text)

        page_kind = {}
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pi, page in enumerate(pdf.pages):
                txt = (page.extract_text() or "").lower()
                if ("lakhs" in txt) or ("₹" in txt) or ("in lakhs" in txt):
                    page_kind[pi] = "amount"
                elif ("no. of claims only" in txt) or ("no of claims only" in txt):
                    page_kind[pi] = "count"
                else:
                    page_kind[pi] = "count" if pi == 0 else "amount"

        count_tables  = [t for (pi, t) in tables_with_pages if page_kind.get(pi) == "count"]
        amount_tables = [t for (pi, t) in tables_with_pages if page_kind.get(pi) == "amount"]

        count_tables  = _split_merged_cells_pipeline(count_tables, ck)
        amount_tables = _split_merged_cells_pipeline(amount_tables, ck)

        parsed_counts  = [_parse_nl37_table(t) for t in count_tables]
        parsed_amounts = [_parse_nl37_table(t) for t in amount_tables]

        parsed_counts  = [d for d in parsed_counts if not _df_is_blank(d)]
        parsed_amounts = [d for d in parsed_amounts if not _df_is_blank(d)]

        df_count  = _merge_segment_data(parsed_counts) if parsed_counts else _empty_df()
        df_amount = _merge_segment_data(parsed_amounts) if parsed_amounts else _empty_df()

        remap_cfg = COMPANY_ERIDX_REMAP.get(ck)
        if remap_cfg:
            df_count  = apply_eridx_remap(df_count, remap_cfg.get("count", {}), remap_cfg.get("blank", set()))
            df_amount = apply_eridx_remap(df_amount, remap_cfg.get("amount", {}), remap_cfg.get("blank", set()))

        v_count  = validate_placement_pre_write(df_count, label="Count")
        v_amount = validate_placement_pre_write(df_amount, label="Amount")
        df_count.attrs["validation"]  = v_count
        df_amount.attrs["validation"] = v_amount

        return df_count, df_amount

    if ck in _NEWINDIA_KEYS:
        all_tables = _collect_raw_tables(pdf_bytes)

        lob_tables = [t for t in all_tables if _is_lob_table(t)]
        if len(lob_tables) < 2:
            lob_tables = all_tables

        if len(lob_tables) < 2:
            return None, None

        df_count  = _parse_nl37_table_newindia(lob_tables[0], pdf_bytes, is_amount=False)
        df_amount = _parse_nl37_table_newindia(lob_tables[1], pdf_bytes, is_amount=True)

        df_count, df_amount = _fix_newindia_critical_rows(df_count, df_amount, pdf_bytes)

        remap_cfg = COMPANY_ERIDX_REMAP.get(ck)
        if remap_cfg:
            count_remap  = remap_cfg.get("count", {})
            amount_remap = remap_cfg.get("amount", {})
            blank_slots  = remap_cfg.get("blank", set())
            df_count  = apply_eridx_remap(df_count, count_remap, blank_slots)
            df_amount = apply_eridx_remap(df_amount, amount_remap, blank_slots)

        df_count, df_amount = _apply_company_post_fixes(ck, df_count, df_amount, pdf_bytes)

        v_count  = validate_placement_pre_write(df_count, label="Count")
        v_amount = validate_placement_pre_write(df_amount, label="Amount")
        df_count.attrs["validation"]  = v_count
        df_amount.attrs["validation"] = v_amount

        return df_count, df_amount

    if ck in _ICICI_KEYS:
        count_table, amount_table = _extract_icici_page1_tables(pdf_bytes)

        if not count_table or not amount_table:
            return None, None

        df_count = _parse_nl37_table_icici(count_table)
        df_amount = _parse_nl37_table_icici(amount_table)

        remap_cfg = COMPANY_ERIDX_REMAP.get(ck)
        if remap_cfg:
            count_remap  = remap_cfg.get("count", {})
            amount_remap = remap_cfg.get("amount", {})
            blank_slots  = remap_cfg.get("blank", set())
            df_count  = apply_eridx_remap(df_count, count_remap, blank_slots)
            df_amount = apply_eridx_remap(df_amount, amount_remap, blank_slots)

        v_count  = validate_placement_pre_write(df_count, label="Count")
        v_amount = validate_placement_pre_write(df_amount, label="Amount")
        df_count.attrs["validation"]  = v_count
        df_amount.attrs["validation"] = v_amount

        return df_count, df_amount

    # ✅ NIC dedicated branch
    if ck in _NIC_KEYS:
        count_table, amount_table = _extract_nic_page_tables(pdf_bytes)

        if not count_table or not amount_table:
            return None, None

        df_count = _parse_nl37_table_nic(count_table)
        df_amount = _parse_nl37_table_nic(amount_table)

        remap_cfg = COMPANY_ERIDX_REMAP.get(ck)
        if remap_cfg:
            count_remap  = remap_cfg.get("count", {})
            amount_remap = remap_cfg.get("amount", {})
            blank_slots  = remap_cfg.get("blank", set())
            df_count  = apply_eridx_remap(df_count, count_remap, blank_slots)
            df_amount = apply_eridx_remap(df_amount, amount_remap, blank_slots)

        v_count  = validate_placement_pre_write(df_count, label="Count")
        v_amount = validate_placement_pre_write(df_amount, label="Amount")
        df_count.attrs["validation"]  = v_count
        df_amount.attrs["validation"] = v_amount

        return df_count, df_amount

    if ck in _CARE_KEYS:
        return _extract_tables_care(pdf_bytes, ck)

    if ck in _GODIGIT_KEYS:
        return _extract_tables_godigit(pdf_bytes, ck)

    if ck in _TEXT_STRATEGY_COMPANIES:
        all_tables = _collect_raw_tables_text_strategy(pdf_bytes)
        if len(all_tables) < 2:
            all_tables = _collect_raw_tables(pdf_bytes)
    else:
        all_tables = _collect_raw_tables(pdf_bytes)

    if ck == "aic":
        lob_tables = all_tables
    else:
        lob_tables = [t for t in all_tables if _is_lob_table(t)]

        if len(lob_tables) < 2:
            lob_tables = [
                t for t in all_tables
                if sum(1 for kw in LOB_VALIDATOR_KEYWORDS
                       if kw in " ".join(str(c).lower() for row in t[:6] for c in row if c)) >= 1
            ]

        if len(lob_tables) < 2:
            lob_tables = all_tables

    if len(lob_tables) < 2:
        return None, None

    if ck not in _GENERALI_KEYS:
        lob_tables = _split_merged_cells_pipeline(lob_tables, ck)

    if ck in _GENERALI_KEYS:
        df_count  = _parse_nl37_table_generali(lob_tables[0])
        df_amount = _parse_nl37_table_generali(lob_tables[1])
        df_count, df_amount = _fix_generali_first_row_and_settled_other_adjustment(
            df_count, df_amount, pdf_bytes
        )
    else:
        df_count  = _parse_nl37_table(lob_tables[0])
        df_amount = _parse_nl37_table(lob_tables[1])

    if ck in _GODIGIT_KEYS:
        df_count  = _fix_godigit_decimal_split(df_count)
        df_amount = _fix_godigit_decimal_split(df_amount)

    if ck in _COMMA_SPLIT_FIX_COMPANIES:
        df_count  = _fix_comma_split_values(df_count)
        df_amount = _fix_comma_split_values(df_amount)

    if ck in _TEXT_STRATEGY_COMPANIES:
        if _has_implausibly_large_values(df_count) or _has_implausibly_large_values(df_amount):
            fallback_tables = _collect_raw_tables(pdf_bytes)
            if len(fallback_tables) >= 2:
                if ck not in _GENERALI_KEYS:
                    fallback_tables = _split_merged_cells_pipeline(fallback_tables, ck)

                if ck in _GENERALI_KEYS:
                    df_count_fb  = _parse_nl37_table_generali(fallback_tables[0])
                    df_amount_fb = _parse_nl37_table_generali(fallback_tables[1])
                    df_count_fb, df_amount_fb = _fix_generali_first_row_and_settled_other_adjustment(
                        df_count_fb, df_amount_fb, pdf_bytes
                    )
                else:
                    df_count_fb  = _parse_nl37_table(fallback_tables[0])
                    df_amount_fb = _parse_nl37_table(fallback_tables[1])

                if (_count_valid_values(df_count_fb) > _count_valid_values(df_count)
                        and not _has_implausibly_large_values(df_count_fb)):
                    df_count = df_count_fb
                if (_count_valid_values(df_amount_fb) > _count_valid_values(df_amount)
                        and not _has_implausibly_large_values(df_amount_fb)):
                    df_amount = df_amount_fb

    _CHOLA_KEYS = {"chola", "cholams", "chola ms"}
    _SBI_KEYS   = {"sbi", "sbigeneral", "sbi general"}

    if ck in _CHOLA_KEYS:
        df_count  = _copy_others_to_misc_and_clear_others(df_count)
        df_amount = _copy_others_to_misc_and_clear_others(df_amount)
    elif ck in _SBI_KEYS:
        df_count  = _copy_others_to_misc_if_blank(df_count)
        df_amount = _copy_others_to_misc_if_blank(df_amount)

    remap_cfg = COMPANY_ERIDX_REMAP.get(ck)
    if remap_cfg:
        count_remap  = remap_cfg.get("count", {})
        amount_remap = remap_cfg.get("amount", {})
        blank_slots  = remap_cfg.get("blank", set())
        df_count  = apply_eridx_remap(df_count, count_remap, blank_slots)
        df_amount = apply_eridx_remap(df_amount, amount_remap, blank_slots)

    df_count, df_amount = _apply_company_post_fixes(ck, df_count, df_amount, pdf_bytes)

    v_count  = validate_placement_pre_write(df_count, label="Count")
    v_amount = validate_placement_pre_write(df_amount, label="Amount")
    df_count.attrs["validation"]  = v_count
    df_amount.attrs["validation"] = v_amount

    return df_count, df_amount


_THIN      = Side(style="thin", color="000000")
_BORDER    = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL  = PatternFill("solid", fgColor="BDD7EE")
_SUB_FILL  = PatternFill("solid", fgColor="DDEBF7")
_META_FILL = PatternFill("solid", fgColor="E2EFDA")
_DATA_FILL = PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL  = PatternFill("solid", fgColor="EEF4FB")
_F_HDR  = Font(bold=True,  name="Aptos Narrow", size=11)
_F_SUB  = Font(bold=False, name="Aptos Narrow", size=11)
_F_DATA = Font(bold=False, name="Aptos Narrow", size=10)
_AL_C  = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L  = Alignment(horizontal="left", vertical="center", wrap_text=False)
_AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
_AL_R  = Alignment(horizontal="right", vertical="center", wrap_text=False)

_COL_WIDTHS = {
    "A": 26.63, "B": 24.00, "C": 14.82, "D":  9.63,
    "E":  7.91, "F": 13.00, "G": 13.00, "H": 13.36,
    "I": 20.36, "J": 19.73, "K": 18.45, "L": 12.09,
    "M": 34.82, "N": 18.00, "O": 28.45, "P": 29.18,
    "Q": 28.00, "R": 27.55, "S": 18.00, "T": 28.27,
    "U": 32.09, "V": 18.00, "W": 26.55, "X": 28.00,
    "Y": 33.18, "Z": 29.73, "AA": 18.00, "AB": 26.55,
    "AC": 26.45, "AD": 26.27, "AE": 26.45,
}


def _wc(ws, row, col, value, font, align, fill, num_fmt=None):
    c = ws.cell(row=row, column=col)
    c.value, c.font, c.alignment, c.fill, c.border = value, font, align, fill, _BORDER
    if num_fmt:
        c.number_format = num_fmt


def _write_header_rows(ws):
    for col_letter, width in _COL_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width
    for r in [1, 2, 3]:
        ws.row_dimensions[r].height = 40

    for col in range(1, 13):
        _wc(ws, 1, col, None, _F_HDR, _AL_C, _META_FILL)
    for col_num, _, r1_hdr, _ in NEW_CLAIM_COL_DEFS:
        _wc(ws, 1, col_num, r1_hdr, _F_HDR, _AL_LW, _HDR_FILL)

    for col in range(1, 13):
        _wc(ws, 2, col, None, _F_SUB, _AL_C, _META_FILL)
    for col_num, _, _, r2_hdr in NEW_CLAIM_COL_DEFS:
        _wc(ws, 2, col_num, r2_hdr, _F_SUB, _AL_LW, _SUB_FILL)

    for col_idx, hdr in enumerate(META_HEADERS, start=1):
        _wc(ws, 3, col_idx, hdr, _F_HDR, _AL_C, _META_FILL)
    for col in range(13, 32):
        _wc(ws, 3, col, None, _F_HDR, _AL_C, _HDR_FILL)


def _write_company_rows(ws, df_count, df_amount,
                        company_name, company_code, quarter, year,
                        year_info, sector, industry_competitors, gi_companies_type,
                        start_row, row_fill):
    lob_order = [seg for seg in SEGMENT_COLUMNS if seg in LOB_MAPPING]
    cur_row   = start_row

    blocked_count  = (df_count.attrs.get("validation", {}).get("blocked_cells", set())
                      if df_count is not None else set())
    blocked_amount = (df_amount.attrs.get("validation", {}).get("blocked_cells", set())
                      if df_amount is not None else set())

    for seg in lob_order:
        lob_particulars, grouped_lob = LOB_MAPPING[seg]
        for claim_info in ("No. of Claims", "Amt of Claims (in Lakhs)"):
            ws.row_dimensions[cur_row].height = 14.5
            is_count = (claim_info == "No. of Claims")
            df = df_count if is_count else df_amount
            blocked = blocked_count if is_count else blocked_amount

            meta_vals = [
                lob_particulars, grouped_lob, company_name, company_code,
                "NL37", quarter, int(year) if year else None, year_info,
                claim_info, sector, industry_competitors, gi_companies_type,
            ]
            for col_idx, val in enumerate(meta_vals, start=1):
                _wc(ws, cur_row, col_idx, val, _F_DATA, _AL_L, row_fill)

            for col_num, er_idx, _, _ in NEW_CLAIM_COL_DEFS:
                val = None
                if (er_idx in ERIDX_TO_EXCEL_TITLE and (er_idx, seg) not in blocked
                        and df is not None and er_idx < len(df)):
                    raw = df.iloc[er_idx][seg] if seg in df.columns else None
                    if raw is not None and not (isinstance(raw, float) and pd.isna(raw)):
                        val = raw

                fmt = ("#,##0" if is_count else "#,##0.00") if val is not None else None
                _wc(ws, cur_row, col_num, val, _F_DATA, _AL_R, row_fill, fmt)

            cur_row += 1

    return cur_row




# ================= NL-12-style workbook/output patch for NL-37 =================

_NL37_VALIDATION_FILL = {
    "FAIL": PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid"),
    "WARN": PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid"),
}

def _style_validation_sheet(ws, header_rows=(1,)):
    for row in ws.iter_rows():
        for c in row:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row in header_rows:
                c.font = _F_HDR
                c.fill = _HDR_FILL

def _nl37_year_token(year_val):
    try:
        y = int(year_val)
        return int(f"{y}{str(y + 1)[-2:]}")
    except Exception:
        return year_val

def _nl37_company_sheet_name(result):
    company_name = re.sub(r"[^A-Za-z0-9]+", "", str(result.get("company_name") or "NL37Company").title()) or "NL37Company"
    quarter = result.get("quarter") or "Qx"
    year_token = _nl37_year_token(result.get("year"))
    return f"{company_name}_{quarter}_{year_token}"[:31]

def _nl37_clean_label(text):
    s = str(text or "").replace("\n", " ")
    return re.sub(r"\s+", " ", s).strip()

def _display_row_label(df: pd.DataFrame, er_idx: int) -> str:
    reg = (df.attrs.get("label_registry") or {}) if df is not None else {}
    label = reg.get(er_idx)
    if label and str(label).strip() and str(label).strip() != '<sequential-fallback>':
        return str(label).strip()
    return _nl37_clean_label(ERIDX_TO_EXCEL_TITLE.get(er_idx, f"Row {er_idx}"))

def _write_nl37_company_verification_sheet(ws, result):
    meta = [
        ["Company", result.get("company_name")],
        ["Code", result.get("company_code")],
        ["Quarter", result.get("quarter")],
        ["Year", _nl37_year_token(result.get("year"))],
        ["Source_File", Path(result.get("filename") or "").name],
    ]
    for r_idx, row in enumerate(meta, 1):
        for c_idx, val in enumerate(row, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.border = _BORDER
            if c_idx == 1:
                c.font = _F_HDR
                c.fill = _META_FILL
            else:
                c.fill = _DATA_FILL
    start = 7
    headers = ["Claim Row", "Claim_Info", *SEGMENT_COLUMNS]
    for c_idx, hdr in enumerate(headers, 1):
        c = ws.cell(row=start, column=c_idx, value=hdr)
        c.font = _F_HDR
        c.fill = _HDR_FILL
        c.alignment = _AL_C
        c.border = _BORDER
    out_row = start + 1
    for claim_info, df in (("No. of Claims", result.get("df_count")), ("Amt of Claims (in Lakhs)", result.get("df_amount"))):
        for er_idx in range(NUM_DATA_ROWS):
            c = ws.cell(row=out_row, column=1, value=_display_row_label(df, er_idx))
            c.border = _BORDER
            c = ws.cell(row=out_row, column=2, value=claim_info)
            c.border = _BORDER
            for j, seg in enumerate(SEGMENT_COLUMNS, start=3):
                val = None
                if df is not None and seg in df.columns and er_idx < len(df):
                    val = df.iloc[er_idx][seg]
                    if isinstance(val, float) and pd.isna(val):
                        val = None
                c = ws.cell(row=out_row, column=j, value=val)
                c.border = _BORDER
                c.alignment = _AL_R if val is not None else _AL_L
                if isinstance(val, (int, float)):
                    c.number_format = "#,##0.00" if claim_info.startswith("Amt") else "#,##0"
            out_row += 1
    ws.freeze_panes = 'A8'
    for col in range(1, len(headers) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 20 if col < 3 else 14

def _write_nl37_meta_sheet(ws, results, stats=None):
    stats = stats or {}
    data = [
        ["Key", "Value"],
        ["extraction_date", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["files_processed", stats.get("files_processed", len(results))],
        ["files_succeeded", stats.get("files_succeeded", len(results))],
        ["files_failed", stats.get("files_failed", 0)],
        ["companies", ", ".join(sorted(set(r.get("company_name", "") for r in results if r.get("company_name"))))],
    ]
    for r_idx, row in enumerate(data, 1):
        for c_idx, val in enumerate(row, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.border = _BORDER
            if r_idx == 1:
                c.font = _F_HDR
                c.fill = _HDR_FILL
            else:
                c.fill = _META_FILL

def generate_nl37_validation_rows(results):
    rows = []
    for r in results:
        company = r.get("company_name")
        quarter = r.get("quarter")
        year = _nl37_year_token(r.get("year"))
        source_file = Path(r.get("filename") or "").name
        for claim_info, df in (("No. of Claims", r.get("df_count")), ("Amt of Claims (in Lakhs)", r.get("df_amount"))):
            v = (df.attrs.get("validation") or {}) if df is not None else {}
            status = "PASS" if v.get("ok", True) else "FAIL"
            rows.append({
                "company": company, "quarter": quarter, "year": year, "lob": "ALL", "period": claim_info,
                "check_name": f"prewrite_{'count' if claim_info.startswith('No') else 'amount'}",
                "status": status,
                "expected": v.get("total", 0), "actual": v.get("passed", 0),
                "delta": v.get("failed", 0),
                "note": f"passed={v.get('passed', 0)} failed={v.get('failed', 0)}",
                "source_file": source_file,
            })
            for issue in v.get("issues", []):
                rows.append({
                    "company": company, "quarter": quarter, "year": year, "lob": "ALL", "period": claim_info,
                    "check_name": "placement_validation", "status": "FAIL",
                    "expected": None, "actual": None, "delta": None, "note": issue, "source_file": source_file,
                })
            if not v.get("issues") and v.get("total", 0) == 0:
                rows.append({
                    "company": company, "quarter": quarter, "year": year, "lob": "ALL", "period": claim_info,
                    "check_name": "placement_validation", "status": "SKIP",
                    "expected": 0, "actual": 0, "delta": 0,
                    "note": "No populated cells available for validation", "source_file": source_file,
                })
    return rows

def write_nl37_validation_report_csv(validation_rows, report_csv_path):
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(validation_rows)

def write_nl37_validation_report_sheet(report_csv_path: str, master_path: str):
    import pandas as pd
    wb = openpyxl.load_workbook(master_path)
    if 'Validation_Report' in wb.sheetnames:
        del wb['Validation_Report']
    ws = wb.create_sheet('Validation_Report')
    df = pd.read_csv(report_csv_path)
    if df.empty:
        ws.append(["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"])
        ws.append([None, None, None, None, None, "no_issues", "INFO", None, None, None, "No validation rows generated", None])
    else:
        ws.append(df.columns.tolist())
        for row in df.itertuples(index=False):
            ws.append(list(row))
    _style_validation_sheet(ws)
    wb.save(master_path)

def write_nl37_validation_summary_sheet(report_csv_path: str, master_path: str, stats=None):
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
    with pd.ExcelWriter(master_path, mode='a', engine='openpyxl', if_sheet_exists='replace') as writer:
        summary.to_excel(writer, sheet_name='Validation_Summary', index=False)
    wb = openpyxl.load_workbook(master_path)
    ws = wb['Validation_Summary']
    _style_validation_sheet(ws)
    wb.save(master_path)

def write_nl37_validation_detail_sheet(report_csv_path: str, master_path: str):
    import pandas as pd
    df = pd.read_csv(report_csv_path)
    cols_map = {
        "company": "Company", "quarter": "Quarter", "year": "Year", "lob": "LOB", "period": "Period",
        "check_name": "Check_Name", "status": "Status", "expected": "Expected", "actual": "Actual",
        "delta": "Delta", "note": "Note", "source_file": "Source_File"
    }
    detail = df[df['status'].isin(['FAIL', 'WARN'])].copy()
    if detail.empty:
        detail = pd.DataFrame(columns=list(cols_map.values()))
    else:
        detail = detail.rename(columns=cols_map)[list(cols_map.values())]
    with pd.ExcelWriter(master_path, mode='a', engine='openpyxl', if_sheet_exists='replace') as writer:
        detail.to_excel(writer, sheet_name='Validation_Detail', index=False)
    wb = openpyxl.load_workbook(master_path)
    ws = wb['Validation_Detail']
    _style_validation_sheet(ws)
    status_col = 7
    for row_idx in range(2, ws.max_row + 1):
        sev = str(ws.cell(row=row_idx, column=status_col).value or "").upper()
        fill = _NL37_VALIDATION_FILL.get(sev)
        if fill:
            for col_idx in range(1, ws.max_column + 1):
                ws.cell(row=row_idx, column=col_idx).fill = fill
    wb.save(master_path)

def append_nl37_validation_sheets_from_csv(workbook_path, report_csv_path, stats=None):
    write_nl37_validation_report_sheet(report_csv_path, workbook_path)
    write_nl37_validation_summary_sheet(report_csv_path, workbook_path, stats=stats)
    write_nl37_validation_detail_sheet(report_csv_path, workbook_path)
def build_consolidated_excel(results, stats=None):
    stats = stats or {}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL37_Consolidated"
    _write_header_rows(ws)

    next_row = 4
    for company_idx, r in enumerate(results):
        row_fill = _DATA_FILL if company_idx % 2 == 0 else _ALT_FILL
        next_row = _write_company_rows(
            ws, r["df_count"], r["df_amount"],
            r["company_name"], r["company_code"],
            r["quarter"], r["year"], r["year_info"],
            r["sector"], r["industry_competitors"], r["gi_companies_type"],
            start_row=next_row, row_fill=row_fill,
        )

    ws.freeze_panes = "A4"
    ws_vr = wb.create_sheet("Validation_Report")
    ws_vr.append(["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"])
    ws_vs = wb.create_sheet("Validation_Summary")
    ws_vs.append(["Company", "Quarter", "Year", "Files_Processed", "Total_Checks", "PASS", "SKIP", "WARN", "FAIL"])
    ws_vd = wb.create_sheet("Validation_Detail")
    ws_vd.append(["Company", "Quarter", "Year", "LOB", "Period", "Check_Name", "Status", "Expected", "Actual", "Delta", "Note", "Source_File"])
    for result in results:
        ws_ver = wb.create_sheet(title=_nl37_company_sheet_name(result))
        _write_nl37_company_verification_sheet(ws_ver, result)
    ws_meta = wb.create_sheet("_meta")
    _write_nl37_meta_sheet(ws_meta, results, stats)
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out

def build_single_excel(df_count, df_amount, company_name, company_code,
                       quarter, year, year_info, sector,
                       industry_competitors, gi_companies_type):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = (company_name or "NL37")[:31]
    _write_header_rows(ws)
    _write_company_rows(
        ws, df_count, df_amount, company_name, company_code,
        quarter, year, year_info, sector,
        industry_competitors, gi_companies_type,
        start_row=4, row_fill=_DATA_FILL,
    )
    ws.freeze_panes = "A4"
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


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


def auto_save_excel(buf: io.BytesIO, filename: str, folder_path: str) -> str:
    out_dir = Path(folder_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / filename
    with open(out_path, "wb") as f:
        f.write(buf.read())
    return str(out_path)


def main():
    if st is None:
        raise RuntimeError("streamlit is not installed; run extraction via CLI or install streamlit")
    st.set_page_config(page_title="NL-37 Batch Processor", page_icon="📊", layout="wide")

    st.markdown("""
        <style>
        .main-header {
            background: linear-gradient(135deg,#0D3B66 0%,#1F4E79 100%);
            color: white; padding: 24px 32px; border-radius: 12px; margin-bottom: 24px;
        }
        .main-header h1 { margin: 0; font-size: 1.8rem; }
        .main-header p  { margin: 4px 0 0; opacity: 0.85; font-size: 0.95rem; }
        .feature-card {
            background: white; border: 1px solid #e0e7ef;
            border-left: 4px solid #1F4E79; border-radius: 8px;
            padding: 18px 20px; margin-bottom: 14px;
        }
        .step-badge {
            display: inline-block; background: #1F4E79; color: white;
            border-radius: 50%; width: 28px; height: 28px; line-height: 28px;
            text-align: center; font-weight: bold; margin-right: 10px;
        }
        .file-card {
            background: #f8fafc; border: 1px solid #dde3ea;
            border-radius: 8px; padding: 14px 16px; margin-bottom: 10px;
        }
        .save-box {
            background: #e3f2fd; border: 1px solid #42a5f5;
            border-radius: 8px; padding: 12px 16px; color: #0d47a1; margin-bottom: 8px;
        }
        </style>
    """, unsafe_allow_html=True)

    st.markdown("""
        <div class="main-header">
            <h1>📊 NL-37 Batch Claims Processor</h1>
            <p>Includes all company-specific parsers: ICICI, NewIndia, Generali, NIC, Magma and more.</p>
        </div>
    """, unsafe_allow_html=True)

    with st.sidebar:
        st.markdown("### 📋 About")
        st.markdown("""
        **Included Fixes:**
        - ✅ Generali Central: header row included as data when first row is merged in Amount table.
        - ✅ Generali Central: text-based opening-row recovery.
        - ✅ Generali Central: Claims Settled → Other Adjustment retained correctly.
        - ✅ NewIndia fixed-column parser retained.
        - ✅ NewIndia robust text recovery for critical rows.
        - ✅ ICICI Lombard corrected page-1 table parser.
        - ✅ ICICI Column X fix: "Claim closed without payment" → er_idx=11 (unconditional override).
        - ✅ **NIC (National Insurance): dedicated parser with cell-repair + multiline label merge.**
        - ✅ SBI Patch.
        - ✅ CHOLA_MS Miscellaneous patch.
        - ✅ GoDigit decimal split recombine.
        - ✅ MAGMA page-aware Count/Amount extraction.
        - ✅ Navi General Insurance added.
        - ✅ Navi column placement fix: Claims O/S at End (er_idx 11-15 → 14-18).
        """)
        st.divider()
        st.markdown("**Folder Paths**")
        st.code(f"📂 Input:\n{PDF_INPUT_FOLDER}\n\n💾 Output:\n{AUTO_SAVE_OUTPUT_FOLDER}")

    st.markdown('<div class="feature-card"><span class="step-badge">1</span><b>Folder &amp; Period Settings</b></div>', unsafe_allow_html=True)

    if "input_folder_presets" not in st.session_state:
        st.session_state["input_folder_presets"] = [PDF_INPUT_FOLDER]

    if "selected_input_folder" not in st.session_state:
        st.session_state["selected_input_folder"] = PDF_INPUT_FOLDER

    if "quarter" not in st.session_state:
        st.session_state["quarter"] = "Q2"
    if "year" not in st.session_state:
        st.session_state["year"] = 2025
    if "year_info" not in st.session_state:
        st.session_state["year_info"] = "Current Year"

    if "last_period_input_folder" not in st.session_state:
        st.session_state["last_period_input_folder"] = ""

    col_path, col_out = st.columns(2)
    with col_path:
        st.markdown("**📂 PDF Input Folder Library**")
        input_folder = st.selectbox(
            "Select Input Folder",
            options=st.session_state["input_folder_presets"],
            index=max(0, st.session_state["input_folder_presets"].index(st.session_state["selected_input_folder"]) if st.session_state["selected_input_folder"] in st.session_state["input_folder_presets"] else 0),
            key="selected_input_folder",
        )

        new_folder = st.text_input("Add New Input Folder", value=input_folder, key="new_input_folder")
        if st.button("➕ Add Input Folder", use_container_width=True):
            nf = (new_folder or "").strip()
            if nf:
                if nf not in st.session_state["input_folder_presets"]:
                    st.session_state["input_folder_presets"].append(nf)
                st.session_state["selected_input_folder"] = nf
                st.success("Input folder added to list.")
            else:
                st.warning("Please enter a valid folder path.")

    with col_out:
        output_folder = st.text_input("💾 Output Save Folder", value=AUTO_SAVE_OUTPUT_FOLDER)

    if input_folder != st.session_state.get("last_period_input_folder", ""):
        inferred = infer_period_from_input_folder(input_folder)
        if inferred:
            q, y, yi = inferred
            st.session_state["quarter"] = q
            st.session_state["year"] = y
            st.session_state["year_info"] = yi
        st.session_state["last_period_input_folder"] = input_folder

    c1, c2, c3 = st.columns(3)
    with c1:
        quarter = st.selectbox("Quarter", ["Q1", "Q2", "Q3", "Q4"], key="quarter")
    with c2:
        year = st.number_input("Year", min_value=2000, max_value=2100, step=1, key="year")
    with c3:
        year_info = st.selectbox("Year Info", ["Current Year", "Previous Year", "YTD"], key="year_info")

    st.divider()
    st.markdown('<div class="feature-card"><span class="step-badge">2</span><b>Auto-Scan PDF Folder</b></div>', unsafe_allow_html=True)

    use_manual_upload = st.checkbox("📤 Use manual file upload instead of folder scan", value=False)
    pdf_file_list = []

    if use_manual_upload:
        uploaded_files = st.file_uploader("Drop NL-37 PDFs here", type=["pdf"], accept_multiple_files=True)
        if uploaded_files:
            for uf in uploaded_files:
                pdf_file_list.append((None, uf.name, uf.read()))
    else:
        if st.button("🔍 Scan Folder for PDFs", use_container_width=True):
            scanned, err = scan_pdf_folder(input_folder)
            if err:
                st.error(err)
            else:
                st.session_state["scanned_files"] = scanned
                if input_folder not in st.session_state["input_folder_presets"]:
                    st.session_state["input_folder_presets"].append(input_folder)
                st.success(f"✅ Found {len(scanned)} PDF file(s) in `{input_folder}`")

        if "scanned_files" in st.session_state:
            pdf_file_list = st.session_state["scanned_files"]
            st.info(f"📁 {len(pdf_file_list)} file(s) ready from last scan")

    st.divider()

    if not pdf_file_list:
        st.info("👆 Scan your folder or upload PDFs above to continue.")
        return

    st.markdown(
        '<div class="feature-card"><span class="step-badge">3</span>'
        f"<b>Company Assignment</b> — {len(pdf_file_list)} file(s).</div>",
        unsafe_allow_html=True,
    )

    file_configs = []
    for i, (fpath, fname, fbytes) in enumerate(pdf_file_list):
        detected_key  = detect_company(fname, fbytes)
        detected_meta = get_company_meta(detected_key) if detected_key else None

        with st.container():
            st.markdown("<div class='file-card'>", unsafe_allow_html=True)
            col_name, col_select, col_code = st.columns([3, 3, 2])

            with col_name:
                st.markdown(f"**📄 {fname}**")
                if fpath:
                    st.caption(f"📂 `{fpath}`")
                if detected_key:
                    method = "filename" if detect_company_from_filename(fname) else "PDF text"
                    st.caption(f"✅ Detected via **{method}**: **{detected_meta[0]}**")
                else:
                    st.caption("⚠️ Could not auto-detect — please select manually")

            with col_select:
                detected_display = next((d for d, k in DISPLAY_TO_KEY.items() if k == detected_key), None) if detected_key else None
                default_idx = COMPANY_DISPLAY_NAMES.index(detected_display) if detected_display and detected_display in COMPANY_DISPLAY_NAMES else 0
                selected_display = st.selectbox(
                    "Company", COMPANY_DISPLAY_NAMES, index=default_idx,
                    key=f"company_select_{i}", label_visibility="collapsed",
                )

            with col_code:
                selected_meta = get_company_meta(DISPLAY_TO_KEY[selected_display])
                st.caption(f"Code: `{selected_meta[1]}`")
                st.caption(f"Sector: `{selected_meta[2]}`")

            st.markdown("</div>", unsafe_allow_html=True)

        file_configs.append({
            "fname": fname,
            "fbytes": fbytes,
            "company_key": DISPLAY_TO_KEY.get(selected_display, ""),
            "company_name": selected_meta[0],
            "company_code": selected_meta[1],
            "sector": selected_meta[2],
            "industry_competitors": selected_meta[3],
            "gi_companies_type": selected_meta[4],
        })

    st.divider()
    st.markdown('<div class="feature-card"><span class="step-badge">4</span><b>Extract &amp; Save</b></div>', unsafe_allow_html=True)

    if st.button("🚀 Extract All Files & Auto-Save", type="primary", use_container_width=True):
        results, errors = [], []
        progress_bar = st.progress(0, text="Starting extraction…")

        for i, cfg in enumerate(file_configs):
            progress_bar.progress(i / len(file_configs), text=f"Processing {i+1}/{len(file_configs)}: {cfg['fname']}")
            try:
                df_count, df_amount = extract_tables_from_pdf(cfg["fbytes"], cfg.get("company_key", ""))
                if df_count is None or df_amount is None:
                    errors.append(f"❌ **{cfg['fname']}** — Could not detect two LOB tables.")
                    continue
                results.append({
                    "filename": cfg["fname"],
                    "df_count": df_count,
                    "df_amount": df_amount,
                    "company_name": cfg["company_name"],
                    "company_code": cfg["company_code"],
                    "quarter": quarter,
                    "year": int(year),
                    "year_info": year_info,
                    "sector": cfg["sector"],
                    "industry_competitors": cfg["industry_competitors"],
                    "gi_companies_type": cfg["gi_companies_type"],
                })
            except Exception as e:
                errors.append(f"❌ **{cfg['fname']}** — Error: {e}")

        progress_bar.progress(1.0, text="Extraction complete!")

        pipeline_stats = {"files_processed": len(results), "files_succeeded": len(results), "files_failed": len(errors)}
        consolidated_buf = build_consolidated_excel(results, stats=pipeline_stats)
        fname_consol = f"NL37_Consolidated_{quarter}_{int(year)}.xlsx"
        try:
            saved_path = auto_save_excel(io.BytesIO(consolidated_buf.read()), fname_consol, output_folder)
            validation_rows = generate_nl37_validation_rows(results)
            report_csv_path = str(Path(saved_path).with_name("validation_report.csv"))
            write_nl37_validation_report_csv(validation_rows, report_csv_path)
            append_nl37_validation_sheets_from_csv(saved_path, report_csv_path, stats=pipeline_stats)
            consolidated_buf = io.BytesIO(Path(saved_path).read_bytes())
            consolidated_buf.seek(0)
            st.markdown(f'<div class="save-box">💾 <b>Saved:</b> <code>{saved_path}</code></div>', unsafe_allow_html=True)
        except Exception as e:
            st.warning(f"⚠️ Could not auto-save ({e}).")
            consolidated_buf.seek(0)

        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in results:
                buf = build_single_excel(
                    r["df_count"], r["df_amount"],
                    r["company_name"], r["company_code"],
                    r["quarter"], r["year"], r["year_info"],
                    r["sector"], r["industry_competitors"], r["gi_companies_type"],
                )
                zf.writestr(
                    f"NL37_{r['company_name']}_{r['quarter']}_{r['year']}_NewFormat.xlsx",
                    buf.read(),
                )
        zip_buf.seek(0)

        try:
            fname_zip = f"NL37_Individual_{quarter}_{int(year)}.zip"
            saved_zip = auto_save_excel(io.BytesIO(zip_buf.read()), fname_zip, output_folder)
            st.markdown(f'<div class="save-box">💾 <b>Saved ZIP:</b> <code>{saved_zip}</code></div>', unsafe_allow_html=True)
            zip_buf.seek(0)
        except Exception as e:
            st.warning(f"⚠️ Could not auto-save ZIP ({e}).")
            zip_buf.seek(0)

        dl_col1, dl_col2 = st.columns(2)
        with dl_col1:
            consolidated_buf.seek(0)
            st.download_button(
                label="📥 Download Consolidated Excel",
                data=consolidated_buf,
                file_name=fname_consol,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with dl_col2:
            zip_buf.seek(0)
            st.download_button(
                label="📦 Download ZIP (individual files)",
                data=zip_buf,
                file_name=f"NL37_Individual_{quarter}_{int(year)}.zip",
                mime="application/zip",
                use_container_width=True,
            )

        if errors:
            st.markdown("#### ⚠️ Processing Errors")
            for err in errors:
                st.error(err)

    else:
        st.info(f"👆 {len(pdf_file_list)} file(s) ready. Click **Extract All Files & Auto-Save**.")


if __name__ == "__main__":
    main()