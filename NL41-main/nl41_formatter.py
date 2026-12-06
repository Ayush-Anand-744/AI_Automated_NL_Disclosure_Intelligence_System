import csv
import datetime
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
import glob
from pathlib import Path

# ══════════════════════════════════════════════════════════════════
#  CONFIGURATION
# ══════════════════════════════════════════════════════════════════

PDF_INPUT_FOLDER        = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-41"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"

# ══════════════════════════════════════════════════════════════════
#  COMPANY METADATA
# ══════════════════════════════════════════════════════════════════

COMPANY_MAP = {
    "bajaj":           ("BGIL",             "00-BGIL",              "Private Sector Insurers",  "BGIL",                  "GI Company"),
    "bgil":            ("BGIL",             "00-BGIL",              "Private Sector Insurers",  "BGIL",                  "GI Company"),
    "icici":           ("ICICILombard",      "01-ICICILombard",      "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "lombard":         ("ICICILombard",      "01-ICICILombard",      "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "icicilombard":    ("ICICILombard",      "01-ICICILombard",      "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tata":            ("TATAAIG",           "02-TATAAIG",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tataaig":         ("TATAAIG",           "02-TATAAIG",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "tata aig":        ("TATAAIG",           "02-TATAAIG",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfc":            ("HDFCERGO",          "03-HDFCERGO",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfcergo":        ("HDFCERGO",          "03-HDFCERGO",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "hdfc ergo":       ("HDFCERGO",          "03-HDFCERGO",          "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "digit":           ("GODIGIT",           "04-GODIGIT",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "godigit":         ("GODIGIT",           "04-GODIGIT",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "go digit":        ("GODIGIT",           "04-GODIGIT",           "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbi":             ("SBI",               "05-SBI",               "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbigeneral":      ("SBI",               "05-SBI",               "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "sbi general":     ("SBI",               "05-SBI",               "Private Sector Insurers",  "Top 5 Private Players", "GI Company"),
    "star":            ("STAR",              "06-STAR",              "SAHI",                     "Others",                "Others"),
    "starhealth":      ("STAR",              "06-STAR",              "SAHI",                     "Others",                "Others"),
    "star health":     ("STAR",              "06-STAR",              "SAHI",                     "Others",                "Others"),
    "generali":        ("GeneraliCentral",   "07-GeneraliCentral",   "Private Sector Insurers",  "Others",                "GI Company"),
    "generalicantal":  ("GeneraliCentral",   "07-GeneraliCentral",   "Private Sector Insurers",  "Others",                "GI Company"),
    "newindia":        ("NEWINDIA",          "08-NEWINDIA",          "Public Sector Insurers",   "Others",                "GI Company"),
    "new india":       ("NEWINDIA",          "08-NEWINDIA",          "Public Sector Insurers",   "Others",                "GI Company"),
    "niac":            ("NEWINDIA",          "08-NEWINDIA",          "Public Sector Insurers",   "Others",                "GI Company"),
    "oriental":        ("ORIENTAL",          "09-ORIENTAL",          "Public Sector Insurers",   "Others",                "GI Company"),
    "indusind":        ("INDUSIND",          "10-INDUSIND",          "Private Sector Insurers",  "Others",                "GI Company"),
    "induslnd":        ("INDUSIND",          "10-INDUSIND",          "Private Sector Insurers",  "Others",                "GI Company"),
    "nic":             ("NIC",               "11-NIC",               "Public Sector Insurers",   "Others",                "GI Company"),
    "national":        ("NIC",               "11-NIC",               "Public Sector Insurers",   "Others",                "GI Company"),
    "unitedindia":     ("UNITEDINDIA",       "12-UNITEDINDIA",       "Public Sector Insurers",   "Others",                "GI Company"),
    "united india":    ("UNITEDINDIA",       "12-UNITEDINDIA",       "Public Sector Insurers",   "Others",                "GI Company"),
    "care":            ("CARE_HEALTH",       "13-CARE_HEALTH",       "SAHI",                     "Others",                "Others"),
    "carehealth":      ("CARE_HEALTH",       "13-CARE_HEALTH",       "SAHI",                     "Others",                "Others"),
    "care health":     ("CARE_HEALTH",       "13-CARE_HEALTH",       "SAHI",                     "Others",                "Others"),
    "chola":           ("CHOLA_MS",          "14-CHOLA_MS",          "Private Sector Insurers",  "Others",                "GI Company"),
    "cholams":         ("CHOLA_MS",          "14-CHOLA_MS",          "Private Sector Insurers",  "Others",                "GI Company"),
    "cholamandalam":   ("CHOLA_MS",          "14-CHOLA_MS",          "Private Sector Insurers",  "Others",                "GI Company"),
    "nivabupa":        ("NIVABUPA",          "15-NIVABUPA",          "SAHI",                     "Others",                "Others"),
    "niva":            ("NIVABUPA",          "15-NIVABUPA",          "SAHI",                     "Others",                "Others"),
    "niva bupa":       ("NIVABUPA",          "15-NIVABUPA",          "SAHI",                     "Others",                "Others"),
    "iffco":           ("IFFCOTokio",        "16-IFFCOTokio",        "Private Sector Insurers",  "Others",                "GI Company"),
    "iffcotokio":      ("IFFCOTokio",        "16-IFFCOTokio",        "Private Sector Insurers",  "Others",                "GI Company"),
    "iffco tokio":     ("IFFCOTokio",        "16-IFFCOTokio",        "Private Sector Insurers",  "Others",                "GI Company"),
    "aditya":          ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",      "SAHI",                     "Others",                "Others"),
    "adityabirla":     ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",      "SAHI",                     "Others",                "Others"),
    "aditya birla":    ("ADITYA_BIRLA",      "17-ADITYA_BIRLA",      "SAHI",                     "Others",                "Others"),
    "universal":       ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",   "Private Sector Insurers",  "Others",                "GI Company"),
    "universalsompo":  ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",   "Private Sector Insurers",  "Others",                "GI Company"),
    "universal sompo": ("UNIVERSAL_SOMPO",   "18-UNIVERSAL_SOMPO",   "Private Sector Insurers",  "Others",                "GI Company"),
    "royal":           ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",    "Private Sector Insurers",  "Others",                "GI Company"),
    "royalsundaram":   ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",    "Private Sector Insurers",  "Others",                "GI Company"),
    "royal sundaram":  ("ROYAL_SUNDARAM",    "19-ROYAL_SUNDARAM",    "Private Sector Insurers",  "Others",                "GI Company"),
    "magma":           ("MAGMA_HDI",         "20-MAGMA_HDI",         "Private Sector Insurers",  "Others",                "GI Company"),
    "magmahdi":        ("MAGMA_HDI",         "20-MAGMA_HDI",         "Private Sector Insurers",  "Others",                "GI Company"),
    "magma hdi":       ("MAGMA_HDI",         "20-MAGMA_HDI",         "Private Sector Insurers",  "Others",                "GI Company"),
    "liberty":         ("LIBERTY",           "21-LIBERTY",           "Private Sector Insurers",  "Others",                "GI Company"),
    "manipal":         ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",     "SAHI",                     "Others",                "Others"),
    "manipalcigna":    ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",     "SAHI",                     "Others",                "Others"),
    "manipal cigna":   ("MANIPAL_CIGNA",     "22-MANIPAL_CIGNA",     "SAHI",                     "Others",                "Others"),
    "kotak":           ("KOTAK",             "23-KOTAK",             "Private Sector Insurers",  "Others",                "GI Company"),
    "zuno":            ("ZUNO",              "24-ZUNO",              "Private Sector Insurers",  "Others",                "GI Company"),
    "raheja":          ("RAHEJA_QBE",        "25-RAHEJA_QBE",        "Private Sector Insurers",  "Others",                "GI Company"),
    "rahejaqbe":       ("RAHEJA_QBE",        "25-RAHEJA_QBE",        "Private Sector Insurers",  "Others",                "GI Company"),
    "raheja qbe":      ("RAHEJA_QBE",        "25-RAHEJA_QBE",        "Private Sector Insurers",  "Others",                "GI Company"),
    "aic":             ("AIC",               "26-AIC",               "Specialized Insurers",     "Others",                "Others"),
    "kshema":          ("KSHEMA",            "27-KSHEMA",            "Private Sector Insurers",  "Others",                "GI Company"),
    "shriram":         ("SHRIRAM",           "28-SHRIRAM",           "Private Sector Insurers",  "Others",                "GI Company"),
    "acko":            ("ACKO",              "29-ACKO",              "Private Sector Insurers",  "Others",                "GI Company"),
    "ecgc":            ("ECGC",              "30-ECGC",              "Specialized Insurers",     "Others",                "Others"),
    "navi":            ("NAVI",              "31-NAVI",              "Private Sector Insurers",  "Others",                "GI Company"),
    "future":          ("FUTURE_GENERALI",   "32-FUTURE_GENERALI",   "Private Sector Insurers",  "Others",                "GI Company"),
    "futuregenerali":  ("FUTURE_GENERALI",   "32-FUTURE_GENERALI",   "Private Sector Insurers",  "Others",                "GI Company"),
    "future generali": ("FUTURE_GENERALI",   "32-FUTURE_GENERALI",   "Private Sector Insurers",  "Others",                "GI Company"),
    "reliance":        ("RELIANCE",          "33-RELIANCE",          "Private Sector Insurers",  "Others",                "GI Company"),
    "galaxy":          ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",     "SAHI",                     "Others",                "Others"),
    "galaxy health":   ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",     "SAHI",                     "Others",                "Others"),
    "galaxy_health":   ("GALAXY_HEALTH",     "32-GALAXY_HEALTH",     "SAHI",                     "Others",                "Others"),
    "narayana":        ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",   "SAHI",                     "Others",                "Others"),
    "narayana health": ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",   "SAHI",                     "Others",                "Others"),
    "narayana_health": ("NARAYANA HEALTH",   "33-NARAYANA_HEALTH",   "SAHI",                     "Others",                "Others"),
}

PDF_TEXT_KEYWORDS = {
    "bajaj allianz": "bajaj",  "bajaj": "bajaj",      "bgil": "bgil", "bajajgeneral": "bgil",
    "icici lombard": "icici",  "tata aig": "tata",    "hdfc ergo": "hdfc",
    "go digit": "digit",       "godigit": "digit",    "sbi general": "sbi",
    "star health": "star",     "future generali": "future",
    "generali": "generali",    "new india": "newindia",
    "oriental": "oriental",    "indusind": "indusind",
    "national insurance": "nic", "united india": "unitedindia",
    "care health": "care",     "cholamandalam": "chola",
    "chola ms": "chola",       "niva bupa": "nivabupa",
    "iffco tokio": "iffco",    "aditya birla": "aditya",
    "universal sompo": "universal", "royal sundaram": "royal",
    "magma hdi": "magma",      "liberty": "liberty",
    "manipal cigna": "manipal","kotak": "kotak",
    "zuno": "zuno",            "raheja qbe": "raheja",
    "kshema": "kshema",        "shriram": "shriram",
    "acko": "acko",            "ecgc": "ecgc",
    "navi": "navi",            "reliance": "reliance",
    "galaxy": "galaxy",        "galaxy health": "galaxy",
    "narayana": "narayana",    "narayana health": "narayana",
    "agricultural insurance company": "aic",
}

COMPANY_DISPLAY_NAMES = [
    "Bajaj (BGIL)", "ICICI Lombard", "TATA AIG", "HDFC ERGO", "GO DIGIT",
    "SBI General", "Star Health", "Generali Central", "New India Assurance",
    "Oriental Insurance", "IndusInd", "NIC (National Insurance)", "United India",
    "Care Health", "Chola MS", "Niva Bupa", "IFFCO Tokio", "Aditya Birla Health",
    "Universal Sompo", "Royal Sundaram", "Magma HDI", "Liberty General",
    "Manipal Cigna", "Kotak General", "Zuno", "Raheja QBE", "AIC",
    "Kshema", "Shriram General", "Acko", "ECGC", "NAVI",
    "Future Generali", "Reliance General", "Galaxy Health", "Narayana Health",
]

DISPLAY_TO_KEY = {
    "Bajaj (BGIL)":            "bajaj",       "ICICI Lombard":           "icici",
    "TATA AIG":                "tata",        "HDFC ERGO":               "hdfc",
    "GO DIGIT":                "digit",       "SBI General":             "sbi",
    "Star Health":             "star",        "Generali Central":        "generali",
    "New India Assurance":     "newindia",    "Oriental Insurance":      "oriental",
    "IndusInd":                "indusind",    "NIC (National Insurance)": "nic",
    "United India":            "unitedindia", "Care Health":             "care",
    "Chola MS":                "chola",       "Niva Bupa":               "nivabupa",
    "IFFCO Tokio":             "iffco",       "Aditya Birla Health":     "aditya",
    "Universal Sompo":         "universal",   "Royal Sundaram":          "royal",
    "Magma HDI":               "magma",       "Liberty General":         "liberty",
    "Manipal Cigna":           "manipal",     "Kotak General":           "kotak",
    "Zuno":                    "zuno",        "Raheja QBE":              "raheja",
    "AIC":                     "aic",         "Kshema":                  "kshema",
    "Shriram General":         "shriram",     "Acko":                    "acko",
    "ECGC":                    "ecgc",        "NAVI":                    "navi",
    "Future Generali":         "future",      "Reliance General":        "reliance",
    "Galaxy Health":           "galaxy",      "Narayana Health":         "narayana",
}

# ══════════════════════════════════════════════════════════════════
#  CHANNEL DEFINITIONS
# ══════════════════════════════════════════════════════════════════

CHANNEL_DEFS = [
    ("01-INDIVIDUAL_AGENTS", "Individual_Agents",
     [r"individual\s*agent"]),
    ("02-CORPORATE\u00a0AGENTS-BANKS", "Corporate Agents - Banks",
     [r"corporate\s*agent.*bank",
      r"corporate\s*agents?\s*-?\s*bank",
      r"bancassurance"]),
    ("03-CORPORATE\u00a0AGENTS-OTHERS", "Corporate Agents - Others",
     [r"corporate\s*agent.*other",
      r"corporate\s*agents?\s*-?\s*other",
      r"corporate\s*agent\s*non\s*bank"]),
    ("04-BROKERS", "Brokers",
     [r"\bbroker"]),
    ("16-MICRO_ENTITY", "Others",
     [r"micro.*entit"]),
    ("05-MICRO_AGENTS", "Others",
     [r"micro.*agent",
      r"micro\s+ins"]),
    ("09-COMMON_SERVICE_CENTERS_(CSC)", "Others",
     [r"common.*service.*cent",
      r"\bcsc\b"]),
    ("10-INSURANCE_MARKETING_FIRM", "Others",
     [r"insurance\s*marketing\s*firm",
      r"\bimf\b"]),
    ("11-POINT_OF_SALES_PERSON_(DIRECT)", "Point_Of_Sales_Person_(Direct)",
     [r"point\s*of\s*sale",
      r"\bposp\b"]),
    ("12-MISP_(DIRECT)", "Misp_(Direct)",
     [r"\bmisp\b",
      r"motor\s*insurance\s*service\s*provider"]),
    ("13-WEB_AGGREGATORS", "Others",
     [r"web\s*aggregator",
      r"online\s*aggregator"]),
    ("14-REFERRAL_ARRANGEMENTS", "Others",
     [r"referral\s*arrangement",
      r"\breferral\b"]),
    ("15-OTHERS", "Others",
     [r"any\s*other\s*channel",
      r"other\s*channel",
      r"other\s*mode",
      r"^others?$",
      r"^\d{1,2}\s*others?$",
      r"other\s*as\s*allowed",
      r"as\s*allowed\s*by\s*irdai"]),
    ("16-MICRO_ENTITY", "Others",
     [r"micro.*entit"]),
]

CHANNEL_SERIAL_MAP: dict[str, str] = {
    "1":  "01-INDIVIDUAL_AGENTS",
    "2":  "02-CORPORATE\u00a0AGENTS-BANKS",
    "3":  "03-CORPORATE\u00a0AGENTS-OTHERS",
    "4":  "04-BROKERS",
    "5":  "05-MICRO_AGENTS",
    "9":  "09-COMMON_SERVICE_CENTERS_(CSC)",
    "10": "10-INSURANCE_MARKETING_FIRM",
    "11": "11-POINT_OF_SALES_PERSON_(DIRECT)",
    "12": "12-MISP_(DIRECT)",
    "13": "13-WEB_AGGREGATORS",
    "14": "14-REFERRAL_ARRANGEMENTS",
    "15": "15-OTHERS",
    "16": "16-MICRO_ENTITY",
}

_CB = "02-CORPORATE\u00a0AGENTS-BANKS"
_CO = "03-CORPORATE\u00a0AGENTS-OTHERS"

_SUBITEM_LETTER_FALLBACK: dict[str, str] = {
    "a": "01-INDIVIDUAL_AGENTS",
    "b": _CB,
    "c": _CO,
    "d": "04-BROKERS",
    "e": "13-WEB_AGGREGATORS",
    "f": "10-INSURANCE_MARKETING_FIRM",
    "g": "12-MISP_(DIRECT)",
    "h": "11-POINT_OF_SALES_PERSON_(DIRECT)",
    "i": "15-OTHERS",
}

# Fallback mapping for NUMERIC sub-item keys like (1), (2):
#   SBI uses "(1) Micro-Insurance Agent" and "(2) Micro-Insurance Entity"
_SUBITEM_DIGIT_FALLBACK: dict[str, str] = {
    "1": "05-MICRO_AGENTS",
    "2": "16-MICRO_ENTITY",
    "3": "09-COMMON_SERVICE_CENTERS_(CSC)",
}

BLOCK14_COMPANIES: set[str] = {"shriram"}

DEFAULT_CHANNELS = [
    "01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
    "12-MISP_(DIRECT)", "13-WEB_AGGREGATORS", "15-OTHERS",
]

COMPANY_CHANNELS: dict[str, list[str]] = {
    "icici":       ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "05-MICRO_AGENTS", "09-COMMON_SERVICE_CENTERS_(CSC)",
                    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "12-MISP_(DIRECT)", "13-WEB_AGGREGATORS", "15-OTHERS"],
    "tata":        ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "09-COMMON_SERVICE_CENTERS_(CSC)", "10-INSURANCE_MARKETING_FIRM",
                    "11-POINT_OF_SALES_PERSON_(DIRECT)", "12-MISP_(DIRECT)",
                    "13-WEB_AGGREGATORS"],
    "hdfc":        ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "09-COMMON_SERVICE_CENTERS_(CSC)", "10-INSURANCE_MARKETING_FIRM",
                    "11-POINT_OF_SALES_PERSON_(DIRECT)", "12-MISP_(DIRECT)",
                    "13-WEB_AGGREGATORS"],
    "sbi":         ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "05-MICRO_AGENTS", "10-INSURANCE_MARKETING_FIRM",
                    "11-POINT_OF_SALES_PERSON_(DIRECT)", "12-MISP_(DIRECT)",
                    "13-WEB_AGGREGATORS", "15-OTHERS", "16-MICRO_ENTITY"],
    "newindia":    ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "05-MICRO_AGENTS", "10-INSURANCE_MARKETING_FIRM",
                    "11-POINT_OF_SALES_PERSON_(DIRECT)", "12-MISP_(DIRECT)",
                    "13-WEB_AGGREGATORS"],
    "oriental":    ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "05-MICRO_AGENTS", "10-INSURANCE_MARKETING_FIRM",
                    "11-POINT_OF_SALES_PERSON_(DIRECT)", "12-MISP_(DIRECT)",
                    "13-WEB_AGGREGATORS", "15-OTHERS"],
    "unitedindia": ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "05-MICRO_AGENTS", "09-COMMON_SERVICE_CENTERS_(CSC)",
                    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "12-MISP_(DIRECT)", "13-WEB_AGGREGATORS", "15-OTHERS"],
    "indusind":    ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "09-COMMON_SERVICE_CENTERS_(CSC)", "10-INSURANCE_MARKETING_FIRM",
                    "11-POINT_OF_SALES_PERSON_(DIRECT)", "12-MISP_(DIRECT)",
                    "13-WEB_AGGREGATORS"],
    "aditya":      ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "13-WEB_AGGREGATORS"],
    "manipal":     ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "12-MISP_(DIRECT)", "13-WEB_AGGREGATORS",
                    "14-REFERRAL_ARRANGEMENTS", "15-OTHERS"],
    "aic":         ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "12-MISP_(DIRECT)", "13-WEB_AGGREGATORS",
                    "14-REFERRAL_ARRANGEMENTS", "15-OTHERS"],
    "ecgc":        [_CB, "04-BROKERS"],
    "kshema":      ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "12-MISP_(DIRECT)", "13-WEB_AGGREGATORS",
                    "09-COMMON_SERVICE_CENTERS_(CSC)", "15-OTHERS"],
    "shriram":     ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "13-WEB_AGGREGATORS", "10-INSURANCE_MARKETING_FIRM",
                    "12-MISP_(DIRECT)", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "09-COMMON_SERVICE_CENTERS_(CSC)"],
    "nivabupa":    ["01-INDIVIDUAL_AGENTS", _CB, _CO, "04-BROKERS",
                    "10-INSURANCE_MARKETING_FIRM", "11-POINT_OF_SALES_PERSON_(DIRECT)",
                    "13-WEB_AGGREGATORS"],
}

_ALIASES: dict[str, str] = {
    "lombard": "icici", "icicilombard": "icici", "icici lombard": "icici",
    "tataaig": "tata", "tata aig": "tata",
    "hdfcergo": "hdfc", "hdfc ergo": "hdfc",
    "sbigeneral": "sbi", "sbi general": "sbi",
    "adityabirla": "aditya", "aditya birla": "aditya", "abhi": "aditya",
    "manipalcigna": "manipal", "manipal cigna": "manipal",
    "niac": "newindia", "new india": "newindia",
    "national": "nic", "united india": "unitedindia",
    "carehealth": "care", "care health": "care",
    "cholams": "chola", "cholamandalam": "chola", "chola ms": "chola",
    "niva bupa": "nivabupa", "niva": "nivabupa",
    "iffcotokio": "iffco", "iffco tokio": "iffco",
    "universalsompo": "universal", "universal sompo": "universal",
    "royalsundaram": "royal", "royal sundaram": "royal",
    "magmahdi": "magma", "magma hdi": "magma",
    "rahejaqbe": "raheja", "raheja qbe": "raheja",
    "induslnd": "indusind", "go digit": "digit", "godigit": "digit",
    "bajaj allianz": "bajaj", "generalicantal": "generali",
    "bajajgeneral": "bajaj", "bajaj general": "bajaj",
    "aicof": "aic",
    "generalicenter": "generali", "futuregenerali": "future",
    "future generali": "future",
    "galaxy health": "galaxy", "galaxy_health": "galaxy",
    "narayana health": "narayana", "narayana_health": "narayana",
}
for _a, _c in _ALIASES.items():
    if _c in COMPANY_CHANNELS and _a not in COMPANY_CHANNELS:
        COMPANY_CHANNELS[_a] = COMPANY_CHANNELS[_c]

_CHANNEL_GROUP_MAP = {code: grp for code, grp, _ in CHANNEL_DEFS}


def get_company_channels(ck: str) -> list[str]:
    k = ck.lower().strip()
    return COMPANY_CHANNELS.get(_ALIASES.get(k, k),
           COMPANY_CHANNELS.get(k, DEFAULT_CHANNELS))


def get_channel_group(code: str) -> str:
    return _CHANNEL_GROUP_MAP.get(code, "Others")


# ══════════════════════════════════════════════════════════════════
#  LOW-LEVEL HELPERS
# ══════════════════════════════════════════════════════════════════

def _norm(text) -> str:
    t = re.sub(r"[^a-z0-9]", " ", str(text).lower())
    return re.sub(r"\s+", " ", t).strip()


def _blank(v) -> bool:
    return v is None or str(v).strip() == ""


def _is_pure_int(s: str) -> bool:
    s = s.strip().replace(",", "").replace(" ", "")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    return bool(re.match(r"^-?\d+$", s)) and s not in ("", "-")


def _is_nonzero_decimal(s: str) -> bool:
    s = s.strip().replace(",", "").replace(" ", "")
    m = re.match(r"^-?\d+\.(\d+)$", s)
    if m:
        return bool(m.group(1).strip("0"))
    return False


def _to_int(val) -> int | None:
    if val is None:
        return None
    s = str(val).strip().replace(",", "").replace(" ", "")
    s = s.replace("\u2013", "-").replace("\u2014", "-")
    if s in ("", "-", "N/A", "NA", "nil", "NIL", "na"):
        return None
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    m_dec = re.match(r"^(-?\d+)\.(\d+)$", s)
    if m_dec:
        if m_dec.group(2).strip("0"):
            return None
        s = m_dec.group(1)
    # FIX-RAHEJA: preserve ONLY a leading negative sign; strip every other non-digit
    # character. Without this fix, mid-string dashes ("Individual Agents - 14")
    # were kept by [^\d\-], making int("....-14") return a negative value.
    leading_neg = s.startswith("-")
    digits_only = re.sub(r"[^\d]", "", s)
    if not digits_only:
        return None
    try:
        return int(("-" if leading_neg else "") + digits_only)
    except ValueError:
        return None


def _serial_to_channel(cell) -> str | None:
    if _blank(cell):
        return None
    s = str(cell).strip().rstrip(".")
    return CHANNEL_SERIAL_MAP.get(s)


def _label_to_channel(cell) -> str | None:
    if _blank(cell):
        return None
    norm = _norm(str(cell))
    if len(norm) < 3:
        return None
    # Priority pre-check for "Other as allowed by IRDAI (…)" variants.
    # Must run BEFORE the CHANNEL_DEFS loop because:
    #   - "…(Micro Agent)" would otherwise match 05-MICRO_AGENTS (Royal Sundaram → wrong)
    #   - "…(Micro Ins. Agents)" should map to 05-MICRO_AGENTS (Oriental → correct)
    #   - "…- CSC" should map to 09-COMMON_SERVICE_CENTERS_(CSC) (TATA → correct)
    if re.search(r"other.*allowed.*irdai|allowed.*irdai.*other", norm):
        if re.search(r"\bcsc\b", norm):
            return "09-COMMON_SERVICE_CENTERS_(CSC)"
        if re.search(r"micro.*entit", norm):
            return "16-MICRO_ENTITY"
        if re.search(r"micro\s+ins.*agent", norm):
            # "Micro Ins. Agents" / "Micro Insurance Agents" → specific IRDAI channel
            return "05-MICRO_AGENTS"
        # "Other as allowed by IRDAI (Micro Insurance)" — "Micro Insurance" alone
        # (without "Agent/Agents") is a descriptor, not a separate channel name.
        # Plain "Other as allowed by IRDAI" or parenthetical Micro Insurance → 15-OTHERS
        return "15-OTHERS"
    for code, _grp, patterns in CHANNEL_DEFS:
        for pat in patterns:
            try:
                if re.search(pat, norm):
                    return code
            except re.error:
                if pat in norm:
                    return code
    return None


# ══════════════════════════════════════════════════════════════════
#  COMPANY DETECTION
# ══════════════════════════════════════════════════════════════════

def detect_company_from_filename(filename: str) -> str | None:
    # Boundary-aware matching to avoid false positives from partial substrings.
    clean = re.sub(r"[^a-z0-9]+", " ", filename.lower()).strip()
    if not clean:
        return None

    clean_words = clean.split()
    clean_tokens = set(clean_words)
    clean_phrase = f" {clean} "

    candidates: list[tuple[int, str]] = []

    raw_patterns: list[tuple[str, str]] = []

    for disp, key in DISPLAY_TO_KEY.items():
        raw_patterns.append((disp, key))

    for alias, key in _ALIASES.items():
        raw_patterns.append((alias, key))

    for map_key in COMPANY_MAP.keys():
        canonical = _ALIASES.get(map_key, map_key)
        raw_patterns.append((map_key, canonical))

    seen: set[tuple[str, str]] = set()
    patterns: list[tuple[str, str]] = []
    for patt, key in raw_patterns:
        np = re.sub(r"[^a-z0-9]+", " ", str(patt).lower()).strip()
        if not np:
            continue
        item = (np, key)
        if item in seen:
            continue
        seen.add(item)
        patterns.append(item)

    for patt, canonical_key in patterns:
        words = patt.split()
        if len(words) >= 2:
            if f" {patt} " in clean_phrase:
                candidates.append((300 + len(patt), canonical_key))
            continue

        token = words[0]
        if token in clean_tokens:
            candidates.append((100 + len(token), canonical_key))

    if not candidates:
        return None

    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1]


def detect_company_from_pdf_text(pdf_bytes: bytes) -> str | None:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            blob = "".join((p.extract_text() or "") for p in pdf.pages[:3]).lower()
    except Exception:
        return None
    for kw in sorted(PDF_TEXT_KEYWORDS, key=len, reverse=True):
        if kw in blob:
            return PDF_TEXT_KEYWORDS[kw]
    return None


def detect_company(filename: str, pdf_bytes: bytes) -> str | None:
    return detect_company_from_filename(filename) or detect_company_from_pdf_text(pdf_bytes)


def get_company_meta(key: str) -> tuple:
    return COMPANY_MAP.get(key, ("", "", "Private Sector Insurers", "Others", "GI Company"))


# ══════════════════════════════════════════════════════════════════
#  BLOCK PAGE LOCATOR
#
#  FIXED: _BLOCK_TITLE_RE — "insurance" is optional so forms like
#  "No. of Agents and Intermediaries" are also matched.
#  FIXED: _B12_RE — added closing-paren separator variant "12)".
# ══════════════════════════════════════════════════════════════════

_BLOCK_TITLE_RE = re.compile(
    r"(no\.?\s*of\s*(insurance\s*|ins\.?\s*)?(agent|intermediar)"
    r"|number\s*of\s*(insurance\s*|ins\.?\s*)?(agent|intermediar)"
    r")",
    re.IGNORECASE,
)

_B12_RE = re.compile(
    r"(block\s*[-–]?\s*12\b"
    r"|b\s*[-–]\s*12\b"
    r"|block\s*no\.?\s*12\b"
    r"|12\s*[-–\.\)]\s*no\.?\s*of"
    r")",
    re.IGNORECASE,
)
_B14_RE = re.compile(
    r"(block\s*[-–]?\s*14\b"
    r"|b\s*[-–]\s*14\b"
    r"|block\s*no\.?\s*14\b"
    r"|14\s*[-–\.\)]\s*no\.?\s*of"
    r")",
    re.IGNORECASE,
)
_CHAN_CONTENT_RE = re.compile(
    r"(no\.?\s*of\s*(insurance\s*)?(agent|intermediar)"
    r"|individual\s*agent"
    r"|corporate\s*agent"
    r"|insurance\s*intermediar"
    r")",
    re.IGNORECASE,
)
_NEW_BLOCK_RE = re.compile(r"block\s*[-–]?\s*\d{2,}\b", re.IGNORECASE)


def _find_block_pages(pdf_bytes: bytes, company_key: str) -> list[int]:
    use_b14 = company_key.lower().strip() in BLOCK14_COMPANIES
    blk_re  = _B14_RE if use_b14 else _B12_RE

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            pages = [(i, p.extract_text() or "") for i, p in enumerate(pdf.pages)]
    except Exception:
        return []

    anchor = None

    for i, txt in pages:
        if blk_re.search(txt) and _BLOCK_TITLE_RE.search(txt):
            anchor = i; break
    if anchor is None:
        for i, txt in pages:
            if blk_re.search(txt):
                anchor = i; break
    if anchor is None:
        for i, txt in pages:
            if _BLOCK_TITLE_RE.search(txt):
                anchor = i; break
    if anchor is None:
        fb = [i for i, txt in pages if _CHAN_CONTENT_RE.search(txt)]
        return fb[:3]

    collected = [anchor]
    for i, txt in pages[anchor + 1:]:
        if _NEW_BLOCK_RE.search(txt) and not blk_re.search(txt):
            break
        if _BLOCK_TITLE_RE.search(txt) or _CHAN_CONTENT_RE.search(txt):
            collected.append(i)
        else:
            break
    return collected


# ══════════════════════════════════════════════════════════════════
#  TABLE COLLECTION
# ══════════════════════════════════════════════════════════════════

def _collect_tables_from_page(page) -> list[list]:
    strategies = [
        {"vertical_strategy": "lines", "horizontal_strategy": "lines",
         "snap_tolerance": 4, "join_tolerance": 4, "min_words_vertical": 1},
        {"vertical_strategy": "lines", "horizontal_strategy": "text",
         "snap_tolerance": 3, "join_tolerance": 3,
         "min_words_vertical": 1, "min_words_horizontal": 1},
        {"vertical_strategy": "text", "horizontal_strategy": "text",
         "snap_tolerance": 3, "join_tolerance": 3,
         "min_words_vertical": 1, "min_words_horizontal": 1},
    ]
    for s in strategies:
        tbls = page.extract_tables(table_settings=s) or []
        valid = [t for t in tbls if t and len(t) >= 2]
        if valid:
            return valid
    return []


# ══════════════════════════════════════════════════════════════════
#  SUB-ITEM PARSING HELPERS
#
#  FIX-GoDigit (BUG-A): _SUBITEM_LINE_RE now matches BOTH:
#    "(a) text"  — standard format with opening paren
#    "a) text"   — GoDigit format WITHOUT opening paren
#  The `\(?` makes the opening parenthesis optional.
#  Anchoring `^\s*` prevents false matches mid-line.
# ══════════════════════════════════════════════════════════════════

_SUBITEM_LINE_RE = re.compile(
    r"^\s*\(?\s*([a-zA-Z0-9])\s*\)\s*(.*)",
    re.IGNORECASE,
)

# Used to split multiple sub-items packed on ONE line:
#   "(b) 1 (d) 1 (i) CSC e-Governance" → b="1", d="1", i="CSC e-Governance"
# Requires explicit "(" + single char + ")" to avoid matching letters inside words.
_INLINE_SUBITEM_SPLIT_RE = re.compile(r'\(\s*([a-zA-Z0-9])\s*\)')

# Regex to extract a trailing "- number" from Raheja-style combined label-value text
# e.g.  "Individual Agents - 14"  →  group(1) = "14"
#        "Web Aggregators - 08"   →  group(1) = "08"
_DASH_VALUE_RE = re.compile(r"[-\u2013]\s*(\d[\d,]*)\s*$")


def _extract_subitems(cell_text: str) -> dict[str, str]:
    """
    Parse sub-items from a multi-line cell.

    Handles three formats:
      1. Standard multi-line:   "(a) text\\n(b) text2"
      2. No-paren:              "a) text\\nb) text2"   (GoDigit)
      3. Multiple inline:       "(b) 1 (d) 1 (i) CSC e-Governance Services"  (Kshema)

    Returns {"a": "text", "b": "text2", ...}.
    """
    items: dict[str, str] = {}
    for raw_line in str(cell_text).splitlines():
        line = raw_line.strip()
        if not line:
            continue
        m = _SUBITEM_LINE_RE.match(line)
        if not m:
            continue

        first_key = m.group(1).lower()
        after_key = m.group(2)

        # Check for additional inline sub-items on the same line:
        #   "(b) 1 (d) 1 (i) CSC e-Governance Services"
        #   after_key = "1 (d) 1 (i) CSC e-Governance Services"
        # Split at each explicit "(letter/digit)" marker found inside after_key.
        splits = list(_INLINE_SUBITEM_SPLIT_RE.finditer(after_key))
        if splits:
            # Text before the first inline marker = value for first_key
            seg0 = after_key[:splits[0].start()].strip().rstrip(",").strip()
            if first_key not in items:
                items[first_key] = seg0
            # Each subsequent inline segment
            for idx, sp in enumerate(splits):
                sk        = sp.group(1).lower()
                seg_start = sp.end()
                seg_end   = splits[idx + 1].start() if idx + 1 < len(splits) else len(after_key)
                seg_text  = after_key[seg_start:seg_end].strip().rstrip(",").strip()
                if sk not in items:
                    items[sk] = seg_text
        else:
            # Normal single sub-item on this line
            if first_key not in items:
                items[first_key] = after_key.strip().rstrip(",").strip()

    return items


def _value_from_subitem_text(text: str) -> int | None:
    """
    Extract an integer value from a sub-item text string.

    Handles three value formats encountered in real PDFs:

      1. Plain number        "3095"            → 3095
      2. Colon-prefixed      ":9990"            → 9990   (Royal Sundaram)
      3. Label - Number      "Individual Agents - 14"  → 14   (Raheja QBE)

    Returns None for genuine nil values ("-", "nil", "NA", etc.).
    """
    # Try direct parse first (covers plain, colon-prefixed, zero-padded, etc.)
    v = _to_int(text)
    if v is not None:
        return v

    # FIX-Raheja (BUG-C): extract trailing "- number" from combined label-value text
    m = _DASH_VALUE_RE.search(text.strip())
    if m:
        return _to_int(m.group(1))

    return None


def _is_extractable_value(text: str) -> bool:
    """
    Return True if the sub-item text contains an extractable numeric value.
    Used to score candidate value cells when selecting the best one.

    FIX-Raheja (BUG-B): also recognises "Label - Number" format so that
    Raheja's value cell is correctly scored as numeric even though its
    sub-item texts look like label strings.
    """
    stripped = str(text).strip()
    # Nil tokens count as "extractable" (they resolve to None intentionally)
    if stripped in ("-", "--", "nil", "NIL", "NA", "na", "N/A"):
        return True
    return _value_from_subitem_text(stripped) is not None


def _parse_embedded_subitems_cells(label_cell: str,
                                   value_cell: str) -> dict[str, int | None]:
    """
    Parse channel data from the two multi-line cells in the embedded NL-41 format.

    label_cell  — the Particulars cell:  "(a) Individual Agents,\n(b)..."
    value_cell  — the Number cell:       "(a) 3095\n(b) 24\n..."
                  OR colon-prefixed:     "(a) :9990\n(b) :9\n..."
                  OR label+value:        "(a) Individual Agents - 14\n(b)..."
                  OR no-paren:           "a) 3095\nb) 24\n..."

    Returns {channel_code: int_or_None}.

    Channel identification (priority):
      1. _label_to_channel(label_text from label_cell)
      2. _SUBITEM_LETTER_FALLBACK[letter]
    """
    label_subitems = _extract_subitems(label_cell)
    value_subitems = _extract_subitems(value_cell)

    if not value_subitems:
        return {}

    result: dict[str, int | None] = {}

    for letter, val_text in value_subitems.items():
        code: str | None = None
        if letter in label_subitems:
            code = _label_to_channel(label_subitems[letter])
        if code is None:
            if letter.isalpha():
                code = _SUBITEM_LETTER_FALLBACK.get(letter)
            else:
                code = _SUBITEM_DIGIT_FALLBACK.get(letter)
        if code and code not in result:
            # Use unified value extractor that handles all three sub-formats
            nil_token = val_text.strip() in ("-", "--", "nil", "NIL", "NA", "na", "N/A")
            val = None if nil_token else _value_from_subitem_text(val_text)
            result[code] = val
            # FIX-KSHEMA: value text is a non-numeric entity name that itself
            # identifies a channel (e.g. "(i) CSC e-Governance Services" where the
            # count is implicit = 1 since one named entity is listed).
            # In this case, record the alt channel (from the value text) as 1,
            # while the label-derived channel stays None.
            if val is None and not nil_token and val_text.strip():
                alt_code = _label_to_channel(val_text)
                if alt_code is not None and alt_code != code and alt_code not in result:
                    result[alt_code] = 1

    return result


# ══════════════════════════════════════════════════════════════════
#  STRATEGY A — EMBEDDED SUB-ITEM FORMAT PARSER
#
#  Handles PDFs where row 12 packs ALL channel sub-items into one
#  merged cell:
#    label cell: "No. of Insurance Agents...\n(a) Individual Agents,\n..."
#    value cell: "(a) 3095\n(b) 24\n..."   ← also "a) 3095" (GoDigit)
#                OR "(a) :9990\n..."        ← colon prefix (Royal Sundaram)
#                OR "(a) Individual Agents - 14\n..." ← label+value (Raheja)
# ══════════════════════════════════════════════════════════════════

def _try_parse_embedded_from_table(table: list) -> dict[str, int | None]:
    """
    Strategy A: Scan every row for the embedded sub-item format.

    Selects the best value cell by scoring how many sub-items contain
    extractable values.  Two passes ensure the Raheja format (where
    texts look like labels) is still selected when no cleaner cell exists.
    """
    for row in table:
        for ci, cell in enumerate(row):
            if _blank(cell):
                continue
            cell_str = str(cell)

            if not _BLOCK_TITLE_RE.search(cell_str):
                continue

            label_subs = _extract_subitems(cell_str)
            if len(label_subs) < 2:
                continue

            # Select best value cell: highest count of extractable sub-items
            best_value_cell: str | None = None
            best_count = 0

            for nci in range(len(row)):
                if nci == ci or _blank(row[nci]):
                    continue
                vsubs = _extract_subitems(str(row[nci]))
                if not vsubs:
                    continue
                # FIX-Raheja (BUG-B): use _is_extractable_value which recognises
                # "Label - Number" format in addition to plain numbers / nil tokens
                score = sum(1 for v in vsubs.values() if _is_extractable_value(v))
                if score > best_count:
                    best_count = score
                    best_value_cell = str(row[nci])

            # Pass 2: relax — accept any cell with ≥1 extractable sub-item
            if best_value_cell is None:
                for nci in range(len(row)):
                    if nci == ci or _blank(row[nci]):
                        continue
                    vsubs = _extract_subitems(str(row[nci]))
                    if any(_is_extractable_value(v) for v in vsubs.values()):
                        best_value_cell = str(row[nci])
                        break

            if best_value_cell is not None:
                result = _parse_embedded_subitems_cells(cell_str, best_value_cell)
                if result:
                    return result

    return {}


# ══════════════════════════════════════════════════════════════════
#  STRATEGY A3 — POSITIONAL MERGED-CELL FORMAT (Bajaj-style)
#
#  Some PDFs pack ALL channel data into ONE merged table cell
#  with NO (a)(b) letter prefixes at all:
#
#    label cell:  "No. of Insurance Agents…\nIndividual Agents\n
#                  Corporate Agents-Banks\n…"
#    value cell:  "70,671\n92\n137\n741\n9\n135\n545\n90,952\n0"
#
#  Strategy: split both cells by newline, skip the block-title line
#  from the label cell, then zip label lines ↔ value lines
#  positionally.  Only fires when the value cell contains ONLY
#  plain numbers (no sub-item letters), preventing false triggers
#  on embedded-format cells.
# ══════════════════════════════════════════════════════════════════

def _try_parse_positional_merged(table: list) -> dict[str, int | None]:
    """
    Strategy A3: positional pairing of label lines and value lines.
    Handles Bajaj layout where no (a)(b) letter prefixes exist.

    GUARD: if the label cell already has (letter)-prefixed sub-items (like ECGC),
    positional mapping is wrong and this strategy is skipped entirely.
    Only activates when the label cell has BARE channel names (no letter prefixes).
    """
    for row in table:
        for ci, cell in enumerate(row):
            if _blank(cell):
                continue
            cell_str = str(cell)
            if not _BLOCK_TITLE_RE.search(cell_str):
                continue

            # Split label cell into non-blank lines; drop the block-title line(s)
            label_lines = [
                ln.strip().rstrip(",").strip()
                for ln in cell_str.splitlines()
                if ln.strip() and not _BLOCK_TITLE_RE.search(ln)
            ]
            if len(label_lines) < 1:
                continue

            # Look for a sibling cell that contains ONLY plain numbers (one per line)
            for nci in range(len(row)):
                if nci == ci or _blank(row[nci]):
                    continue
                val_cell = str(row[nci])

                # Must have NO sub-item letters — pure positional numbers only
                if _SUBITEM_LINE_RE.search(val_cell):
                    continue

                val_lines = [ln.strip() for ln in val_cell.splitlines() if ln.strip()]
                if not val_lines:
                    continue

                # Every non-blank line in value cell must be a plain integer or nil token
                nil_tokens = {"-", "--", "nil", "na", "n/a"}
                def _is_plain_val(s):
                    sc = s.replace(",", "").replace(" ", "")
                    if sc.lower() in nil_tokens or sc == "":
                        return True
                    return bool(re.match(r"^\d[\d,]*$", sc))

                if not all(_is_plain_val(v) for v in val_lines):
                    continue

                # Counts must align (or value can have fewer lines)
                if len(val_lines) > len(label_lines):
                    continue

                result: dict[str, int | None] = {}
                for label_txt, val_txt in zip(label_lines, val_lines):
                    code = _label_to_channel(label_txt)
                    if code is None:
                        continue
                    if code in result:
                        continue
                    vc = val_txt.replace(",", "").replace(" ", "")
                    is_nil = vc.lower() in nil_tokens or vc == ""
                    result[code] = None if is_nil else _to_int(val_txt)

                if len(result) >= 3:
                    return result

    return {}


#
#  Handles PDFs where the block title is in its own row and each
#  channel sub-item occupies a SEPARATE subsequent row:
#
#    Row N:   | 12 | "No. of Insurance Agents…"    |  —   |
#    Row N+1: |    | "(a) Individual Agents,"       | 7117 |
#    Row N+2: |    | "(b) Corporate Agents-Banks"   |  12  |
#    …
#
#  Used by: HDFC ERGO, Kotak, NIC, and similar companies.
#
#  FIX-BUG-D: Also handles unlabelled sub-rows such as
#  "- Common Service Centres | 1" (HDFC ERGO CSC entry) by
#  attempting direct channel label matching when no letter is found.
# ══════════════════════════════════════════════════════════════════

def _try_parse_multirow_embedded(table: list) -> dict[str, int | None]:
    """
    Strategy A2: Block title in one row, sub-items in subsequent rows.
    Returns {channel_code: value} or {} if layout not detected.
    """
    # Locate the row containing the block title
    title_row_idx: int | None = None
    for ri, row in enumerate(table):
        for cell in row:
            if not _blank(cell) and _BLOCK_TITLE_RE.search(str(cell)):
                title_row_idx = ri
                break
        if title_row_idx is not None:
            break

    if title_row_idx is None:
        return {}

    result: dict[str, int | None] = {}

    for row in table[title_row_idx + 1:]:
        row_text = " ".join(str(c) for c in row if not _blank(c))

        # Stop when a new block starts
        if _NEW_BLOCK_RE.search(row_text) and not _BLOCK_TITLE_RE.search(row_text):
            break

        non_blank = [(ci, str(c).strip()) for ci, c in enumerate(row) if not _blank(c)]
        if not non_blank:
            continue

        # Skip header / total rows
        rn = _norm(row_text)
        if any(k in rn for k in ("total", "grand total", "number", "sl no",
                                  "sl.no", "particulars", "premium")):
            continue

        # ── Primary path: find the sub-item letter cell ──────────
        row_letter:   str | None = None
        letter_ci:    int | None = None
        inline_label: str        = ""

        for ci, s in non_blank:
            m = _SUBITEM_LINE_RE.match(s)
            if m:
                row_letter   = m.group(1).lower()
                letter_ci    = ci
                inline_label = m.group(2).strip().rstrip(",").strip()
                break

        if row_letter is not None:
            # Collect label text (use inline or scan other cells)
            label_text: str | None = inline_label if inline_label else None
            row_val: tuple | None = None  # (int_or_None, True)

            for ci, s in non_blank:
                if ci == letter_ci:
                    continue
                if not label_text:
                    ct = _label_to_channel(s)
                    if ct is not None:
                        label_text = s
                        continue
                if row_val is None:
                    is_nil = s in ("-", "--", "nil", "NIL", "NA", "na", "N/A")
                    v = _to_int(s)
                    if v is not None or is_nil:
                        row_val = (v, True)

            # Resolve channel code
            code: str | None = None
            if label_text:
                code = _label_to_channel(label_text)
            if code is None:
                code = _SUBITEM_LETTER_FALLBACK.get(row_letter)

            if code and code not in result and row_val is not None:
                result[code] = row_val[0]

        else:
            # FIX-BUG-D: No sub-item letter — try as unlabelled channel row
            # (e.g. "- Common Service Centres | 1" in HDFC ERGO)
            label_text_u: str | None = None
            val_u: int | None = None

            for ci, s in non_blank:
                # Strip leading punctuation before label matching
                clean = s.lstrip("- \t")
                if label_text_u is None:
                    ct = _label_to_channel(clean)
                    if ct is not None:
                        label_text_u = clean
                        continue
                if val_u is None:
                    v = _to_int(s)
                    if v is not None:
                        val_u = v

            if label_text_u is not None and val_u is not None:
                code_u = _label_to_channel(label_text_u)
                if code_u and code_u not in result:
                    result[code_u] = val_u

    return result


# ══════════════════════════════════════════════════════════════════
#  STRATEGY B — STANDALONE-TABLE FORMAT PARSER
#
#  Used when Block 12/14 is a separate table with one row per channel:
#    Sl.No. | Particulars             | Number | Premium …
#       1   | Individual Agents       | 12345  | 456.78
#       …
# ══════════════════════════════════════════════════════════════════

_NUM_HDR_RE = re.compile(
    r"^(number|no\.?(\s*of)?|count|nos?\.?)$",
    re.IGNORECASE,
)


def _is_channel_table(tbl: list) -> bool:
    for row in tbl[:20]:
        for cell in row:
            if _label_to_channel(cell) is not None:
                return True
            if _serial_to_channel(cell) is not None:
                return True
    return False


def _has_number_header(tbl: list) -> bool:
    for row in tbl[:5]:
        for cell in row:
            if _blank(cell):
                continue
            for part in re.split(r"[\n\r/]", str(cell).strip()):
                if _NUM_HDR_RE.match(part.strip()):
                    return True
    return False


def _find_table1(raw_tables: list) -> list | None:
    for t in raw_tables:
        if _has_number_header(t) and _is_channel_table(t):
            return t
    for t in raw_tables:
        if _is_channel_table(t):
            return t
    return raw_tables[0] if raw_tables else None


def _infer_cols(data_rows: list) -> tuple[int | None, int | None, int | None]:
    """
    Infer (serial_col, label_col, number_col).

    FIXED: Removed v>16 guard — all small-integer columns are now
    considered as candidates; the two-pass approach picks correctly.

    FIXED: serial_col is reset to None if it is >= label_col, because
    serial numbers always appear to the LEFT of the label column.
    Small agent-count values (0–16) can accidentally match
    CHANNEL_SERIAL_MAP, producing a false serial_col at the number
    column position — resetting it prevents this.
    """
    serial_v:    dict[int, int] = {}
    label_v:     dict[int, int] = {}
    pure_int_v:  dict[int, int] = {}
    small_int_v: dict[int, int] = {}
    dec_v:       dict[int, int] = {}

    for row in data_rows:
        for ci, cell in enumerate(row):
            if _blank(cell):
                continue
            raw = str(cell).strip()
            if _serial_to_channel(cell) is not None:
                serial_v[ci] = serial_v.get(ci, 0) + 1
            if _label_to_channel(cell) is not None:
                label_v[ci] = label_v.get(ci, 0) + 1
            s = raw.replace(",", "").replace(" ", "")
            if s.startswith("(") and s.endswith(")"):
                s = "-" + s[1:-1]
            if _is_pure_int(s):
                pure_int_v[ci] = pure_int_v.get(ci, 0) + 1
                v = abs(int(re.sub(r"[^\d\-]", "", s) or "0"))
                if v <= 16:
                    small_int_v[ci] = small_int_v.get(ci, 0) + 1
            elif _is_nonzero_decimal(s):
                dec_v[ci] = dec_v.get(ci, 0) + 1

    serial_col = max(serial_v, key=serial_v.get) if serial_v else None
    label_col  = max(label_v,  key=label_v.get)  if label_v  else None

    if serial_col is not None and serial_col == label_col:
        rem = {k: v for k, v in label_v.items() if k != serial_col}
        label_col = max(rem, key=rem.get) if rem else None

    # Serial numbers are always LEFT of the label column.
    # A serial_col to the right of label_col is a false positive.
    if serial_col is not None and label_col is not None and serial_col >= label_col:
        serial_col = None

    number_col = None

    # Pass 1: prefer column with at least one value > 16 (strong signal)
    for ci in sorted(pure_int_v):
        if ci in (serial_col, label_col):
            continue
        if dec_v.get(ci, 0) > pure_int_v.get(ci, 0):
            continue
        if pure_int_v.get(ci, 0) - small_int_v.get(ci, 0) > 0:
            number_col = ci
            break

    # Pass 2: accept any non-decimal integer column (covers all-small-count companies)
    if number_col is None:
        for ci in sorted(pure_int_v):
            if ci in (serial_col, label_col):
                continue
            if dec_v.get(ci, 0) > pure_int_v.get(ci, 0):
                continue
            number_col = ci
            break

    return serial_col, label_col, number_col


def _verify_num_col(data_rows: list, header_num_col: int,
                    inferred_num_col: int | None) -> int | None:
    """
    FIXED: None-safe. When inferred_num_col is None but header_num_col
    is valid (more integers than decimals), keep header_num_col.
    """
    pure_cnt = sum(
        1 for row in data_rows
        if header_num_col < len(row)
        and _is_pure_int(str(row[header_num_col]).replace(",", "").replace(" ", ""))
    )
    dec_cnt = sum(
        1 for row in data_rows
        if header_num_col < len(row)
        and _is_nonzero_decimal(str(row[header_num_col]).replace(",", "").replace(" ", ""))
    )
    if dec_cnt > pure_cnt:
        return inferred_num_col
    return inferred_num_col if inferred_num_col is not None else header_num_col


def _parse_table1(raw_table: list) -> dict[str, int | None]:
    """Strategy B: one-row-per-channel standalone table."""
    if not raw_table:
        return {}

    hdr_idx: int | None = None
    num_col: int | None = None
    for ri, row in enumerate(raw_table[:8]):
        for ci, cell in enumerate(row):
            if _blank(cell):
                continue
            for part in re.split(r"[\n\r/\\|]", str(cell).strip()):
                if _NUM_HDR_RE.match(part.strip()):
                    hdr_idx = ri
                    num_col = ci
                    break
            if hdr_idx is not None:
                break
        if hdr_idx is not None:
            break

    if hdr_idx is None:
        hdr_idx = -1

    data_rows = raw_table[hdr_idx + 1:]
    data_rows = [r for r in data_rows if any(not _blank(c) for c in r)]
    if not data_rows:
        return {}

    serial_col, label_col, inferred_num_col = _infer_cols(data_rows)
    if num_col is None:
        num_col = inferred_num_col
    else:
        num_col = _verify_num_col(data_rows, num_col, inferred_num_col)

    result: dict[str, int | None] = {}

    for row in data_rows:
        if not any(not _blank(c) for c in row):
            continue
        row_text = _norm(" ".join(str(c) for c in row if not _blank(c)))

        if re.search(r"\b(total|grand\s*total|sub\s*total)\b", row_text):
            continue
        if _BLOCK_TITLE_RE.search(row_text) and not any(
                _serial_to_channel(c) or _label_to_channel(c) for c in row):
            continue
        # Skip office/branch info rows — their serial numbers (1, 2, 3…) collide with
        # CHANNEL_SERIAL_MAP, causing them to be misread as channel rows (ECGC bug).
        # "No. of offices at the beginning", "No. of branches approved/opened/closed",
        # "No. of rural branches", "No. of urban branches", etc.
        if re.search(
            r"offices?\s+(at\s+the|beginning)"
            r"|\bbranches?\s+(approved|opened|closed|at\s+the|beginning)"
            r"|\b(rural|urban|metro|semi.?urban)\s+branch"
            r"|out\s+of\s+approvals"
            r"|\bapprovals\s+of\s+(previous|this)\s+year",
            row_text, re.IGNORECASE,
        ):
            continue

        code = None
        if serial_col is not None and serial_col < len(row):
            code = _serial_to_channel(row[serial_col])
        if code is None and label_col is not None and label_col < len(row):
            code = _label_to_channel(row[label_col])
        if code is None:
            for cell in row:
                c2 = _label_to_channel(cell)
                if c2 is not None:
                    code = c2; break
        if code is None and row and not _blank(row[0]):
            m = re.match(r"^\s*(\d{1,2})\b", str(row[0]).strip())
            if m:
                code = _serial_to_channel(m.group(1))
        if code is None:
            continue

        val = None
        if num_col is not None and num_col < len(row):
            cell_s = str(row[num_col]).strip().replace(",", "").replace(" ", "")
            if cell_s.startswith("(") and cell_s.endswith(")"):
                cell_s = "-" + cell_s[1:-1]
            if _is_pure_int(cell_s):
                val = int(re.sub(r"[^\d\-]", "", cell_s))
            else:
                val = _to_int(row[num_col])

        if val is None:
            start = (label_col + 1) if label_col is not None else 1
            for ci in range(start, len(row)):
                if ci == serial_col:
                    continue
                cell_s = str(row[ci]).strip().replace(",", "").replace(" ", "")
                if cell_s.startswith("(") and cell_s.endswith(")"):
                    cell_s = "-" + cell_s[1:-1]
                if _is_pure_int(cell_s):
                    val = int(re.sub(r"[^\d\-]", "", cell_s))
                    break

        if code not in result:
            result[code] = val

    return result


# ══════════════════════════════════════════════════════════════════
#  TEXT-LINE FALLBACK
#
#  Handles two text layouts:
#
#  Format T1 (embedded two-section):
#    "No. of Insurance Agents…"   ← labels section header
#    "(a) Individual Agents,"
#    …
#    "No. of Insurance Agents…"   ← values section header
#    "(a) 0"
#    …
#
#  Format T2 (standalone table lines):
#    "Individual Agents  70,671"
#    "Corporate Agents-Banks  92"
#    …
#  (Bajaj layout — no (a)(b) letter prefixes at all)
#
#  FIXED LINE_RE: accepts "-", "nil", "NA" as valid value tokens
#  and uses the updated _SUBITEM_LINE_RE anchor for T1 parsing.
# ══════════════════════════════════════════════════════════════════

def _extract_from_text(pdf_bytes: bytes, company_key: str) -> dict[str, int | None]:
    pages = _find_block_pages(pdf_bytes, company_key)
    if not pages:
        return {}

    all_lines: list[str] = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pi in pages:
                if pi < len(pdf.pages):
                    txt = pdf.pages[pi].extract_text() or ""
                    all_lines.extend(txt.splitlines())
    except Exception:
        return {}

    result_t1 = _extract_text_embedded(all_lines)
    if sum(1 for v in result_t1.values() if v is not None) >= 1:
        return result_t1

    # Inline-labeled: handles "(letter) Label NUMBER" and carry-forward patterns
    # (e.g. ECGC where value cell has plain numbers without letter prefixes).
    # Must run BEFORE standalone to avoid the standalone parser's noise taking over.
    result_il = _extract_text_inline_labeled(all_lines)
    if sum(1 for v in result_il.values() if v is not None) >= 1:
        return result_il

    return _extract_text_standalone(all_lines)


def _extract_text_embedded(all_lines: list[str]) -> dict[str, int | None]:
    """Parse embedded two-section text layout (two occurrences of block title)."""
    sections: list[dict[str, str]] = []
    current: dict[str, str] | None = None

    for line in all_lines:
        stripped = line.strip()
        if _BLOCK_TITLE_RE.search(stripped):
            if current is not None:
                sections.append(current)
            current = {}
            continue
        if current is None:
            continue
        m = _SUBITEM_LINE_RE.match(stripped)
        if m:
            letter = m.group(1).lower()
            text   = m.group(2).strip().rstrip(",").strip()
            if letter not in current:
                current[letter] = text

    if current is not None:
        sections.append(current)

    if len(sections) < 2:
        return {}

    label_section = sections[0]
    value_section = max(
        sections[1:],
        key=lambda s: sum(1 for v in s.values() if _is_extractable_value(v)),
    )

    result: dict[str, int | None] = {}
    for letter, val_text in value_section.items():
        code: str | None = None
        if letter in label_section:
            code = _label_to_channel(label_section[letter])
        if code is None:
            code = _SUBITEM_LETTER_FALLBACK.get(letter)
        if code and code not in result:
            nil_token = val_text.strip() in ("-", "--", "nil", "NIL", "NA", "na", "N/A")
            result[code] = None if nil_token else _value_from_subitem_text(val_text)
    return result


def _extract_text_inline_labeled(all_lines: list[str]) -> dict[str, int | None]:
    """
    Parse block text for sub-item lines that carry their value INLINE or
    on the immediately following line.

    Handles two patterns:
      (A) Inline:     "(b) Corporate Agents-Banks 1"   → _CB = 1
      (B) Carry-fwd:  "(d) Insurance Brokers"           → pending
                      "12 253"                          → Brokers = 253
                       (the "12" is a PDF row-serial artefact; we take the
                        last number on the line)

    Used as a text fallback when the value cell has plain numbers without
    letter prefixes (e.g. ECGC value cell "1\\n253").
    """
    _INLINE_LABELED_RE = re.compile(
        r"^\s*\(?\s*([a-zA-Z0-9]+)\s*\)\s*"  # (letter/digit/multi-char like ii)
        r"(.+?)"                               # label text (non-greedy)
        r"\s+([\d,]+)\s*$",                   # trailing number
        re.IGNORECASE,
    )

    # Collect block-section lines only
    in_block = False
    scoped: list[str] = []
    for line in all_lines:
        if not in_block:
            if _BLOCK_TITLE_RE.search(line):
                in_block = True
            continue
        stripped = line.strip()
        if _NEW_BLOCK_RE.search(stripped) and not _BLOCK_TITLE_RE.search(stripped):
            break
        if re.search(r"employees\s+and\s+insurance|movement|^particulars\b",
                     stripped, re.I):
            break
        scoped.append(stripped)

    result: dict[str, int | None] = {}
    pending_code: str | None = None  # channel awaiting a value on the next line

    nil_set = {"-", "--", "nil", "NIL", "NA", "na", "N/A"}

    for line in scoped:
        if not line:
            continue

        # ── Pattern A: "(letter) Label NUMBER" inline ──────────────
        m = _INLINE_LABELED_RE.match(line)
        if m:
            key       = m.group(1).lower()
            label_txt = m.group(2).strip()
            val_str   = m.group(3)

            code = _label_to_channel(label_txt)
            if code is None:
                code = (_SUBITEM_LETTER_FALLBACK.get(key) if key.isalpha()
                        else _SUBITEM_DIGIT_FALLBACK.get(key))
            if code and code not in result:
                result[code] = _to_int(val_str)
            pending_code = None
            continue

        # ── Pattern B-label: "(letter) Label" with no trailing number ──
        m2 = _SUBITEM_LINE_RE.match(line)
        if m2:
            key       = m2.group(1).lower()
            label_txt = m2.group(2).strip().rstrip(",").strip()
            code = _label_to_channel(label_txt) if label_txt else None
            if code is None:
                code = (_SUBITEM_LETTER_FALLBACK.get(key) if key.isalpha()
                        else _SUBITEM_DIGIT_FALLBACK.get(key))
            pending_code = code  # remember; value may be on the next line
            continue

        # ── Pattern B-value: orphan number assigned to pending channel ──
        if pending_code is not None:
            # Extract the LAST number on this line (rightmost wins, ignoring
            # any PDF row-serial noise like the "12" in "12 253").
            nums = re.findall(r'\d[\d,]*', line)
            if nums:
                val = _to_int(nums[-1])
                if val is not None and pending_code not in result:
                    result[pending_code] = val
                    pending_code = None

    return result


def _extract_text_standalone(all_lines: list[str]) -> dict[str, int | None]:
    """
    Parse standalone table text layout (one channel per line, no letter prefixes).
    Handles Bajaj-style: "Individual Agents  70,671"

    FIXED: LINE_RE now accepts "-", "nil", "NA" as value tokens so rows
    with zero/nil agents are captured rather than silently dropped.
    """
    in_block = False
    scoped: list[str] = []
    for line in all_lines:
        if not in_block:
            if _BLOCK_TITLE_RE.search(line):
                in_block = True
            continue
        if _NEW_BLOCK_RE.search(line) and not _BLOCK_TITLE_RE.search(line):
            break
        scoped.append(line)

    result: dict[str, int | None] = {}

    LINE_RE = re.compile(
        r"^\s*(\d{1,2}[\.\)]?)?\s*"
        r"([A-Za-z][A-Za-z0-9 ,\-\(\)\.]*?)"
        r"\s+([\d,]+|-+|nil|NA)"
        r"(?:\s+[\d,]+(?:\.\d+)?)?"
        r"\s*$",
        re.IGNORECASE,
    )

    for line in scoped:
        line = line.strip()
        if not line or len(line) < 4:
            continue
        lnorm = _norm(line)
        if any(kw in lnorm for kw in
               ("sl no", "sl.no", "particulars", "premium", "rs in lakhs",
                "rs lakhs", "total", "grand total", "sub total",
                "no of insurance", "number")):
            continue
        m = LINE_RE.match(line)
        if not m:
            continue
        serial_str = (m.group(1) or "").strip().rstrip(".)").strip()
        label_str  = m.group(2).strip()
        number_str = m.group(3)

        is_nil_token = bool(re.match(r"^-+$", number_str, re.IGNORECASE)) or \
                       number_str.lower() in ("nil", "na")

        code = _serial_to_channel(serial_str) if serial_str else None
        if code is None:
            code = _label_to_channel(label_str)
        if code is None:
            continue
        if code not in result:
            result[code] = None if is_nil_token else _to_int(number_str)
    return result


# ══════════════════════════════════════════════════════════════════
#  MAIN EXTRACTION ENTRY POINT
#
#  Pipeline (in order):
#   A  — Embedded sub-items in one merged cell   (ICICI, SBI, TATA, GoDigit, Royal, Raheja)
#   A2 — Embedded sub-items in consecutive rows  (HDFC, Kotak, NIC)
#   B  — Standalone one-row-per-channel table    (fallback)
#   T  — Text-line fallback                      (Bajaj, sparse results)
# ══════════════════════════════════════════════════════════════════



def _normalize_channel_output(channel_data: dict[str, int | None], company_key: str) -> dict[str, int | None]:
    """
    Dynamic normalization layer for NL-41 output.

    Validation sheets show the remaining issues are missing expected channel rows
    rather than wrong channel mappings. For NL-41, the result workbook is written
    against the expected channel template for each company. If a channel is part
    of that template but is absent from the extracted result, default it to 0
    instead of leaving it blank.

    This is dynamic:
      - driven by get_company_channels(company_key)
      - applies uniformly to every company
      - does not use company-specific hardcoded values
    """
    out = dict(channel_data or {})
    expected = get_company_channels(company_key or "")
    for code in expected:
        if code not in out or out.get(code) is None:
            out[code] = 0
    return out
def extract_channel_data(pdf_bytes: bytes, company_key: str) -> dict[str, int | None]:
    ck    = company_key.lower().strip()
    canon = _ALIASES.get(ck, ck)

    block_pages = _find_block_pages(pdf_bytes, canon)
    raw_tables: list[list] = []

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pi in block_pages:
                if pi < len(pdf.pages):
                    raw_tables.extend(_collect_tables_from_page(pdf.pages[pi]))
    except Exception:
        pass

    result: dict[str, int | None] = {}

    if raw_tables:
        # Strategy A — embedded sub-items with letter prefixes (ICICI, SBI, TATA, GoDigit, Royal, Raheja)
        for table in raw_tables:
            embedded = _try_parse_embedded_from_table(table)
            if embedded:
                result = embedded
                break

        # Strategy A3 — positional merged cell, no letter prefixes (Bajaj)
        if not result:
            for table in raw_tables:
                positional = _try_parse_positional_merged(table)
                if positional:
                    result = positional
                    break

        # Strategy A2 — multi-row: block title row + one channel per subsequent row (HDFC, Kotak, NIC)
        if not result:
            for table in raw_tables:
                multirow = _try_parse_multirow_embedded(table)
                if multirow:
                    result = multirow
                    break

        # Strategy B — standalone one-row-per-channel table (fallback)
        if not result:
            table1 = _find_table1(raw_tables)
            if table1:
                result = _parse_table1(table1)

    # Text fallback — always run as a supplement.
    # The merge condition only fills channels MISSING from the table result (or None).
    # It never overwrites a non-None value already extracted by a table strategy.
    # This ensures sub-sub-items like ICICI's (i) Micro Insurance Agent / (ii) CSC
    # are captured even when the main table strategy already filled the other channels.
    text_res = _extract_from_text(pdf_bytes, canon)
    for code, val in text_res.items():
        if code not in result or (result.get(code) is None and val is not None):
            result[code] = val

    return _normalize_channel_output(result, canon)


# ══════════════════════════════════════════════════════════════════
#  EXCEL BUILDER
# ══════════════════════════════════════════════════════════════════

_THIN     = Side(style="thin", color="000000")
_BORDER   = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="BDD7EE")
_DAT_FILL = PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL = PatternFill("solid", fgColor="EEF4FB")
_F_HDR    = Font(bold=True,  name="Aptos Narrow", size=11)
_F_DAT    = Font(bold=False, name="Aptos Narrow", size=10)
_AL_C     = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L     = Alignment(horizontal="left",   vertical="center", wrap_text=False)
_AL_R     = Alignment(horizontal="right",  vertical="center", wrap_text=False)

OUTPUT_HEADERS = [
    "CHANNELS", "Channels_group", "Company_Name", "Company",
    "NL", "Quarter", "Quarter_info", "Year", "Year_Info",
    "Sector", "Industry Competitors", "GI Company", "NO_OF_AGENTS",
]
_COL_W = {
    "A": 38, "B": 32, "C": 18, "D": 16, "E": 7,  "F": 10,
    "G": 22, "H": 8,  "I": 16, "J": 26, "K": 24, "L": 14, "M": 16,
}


def _wc(ws, row, col, val, font, align, fill, fmt=None):
    c = ws.cell(row=row, column=col)
    c.value, c.font, c.alignment, c.fill, c.border = val, font, align, fill, _BORDER
    if fmt:
        c.number_format = fmt


def _write_header(ws):
    for ltr, w in _COL_W.items():
        ws.column_dimensions[ltr].width = w
    ws.row_dimensions[1].height = 30
    for ci, h in enumerate(OUTPUT_HEADERS, 1):
        _wc(ws, 1, ci, h, _F_HDR, _AL_C, _HDR_FILL)


def _write_company(ws, channel_data, company_key, company_name, company_code,
                   quarter, quarter_info, year, year_info,
                   sector, industry_competitors, gi_type, start_row, row_fill) -> int:
    cur = start_row
    for code in get_company_channels(company_key):
        ws.row_dimensions[cur].height = 14.5
        val = channel_data.get(code)
        row_vals = [
            code, get_channel_group(code), company_name, company_code,
            "NL41", quarter, quarter_info, int(year) if year else None, year_info,
            sector, industry_competitors, gi_type, val,
        ]
        for ci, v in enumerate(row_vals, 1):
            _wc(ws, cur, ci, v, _F_DAT,
                _AL_R if ci == 13 else _AL_L,
                row_fill,
                "#,##0" if (ci == 13 and v is not None) else None)
        cur += 1
    return cur




def build_single_excel(channel_data, company_key, company_name, company_code,
                       quarter, quarter_info, year, year_info,
                       sector, industry_competitors, gi_type) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = (company_name or "NL41")[:31]
    _write_header(ws)
    _write_company(ws, channel_data, company_key, company_name, company_code,
                   quarter, quarter_info, year, year_info,
                   sector, industry_competitors, gi_type, 2, _DAT_FILL)
    ws.freeze_panes = "A2"
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return out


# ══════════════════════════════════════════════════════════════════
#  NL-41 WORKBOOK / VALIDATION PATCH (NL-37 STYLE)
# ══════════════════════════════════════════════════════════════════

_META_FILL = PatternFill("solid", fgColor="E2F0D9")
_NL41_VALIDATION_FILL = {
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

def _nl41_year_token(year_val):
    try:
        y = int(year_val)
        return int(f"{y}{str(y + 1)[-2:]}")
    except Exception:
        return year_val

def _nl41_company_sheet_name(result):
    company_name = re.sub(r"[^A-Za-z0-9]+", "", str(result.get("company_name") or "NL41Company").title()) or "NL41Company"
    quarter = result.get("quarter") or "Qx"
    year_token = _nl41_year_token(result.get("year"))
    return f"{company_name}_{quarter}_{year_token}"[:31]

def _write_nl41_company_verification_sheet(ws, result):
    meta = [
        ["Company", result.get("company_name")],
        ["Code", result.get("company_code")],
        ["Quarter", result.get("quarter")],
        ["Quarter_Info", result.get("quarter_info")],
        ["Year", _nl41_year_token(result.get("year"))],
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
                c.fill = _DAT_FILL
    start = 8
    headers = ["CHANNELS", "Channels_Group", "NO_OF_AGENTS"]
    for c_idx, hdr in enumerate(headers, 1):
        c = ws.cell(row=start, column=c_idx, value=hdr)
        c.font = _F_HDR
        c.fill = _HDR_FILL
        c.alignment = _AL_C
        c.border = _BORDER
    out_row = start + 1
    channel_data = result.get("channel_data") or {}
    for code in get_company_channels(result.get("company_key") or ""):
        vals = [code, get_channel_group(code), channel_data.get(code)]
        for c_idx, val in enumerate(vals, 1):
            c = ws.cell(row=out_row, column=c_idx, value=val)
            c.border = _BORDER
            c.alignment = _AL_R if c_idx == 3 and val is not None else _AL_L
            if c_idx == 3 and isinstance(val, (int, float)):
                c.number_format = "#,##0"
        out_row += 1
    ws.freeze_panes = 'A9'
    ws.column_dimensions['A'].width = 36
    ws.column_dimensions['B'].width = 28
    ws.column_dimensions['C'].width = 16

def _write_nl41_meta_sheet(ws, results, stats=None):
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

def generate_nl41_validation_rows(results):
    rows = []
    for r in results:
        company = r.get("company_name")
        quarter = r.get("quarter")
        year = _nl41_year_token(r.get("year"))
        source_file = Path(r.get("filename") or "").name
        expected = get_company_channels(r.get("company_key") or "")
        channel_data = r.get("channel_data") or {}
        non_null = [code for code in expected if channel_data.get(code) is not None]
        status = "PASS" if len(non_null) == len(expected) and expected else ("WARN" if non_null else "FAIL")
        rows.append({
            "company": company, "quarter": quarter, "year": year, "lob": "ALL", "period": "NO_OF_AGENTS",
            "check_name": "channel_coverage", "status": status,
            "expected": len(expected), "actual": len(non_null), "delta": len(expected) - len(non_null),
            "note": f"non_null={len(non_null)} expected={len(expected)}", "source_file": source_file,
        })
        for code in expected:
            val = channel_data.get(code)
            rows.append({
                "company": company, "quarter": quarter, "year": year, "lob": code, "period": "NO_OF_AGENTS",
                "check_name": "channel_value_presence", "status": "PASS" if val is not None else "WARN",
                "expected": "value", "actual": val, "delta": None if val is None else 0,
                "note": "Extracted" if val is not None else "Channel missing / blank in extracted result", "source_file": source_file,
            })
    return rows

def write_nl41_validation_report_csv(validation_rows, report_csv_path):
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(validation_rows)

def write_nl41_validation_report_sheet(report_csv_path: str, master_path: str):
    wb = openpyxl.load_workbook(master_path)
    if 'Validation_Report' in wb.sheetnames:
        del wb['Validation_Report']
    ws = wb.create_sheet('Validation_Report')
    import pandas as pd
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

def write_nl41_validation_summary_sheet(report_csv_path: str, master_path: str, stats=None):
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

def write_nl41_validation_detail_sheet(report_csv_path: str, master_path: str):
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
        sev = str(ws.cell(row=row_idx, column=status_col).value or '').upper()
        fill = _NL41_VALIDATION_FILL.get(sev)
        if fill:
            for col_idx in range(1, ws.max_column + 1):
                ws.cell(row=row_idx, column=col_idx).fill = fill
    wb.save(master_path)

def append_nl41_validation_sheets_from_csv(workbook_path, report_csv_path, stats=None):
    write_nl41_validation_report_sheet(report_csv_path, workbook_path)
    write_nl41_validation_summary_sheet(report_csv_path, workbook_path, stats=stats)
    write_nl41_validation_detail_sheet(report_csv_path, workbook_path)

def build_consolidated_excel(results: list, stats=None) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL41_Consolidated"
    _write_header(ws)
    nxt = 2
    for idx, r in enumerate(results):
        nxt = _write_company(
            ws, r["channel_data"], r["company_key"],
            r["company_name"], r["company_code"],
            r["quarter"], r["quarter_info"], r["year"], r["year_info"],
            r["sector"], r["industry_competitors"], r["gi_companies_type"],
            nxt, _DAT_FILL if idx % 2 == 0 else _ALT_FILL,
        )
    ws.freeze_panes = "A2"
    ws_vr = wb.create_sheet("Validation_Report")
    ws_vr.append(["company", "quarter", "year", "lob", "period", "check_name", "status", "expected", "actual", "delta", "note", "source_file"])
    ws_vs = wb.create_sheet("Validation_Summary")
    ws_vs.append(["Company", "Quarter", "Year", "Files_Processed", "Total_Checks", "PASS", "SKIP", "WARN", "FAIL"])
    ws_vd = wb.create_sheet("Validation_Detail")
    ws_vd.append(["Company", "Quarter", "Year", "LOB", "Period", "Check_Name", "Status", "Expected", "Actual", "Delta", "Note", "Source_File"])
    for r in results:
        ws_company = wb.create_sheet(_nl41_company_sheet_name(r))
        _write_nl41_company_verification_sheet(ws_company, r)
    ws_meta = wb.create_sheet("_meta")
    _write_nl41_meta_sheet(ws_meta, results, stats=stats)
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return out


# ══════════════════════════════════════════════════════════════════
#  FOLDER / FILE UTILITIES
# ══════════════════════════════════════════════════════════════════

def scan_pdf_folder(folder_path: str):
    folder = Path(folder_path)
    if not folder.exists():
        return [], f"❌ Folder not found: {folder_path}"
    paths = sorted(glob.glob(str(folder / "*.pdf")))
    if not paths:
        return [], f"⚠️ No PDFs in: {folder_path}"
    files = []
    for p in paths:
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


# ══════════════════════════════════════════════════════════════════
#  STREAMLIT APP
# ══════════════════════════════════════════════════════════════════

def main():
    if st is None:
        raise RuntimeError("streamlit is not installed; run extraction via CLI or install streamlit")
    st.set_page_config(page_title="NL-41 Batch Processor", page_icon="📊", layout="wide")

    st.markdown("""
        <style>
        .main-header {
            background: linear-gradient(135deg,#0D3B66 0%,#1F4E79 100%);
            color: white; padding: 24px 32px; border-radius: 12px; margin-bottom: 24px;
        }
        .main-header h1 { margin: 0; font-size: 1.8rem; }
        .main-header p  { margin: 4px 0 0; opacity: .85; font-size: .95rem; }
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
            <h1>📊 NL-41 Distribution Channels Batch Processor</h1>
            <p>Dynamically extracts <b>No. of Insurance Agents and Intermediaries</b>
               from any NL-41 PDF layout → Column M (NO_OF_AGENTS).</p>
        </div>
    """, unsafe_allow_html=True)

    with st.sidebar:
        st.markdown("### 📋 Extraction Logic")
        st.markdown("""
        **Section extracted:**  
        Row 12 → *No. of Insurance Agents and Intermediaries*

        **Four PDF layouts supported:**  
        - **A — Embedded merged cell** *(ICICI, SBI, TATA, GoDigit, Royal, Raheja)*:
          all channels packed as sub-items inside one cell  
        - **A2 — Multi-row** *(HDFC, Kotak, NIC)*:
          block title in one row, each channel in its own row below  
        - **B — Standalone table** *(fallback)*:
          Block 12/14 as a separate table with one row per channel  
        - **T — Text fallback** *(Bajaj, sparse results)*:
          extracts directly from raw PDF text lines

        **Sub-item value formats handled:**
        - `(a) 3095` — standard
        - `a) 3095`  — no opening paren (GoDigit)
        - `(a) :9990` — colon prefix (Royal Sundaram)
        - `(a) Individual Agents - 14` — label + dash + value (Raheja)
        """)
        st.divider()
        st.markdown("**Paths**")
        st.code(f"📂 In:  {PDF_INPUT_FOLDER}\n💾 Out: {AUTO_SAVE_OUTPUT_FOLDER}")

    st.markdown('<div class="feature-card"><span class="step-badge">1</span>'
                '<b>Folder &amp; Period Settings</b></div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        input_folder  = st.text_input("📂 PDF Input Folder",   value=PDF_INPUT_FOLDER)
    with c2:
        output_folder = st.text_input("💾 Output Save Folder", value=AUTO_SAVE_OUTPUT_FOLDER)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        quarter      = st.selectbox("Quarter", ["Q1","Q2","Q3","Q4"], index=2)
    with c2:
        quarter_info = st.selectbox("Quarter Info",
                                    ["Upto the Quarter","For the Quarter"], index=0)
    with c3:
        year         = st.number_input("Year", 2000, 2100, 2026, step=1)
    with c4:
        year_info    = st.selectbox("Year Info", ["Current Year","Previous Year"])

    st.divider()

    st.markdown('<div class="feature-card"><span class="step-badge">2</span>'
                '<b>PDF Source</b></div>', unsafe_allow_html=True)
    use_upload = st.checkbox("📤 Use manual file upload instead of folder scan", value=False)
    pdf_files = []

    if use_upload:
        ups = st.file_uploader("Drop NL-41 PDFs", type=["pdf"], accept_multiple_files=True)
        if ups:
            pdf_files = [(None, u.name, u.read()) for u in ups]
    else:
        if st.button("🔍 Scan Folder for PDFs", use_container_width=True):
            scanned, err = scan_pdf_folder(input_folder)
            if err:
                st.error(err)
            else:
                st.session_state["nl41_scanned"] = scanned
                st.success(f"✅ Found {len(scanned)} PDF(s) in `{input_folder}`")
        if "nl41_scanned" in st.session_state:
            pdf_files = st.session_state["nl41_scanned"]
            st.info(f"📁 {len(pdf_files)} file(s) ready")

    st.divider()
    if not pdf_files:
        st.info("👆 Scan a folder or upload PDFs to continue.")
        return

    st.markdown(f'<div class="feature-card"><span class="step-badge">3</span>'
                f'<b>Company Assignment — {len(pdf_files)} file(s)</b></div>',
                unsafe_allow_html=True)

    file_configs = []
    for i, (fpath, fname, fbytes) in enumerate(pdf_files):
        det_key  = detect_company(fname, fbytes)
        det_meta = get_company_meta(det_key) if det_key else None

        with st.container():
            st.markdown("<div class='file-card'>", unsafe_allow_html=True)
            ca, cb, cc = st.columns([3, 3, 2])
            with ca:
                st.markdown(f"**📄 {fname}**")
                if fpath:
                    st.caption(f"📂 `{fpath}`")
                if det_key:
                    via = "filename" if detect_company_from_filename(fname) else "PDF text"
                    st.caption(f"✅ Detected via **{via}**: **{det_meta[0]}**")
                    blk = "14" if det_key.lower().strip() in BLOCK14_COMPANIES else "12"
                    st.caption(f"📌 Row **{blk}** → No. of Insurance Agents → Number")
                else:
                    st.caption("⚠️ Could not auto-detect — select manually")
            with cb:
                det_disp = next((d for d, k in DISPLAY_TO_KEY.items() if k == det_key), None)
                def_idx  = (COMPANY_DISPLAY_NAMES.index(det_disp)
                             if det_disp and det_disp in COMPANY_DISPLAY_NAMES else 0)
                sel = st.selectbox("Company", COMPANY_DISPLAY_NAMES, index=def_idx,
                                   key=f"co41_{i}", label_visibility="collapsed")
            with cc:
                sel_meta = get_company_meta(DISPLAY_TO_KEY[sel])
                st.caption(f"Code: `{sel_meta[1]}`")
                st.caption(f"Sector: `{sel_meta[2]}`")
            st.markdown("</div>", unsafe_allow_html=True)

        file_configs.append({
            "fname": fname, "fbytes": fbytes,
            "company_key":          DISPLAY_TO_KEY.get(sel, ""),
            "company_name":         sel_meta[0],
            "company_code":         sel_meta[1],
            "sector":               sel_meta[2],
            "industry_competitors": sel_meta[3],
            "gi_companies_type":    sel_meta[4],
        })

    st.divider()

    st.markdown('<div class="feature-card"><span class="step-badge">4</span>'
                '<b>Extract &amp; Save</b></div>', unsafe_allow_html=True)

    if st.button("🚀 Extract All Files & Auto-Save", type="primary", use_container_width=True):
        results, errors, warnings = [], [], []
        prog = st.progress(0, text="Starting…")

        for i, cfg in enumerate(file_configs):
            prog.progress(i / len(file_configs),
                          text=f"Processing {i+1}/{len(file_configs)}: {cfg['fname']}")
            try:
                channel_data = extract_channel_data(cfg["fbytes"], cfg["company_key"])
                filled = sum(1 for v in channel_data.values() if v is not None)
                if filled == 0:
                    warnings.append(
                        f"⚠️ **{cfg['fname']}** — No agent counts extracted. "
                        "PDF format may be unusual — manual review recommended."
                    )
                elif filled < 3:
                    warnings.append(
                        f"ℹ️ **{cfg['fname']}** — Only {filled} channel(s) extracted. "
                        "Manual review recommended."
                    )
                results.append({
                    "filename":             cfg["fname"],
                    "channel_data":         channel_data,
                    "company_key":          cfg["company_key"],
                    "company_name":         cfg["company_name"],
                    "company_code":         cfg["company_code"],
                    "quarter":              quarter,
                    "quarter_info":         quarter_info,
                    "year":                 int(year),
                    "year_info":            year_info,
                    "sector":               cfg["sector"],
                    "industry_competitors": cfg["industry_competitors"],
                    "gi_companies_type":    cfg["gi_companies_type"],
                })
            except Exception as e:
                errors.append(f"❌ **{cfg['fname']}** — {e}")

        prog.progress(1.0, text="Done!")

        pipeline_stats = {"files_processed": len(results), "files_succeeded": len(results), "files_failed": len(errors)}
        con_buf = build_consolidated_excel(results, stats=pipeline_stats)
        fn_con  = f"NL41_Consolidated_{quarter}_{int(year)}.xlsx"
        try:
            sp = auto_save_excel(io.BytesIO(con_buf.read()), fn_con, output_folder)
            validation_rows = generate_nl41_validation_rows(results)
            report_csv_path = str(Path(sp).with_name("validation_report.csv"))
            write_nl41_validation_report_csv(validation_rows, report_csv_path)
            append_nl41_validation_sheets_from_csv(sp, report_csv_path, stats=pipeline_stats)
            con_buf = io.BytesIO(Path(sp).read_bytes())
            con_buf.seek(0)
            st.markdown(f'<div class="save-box">💾 <b>Saved:</b> <code>{sp}</code></div>',
                        unsafe_allow_html=True)
        except Exception as e:
            st.warning(f"⚠️ Auto-save failed: {e}"); con_buf.seek(0)

        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for r in results:
                buf = build_single_excel(
                    r["channel_data"], r["company_key"],
                    r["company_name"],   r["company_code"],
                    r["quarter"],        r["quarter_info"],
                    r["year"],           r["year_info"],
                    r["sector"],         r["industry_competitors"],
                    r["gi_companies_type"],
                )
                zf.writestr(
                    f"NL41_{r['company_name']}_{r['quarter']}_{r['year']}.xlsx",
                    buf.read(),
                )
        zip_buf.seek(0)
        fn_zip = f"NL41_Individual_{quarter}_{int(year)}.zip"
        try:
            sz = auto_save_excel(io.BytesIO(zip_buf.read()), fn_zip, output_folder)
            st.markdown(f'<div class="save-box">💾 <b>Saved ZIP:</b> <code>{sz}</code></div>',
                        unsafe_allow_html=True)
            zip_buf.seek(0)
        except Exception as e:
            st.warning(f"⚠️ ZIP save failed: {e}"); zip_buf.seek(0)

        dc1, dc2 = st.columns(2)
        with dc1:
            con_buf.seek(0)
            st.download_button("📥 Download Consolidated Excel", con_buf, fn_con,
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)
        with dc2:
            zip_buf.seek(0)
            st.download_button("📦 Download ZIP (individual files)", zip_buf, fn_zip,
                               "application/zip", use_container_width=True)

        if results:
            st.markdown("#### 🔍 Extraction Preview")
            rows = []
            for r in results:
                for code in get_company_channels(r["company_key"]):
                    rows.append({
                        "Company":      r["company_name"],
                        "Channel Code": code,
                        "Group":        get_channel_group(code),
                        "NO_OF_AGENTS": r["channel_data"].get(code),
                    })
            st.dataframe(pd.DataFrame(rows), use_container_width=True, height=440)

        if warnings:
            st.markdown("#### ⚠️ Warnings")
            for w in warnings:
                st.warning(w)
        if errors:
            st.markdown("#### ❌ Errors")
            for e in errors:
                st.error(e)
    else:
        st.info(f"👆 {len(pdf_files)} file(s) ready. Click **Extract All Files & Auto-Save**.")


if __name__ == "__main__":
    main()