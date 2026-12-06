import os
import re
import time
from urllib.parse import urljoin, unquote
from io import BytesIO
import zipfile

try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.common.action_chains import ActionChains
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("⚠️ Selenium not installed. Run: pip install selenium")

from bs4 import BeautifulSoup
import requests
import streamlit as st
import PyPDF2
import fitz  # PyMuPDF
import shutil
import urllib3

from requests.adapters import HTTPAdapter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

BASE_URL = "https://www.starhealth.in/media-center/"
ROOT     = "https://www.starhealth.in"

DEFAULT_DOWNLOAD_ROOT = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\STAR_HEALTH_PUBLIC_DISCLOSURES"

MIN_NL       = 1
MAX_NL       = 47
CRITICAL_NLS = [22, 28, 38, 40, 45]

DEBUG_MESSAGES = []

CLICK_SETTLE_SEC = 0.8
PAGE_LOAD_SEC = 2.5
NAV_WAIT_SEC = 1.2
SCROLL_WAIT_SEC = 0.35

_HTTP_SESSION = requests.Session()
_HTTP_SESSION.mount("http://", HTTPAdapter(pool_connections=10, pool_maxsize=10))
_HTTP_SESSION.mount("https://", HTTPAdapter(pool_connections=10, pool_maxsize=10))

# ─────────────────────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────────────────────

def log(msg: str, use_st: bool = False):
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_st:
        st.text(msg)

# ─────────────────────────────────────────────────────────────────────────────
# SELENIUM DRIVER SETUP
# ─────────────────────────────────────────────────────────────────────────────

def make_driver():
    if not SELENIUM_AVAILABLE:
        return None
    opts = Options()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    )
    try:
        return webdriver.Chrome(options=opts)
    except Exception as e:
        print(f"⚠️ ChromeDriver error: {e}")
        return None

def js_click(driver, el):
    """JavaScript click — works even when element is hidden or overlapped."""
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    time.sleep(0.1)
    try:
        el.click()
    except Exception:
        driver.execute_script("arguments[0].click();", el)

def wait_el(driver, by, val, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((by, val))
    )

# ─────────────────────────────────────────────────────────────────────────────
# ELEMENT FINDER  — finds any visible element whose text matches a label
# ─────────────────────────────────────────────────────────────────────────────

# Tags that are typically clickable menu / accordion items
_CLICKABLE_TAGS = ["button", "a", "li", "div", "span", "h2", "h3", "h4", "h5", "p", "label"]

def find_by_text(driver, needle: str, partial: bool = True, visible_only: bool = True) -> object:
    """
    Return the first element whose visible text matches `needle` (case-insensitive).
    Tries all common clickable tags.
    """
    needle_up = needle.strip().upper()
    for tag in _CLICKABLE_TAGS:
        try:
            els = driver.find_elements(By.TAG_NAME, tag)
        except Exception:
            continue
        for el in els:
            try:
                text_candidates = []
                raw = el.text.strip()
                if raw:
                    text_candidates.append(raw.upper())
                try:
                    inner = driver.execute_script(
                        "return arguments[0].innerText || arguments[0].textContent;", el)
                    if inner:
                        text_candidates.append(inner.strip().upper())
                except Exception:
                    pass
                for attr in ["aria-label","title","data-tab","data-target",
                             "data-id","data-name","data-value","data-title",
                             "placeholder","alt","name","id"]:
                    try:
                        val = el.get_attribute(attr)
                        if val:
                            text_candidates.append(val.strip().upper())
                    except Exception:
                        pass
                for txt in text_candidates:
                    if not txt:
                        continue
                    if partial:
                        if needle_up in txt:
                            return el
                    else:
                        if txt == needle_up:
                            return el
            except Exception:
                continue
    return None

def find_by_any_text(driver, candidates: list, partial: bool = True) -> tuple:
    """
    Try multiple text candidates; return (element, matched_text) for the first match.
    """
    for text in candidates:
        el = find_by_text(driver, text, partial=partial)
        if el:
            return el, text
    return None, None

def click_label(driver, candidates: list, step_name: str, debug: bool, use_st: bool,
                partial: bool = True, wait_sec: float = NAV_WAIT_SEC) -> bool:
    """
    Try to click an element matching any of the candidate texts.
    Returns True if clicked, False if not found.
    """
    el, matched = find_by_any_text(driver, candidates, partial=partial)
    if el:
        if debug:
            log(f"   ✅ {step_name}: clicked '{matched}'", use_st)
        js_click(driver, el)
        time.sleep(wait_sec)
        return True
    else:
        if debug:
            log(f"   ⚠️  {step_name}: none of {candidates} found — continuing", use_st)
        return False

# ─────────────────────────────────────────────────────────────────────────────
# YEAR / QUARTER LABEL VARIANTS
# ─────────────────────────────────────────────────────────────────────────────

def year_labels(year: str) -> list:
    """
    All text labels a website might use for a given financial year.
    year format: '2025-2026'
    """
    y1  = year[:4]        # 2025
    y2  = year[-4:]       # 2026
    y2s = year[-2:]       # 26
    return [
        year,             # 2025-2026
        f"{y1}-{y2s}",    # 2025-26
        f"{y1}–{y2s}",    # en-dash variant
        f"{y1} - {y2s}",
        f"{y1} – {y2s}",
        f"FY {year}",
        f"FY{year}",
        f"FY {y1}-{y2s}",
        f"FY{y1}-{y2s}",
        f"{y1}/{y2s}",
        f"{y1}/{y2}",
        y1,               # sometimes sites just show the start year
    ]

def quarter_labels(q: str) -> list:
    """
    All text labels a website might use for a quarter.
    q format: 'Q1', 'Q2', 'Q3', 'Q4'
    """
    n = q[1]   # '1'–'4'
    ordinals = {"1": ["1st", "First"], "2": ["2nd", "Second"],
                "3": ["3rd", "Third"], "4": ["4th", "Fourth"]}
    month_ranges = {
        "1": ["Apr-Jun", "April-June", "APR-JUN"],
        "2": ["Jul-Sep", "July-September", "JUL-SEP"],
        "3": ["Oct-Dec", "October-December", "OCT-DEC"],
        "4": ["Jan-Mar", "January-March", "JAN-MAR"],
    }
    labels = [
        q,              # Q3
        f"Q-{n}",
        f"Q {n}",
        f"Quarter {n}",
        f"Quarter{n}",
        f"Qtr {n}",
        f"Qtr{n}",
    ]
    for o in ordinals.get(n, []):
        labels.append(f"{o} Quarter")
        labels.append(f"{o}Quarter")
    labels += month_ranges.get(n, [])
    return labels

# ─────────────────────────────────────────────────────────────────────────────
# COLLECT ALL PDF LINKS VISIBLE ON THE PAGE AFTER NAVIGATION
# ─────────────────────────────────────────────────────────────────────────────

def collect_pdf_links(driver, debug: bool = False, use_st: bool = False) -> list:
    """
    After navigating to the correct accordion section, harvest all PDF href links.
    Returns list of absolute URLs.
    """
    links = []
    seen = set()

    # Progressive short scans are faster than long fixed sleeps and still catch lazy-loaded links.
    for _ in range(6):
        soup = BeautifulSoup(driver.page_source, "html.parser")
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            if not href:
                continue
            hl = href.lower()
            if not (hl.endswith(".pdf") or ".pdf" in hl or hl.endswith(".zip")):
                continue
            full = urljoin(ROOT, href) if not href.startswith("http") else href
            if full in seen:
                continue
            seen.add(full)
            links.append(full)

        if links:
            break

        driver.execute_script("window.scrollBy(0, 900);")
        time.sleep(SCROLL_WAIT_SEC)

    if debug:
        log(f"   🔗 Total PDF/ZIP links found on page: {len(links)}", use_st)
        for lnk in links[:20]:
            log(f"      {lnk}", use_st)

    return links

# ─────────────────────────────────────────────────────────────────────────────
# FILTER: KEEP ONLY THE URL MATCHING THE REQUESTED YEAR + QUARTER
# ─────────────────────────────────────────────────────────────────────────────

def _compact_token(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (value or "").lower())


def filter_links(links: list, year: str, quarter: str, debug: bool = False, use_st: bool = False) -> list:
    if not links:
        return []

    y1 = year[:4]
    y2 = year[-4:]
    year_tokens = {_compact_token(v) for v in year_labels(year)} | {_compact_token(y1), _compact_token(y2)}
    quarter_tokens = {_compact_token(v) for v in quarter_labels(quarter)}

    scored = []
    exact = []

    for url in links:
        ul = unquote(url).lower()
        compact = _compact_token(ul)

        y_hits = sum(1 for t in year_tokens if t and t in compact)
        q_hits = sum(1 for t in quarter_tokens if t and t in compact)

        if y_hits > 0 and q_hits > 0:
            exact.append(url)

        score = (3 * y_hits) + (5 * q_hits)
        scored.append((score, url))

    if exact:
        if debug:
            log(f"   ✅ Year+Quarter match count: {len(exact)}", use_st)
        return exact

    scored.sort(key=lambda x: x[0], reverse=True)
    best_score = scored[0][0] if scored else 0

    if best_score > 0:
        fallback = [u for s, u in scored if s == best_score][:3]
        if debug:
            log(f"   ⚠️  Using top-scored fallback links (score={best_score}): {len(fallback)}", use_st)
        return fallback

    if len(links) == 1:
        if debug:
            log("   ⚠️  No token confidence; only one link available, using it", use_st)
        return links

    if debug:
        log("   ❌ No confident year/quarter match in discovered links", use_st)
    return []

# ─────────────────────────────────────────────────────────────────────────────
# MAIN SELENIUM NAVIGATOR
# Clicks:  Public Disclosures → Financials → Year → Quarter → harvest PDFs
# ─────────────────────────────────────────────────────────────────────────────

def dump_visible_text(driver, label: str, use_st: bool, max_items: int = 60):
    """
    After a click, dump ALL unique visible text strings on the page
    so we can see exactly what labels the site is using.
    """
    soup = BeautifulSoup(driver.page_source, "html.parser")
    seen = set()
    log(f"   📋 [{label}] Visible text snippets on page:", use_st)
    count = 0
    for tag in ["button","a","li","div","span","h2","h3","h4","h5","p","label"]:
        for el in soup.find_all(tag):
            txt = el.get_text(strip=True)
            if not txt or len(txt) < 2 or len(txt) > 120:
                continue
            if txt in seen:
                continue
            seen.add(txt)
            log(f"      [{tag}] {txt}", use_st)
            count += 1
            if count >= max_items:
                return


def click_year_accordion(driver, year: str, debug: bool, use_st: bool) -> bool:
    """
    Try every strategy to click the year accordion.
    Returns True if clicked.
    """
    y1  = year[:4]      # e.g. 2025
    y2  = year[-4:]     # e.g. 2026
    y2s = year[-2:]     # e.g. 26

    all_candidates = year_labels(year)

    # Strategy A — exact text match across all tags
    for candidate in all_candidates:
        el = find_by_text(driver, candidate, partial=False)
        if el:
            if debug: log(f"   ✅ Year: exact match '{candidate}'", use_st)
            js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True

    # Strategy B — partial text match
    for candidate in all_candidates:
        el = find_by_text(driver, candidate, partial=True)
        if el:
            if debug: log(f"   ✅ Year: partial match '{candidate}'", use_st)
            js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True

    # Strategy C — XPath with contains(text(), ...)
    for needle in [year, f"{y1}-{y2s}", y1]:
        try:
            els = driver.find_elements(
                By.XPATH,
                f"//*[contains(text(),'{needle}')]"
            )
            for el in els:
                try:
                    if el.is_displayed() and el.text.strip():
                        if debug: log(f"   ✅ Year: XPath contains '{needle}' → '{el.text.strip()}'", use_st)
                        js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True
                except Exception:
                    continue
        except Exception:
            pass

    # Strategy D — look for accordion headers (common class names)
    accordion_classes = [
        "accordion", "collapse", "panel", "card-header",
        "tab-title", "tab-header", "year", "disclosure-year",
        "accordion-button", "accordion-header"
    ]
    for cls in accordion_classes:
        try:
            els = driver.find_elements(By.XPATH, f"//*[contains(@class,'{cls}')]")
            for el in els:
                try:
                    txt = el.text.strip()
                    if not txt or not el.is_displayed():
                        continue
                    if y1 in txt or y2s in txt:
                        if debug: log(f"   ✅ Year: class '{cls}' text='{txt}'", use_st)
                        js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True
                except Exception:
                    continue
        except Exception:
            pass

    # Strategy E — look at ALL visible elements and match by year digit
    soup = BeautifulSoup(driver.page_source, "html.parser")
    for tag in ["button","li","div","span","h3","h4","h5","a","p"]:
        for el_soup in soup.find_all(tag):
            txt = el_soup.get_text(strip=True)
            if not txt:
                continue
            # Must contain the 4-digit start year
            if y1 in txt and len(txt) < 30:
                # Try to find this element in Selenium
                try:
                    sel_els = driver.find_elements(
                        By.XPATH,
                        f"//{tag}[contains(text(),'{y1}')]"
                    )
                    for sel_el in sel_els:
                        if sel_el.is_displayed():
                            if debug: log(f"   ✅ Year: soup scan '{txt}'", use_st)
                            js_click(driver, sel_el); time.sleep(CLICK_SETTLE_SEC); return True
                except Exception:
                    continue

    if debug:
        log(f"   ❌ Year '{year}' — no strategy worked", use_st)
    return False


def click_quarter_accordion(driver, quarter: str, debug: bool, use_st: bool) -> bool:
    """
    Try every strategy to click the quarter accordion after year is open.
    Returns True if clicked.
    """
    all_candidates = quarter_labels(quarter)
    n = quarter[1]

    # Strategy A — exact match
    for candidate in all_candidates:
        el = find_by_text(driver, candidate, partial=False)
        if el:
            if debug: log(f"   ✅ Quarter: exact '{candidate}'", use_st)
            js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True

    # Strategy B — partial match (but avoid matching wrong quarters)
    safe_partials = [quarter, f"Q{n}", f"Quarter {n}", f"Qtr {n}"]
    for candidate in safe_partials:
        el = find_by_text(driver, candidate, partial=True)
        if el:
            if debug: log(f"   ✅ Quarter: partial '{candidate}'", use_st)
            js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True

    # Strategy C — XPath contains
    for needle in [quarter, f"Q{n}", f"Quarter {n}"]:
        try:
            els = driver.find_elements(
                By.XPATH,
                f"//*[contains(text(),'{needle}')]"
            )
            for el in els:
                try:
                    if el.is_displayed() and el.text.strip():
                        if debug: log(f"   ✅ Quarter: XPath '{needle}' → '{el.text.strip()}'", use_st)
                        js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True
                except Exception:
                    continue
        except Exception:
            pass

    # Strategy D — class-based accordion scan
    month_hints = {
        "1":["apr","jun"],"2":["jul","sep"],
        "3":["oct","dec"],"4":["jan","mar"]
    }
    hints = month_hints.get(n, []) + [f"q{n}", f"quarter{n}"]
    for cls in ["accordion","collapse","panel","tab","quarter","card-header","accordion-button"]:
        try:
            els = driver.find_elements(By.XPATH, f"//*[contains(@class,'{cls}')]")
            for el in els:
                try:
                    txt = el.text.strip().lower()
                    if not txt or not el.is_displayed():
                        continue
                    if any(h in txt for h in hints):
                        if debug: log(f"   ✅ Quarter: class '{cls}' text='{el.text.strip()}'", use_st)
                        js_click(driver, el); time.sleep(CLICK_SETTLE_SEC); return True
                except Exception:
                    continue
        except Exception:
            pass

    if debug:
        log(f"   ❌ Quarter '{quarter}' — no strategy worked", use_st)
    return False


def navigate_star_health(driver, year: str, quarter: str,
                         debug: bool = False, use_st: bool = False) -> list:
    """
    Full click-through navigation:
      Public Disclosures → Financials → Year accordion → Quarter accordion → collect PDFs
    """
    try:
        if debug:
            log(f"🌐 Opening {BASE_URL}", use_st)
        driver.get(BASE_URL)
        time.sleep(PAGE_LOAD_SEC)

        # Dismiss popups
        for txt in ["Accept All", "Accept", "OK", "Close", "Got it"]:
            btn = find_by_text(driver, txt, partial=False)
            if btn:
                try: js_click(driver, btn); time.sleep(0.25)
                except Exception: pass

        # STEP 1 — Public Disclosures
        if debug: log("🖱️  Step 1 → Public Disclosures", use_st)
        clicked = click_label(driver,
            candidates=["Public Disclosures","Public Disclosure","PublicDisclosures"],
            step_name="Public Disclosures", debug=debug, use_st=use_st,
            partial=True, wait_sec=NAV_WAIT_SEC)
        if not clicked:
            try:
                el = driver.find_element(By.XPATH,
                    "//a[contains(translate(@href,'ABCDEFGHIJKLMNOPQRSTUVWXYZ',"
                    "'abcdefghijklmnopqrstuvwxyz'),'disclosure')"
                    " or contains(translate(@href,'ABCDEFGHIJKLMNOPQRSTUVWXYZ',"
                    "'abcdefghijklmnopqrstuvwxyz'),'public')]")
                js_click(driver, el); time.sleep(NAV_WAIT_SEC)
                if debug: log("   ✅ Public Disclosures: href XPath fallback", use_st)
            except Exception:
                if debug: log("   ⚠️  Public Disclosures not found", use_st)

        # STEP 2 — Financials
        if debug: log("🖱️  Step 2 → Financials", use_st)
        click_label(driver,
            candidates=["Financials","Financial","Financial Disclosures","Financial Data"],
            step_name="Financials", debug=debug, use_st=use_st,
            partial=True, wait_sec=NAV_WAIT_SEC)

        # DIAGNOSTIC — dump what the page shows after Financials
        if debug:
            log("🔎 Page state after Financials click:", use_st)
            dump_visible_text(driver, "After Financials", use_st, max_items=80)

        # STEP 3 — Year
        if debug: log(f"🖱️  Step 3 → Year: {year}", use_st)
        clicked_year = click_year_accordion(driver, year, debug, use_st)
        if clicked_year and debug:
            log("🔎 Page state after Year click:", use_st)
            dump_visible_text(driver, "After Year", use_st, max_items=60)

        # STEP 4 — Quarter
        if debug: log(f"🖱️  Step 4 → Quarter: {quarter}", use_st)
        click_quarter_accordion(driver, quarter, debug, use_st)

        # STEP 5 — Collect links
        if debug: log("🔍 Step 5 → Collecting PDF links…", use_st)
        links = collect_pdf_links(driver, debug=debug, use_st=use_st)
        if not links:
            if debug: log("   ⚠️  No links on first scan — scrolling and retrying…", use_st)
            driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(SCROLL_WAIT_SEC)
            links = collect_pdf_links(driver, debug=debug, use_st=use_st)

        return links

    except Exception as e:
        if debug: log(f"❌ Navigation error: {e}", use_st)
        import traceback; traceback.print_exc()
        return []

def get_pdf_urls_with_driver(driver, year: str, quarter: str,
                             debug: bool = False, use_st: bool = False) -> list:
    """
    Reuse an existing Selenium driver to avoid expensive browser relaunches.
    """
    raw_links = navigate_star_health(driver, year, quarter, debug=debug, use_st=use_st)

    if not raw_links:
        if debug:
            log("⚠️  No PDF links found after navigation.", use_st)
        return []

    filtered = filter_links(raw_links, year, quarter, debug=debug, use_st=use_st)
    if debug:
        log(f"\n📋 Final PDF list ({len(filtered)}):", use_st)
        for u in filtered:
            log(f"   → {u}", use_st)

    return filtered


def get_pdf_urls(year: str, quarter: str, debug: bool = False, use_st: bool = False) -> list:
    """
    Backward-compatible wrapper: create one driver for a single call.
    """
    driver = make_driver()
    if not driver:
        if debug:
            log("❌ Could not start Chrome. Is ChromeDriver installed?", use_st)
        return []

    try:
        return get_pdf_urls_with_driver(driver, year, quarter, debug=debug, use_st=use_st)
    finally:
        try:
            driver.quit()
        except Exception:
            pass

# ─────────────────────────────────────────────────────────────────────────────
# NL EXTRACTION  (same advanced 3-pass logic as Generali / Chola)
# ─────────────────────────────────────────────────────────────────────────────

def extract_text_from_page(page) -> str:
    try:
        return page.get_text()
    except Exception:
        return ""

def extract_top_text(page, lines: int = 15) -> str:
    try:
        blocks = page.get_text("dict")["blocks"]
        rows = []
        for b in blocks:
            for ln in b.get("lines", []):
                y = ln["bbox"][1]
                txt = "".join(sp["text"] for sp in ln["spans"]).strip()
                if txt:
                    rows.append((y, txt))
        rows.sort(key=lambda x: x[0])
        return "\n".join(t for _, t in rows[:lines])
    except Exception:
        try:
            return page.get_text()[:800]
        except Exception:
            return ""

def detect_all_nls_on_page(page, page_num: int) -> list:
    top = extract_top_text(page, lines=15)
    if not top or len(top.strip()) < 3:
        return []
    patterns = [
        r'FORM\s+NL[-\s]*(\d+)',
        r'FORM\s+NL[-\s]*(\d+[A-Z]?)',
        r'Form\s+NL[-\s]*(\d+)',
        r'FORM\s+NL[-\s]*(\d+)-?[A-Z]{0,2}',
    ]
    found = []
    for pat in patterns:
        for m in re.finditer(pat, top, re.IGNORECASE):
            nm = re.match(r'(\d+)', m.group(1))
            if not nm:
                continue
            n = int(nm.group(1))
            if MIN_NL <= n <= MAX_NL:
                ctx = top[max(0, m.start()-30): m.start()].lower()
                if not any(w in ctx for w in ['page','pg','p.']):
                    if n not in found:
                        found.append(n)
    return sorted(found)

def fuzzy_search_for_nl(text: str, nl_num: int) -> bool:
    tl = text.lower()
    sigs = {
        22: ['equity','shareholding','pattern','promoter'],
        28: ['management','expenses','operating'],
        38: ['related party','transactions','rpt'],
        40: ['investment','schedule','portfolio'],
        45: ['policy','complaints','grievances'],
    }
    if nl_num not in sigs:
        return False
    return sum(1 for kw in sigs[nl_num] if kw in tl) >= 2

def detect_nl_boundaries_advanced(pdf_path: str, debug: bool = False, use_st: bool = False) -> dict:
    nl_pages = {}
    try:
        doc   = fitz.open(pdf_path)
        total = len(doc)
        if debug:
            log(f"   📄 Analyzing PDF: {total} pages", use_st)

        page_texts    = {}
        page_nl_map   = {}
        nl_first_seen = {}          # ← prevents duplicates

        # ── PASS 1: detect headers (first occurrence only) ─────────────────
        for pn in range(total):
            pg   = doc[pn]
            text = extract_text_from_page(pg)
            page_texts[pn] = text
            nls  = detect_all_nls_on_page(pg, pn)
            new  = []
            for n in nls:
                if n not in nl_first_seen:
                    nl_first_seen[n] = pn
                    new.append(n)
            if new:
                page_nl_map[pn] = new
                if debug:
                    if len(new) > 1:
                        log(f"      🔀 Page {pn+1}: multi-header {new}", use_st)
                    else:
                        log(f"      🆕 Page {pn+1}: NL-{new[0]}", use_st)

        if debug:
            log(f"   ✅ PASS 1: {len(nl_first_seen)} distinct NLs → {sorted(nl_first_seen)}", use_st)

        # ── PASS 2: assign page ranges ─────────────────────────────────────
        nl_starts = sorted(
            [(pn, n) for pn, nls in page_nl_map.items() for n in nls],
            key=lambda x: (x[0], x[1])
        )
        for i, (sp, n) in enumerate(nl_starts):
            if i < len(nl_starts) - 1:
                nsp = nl_starts[i+1][0]
                ep  = sp if nsp == sp else nsp - 1
            else:
                ep = total - 1
            nl_pages[n] = list(range(sp, ep+1))
            if debug:
                log(f"      ✅ NL-{n}: pages {sp+1}–{ep+1} ({ep-sp+1} pages)", use_st)

        # ── PASS 3: fuzzy rescue for critical NLs ─────────────────────────
        missing = [n for n in CRITICAL_NLS if n not in nl_pages]
        if missing and debug:
            log(f"   🔍 PASS 3 rescue: {missing}", use_st)
        sigs = {
            22: ['equity','shareholding','pattern','promoter'],
            28: ['management','expenses','operating'],
            38: ['related party','transactions','rpt'],
            40: ['investment','schedule','portfolio'],
            45: ['policy','complaints','grievances'],
        }
        for mn in missing:
            best_p, best_s = None, 0
            for pn, txt in page_texts.items():
                if not fuzzy_search_for_nl(txt, mn):
                    continue
                if any(pn in pages for pages in nl_pages.values()):
                    continue
                s = sum(1 for kw in sigs.get(mn,[]) if kw in txt.lower())
                if s > best_s:
                    best_s, best_p = s, pn
            if best_p is not None:
                nl_pages[mn] = [best_p]
                if debug:
                    log(f"      🧠 RESCUED NL-{mn} at page {best_p+1}", use_st)

        doc.close()

        if debug:
            nn = sorted(nl_pages)
            log(f"   ✅ FINAL: {len(nl_pages)} NL forms → {nn}", use_st)
            if len(nn) >= 46:
                log(f"   ✅ PERFECT: {len(nn)} NLs!", use_st)
            else:
                log(f"   ⚠️  Only {len(nn)} NLs (expected 46-47)", use_st)
            mc = [n for n in CRITICAL_NLS if n not in nn]
            if mc:
                log(f"   🔴 Missing critical: {mc}", use_st)
            else:
                log(f"   ✅ All critical NLs found!", use_st)

        return nl_pages

    except Exception as e:
        if debug:
            log(f"   ❌ NL detection error: {e}", use_st)
        import traceback; traceback.print_exc()
        return {}

def is_consolidated_pdf(path: str) -> bool:
    try:
        return len(detect_nl_boundaries_advanced(path)) >= 2
    except Exception:
        return False

def extract_nl_from_consolidated_pdf(pdf_path, year, quarter, download_root,
                                     debug=False, nl_pages=None) -> dict:
    extracted = {}
    folder_name = f"STAR_HEALTH_{year.replace('-','_')}_{quarter}"
    out_dir     = os.path.join(download_root, folder_name)

    try:
        if os.path.exists(out_dir):
            try:
                shutil.rmtree(out_dir)
            except PermissionError:
                import random
                folder_name += f"_{random.randint(1000,9999)}"
                out_dir = os.path.join(download_root, folder_name)
        os.makedirs(out_dir, exist_ok=True)
    except Exception as e:
        if debug: st.error(f"   ❌ Folder error: {e}")
        return {}

    if debug:
        st.write(f"   📁 Output folder: {folder_name}")

    if nl_pages is None:
        nl_pages = detect_nl_boundaries_advanced(pdf_path, debug=debug, use_st=True)
    if not nl_pages:
        if debug: st.warning("   ⚠️ No NL forms detected")
        return {}

    try:
        reader   = PyPDF2.PdfReader(pdf_path)
        total_pp = len(reader.pages)
        if debug:
            st.write(f"   📤 Extracting {len(nl_pages)} NL forms…")

        for nl_num in sorted(nl_pages, key=int):
            pages = sorted(nl_pages[nl_num])
            valid = [p for p in pages if 0 <= p < total_pp]
            if not valid:
                continue
            writer = PyPDF2.PdfWriter()
            for pi in valid:
                try:
                    writer.add_page(reader.pages[pi])
                except Exception as pe:
                    if debug: st.warning(f"      ⚠️ Page {pi}: {pe}")
            if len(writer.pages) == 0:
                continue

            fname = f"NL_{nl_num}_{year.replace('-','_')}_{quarter}_STAR_HEALTH.pdf"
            fpath = os.path.join(out_dir, fname)
            try:
                with open(fpath, "wb") as f:
                    writer.write(f)
            except PermissionError:
                fname = f"NL_{nl_num}_{year.replace('-','_')}_{quarter}_STAR_HEALTH_{int(time.time())}.pdf"
                fpath = os.path.join(out_dir, fname)
                with open(fpath, "wb") as f:
                    writer.write(f)

            if os.path.exists(fpath) and os.path.getsize(fpath) > 0:
                extracted[str(nl_num)] = fpath
                if debug:
                    marker = "🎯" if nl_num in CRITICAL_NLS else ""
                    st.write(f"      ✅ {marker} NL-{nl_num} → {fname} ({len(valid)} pages)")

        if debug:
            nn = sorted(int(k) for k in extracted)
            st.success(f"   ✅ Extracted {len(extracted)} NL forms")
            if len(nn) >= 46: st.success(f"   ✅ PERFECT: {len(nn)} NLs!")
            else:
                st.warning(f"   ⚠️ Only {len(nn)} NLs (expected 46-47)")
                mc = [n for n in CRITICAL_NLS if n not in nn]
                if mc: st.error(f"   🔴 Missing CRITICAL: {mc}")

        return extracted

    except Exception as e:
        if debug: st.error(f"   ❌ Extraction error: {e}")
        return {}

def create_zip_from_folder(folder_path: str) -> BytesIO:
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(folder_path):
            for f in files:
                fp = os.path.join(root, f)
                zf.write(fp, os.path.relpath(fp, folder_path))
    buf.seek(0)
    return buf

# ─────────────────────────────────────────────────────────────────────────────
# FILE HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def is_pdf_file(path: str) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except Exception:
        return False

def is_zip_file(path: str) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(4)[:2] == b"PK"
    except Exception:
        return False

def download_file(url: str, out_path: str, debug: bool = False) -> bool:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    try:
        hdrs = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        r = _HTTP_SESSION.get(url, headers=hdrs, timeout=120, stream=True,
                      verify=False, allow_redirects=True)
        if r.status_code != 200:
            if debug: log(f"  ❌ HTTP {r.status_code}", True)
            return False
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
        valid = is_pdf_file(out_path) or is_zip_file(out_path)
        if debug:
            ft = "PDF" if is_pdf_file(out_path) else ("ZIP" if is_zip_file(out_path) else "Unknown")
            log(f"  {'✅' if valid else '❌'} Downloaded ({ft}, {os.path.getsize(out_path)//1024} KB)", True)
        return valid
    except Exception as e:
        if debug: log(f"  ❌ Download error: {e}", True)
        return False

def normalize_year(yr: str) -> str:
    return yr.replace("FY","").replace("fy","").strip()

# ─────────────────────────────────────────────────────────────────────────────
# MAIN ORCHESTRATOR
# ─────────────────────────────────────────────────────────────────────────────

def fetch_and_download(year_input: str, quarters: list,
                       download_root: str, debug: bool = False) -> dict:
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []

    downloaded_files  = []
    extracted_folders = []
    year = normalize_year(year_input)

    if debug:
        log(f"\n{'='*60}", True)
        log(f"📂 Star Health | Year={year} | Quarters={quarters}", True)
        log(f"{'='*60}", True)

    if not SELENIUM_AVAILABLE:
        st.error("❌ Selenium is required. Install: pip install selenium")
        return {"files": [], "folders": []}

    driver = make_driver()
    if not driver:
        st.error("❌ Could not start Chrome. Is ChromeDriver installed?")
        return {"files": [], "folders": []}

    try:
        for quarter in quarters:
            if debug:
                log(f"\n▶  Processing {year} — {quarter}", True)

            # Reuse the same browser session for all quarters to improve speed.
            pdf_urls = get_pdf_urls_with_driver(driver, year, quarter, debug=debug, use_st=debug)

            if not pdf_urls:
                st.warning(f"⚠️ No PDF found for {year} {quarter}")
                if debug:
                    log("💡 Check Debug Log — enable debug mode to see all navigation steps.", True)
                continue

            for url in dict.fromkeys(pdf_urls):
                raw_fname = unquote(url.split("/")[-1].split("?")[0])
                if not raw_fname.lower().endswith((".pdf", ".zip")):
                    raw_fname = f"STAR_HEALTH_{year}_{quarter}.pdf"

                out_path = os.path.join(
                    download_root,
                    year.replace("-","_"),
                    raw_fname
                )

                if debug:
                    log(f"\n⬇️  Downloading: {url}", True)

                if not download_file(url, out_path, debug=debug):
                    st.warning(f"   ⚠️ Failed to download: {raw_fname}")
                    continue

                st.success(f"   ✅ Downloaded: {raw_fname}")

                if is_pdf_file(out_path):
                    st.write("   🔍 Checking if consolidated PDF…")
                    nl_pages = detect_nl_boundaries_advanced(out_path, debug=debug, use_st=debug)
                    if len(nl_pages) >= 2:
                        st.info("   📄 Consolidated PDF detected — extracting NL forms…")
                        result = extract_nl_from_consolidated_pdf(
                            out_path, year, quarter, download_root, debug=debug, nl_pages=nl_pages
                        )
                        if result:
                            fn = f"STAR_HEALTH_{year.replace('-','_')}_{quarter}"
                            fp = os.path.join(download_root, fn)
                            extracted_folders.append({
                                "name": fn, "path": fp,
                                "quarter": quarter,
                                "nl_count": len(result),
                                "files": result,
                            })
                            st.success(f"   🎉 Extracted {len(result)} NL forms → {fn}")
                            if 46 <= len(result) <= 47:
                                st.success(f"   ✅ PERFECT: {len(result)} NLs!")
                            else:
                                st.warning(f"   ⚠️ {len(result)} NLs (expected 46-47)")
                        else:
                            downloaded_files.append({"path": out_path, "name": raw_fname, "quarter": quarter})
                    else:
                        st.info("   📄 Single PDF (not consolidated)")
                        downloaded_files.append({"path": out_path, "name": raw_fname, "quarter": quarter})
                else:
                    downloaded_files.append({"path": out_path, "name": raw_fname, "quarter": quarter})
    finally:
        try:
            driver.quit()
        except Exception:
            pass

    return {"files": downloaded_files, "folders": extracted_folders}

# ─────────────────────────────────────────────────────────────────────────────
# STREAMLIT UI
# ─────────────────────────────────────────────────────────────────────────────

def ui():
    st.set_page_config(page_title="Star Health – NL Extractor v4.0", layout="wide")

    st.title("📄 Star Health Insurance Company")
    st.subheader("NL Extractor v4.0 — Click-Through Menu Navigation")

    st.markdown("""
    ### 🎯 How it works

    Selenium opens the browser and **clicks through exactly like a human**:

    ```
    media-center/
      → Click  "Public Disclosures"
          → Click  "Financials"
              → Click  Year accordion  (e.g. "2025-2026")
                  → Click  Quarter accordion  (e.g. "Q3")
                      → Harvest PDF links  →  Download  →  Extract 46-47 NLs
    ```

    ✅ Handles every year/quarter label variant (2025-26, FY2025-2026, Q3, 3rd Quarter…)  
    ✅ First-occurrence rule — **zero duplicate NL files**  
    ✅ Multi-header detection + fuzzy rescue for critical NLs (22, 28, 38, 40, 45)  
    ✅ Full debug log shows every click and every link found  
    """)

    if not SELENIUM_AVAILABLE:
        st.error("❌ Selenium required. Run: `pip install selenium`")
    else:
        st.success("✅ Selenium available")

    st.divider()

    # ── Sidebar ────────────────────────────────────────────────────────────
    with st.sidebar:
        st.header("⚙️ Configuration")

        use_custom = st.checkbox("Custom download path", value=False)
        if use_custom:
            DOWNLOAD_ROOT = st.text_input("Path", value=DEFAULT_DOWNLOAD_ROOT)
        else:
            DOWNLOAD_ROOT = DEFAULT_DOWNLOAD_ROOT

        st.caption(f"📍 `{DOWNLOAD_ROOT}`")
        st.info("🎯 Target: 46-47 NLs per quarter")
        st.warning(f"🔴 Critical NLs: {', '.join(map(str, CRITICAL_NLS))}")

        try:
            os.makedirs(DOWNLOAD_ROOT, exist_ok=True)
            st.success("✅ Path ready")
        except Exception as e:
            st.error(f"❌ {e}")

        st.divider()

        tenures = [
            "2025-2026","2024-2025","2023-2024","2022-2023",
            "2021-2022","2020-2021","2019-2020","2018-2019",
        ]
        year     = st.selectbox("📅 Financial Year", tenures)
        quarters = st.multiselect("📊 Quarter(s)", ["Q1","Q2","Q3","Q4"])

        st.divider()
        debug_mode = st.checkbox("🐛 Debug Mode", value=True)

        st.divider()
        st.markdown("""
        ### Navigation Flow
        1. Open Chrome (headless)  
        2. Click **Public Disclosures**  
        3. Click **Financials**  
        4. Click **Year** accordion  
        5. Click **Quarter** accordion  
        6. Download PDF  
        7. Extract 46-47 NL PDFs  
        """)

    # ── Main buttons ───────────────────────────────────────────────────────
    c1, c2 = st.columns([2, 1])
    with c1:
        run = st.button("⬇️  Navigate & Download & Extract", type="primary", use_container_width=True)
    with c2:
        if st.button("🔄 Clear", use_container_width=True):
            st.session_state.pop("result", None)
            st.rerun()

    if run:
        if not quarters:
            st.warning("⚠️ Select at least one quarter.")
        elif not SELENIUM_AVAILABLE:
            st.error("❌ Selenium required. Install it first.")
        else:
            with st.spinner("🔄 Navigating Star Health website — this may take 30-60 s…"):
                result = fetch_and_download(
                    year, quarters, DOWNLOAD_ROOT, debug=debug_mode
                )
                st.session_state.result        = result
                st.session_state.download_root = DOWNLOAD_ROOT

            if DEBUG_MESSAGES:
                with st.expander("🔍 Debug Log", expanded=True):
                    st.code("\n".join(DEBUG_MESSAGES))

    # ── Results ────────────────────────────────────────────────────────────
    if "result" in st.session_state and st.session_state.result:
        result        = st.session_state.result
        files         = result["files"]
        folders       = result["folders"]
        download_root = st.session_state.get("download_root", DOWNLOAD_ROOT)
        total         = len(files) + len(folders)

        if total > 0:
            st.balloons()
            st.success("🎉 Done!")
            st.info(f"📁 Saved to: `{download_root}`")
            st.divider()

            c1, c2, c3, c4 = st.columns(4)
            with c1: st.metric("Downloads",    total)
            with c2: st.metric("NL Folders",   len(folders))
            with c3:
                tnl = sum(f["nl_count"] for f in folders) + len(files)
                st.metric("Total NLs", tnl)
            with c4:
                if folders:
                    all_nls = {int(k) for f in folders for k in f["files"]}
                    cf = sum(1 for n in CRITICAL_NLS if n in all_nls)
                    st.metric("Critical NLs", f"{cf}/{len(CRITICAL_NLS)}")

            st.divider()

            # Folders
            if folders:
                st.subheader("📁 Extracted NL Forms")
                for fi in folders:
                    nn  = sorted(int(k) for k in fi["files"])
                    cm  = [n for n in CRITICAL_NLS if n not in nn]
                    cf  = [n for n in CRITICAL_NLS if n in nn]
                    nlc = fi["nl_count"]
                    if 46 <= nlc <= 47 and not cm:
                        ico, status = "✅", "PERFECT"
                    elif cm:
                        ico, status = "🔴", f"Missing critical: {cm}"
                    elif nlc < 46:
                        ico, status = "⚠️", f"Missing {46-nlc}"
                    else:
                        ico, status = "⚠️", f"{nlc-47} extra"

                    with st.expander(f"{ico} {fi['name']} ({nlc} NLs) — {status}", expanded=True):
                        st.write(f"**Quarter**: {fi['quarter']}  |  **Location**: `{fi['path']}`")
                        if 46 <= nlc <= 47: st.success(f"✅ PERFECT: {nlc} NLs!")
                        elif nlc < 46:      st.warning(f"⚠️ Only {nlc} NLs")
                        else:               st.warning(f"⚠️ {nlc} NLs ({nlc-47} extra)")
                        if cf: st.success(f"✅ Critical found: {cf}")
                        if cm: st.error(f"🔴 Critical MISSING: {cm}")
                        st.markdown("---")

                        for n in nn:
                            fp = fi["files"][str(n)]
                            fn = os.path.basename(fp)
                            if not os.path.exists(fp): continue
                            sz = os.path.getsize(fp) / 1024
                            ca, cb, cc = st.columns([3, 1, 1])
                            with ca:
                                st.text(f"{'🎯' if n in CRITICAL_NLS else '📄'} NL-{n}: {fn}")
                            with cb: st.caption(f"{sz:.1f} KB")
                            with cc:
                                with open(fp, "rb") as fh:
                                    st.download_button("⬇️", fh, fn, "application/pdf",
                                                       key=f"dl_{fi['name']}_{n}")
                        st.divider()
                        cx, cy = st.columns([2, 1])
                        with cx: st.write("**Download as ZIP:**")
                        with cy:
                            if os.path.exists(fi["path"]):
                                try:
                                    zd = create_zip_from_folder(fi["path"])
                                    st.download_button("📦 ZIP", zd, f"{fi['name']}.zip",
                                                       "application/zip", key=f"zip_{fi['name']}")
                                except Exception as ze:
                                    st.error(f"ZIP error: {ze}")

            # Individual files
            if files:
                st.divider()
                st.subheader("📄 Individual Files")
                for fi in files:
                    fp, fn, q = fi["path"], fi["name"], fi["quarter"]
                    if not os.path.exists(fp): continue
                    sz = os.path.getsize(fp) / 1024
                    ca, cb, cc, cd = st.columns([3, 1, 1, 1])
                    with ca: st.text(f"📄 {fn}")
                    with cb: st.caption(q)
                    with cc: st.caption(f"{sz:.1f} KB")
                    with cd:
                        with open(fp, "rb") as fh:
                            st.download_button("⬇️", fh, fn, "application/pdf",
                                               key=f"dl_single_{fn}")
        else:
            st.warning("⚠️ No files downloaded.")
            st.info("💡 Enable Debug Mode and check the log — it shows every click and every link found.")

    st.divider()
    st.caption("Star Health Insurance — NL Extractor v4.0 | Click-Through Selenium Navigation")


if __name__ == "__main__":
    ui()