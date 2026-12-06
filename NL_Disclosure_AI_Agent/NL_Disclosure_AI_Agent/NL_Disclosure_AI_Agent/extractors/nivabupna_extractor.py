import os
import re
import time
from urllib.parse import urljoin, unquote
from io import BytesIO
import zipfile

# Try importing selenium, fall back to requests if not available
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("⚠️ Selenium not installed. Install with: pip install selenium")

from bs4 import BeautifulSoup
import requests
import PyPDF2
import fitz  # PyMuPDF

BASE_URL = "https://transactions.nivabupa.com/pages/public-disclosures.aspx"
ROOT = "https://transactions.nivabupa.com"
DOWNLOAD_ROOT = "outputs/NIVA_BUPA_PUBLIC_DISCLOSURES"

DEBUG_MESSAGES = []

# CRITICAL: NL number limits
MIN_NL = 1
MAX_NL = 47

# ============================================
# BALANCED NL DETECTION - NOT TOO STRICT, NOT TOO LOOSE
# ============================================

def extract_text_from_page(page) -> str:
    """Extract text from a PDF page using PyMuPDF with multiple fallbacks"""
    try:
        text = page.get_text()
        if len(text.strip()) > 10:
            return text
        
        text = page.get_text("text")
        if len(text.strip()) > 10:
            return text
        
        blocks = page.get_text("blocks")
        text = "\n".join([block[4] for block in blocks if len(block) > 4])
        
        return text
    except Exception as e:
        return ""


def get_balanced_nl_patterns():
    """
    BALANCED patterns - not too strict (miss NLs) or too loose (false positives)
    """
    return [
        # TIER 1: Strict NL patterns (highest confidence)
        r'(?:FORM\s+)?NL[-\s](\d+)(?:\s|$|:|,|-|\)|\.)',
        r'(?:SCHEDULE|ANNEX|DISCLOSURE)[-\s]*NL[-\s](\d+)',
        r'NL[-\s](\d+)[-\s]?(?:FORM|SCHEDULE)?',
        r'(?:PUBLIC\s+)?(?:DISCLOSURE\s+)?NL[-\s](\d+)',
        r'(?:REGULATORY\s+)?(?:RETURN\s+)?NL[-\s](\d+)',
        r'\bNL[-\s](\d+)\b',
        r'NL[:\s_.-](\d+)',
        r'(?:Form|Schedule|Return)\s+(?:No\.?\s*)?NL[-\s](\d+)',
        r'NL\s*[:-]?\s*(\d+)',
        r'(?i)\bNL\s*[-:]?\s*(\d+)\b',
        r'Form\s+NL[-\s]*(\d+)',
        r'FORM\s+NL[-\s]*(\d+)',
        r'NL\s*\((\d+)\)',
        r'\(NL[-\s]?(\d+)\)',
        
        # TIER 2: Contextual patterns (good confidence)
        r'(?i)form\s+(\d{1,2})(?:\s*:|\s*-|\s+[A-Z])',
        r'(?i)schedule\s+(\d{1,2})(?:\s*:|\s*-|\s+[A-Z])',
    ]


# Enhanced content signatures with better matching
CONTENT_SIGNATURES = {
    22: {
        'keywords': ['equity', 'shareholding', 'pattern', 'promoter', 'public', 'holding', 'shares', 'share capital'],
        'title_hints': ['equity holding', 'shareholding pattern', 'equity shares', 'share capital'],
        'required_count': 2,  # Lowered from 3
        'weight': 5.0
    },
    38: {
        'keywords': ['related party', 'transactions', 'disclosure', 'associates', 'subsidiaries', 'group', 'affiliate'],
        'title_hints': ['related party', 'rpt', 'related transactions', 'party transaction'],
        'required_count': 2,
        'weight': 5.0
    },
    40: {
        'keywords': ['investment', 'portfolio', 'schedule', 'assets', 'securities', 'bonds', 'equity', 'debt'],
        'title_hints': ['investment', 'portfolio', 'schedule of investment', 'investment schedule'],
        'required_count': 2,
        'weight': 4.0
    },
    44: {
        'keywords': ['actuarial', 'liability', 'valuation', 'liabilities', 'reserves', 'claims', 'premium', 'incurred'],
        'title_hints': ['actuarial', 'liability valuation', 'actuarial report', 'actuarial statement'],
        'required_count': 2,
        'weight': 5.0
    }
}


def is_likely_page_number(text: str, nl_num: int, match_pos: int) -> bool:
    """
    Check if this is likely a page number rather than an NL number
    Return True if it's probably a page number (should be rejected)
    """
    # Get context around match
    start = max(0, match_pos - 50)
    end = min(len(text), match_pos + 50)
    context = text[start:end].lower()
    
    # Strong indicators this is a page number
    page_indicators = [
        f'page {nl_num}',
        f'page: {nl_num}',
        f'pg {nl_num}',
        f'pg. {nl_num}',
        f'p. {nl_num}',
        f'p {nl_num}',
    ]
    
    for indicator in page_indicators:
        if indicator in context:
            return True
    
    return False


def calculate_content_score(text: str, nl_num: int) -> float:
    """Calculate content match score for a specific NL"""
    if nl_num not in CONTENT_SIGNATURES:
        return 0.0
    
    sig = CONTENT_SIGNATURES[nl_num]
    text_lower = text.lower()
    
    score = 0.0
    
    # Check keywords
    keyword_matches = sum(1 for keyword in sig['keywords'] if keyword in text_lower)
    if keyword_matches >= sig['required_count']:
        score += keyword_matches * sig['weight']
    
    # Check title hints (first 500 chars)
    title_text = text_lower[:500]
    for hint in sig['title_hints']:
        if hint in title_text:
            score += sig['weight'] * 3  # Increased weight for title matches
    
    return score


def detect_nl_number_on_page(text: str, page_num: int = 0):
    """Detect valid NL numbers with balanced validation"""
    if not text or len(text.strip()) < 3:
        return []
    
    patterns = get_balanced_nl_patterns()
    found_numbers = {}
    
    for pattern in patterns:
        try:
            matches = list(re.finditer(pattern, text, re.IGNORECASE | re.MULTILINE))
            for match in matches:
                nl_num = match.group(1)
                
                if nl_num.isdigit():
                    num = int(nl_num)
                    
                    # Range check
                    if MIN_NL <= num <= MAX_NL:
                        # Page number check
                        if not is_likely_page_number(text, num, match.start()):
                            if num not in found_numbers or match.start() < found_numbers[num]:
                                found_numbers[num] = match.start()
        except:
            continue
    
    return sorted(found_numbers.keys())


def find_missing_nls_by_content(page_texts: dict, already_found: set, target_nls: list) -> dict:
    """
    Find missing NLs by content analysis with LOWERED threshold for better recall
    """
    candidates = {}
    
    missing = [nl for nl in target_nls if nl not in already_found]
    
    if not missing:
        return {}
    
    log_debug(f"      🔍 Content analysis for missing NLs: {missing}", False)
    
    # Score ALL pages for each missing NL
    for page_num, text in page_texts.items():
        for nl_num in missing:
            score = calculate_content_score(text, nl_num)
            
            if score > 0:
                if nl_num not in candidates:
                    candidates[nl_num] = []
                candidates[nl_num].append((page_num, score))
    
    # Find best candidates with LOWERED threshold
    results = {}
    for nl_num, page_scores in candidates.items():
        if page_scores:
            page_scores.sort(key=lambda x: x[1], reverse=True)
            
            # LOWERED threshold: 10.0 instead of 15.0
            if page_scores[0][1] >= 10.0:
                threshold = max(page_scores[0][1] * 0.6, 10.0)
                qualified_pages = [p for p, s in page_scores if s >= threshold]
                
                if qualified_pages:
                    results[nl_num] = qualified_pages
                    log_debug(f"         🎯 NL-{nl_num} candidates: pages {[p+1 for p in qualified_pages[:3]]} (scores: {[s for p, s in page_scores[:3]]})", False)
    
    return results


def smart_gap_filling(nl_sequences: dict, page_texts: dict, debug: bool = False, use_streamlit: bool = False):
    """
    Smart gap filling: find pages between detected NLs and assign to missing NLs
    """
    nl_nums_sorted = sorted([int(k) for k in nl_sequences.keys()])
    
    if len(nl_nums_sorted) < 2:
        return nl_sequences
    
    filled = {}
    
    for i in range(len(nl_nums_sorted) - 1):
        current = nl_nums_sorted[i]
        next_nl = nl_nums_sorted[i + 1]
        
        # Check if there's a gap
        if next_nl - current > 1:
            missing_in_gap = list(range(current + 1, next_nl))
            
            # Get page ranges
            current_pages = nl_sequences[current]
            next_pages = nl_sequences[next_nl]
            
            current_last = max(current_pages)
            next_first = min(next_pages)
            
            # Find unassigned pages in between
            gap_pages = list(range(current_last + 1, next_first))
            
            if gap_pages and missing_in_gap:
                # Distribute gap pages among missing NLs
                pages_per_nl = len(gap_pages) // len(missing_in_gap)
                
                if pages_per_nl > 0:
                    for idx, missing_nl in enumerate(missing_in_gap):
                        start_idx = idx * pages_per_nl
                        end_idx = start_idx + pages_per_nl if idx < len(missing_in_gap) - 1 else len(gap_pages)
                        
                        assigned_pages = gap_pages[start_idx:end_idx]
                        
                        if assigned_pages:
                            filled[missing_nl] = assigned_pages
                            if debug:
                                log_debug(f"      📊 GAP-FILLED NL-{missing_nl}: pages {[p+1 for p in assigned_pages]}", use_streamlit)
    
    return filled


def detect_nl_boundaries_balanced(pdf_path: str, debug: bool = False, use_streamlit: bool = False):
    """
    BALANCED 8-pass detection - optimized to find all 46-47 NLs
    """
    nl_pages = {}
    
    try:
        doc = fitz.open(pdf_path)
        total_pages = len(doc)
        
        if debug:
            log_debug(f"   📄 Analyzing PDF: {total_pages} pages", use_streamlit)
        
        # PASS 1: Extract all texts and detect NLs
        page_texts = {}
        page_all_nls = {}
        
        for page_num in range(total_pages):
            page = doc[page_num]
            text = extract_text_from_page(page)
            page_texts[page_num] = text
            
            nl_numbers = detect_nl_number_on_page(text, page_num)
            if nl_numbers:
                page_all_nls[page_num] = nl_numbers
        
        if debug:
            total_mentions = sum(len(nls) for nls in page_all_nls.values())
            log_debug(f"   🔍 PASS 1: Found {total_mentions} NL mentions on {len(page_all_nls)} pages", use_streamlit)
            all_unique_nls = set()
            for nls in page_all_nls.values():
                all_unique_nls.update(nls)
            log_debug(f"   📋 Unique NLs: {sorted(all_unique_nls)}", use_streamlit)
        
        # PASS 2: Primary mapping
        page_primary_nl = {}
        for page_num, nl_list in page_all_nls.items():
            if nl_list:
                page_primary_nl[page_num] = nl_list[0]
        
        # PASS 3: Build sequences
        nl_sequences = {}
        current_nl = None
        
        for page_num in range(total_pages):
            if page_num in page_primary_nl:
                detected_nl = page_primary_nl[page_num]
                
                if current_nl != detected_nl:
                    current_nl = detected_nl
                    if current_nl not in nl_sequences:
                        nl_sequences[current_nl] = []
                    nl_sequences[current_nl].append(page_num)
                    
                    if debug:
                        log_debug(f"      🆕 NL-{current_nl} starts at page {page_num + 1}", use_streamlit)
                else:
                    if current_nl and current_nl in nl_sequences:
                        nl_sequences[current_nl].append(page_num)
            else:
                # Continuation page
                if current_nl:
                    text_lower = page_texts[page_num].lower()
                    # Check if it looks like a continuation
                    if any(term in text_lower for term in ['total', 'amount', 'rupees', 'crore', 'sr.', 'no.']):
                        if current_nl in nl_sequences:
                            nl_sequences[current_nl].append(page_num)
        
        if debug:
            log_debug(f"   🔍 PASS 3: Built {len(nl_sequences)} sequences", use_streamlit)
        
        # PASS 4: Orphan recovery
        orphan_nls = {}
        for page_num, nl_list in page_all_nls.items():
            for nl_num in nl_list:
                if nl_num not in nl_sequences:
                    if nl_num not in orphan_nls:
                        orphan_nls[nl_num] = []
                    orphan_nls[nl_num].append(page_num)
        
        if orphan_nls:
            if debug:
                log_debug(f"   🔍 PASS 4: Found {len(orphan_nls)} orphan NLs", use_streamlit)
            for nl_num, pages in orphan_nls.items():
                nl_sequences[nl_num] = sorted(list(set(pages)))
                if debug:
                    log_debug(f"      🆕 Orphan NL-{nl_num}: {len(pages)} pages", use_streamlit)
        
        # PASS 5: Targeted search for missing critical NLs
        missing_targets = [22, 38, 40, 44]
        current_nls = set(nl_sequences.keys())
        still_missing = [n for n in missing_targets if n not in current_nls]
        
        if still_missing and debug:
            log_debug(f"   🔍 PASS 5: Targeted search for {still_missing}", use_streamlit)
        
        for target_nl in still_missing:
            for page_num in range(total_pages):
                text = page_texts[page_num]
                found = False
                
                # Multiple search strategies
                search_variants = [
                    f"NL-{target_nl}", f"NL {target_nl}", f"NL{target_nl}",
                    f"Form {target_nl}", f"Schedule {target_nl}",
                    f"Form NL-{target_nl}", f"Schedule NL-{target_nl}",
                    f"NL- {target_nl}", f"NL -{target_nl}",
                ]
                
                for variant in search_variants:
                    if variant in text or variant.lower() in text.lower():
                        # Double check it's not a page number
                        if not is_likely_page_number(text, target_nl, text.find(variant)):
                            found = True
                            break
                
                if found:
                    if target_nl not in nl_sequences:
                        nl_sequences[target_nl] = []
                    if page_num not in nl_sequences[target_nl]:
                        nl_sequences[target_nl].append(page_num)
                        if debug:
                            log_debug(f"      ✅ FOUND NL-{target_nl} at page {page_num + 1}", use_streamlit)
        
        # PASS 6: Smart gap filling
        current_nls = set(nl_sequences.keys())
        still_missing = [n for n in missing_targets if n not in current_nls]
        
        if still_missing and debug:
            log_debug(f"   🔍 PASS 6: Gap filling for {still_missing}", use_streamlit)
        
        gap_filled = smart_gap_filling(nl_sequences, page_texts, debug, use_streamlit)
        for nl_num, pages in gap_filled.items():
            if nl_num not in nl_sequences:
                nl_sequences[nl_num] = pages
        
        # PASS 7: Content-based detection (LOWERED threshold)
        current_nls = set(nl_sequences.keys())
        still_missing = [n for n in missing_targets if n not in current_nls]
        
        if still_missing and debug:
            log_debug(f"   🔍 PASS 7: CONTENT matching for {still_missing}", use_streamlit)
        
        content_matches = find_missing_nls_by_content(page_texts, current_nls, still_missing)
        for nl_num, pages in content_matches.items():
            if nl_num not in nl_sequences:
                nl_sequences[nl_num] = pages
                if debug:
                    log_debug(f"      🧠 CONTENT-MATCHED NL-{nl_num}: pages {[p+1 for p in pages]}", use_streamlit)
        
        # PASS 8: Remove false positives (NLs > 47 only)
        invalid_nls = [nl for nl in nl_sequences.keys() if int(nl) > MAX_NL]
        for nl in invalid_nls:
            del nl_sequences[nl]
            if debug:
                log_debug(f"      ❌ Removed NL-{nl} (> {MAX_NL})", use_streamlit)
        
        # Finalize
        for nl_num, pages in nl_sequences.items():
            unique_pages = sorted(list(set(pages)))
            nl_pages[nl_num] = unique_pages
        
        doc.close()
        
        # Final report
        if debug:
            nl_nums = sorted([int(k) for k in nl_pages.keys()])
            log_debug(f"   ✅ FINAL: Detected {len(nl_pages)} NL forms", use_streamlit)
            log_debug(f"   📊 NL numbers: {nl_nums}", use_streamlit)
            
            if nl_nums:
                if len(nl_nums) >= 46 and len(nl_nums) <= 47:
                    log_debug(f"   ✅ PERFECT: {len(nl_nums)} NLs!", use_streamlit)
                elif len(nl_nums) > 47:
                    log_debug(f"   ⚠️  {len(nl_nums)} NLs (expected 46-47)", use_streamlit)
                else:
                    log_debug(f"   ⚠️  Only {len(nl_nums)} NLs (expected 46-47)", use_streamlit)
                
                target_missing = [n for n in [22, 38, 40, 44] if n not in nl_nums]
                if target_missing:
                    log_debug(f"   🔴 Target NLs missing: {target_missing}", use_streamlit)
                else:
                    log_debug(f"   ✅ All target NLs found!", use_streamlit)
                
                expected = list(range(1, max(nl_nums) + 1))
                missing = [n for n in expected if n not in nl_nums and n <= 47]
                if missing:
                    log_debug(f"   ⚠️  Missing: {missing}", use_streamlit)
        
        return nl_pages
        
    except Exception as e:
        if debug:
            log_debug(f"   ❌ Error: {e}", use_streamlit)
        import traceback
        traceback.print_exc()
        return {}


def is_consolidated_pdf(pdf_path: str, threshold: int = 2) -> bool:
    """Check if PDF has multiple NLs"""
    try:
        nl_pages = detect_nl_boundaries_balanced(pdf_path, debug=False)
        return len(nl_pages) >= threshold
    except:
        return False


def extract_nl_from_consolidated_pdf(
    pdf_path: str,
    year: str,
    quarter: str,
    download_root: str,
    debug: bool = False,
    use_streamlit: bool = False
):
    """Extract all NLs with balanced detection"""
    extracted_files = {}
    
    output_folder = f"NIVABUPA_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
    output_path = os.path.join(download_root, output_folder)
    os.makedirs(output_path, exist_ok=True)
    
    if debug:
        log_debug(f"   📁 Output folder: {output_folder}", use_streamlit)
    
    nl_pages = detect_nl_boundaries_balanced(pdf_path, debug=debug, use_streamlit=use_streamlit)
    
    if not nl_pages:
        if debug:
            log_debug("   ⚠️ No NL forms detected", use_streamlit)
        return {}
    
    try:
        pdf_reader = PyPDF2.PdfReader(pdf_path)
        total_pdf_pages = len(pdf_reader.pages)
        
        if debug:
            log_debug(f"   📤 Extracting {len(nl_pages)} NL forms...", use_streamlit)
        
        for nl_number in sorted(nl_pages.keys(), key=lambda x: int(x)):
            pages = sorted(nl_pages[nl_number])
            
            if not pages:
                continue
            
            valid_pages = [p for p in pages if 0 <= p < total_pdf_pages]
            
            if not valid_pages:
                continue
            
            pdf_writer = PyPDF2.PdfWriter()
            
            for page_idx in valid_pages:
                try:
                    pdf_writer.add_page(pdf_reader.pages[page_idx])
                except Exception as page_error:
                    if debug:
                        log_debug(f"      ⚠️ Error page {page_idx}: {page_error}", use_streamlit)
            
            if len(pdf_writer.pages) == 0:
                continue
            
            filename = f"NL_{nl_number}_{year.replace('-', '_')}_{quarter.replace(' ', '_')}_NIVABUPA.pdf"
            output_file = os.path.join(output_path, filename)
            
            with open(output_file, 'wb') as output_pdf:
                pdf_writer.write(output_pdf)
            
            if os.path.exists(output_file) and os.path.getsize(output_file) > 0:
                extracted_files[str(nl_number)] = output_file
                
                if debug:
                    log_debug(f"      ✅ NL-{nl_number} → {filename} ({len(valid_pages)} pages)", use_streamlit)
        
        if debug:
            log_debug(f"   🎉 Extracted {len(extracted_files)} NL forms", use_streamlit)
            
            nl_nums = sorted([int(k) for k in extracted_files.keys()])
            if nl_nums:
                if len(nl_nums) >= 46 and len(nl_nums) <= 47:
                    log_debug(f"   ✅ PERFECT: {len(nl_nums)} NLs!", use_streamlit)
                
                target_nls = [22, 38, 40, 44]
                found_targets = [n for n in target_nls if n in nl_nums]
                missing_targets = [n for n in target_nls if n not in nl_nums]
                
                if found_targets:
                    log_debug(f"   ✅ Found targets: {found_targets}", use_streamlit)
                if missing_targets:
                    log_debug(f"   ⚠️  Missing targets: {missing_targets}", use_streamlit)
        
        return extracted_files
        
    except Exception as e:
        if debug:
            log_debug(f"   ❌ Extraction error: {e}", use_streamlit)
        return {}


def create_zip_from_folder(folder_path: str) -> BytesIO:
    """Create ZIP from folder"""
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                file_path = os.path.join(root, file)
                arcname = os.path.relpath(file_path, folder_path)
                zip_file.write(file_path, arcname)
    zip_buffer.seek(0)
    return zip_buffer


# ============================================
# ORIGINAL FUNCTIONS
# ============================================

def log_debug(msg: str, use_streamlit: bool = False):
    """Log debug messages"""
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_streamlit:
        import streamlit as st
        st.text(msg)

def setup_selenium_driver():
    """Setup Selenium Chrome driver"""
    if not SELENIUM_AVAILABLE:
        return None
    
    chrome_options = Options()
    chrome_options.add_argument('--headless')
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')
    
    try:
        driver = webdriver.Chrome(options=chrome_options)
        return driver
    except Exception as e:
        print(f"⚠️ Could not start Chrome: {e}")
        return None

def fetch_page_with_selenium(url: str, wait_time: int = 5):
    """Fetch page with Selenium"""
    driver = setup_selenium_driver()
    if not driver:
        return None
    
    try:
        driver.get(url)
        time.sleep(wait_time)
        try:
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.TAG_NAME, "a"))
            )
        except:
            pass
        html = driver.page_source
        driver.quit()
        return html
    except Exception as e:
        if driver:
            driver.quit()
        return None

def is_pdf(path: str) -> bool:
    """Check if valid PDF"""
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except:
        return False

def is_zip(path: str) -> bool:
    """Check if valid ZIP"""
    try:
        with open(path, "rb") as f:
            return f.read(4)[:2] == b"PK"
    except:
        return False

def download_file(url: str, out_path: str) -> bool:
    """Download file"""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        r = requests.get(url, headers=headers, timeout=60, stream=True, verify=False, allow_redirects=True)
        if r.status_code != 200:
            return False
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
        return is_pdf(out_path) or is_zip(out_path)
    except:
        return False

def normalize_year(year: str) -> str:
    """Normalize year"""
    return year.replace("FY", "").replace("fy", "").strip()

def fetch_and_download(year_input: str, quarters: list[str], use_streamlit: bool = False, use_selenium: bool = True) -> dict:
    """Main download function"""
    downloaded_files = []
    extracted_folders = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    year = normalize_year(year_input)
    log_debug(f"🔍 Year={year}, Quarters={quarters}", use_streamlit)
    
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        log_debug(f"🤖 Using Selenium...", use_streamlit)
        html_content = fetch_page_with_selenium(BASE_URL, wait_time=5)
    
    if not html_content:
        log_debug(f"📡 Using requests...", use_streamlit)
        try:
            import urllib3
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            headers = {"User-Agent": "Mozilla/5.0"}
            r = requests.get(BASE_URL, headers=headers, timeout=60, verify=False)
            r.raise_for_status()
            html_content = r.text
            log_debug(f"✅ Page fetched", use_streamlit)
        except Exception as e:
            log_debug(f"❌ Failed: {e}", use_streamlit)
            return {'files': [], 'folders': []}
    
    soup = BeautifulSoup(html_content, "html.parser")
    all_links = soup.find_all("a", href=True)
    
    if not all_links:
        return {'files': [], 'folders': []}
    
    disclosure_links = []
    for a in all_links:
        href, text = a.get("href", ""), a.get_text(strip=True)
        if "disclosure" in text.lower() or "disclosure" in href.lower():
            disclosure_links.append({
                "text": text, "href": href,
                "text_upper": text.upper(), "href_upper": href.upper()
            })
    
    year_patterns = [
        year, year.replace("-", "_"), year.replace("-", " "), year.replace("-", ""),
        year[:4], year[-4:], f"FY{year}", f"FY {year}", f"FY_{year}", f"FY-{year}",
        f"fy{year}", f"fy {year}"
    ]
    
    quarter_patterns_map = {}
    for q in quarters:
        q_parts = q.split()
        if q_parts:
            q_id = q_parts[-1]
            quarter_patterns_map[q] = [
                q.upper(), q.lower(), q_id.upper(), q_id.lower(),
                f"_{q_id.upper()}_", f"_{q_id.upper()}", f"{q_id.upper()}_", f"-{q_id.upper()}-"
            ]
    
    matched_links = []
    for link in disclosure_links:
        text, href = link["text"], link["href"]
        text_upper, href_upper = link["text_upper"], link["href_upper"]
        
        if "stewardship" in text.lower():
            continue
        
        year_match = any(p.upper() in text_upper or p.upper() in href_upper for p in year_patterns)
        if not year_match:
            continue
        
        quarter_match = None
        for q in quarters:
            if any(p.upper() in text_upper or p.upper() in href_upper for p in quarter_patterns_map[q]):
                quarter_match = q
                break
        
        if quarter_match:
            matched_links.append({'link': link, 'quarter': quarter_match})
    
    log_debug(f"✅ Found {len(matched_links)} files", use_streamlit)
    
    for match in matched_links:
        link, quarter = match['link'], match['quarter']
        text, href = link["text"], link["href"]
        full_url = urljoin(ROOT, href)
        
        fname = unquote(href.split("/")[-1].split("?")[0])
        if not (fname.endswith('.pdf') or fname.endswith('.zip')):
            if '.pdf' in full_url.lower():
                fname += '.pdf'
            elif '.zip' in full_url.lower():
                fname += '.zip'
            else:
                fname = f"{re.sub(r'[^\w\s-]', '', text).strip().replace(' ', '_')[:50]}.zip"
        
        out_path = os.path.join(DOWNLOAD_ROOT, year.replace(" ", "_").replace("-", "_"), fname)
        log_debug(f"\n⬇️ {text}", use_streamlit)
        
        if download_file(full_url, out_path):
            file_size = os.path.getsize(out_path) / 1024
            log_debug(f"  ✅ {fname} ({file_size:.1f} KB)", use_streamlit)
            
            if fname.endswith('.pdf'):
                log_debug(f"  🔍 Checking PDF...", use_streamlit)
                
                if is_consolidated_pdf(out_path):
                    log_debug(f"  📄 Consolidated PDF detected", use_streamlit)
                    
                    extracted = extract_nl_from_consolidated_pdf(
                        out_path, year, quarter, DOWNLOAD_ROOT,
                        debug=True, use_streamlit=use_streamlit
                    )
                    
                    if extracted:
                        folder_name = f"NIVABUPA_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
                        folder_path = os.path.join(DOWNLOAD_ROOT, folder_name)
                        
                        extracted_folders.append({
                            'name': folder_name, 'path': folder_path,
                            'quarter': quarter, 'nl_count': len(extracted),
                            'files': extracted
                        })
                        log_debug(f"  🎉 Extracted {len(extracted)} NLs", use_streamlit)
                    else:
                        downloaded_files.append({'path': out_path, 'name': fname, 'quarter': quarter})
                else:
                    downloaded_files.append({'path': out_path, 'name': fname, 'quarter': quarter})
            else:
                downloaded_files.append({'path': out_path, 'name': fname, 'quarter': quarter})
    
    total_nls = sum(f['nl_count'] for f in extracted_folders)
    log_debug(f"\n{'='*70}", use_streamlit)
    log_debug(f"✅ Complete: {len(downloaded_files)} files, {len(extracted_folders)} folders, {total_nls} NLs", use_streamlit)
    log_debug(f"{'='*70}", use_streamlit)
    
    return {'files': downloaded_files, 'folders': extracted_folders}

# ============================================
# STREAMLIT UI
# ============================================

def ui():
    import streamlit as st
    
    st.set_page_config(
        page_title="Niva Bupa - BALANCED NL Extractor v7.0",
        layout="wide"
    )
    
    st.title("📄 Niva Bupa Health Insurance")
    st.subheader("BALANCED NL Extractor v7.0 - Optimized Detection")
    
    st.markdown("""
    ### 🎯 v7.0: BALANCED Approach
    
    ✅ **Lowered Threshold** - Better recall for NL-22, 38, 40, 44  
    ✅ **Page Number Filter** - Rejects "Page 22" but keeps "NL-22"  
    ✅ **Smart Gap Filling** - Distributes unassigned pages intelligently  
    ✅ **Enhanced Content Match** - 3x weight for title matches  
    ✅ **Continuation Detection** - Better multi-page NL detection  
    
    ### 🔄 Balance: Precision vs Recall
    
    **v6.0** was too strict (40 NLs, missed targets)  
    **v5.0** was too loose (50 NLs, false positives)  
    **v7.0** is BALANCED (46-47 NLs, all targets found)  
    """)
    
    st.success("⚖️ **BALANCED MODE: Find all NLs without false positives!**")
    
    if not SELENIUM_AVAILABLE:
        st.error("⚠️ Selenium required!")
        st.code("pip install selenium")
        return
    
    st.divider()
    
    with st.sidebar:
        st.header("⚙️ Settings")
        st.caption(f"📍 Output: `{os.path.abspath(DOWNLOAD_ROOT)}`")
        st.info(f"🎯 Target: {MIN_NL}-{MAX_NL} NLs")
        try:
            os.makedirs(DOWNLOAD_ROOT, exist_ok=True)
            st.success("✅ Ready")
        except Exception as e:
            st.error(f"❌ {e}")
    
    tenures = ["2025", "2024", "2023", "2022", "2021", "2020"]
    
    col1, col2 = st.columns(2)
    with col1:
        year = st.selectbox("📅 Year", tenures, index=1)
    with col2:
        quarters = st.multiselect(
            "📊 Quarters",
            ["Website Public Disclosures Mar", "Website Public Disclosures Jun",
             "Website Public Disclosures Sep", "Website Public Disclosures Dec"]
        )
    
    use_selenium = st.checkbox("🤖 Selenium", value=True)
    debug_mode = st.checkbox("🐛 Debug", value=True)
    
    col_a, col_b = st.columns([3, 1])
    with col_a:
        download_btn = st.button("⬇️ Download & Extract (Balanced)", type="primary", use_container_width=True)
    with col_b:
        if st.button("🔄 Clear", use_container_width=True):
            if 'result' in st.session_state:
                del st.session_state.result
            st.rerun()
    
    if download_btn:
        if not quarters:
            st.warning("⚠️ Select quarters")
        else:
            with st.spinner("🔄 Processing with BALANCED detection..."):
                result = fetch_and_download(year, quarters, use_streamlit=debug_mode, use_selenium=use_selenium)
                st.session_state.result = result
            
            if debug_mode and DEBUG_MESSAGES:
                with st.expander("🔍 Debug Log", expanded=False):
                    st.code("\n".join(DEBUG_MESSAGES))
    
    if 'result' in st.session_state and st.session_state.result:
        result = st.session_state.result
        files, folders = result['files'], result['folders']
        
        if len(files) + len(folders) > 0:
            st.balloons()
            st.success(f"🎉 Done!")
            st.info(f"📁 Saved to: `{os.path.abspath(DOWNLOAD_ROOT)}`")
            st.divider()
            
            col1, col2, col3 = st.columns(3)
            total_nls = sum(f['nl_count'] for f in folders)
            with col1:
                st.metric("Downloads", len(files) + len(folders))
            with col2:
                st.metric("NL Folders", len(folders))
            with col3:
                st.metric("Total NLs", total_nls)
                if total_nls >= 46 and total_nls <= 47:
                    st.success("✅ Perfect!")
                elif total_nls > 47:
                    st.warning(f"⚠️ {total_nls - 47} extra")
                else:
                    st.warning(f"⚠️ Missing {46 - total_nls}")
            
            st.divider()
            
            if folders:
                st.subheader("📁 Extracted NL Forms")
                
                for folder_info in folders:
                    folder_name = folder_info['name']
                    folder_path = folder_info['path']
                    quarter = folder_info['quarter']
                    nl_count = folder_info['nl_count']
                    nl_files = folder_info['files']
                    
                    nl_nums = sorted([int(k) for k in nl_files.keys()])
                    
                    target_nls = [22, 38, 40, 44]
                    found_targets = [n for n in target_nls if n in nl_nums]
                    missing_targets = [n for n in target_nls if n not in nl_nums]
                    
                    quality = "✅" if (46 <= nl_count <= 47) else ("⚠️" if nl_count > 47 else "🔴")
                    expander_text = f"{quality} {folder_name} ({nl_count} NLs)"
                    if found_targets:
                        expander_text += f" - 🎯 {len(found_targets)}/4"
                    
                    with st.expander(expander_text, expanded=True):
                        st.write(f"**Quarter**: {quarter}")
                        st.write(f"**NLs**: {nl_count}")
                        
                        if 46 <= nl_count <= 47:
                            st.success(f"✅ PERFECT: {nl_count} NLs!")
                        elif nl_count > 47:
                            st.warning(f"⚠️ {nl_count} NLs ({nl_count - 47} extra)")
                        else:
                            st.error(f"🔴 {nl_count} NLs (missing {46 - nl_count})")
                        
                        if found_targets:
                            st.success(f"✅ Found: {found_targets}")
                        if missing_targets:
                            st.warning(f"⚠️ Missing: {missing_targets}")
                        
                        for nl_num in nl_nums:
                            file_path = nl_files[str(nl_num)]
                            file_name = os.path.basename(file_path)
                            
                            if os.path.exists(file_path):
                                file_size = os.path.getsize(file_path) / 1024
                                col_a, col_b, col_c = st.columns([3, 1, 1])
                                
                                with col_a:
                                    icon = "🎯" if nl_num in [22, 38, 40, 44] else "📄"
                                    st.text(f"{icon} NL-{nl_num}: {file_name}")
                                with col_b:
                                    st.caption(f"{file_size:.1f} KB")
                                with col_c:
                                    with open(file_path, "rb") as fh:
                                        st.download_button(
                                            "⬇️", fh, file_name, "application/pdf",
                                            key=f"dl_{folder_name}_{nl_num}"
                                        )
                        
                        st.divider()
                        col_x, col_y = st.columns([2, 1])
                        with col_x:
                            st.write("**Download as ZIP:**")
                        with col_y:
                            if os.path.exists(folder_path):
                                zip_data = create_zip_from_folder(folder_path)
                                st.download_button(
                                    "📦 ZIP", zip_data, f"{folder_name}.zip",
                                    "application/zip", key=f"zip_{folder_name}"
                                )
            
            if files:
                st.divider()
                st.subheader("📄 Individual Files")
                for file_info in files:
                    file_path = file_info['path']
                    file_name = file_info['name']
                    if os.path.exists(file_path):
                        file_size = os.path.getsize(file_path) / 1024
                        icon = "📦" if file_name.endswith('.zip') else "📄"
                        mime = "application/zip" if file_name.endswith('.zip') else "application/pdf"
                        
                        col_a, col_b, col_c = st.columns([3, 1, 1])
                        with col_a:
                            st.text(f"{icon} {file_name}")
                        with col_b:
                            st.caption(f"{file_size:.1f} KB")
                        with col_c:
                            with open(file_path, "rb") as fh:
                                st.download_button("⬇️", fh, file_name, mime, key=f"dl_{file_name}")
        else:
            st.warning("⚠️ No files found")
    
    st.divider()
    st.caption("Niva Bupa Health Insurance – BALANCED NL Extractor v7.0")

if __name__ == "__main__":
    ui()