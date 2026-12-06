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
import streamlit as st
import PyPDF2
import fitz  # PyMuPDF
import shutil

BASE_URL = "https://www.cholainsurance.com/ms/public-disclosure"
ROOT = "https://www.cholainsurance.com"

# Default download path - can be changed in sidebar
DEFAULT_DOWNLOAD_ROOT = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\CHOLAMANDALAM_MS_GENERAL_INSURANCE_PUBLIC_DISCLOSURES"

# CRITICAL: NL number limits
MIN_NL = 1
MAX_NL = 47

# Critical NLs that MUST be found
CRITICAL_NLS = [22, 28, 38, 40, 45]

DEBUG_MESSAGES = []

# ============================================
# ADVANCED NL DETECTION - MULTI-HEADER + RESCUE
# ============================================

def log_debug(msg: str, use_streamlit: bool = False):
    """Log debug messages"""
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_streamlit:
        st.text(msg)

def extract_text_from_page(page) -> str:
    """Extract text from a PDF page using PyMuPDF"""
    try:
        return page.get_text()
    except:
        return ""

def extract_top_text(page, lines: int = 15) -> str:
    """
    Extract ONLY the top portion of the page (first N lines)
    Increased to 15 lines to catch more headers
    """
    try:
        blocks = page.get_text("dict")["blocks"]
        
        text_blocks = []
        for block in blocks:
            if "lines" in block:
                for line in block["lines"]:
                    y_pos = line["bbox"][1]
                    line_text = ""
                    for span in line["spans"]:
                        line_text += span["text"]
                    if line_text.strip():
                        text_blocks.append((y_pos, line_text.strip()))
        
        text_blocks.sort(key=lambda x: x[0])
        top_lines = [text for _, text in text_blocks[:lines]]
        
        return "\n".join(top_lines)
    except:
        try:
            full_text = page.get_text()
            return full_text[:800]
        except:
            return ""

def detect_all_nls_on_page(page, page_num: int) -> list[int]:
    """
    Detect ALL NL numbers on a page (handles multiple headers per page)
    Returns list of NL numbers found
    """
    top_text = extract_top_text(page, lines=15)
    
    if not top_text or len(top_text.strip()) < 3:
        return []
    
    # STRICT patterns
    strict_patterns = [
        r'FORM\s+NL[-\s]*(\d+)',
        r'FORM\s+NL[-\s]*(\d+[A-Z]?)',
        r'Form\s+NL[-\s]*(\d+)',
        r'FORM\s+NL[-\s]*(\d+)-?[A-Z]{0,2}',
    ]
    
    found_nls = []
    
    for pattern in strict_patterns:
        matches = re.finditer(pattern, top_text, re.IGNORECASE)
        for match in matches:
            nl_str = match.group(1)
            
            # Extract numeric part
            numeric_match = re.match(r'(\d+)', nl_str)
            if numeric_match:
                nl_num = int(numeric_match.group(1))
                
                # Range check
                if MIN_NL <= nl_num <= MAX_NL:
                    # Page number check
                    context_before = top_text[max(0, match.start() - 30):match.start()]
                    if not any(word in context_before.lower() for word in ['page', 'pg', 'p.']):
                        if nl_num not in found_nls:
                            found_nls.append(nl_num)
    
    return sorted(found_nls)

def fuzzy_search_for_nl(page_text: str, nl_num: int) -> bool:
    """
    Fuzzy search for specific NL forms that may not have perfect headers
    """
    text_lower = page_text.lower()
    
    # Content signatures for critical NLs
    signatures = {
        22: ['equity', 'shareholding', 'pattern', 'promoter'],
        28: ['management', 'expenses', 'operating'],
        38: ['related party', 'transactions', 'rpt'],
        40: ['investment', 'schedule', 'portfolio'],
        45: ['policy', 'complaints', 'grievances']
    }
    
    if nl_num not in signatures:
        return False
    
    # Check if at least 2 keywords match
    keywords = signatures[nl_num]
    matches = sum(1 for kw in keywords if kw in text_lower)
    
    return matches >= 2

def detect_nl_boundaries_advanced(pdf_path: str, debug: bool = False, use_streamlit: bool = False):
    """
    ADVANCED detection with multi-header support and rescue logic
    """
    nl_pages = {}
    
    try:
        doc = fitz.open(pdf_path)
        total_pages = len(doc)
        
        if debug:
            log_debug(f"   📄 Analyzing PDF: {total_pages} pages", use_streamlit)
            log_debug(f"   🔍 Using ADVANCED multi-header detection + rescue", use_streamlit)
        
        # PASS 1: Detect ALL NL headers (including multiple per page)
        page_nl_map = {}  # page_num -> list of NL numbers on that page
        page_texts = {}
        
        for page_num in range(total_pages):
            page = doc[page_num]
            full_text = extract_text_from_page(page)
            page_texts[page_num] = full_text
            
            # Detect all NLs on this page
            detected_nls = detect_all_nls_on_page(page, page_num)
            
            if detected_nls:
                page_nl_map[page_num] = detected_nls
                if debug:
                    if len(detected_nls) > 1:
                        log_debug(f"      🔀 Page {page_num + 1}: Multiple NLs found {detected_nls}", use_streamlit)
                    else:
                        log_debug(f"      🆕 Page {page_num + 1}: NL-{detected_nls[0]}", use_streamlit)
        
        if debug:
            all_detected = set()
            for nls in page_nl_map.values():
                all_detected.update(nls)
            log_debug(f"   ✅ PASS 1: Found {len(all_detected)} distinct NL headers", use_streamlit)
            log_debug(f"   📋 NL numbers: {sorted(all_detected)}", use_streamlit)
        
        # PASS 2: Build NL -> page assignments
        # Rule: Each NL gets its starting page + all pages until next NL
        
        # First, create a flat list of (page_num, nl_num) for all NL starts
        nl_starts = []
        for page_num, nl_list in page_nl_map.items():
            for nl_num in nl_list:
                nl_starts.append((page_num, nl_num))
        
        # Sort by page number, then by NL number
        nl_starts.sort(key=lambda x: (x[0], x[1]))
        
        # Now assign page ranges
        for i, (start_page, nl_num) in enumerate(nl_starts):
            # For multi-header pages (NL-44 and NL-45 on same page):
            # Each NL gets ONLY that page if another NL starts on same page
            
            # Check if next NL starts on same page
            if i < len(nl_starts) - 1:
                next_start_page, next_nl_num = nl_starts[i + 1]
                
                if next_start_page == start_page:
                    # Multi-header page: this NL gets ONLY this page
                    end_page = start_page
                else:
                    # Normal case: goes until page before next NL
                    end_page = next_start_page - 1
            else:
                # Last NL: goes to end
                end_page = total_pages - 1
            
            # Assign pages
            pages = list(range(start_page, end_page + 1))
            nl_pages[nl_num] = pages
            
            if debug:
                log_debug(f"      ✅ NL-{nl_num}: pages {start_page + 1}-{end_page + 1} ({len(pages)} pages)", use_streamlit)
        
        # PASS 3: RESCUE missing critical NLs using fuzzy search
        found_nls = set(nl_pages.keys())
        missing_critical = [nl for nl in CRITICAL_NLS if nl not in found_nls]
        
        if missing_critical and debug:
            log_debug(f"   🔍 PASS 3: RESCUE search for missing critical NLs: {missing_critical}", use_streamlit)
        
        for missing_nl in missing_critical:
            best_match_page = None
            best_match_score = 0
            
            for page_num, text in page_texts.items():
                if fuzzy_search_for_nl(text, missing_nl):
                    # Check if this page is already assigned
                    already_assigned = False
                    for assigned_nl, assigned_pages in nl_pages.items():
                        if page_num in assigned_pages:
                            already_assigned = True
                            break
                    
                    if not already_assigned:
                        # Count keyword matches for scoring
                        text_lower = text.lower()
                        signatures = {
                            22: ['equity', 'shareholding', 'pattern', 'promoter'],
                            28: ['management', 'expenses', 'operating'],
                            38: ['related party', 'transactions', 'rpt'],
                            40: ['investment', 'schedule', 'portfolio'],
                            45: ['policy', 'complaints', 'grievances']
                        }
                        
                        if missing_nl in signatures:
                            score = sum(1 for kw in signatures[missing_nl] if kw in text_lower)
                            if score > best_match_score:
                                best_match_score = score
                                best_match_page = page_num
            
            if best_match_page is not None:
                nl_pages[missing_nl] = [best_match_page]
                if debug:
                    log_debug(f"      🧠 RESCUED NL-{missing_nl} at page {best_match_page + 1} (score: {best_match_score})", use_streamlit)
        
        doc.close()
        
        # Final validation
        if debug:
            nl_nums = sorted(nl_pages.keys())
            log_debug(f"   ✅ FINAL: Detected {len(nl_pages)} NL forms", use_streamlit)
            log_debug(f"   📊 NL numbers: {nl_nums}", use_streamlit)
            
            if nl_nums:
                if len(nl_nums) >= 46 and len(nl_nums) <= 47:
                    log_debug(f"   ✅ PERFECT: {len(nl_nums)} NLs!", use_streamlit)
                elif len(nl_nums) < 46:
                    log_debug(f"   ⚠️  Only {len(nl_nums)} NLs (expected 46-47)", use_streamlit)
                else:
                    log_debug(f"   ⚠️  {len(nl_nums)} NLs (expected 46-47)", use_streamlit)
                
                # Check critical NLs
                missing_critical = [nl for nl in CRITICAL_NLS if nl not in nl_nums]
                if missing_critical:
                    log_debug(f"   🔴 Missing critical NLs: {missing_critical}", use_streamlit)
                else:
                    log_debug(f"   ✅ All critical NLs found!", use_streamlit)
                
                # Check sequence gaps
                expected = list(range(1, max(nl_nums) + 1))
                missing = [n for n in expected if n not in nl_nums and n <= 47]
                if missing:
                    log_debug(f"   ⚠️  Missing NL numbers: {missing}", use_streamlit)
        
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
        nl_pages = detect_nl_boundaries_advanced(pdf_path, debug=False)
        return len(nl_pages) >= threshold
    except:
        return False

def extract_nl_from_consolidated_pdf(
    pdf_path: str,
    year: str,
    quarter: str,
    download_root: str,
    debug: bool = False
) -> dict[str, str]:
    """
    Extract individual NL PDFs using ADVANCED detection
    """
    extracted_files = {}
    
    # Create output folder
    output_folder = f"CHOLAMANDALAM_{year.replace('-', '_')}_{quarter}"
    output_path = os.path.join(download_root, output_folder)
    
    # Handle permission errors
    try:
        if os.path.exists(output_path):
            try:
                shutil.rmtree(output_path)
            except PermissionError:
                import random
                output_folder = f"CHOLAMANDALAM_{year.replace('-', '_')}_{quarter}_{random.randint(1000, 9999)}"
                output_path = os.path.join(download_root, output_folder)
                if debug:
                    st.warning(f"   ⚠️ Permission issue, using alternative folder: {output_folder}")
        
        os.makedirs(output_path, exist_ok=True)
    except Exception as e:
        if debug:
            st.error(f"   ❌ Cannot create output folder: {e}")
        return {}
    
    if debug:
        st.write(f"   📁 Output folder: {output_folder}")
    
    # Detect NL boundaries using ADVANCED detection
    nl_pages = detect_nl_boundaries_advanced(pdf_path, debug=debug, use_streamlit=True)
    
    if not nl_pages:
        if debug:
            st.warning("   ⚠️ No NL forms detected in PDF")
        return {}
    
    # Extract each NL
    try:
        pdf_reader = PyPDF2.PdfReader(pdf_path)
        total_pdf_pages = len(pdf_reader.pages)
        
        if debug:
            st.write(f"   📤 Extracting {len(nl_pages)} NL forms...")
        
        for nl_number in sorted(nl_pages.keys(), key=lambda x: int(x)):
            pages = sorted(nl_pages[nl_number])
            
            if not pages:
                continue
            
            # Validate page indices
            valid_pages = [p for p in pages if 0 <= p < total_pdf_pages]
            
            if not valid_pages:
                continue
            
            # Create new PDF for this NL
            pdf_writer = PyPDF2.PdfWriter()
            
            # Add pages
            for page_idx in valid_pages:
                try:
                    pdf_writer.add_page(pdf_reader.pages[page_idx])
                except Exception as page_error:
                    if debug:
                        st.warning(f"      ⚠️ Error adding page {page_idx}: {page_error}")
            
            # Skip if no pages were added
            if len(pdf_writer.pages) == 0:
                continue
            
            # Create filename
            filename = f"NL_{nl_number}_{year.replace('-', '_')}_{quarter}_CHOLAMANDALAM.pdf"
            output_file = os.path.join(output_path, filename)
            
            # Write PDF with retry
            try:
                with open(output_file, 'wb') as output_pdf:
                    pdf_writer.write(output_pdf)
            except PermissionError:
                filename = f"NL_{nl_number}_{year.replace('-', '_')}_{quarter}_CHOLAMANDALAM_{int(time.time())}.pdf"
                output_file = os.path.join(output_path, filename)
                with open(output_file, 'wb') as output_pdf:
                    pdf_writer.write(output_pdf)
            
            # Verify file
            if os.path.exists(output_file) and os.path.getsize(output_file) > 0:
                extracted_files[str(nl_number)] = output_file
                
                if debug:
                    critical_marker = "🎯" if nl_number in CRITICAL_NLS else ""
                    st.write(f"      ✅ {critical_marker} NL-{nl_number} → {filename} ({len(valid_pages)} pages)")
        
        if debug:
            st.success(f"   ✅ Extracted {len(extracted_files)} NL forms")
            
            # Quality check
            nl_nums = sorted([int(k) for k in extracted_files.keys()])
            if nl_nums:
                if len(nl_nums) >= 46 and len(nl_nums) <= 47:
                    st.success(f"   ✅ PERFECT: {len(nl_nums)} NLs!")
                elif len(nl_nums) < 46:
                    st.warning(f"   ⚠️ Only {len(nl_nums)} NLs (expected 46-47)")
                    
                    # Show which critical ones are missing
                    missing_critical = [nl for nl in CRITICAL_NLS if nl not in nl_nums]
                    if missing_critical:
                        st.error(f"   🔴 Missing CRITICAL NLs: {missing_critical}")
                    else:
                        st.success(f"   ✅ All critical NLs found!")
                else:
                    st.warning(f"   ⚠️ {len(nl_nums)} NLs (expected 46-47)")
        
        return extracted_files
        
    except Exception as e:
        if debug:
            st.error(f"   ❌ Error extracting NLs: {e}")
        import traceback
        traceback.print_exc()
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
# SELENIUM AND DOWNLOAD FUNCTIONS
# ============================================

def setup_selenium_driver():
    """Setup Selenium Chrome driver with options"""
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
        print(f"⚠️ Could not start Chrome driver: {e}")
        return None

def fetch_page_with_selenium(url: str, wait_time: int = 5, debug: bool = False):
    """Fetch page using Selenium to render JavaScript"""
    driver = setup_selenium_driver()
    
    if not driver:
        if debug:
            log_debug("❌ Selenium not available, falling back to requests", True)
        return None
    
    try:
        if debug:
            log_debug(f"🌐 Loading page with Selenium...", True)
        
        driver.get(url)
        time.sleep(wait_time)
        
        try:
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.TAG_NAME, "a"))
            )
        except:
            pass
        
        html = driver.page_source
        
        if debug:
            log_debug(f"✅ Page loaded, HTML size: {len(html):,} bytes", True)
        
        driver.quit()
        return html
        
    except Exception as e:
        if debug:
            log_debug(f"❌ Selenium error: {e}", True)
        if driver:
            driver.quit()
        return None

def is_pdf(path: str) -> bool:
    """Check if file is valid PDF"""
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except:
        return False

def is_zip(path: str) -> bool:
    """Check if file is valid ZIP"""
    try:
        with open(path, "rb") as f:
            header = f.read(4)
            return header[:2] == b"PK"
    except:
        return False

def download_file(url: str, out_path: str, debug: bool = False) -> bool:
    """Download PDF or ZIP file"""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    
    if debug:
        log_debug(f"  📥 Downloading: {url}", True)
    
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        }
        
        r = requests.get(url, headers=headers, timeout=60, stream=True, verify=False, allow_redirects=True)
        
        if r.status_code != 200:
            if debug:
                log_debug(f"  ❌ HTTP {r.status_code}", True)
            return False
        
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
        
        valid = is_pdf(out_path) or is_zip(out_path)
        if debug:
            file_type = "PDF" if is_pdf(out_path) else ("ZIP" if is_zip(out_path) else "Unknown")
            log_debug(f"  {'✅' if valid else '❌'} File type: {file_type}", True)
        
        return valid
        
    except Exception as e:
        if debug:
            log_debug(f"  ❌ Error: {e}", True)
        return False

def normalize_year(year: str) -> str:
    """Normalize year format"""
    year = year.replace("FY", "").replace("fy", "").strip()
    return year

def fetch_and_download(year_input: str, quarters: list[str], download_root: str, debug: bool = False, use_selenium: bool = True) -> dict:
    """
    Main scraping function with ADVANCED NL extraction
    Returns: dict with 'files' and 'folders'
    """
    downloaded_files = []
    extracted_folders = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    year = normalize_year(year_input)
    
    if debug:
        log_debug(f"\n🔍 Searching for: Year={year} (from {year_input}), Quarters={quarters}", True)
        if use_selenium and SELENIUM_AVAILABLE:
            log_debug(f"🤖 Using Selenium (JavaScript rendering enabled)", True)
        else:
            log_debug(f"📡 Using requests (no JavaScript rendering)", True)
    
    # Try Selenium first
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        html_content = fetch_page_with_selenium(BASE_URL, wait_time=5, debug=debug)
    
    # Fall back to requests
    if not html_content:
        if debug:
            log_debug(f"📡 Fetching page with requests...", True)
        
        try:
            import urllib3
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            
            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
            }
            r = requests.get(BASE_URL, headers=headers, timeout=60, verify=False)
            r.raise_for_status()
            html_content = r.text
            
            if debug:
                log_debug(f"✅ Page fetched (Status: {r.status_code})", True)
        except Exception as e:
            if debug:
                log_debug(f"❌ Failed to fetch: {e}", True)
            return {'files': [], 'folders': []}
    
    soup = BeautifulSoup(html_content, "html.parser")
    all_links = soup.find_all("a", href=True)
    
    if debug:
        log_debug(f"\n📊 Found {len(all_links)} total links", True)
    
    # Year and quarter patterns
    year_patterns = [
        year, year.replace("-", "_"), year.replace("-", " "), year.replace("-", ""),
        year[:4], year[-4:], f"FY{year}", f"FY {year}", f"FY_{year}", f"FY-{year}"
    ]
    
    quarter_patterns_map = {}
    for q in quarters:
        q_num = q[1]
        patterns = [
            q.upper(), q.lower(), f"Q{q_num}", f"Q-{q_num}", f"Q {q_num}",
            f"Q_{q_num}", f"_Q{q_num}_", f"_Q{q_num}", f"Q{q_num}_"
        ]
        quarter_patterns_map[q] = patterns
    
    # Match links
    matched_links = []
    for a in all_links:
        text = a.get_text(strip=True)
        href = a.get("href", "")
        
        if "stewardship" in text.lower():
            continue
        
        if not ("disclosure" in text.lower() or "disclosure" in href.lower()):
            continue
        
        text_upper = text.upper()
        href_upper = href.upper()
        
        year_match = any(p.upper() in text_upper or p.upper() in href_upper for p in year_patterns)
        if not year_match:
            continue
        
        quarter_match = None
        for q in quarters:
            if any(p.upper() in text_upper or p.upper() in href_upper for p in quarter_patterns_map[q]):
                quarter_match = q
                break
        
        if not quarter_match:
            continue
        
        matched_links.append({'text': text, 'href': href, 'quarter': quarter_match})
    
    if debug:
        log_debug(f"\n✅ Found {len(matched_links)} matching links", True)
    
    # Download and process
    for link in matched_links:
        text = link["text"]
        href = link["href"]
        quarter_match = link["quarter"]
        
        full_url = urljoin(ROOT, href)
        fname = href.split("/")[-1].split("?")[0]
        fname = unquote(fname)
        
        if not (fname.endswith('.pdf') or fname.endswith('.zip')):
            if '.pdf' in full_url.lower():
                fname += '.pdf'
            elif '.zip' in full_url.lower():
                fname += '.zip'
            else:
                safe_text = re.sub(r'[^\w\s-]', '', text).strip().replace(' ', '_')
                fname = f"{safe_text[:50]}.pdf"
        
        out_path = os.path.join(download_root, year.replace(" ", "_").replace("-", "_"), fname)
        
        if debug:
            log_debug(f"\n⬇️ Downloading: {text[:60]}", True)
        
        if download_file(full_url, out_path, debug=debug):
            st.success(f"   ✅ Downloaded: {fname}")
            
            # Check if consolidated PDF
            st.write(f"   🔍 Checking if consolidated PDF...")
            
            if is_pdf(out_path) and is_consolidated_pdf(out_path):
                st.info(f"   📄 Detected consolidated PDF with multiple NL forms")
                
                extracted = extract_nl_from_consolidated_pdf(
                    out_path, year, quarter_match, download_root, debug=True
                )
                
                if extracted:
                    folder_name = f"CHOLAMANDALAM_{year.replace('-', '_')}_{quarter_match}"
                    folder_path = os.path.join(download_root, folder_name)
                    
                    extracted_folders.append({
                        'name': folder_name,
                        'path': folder_path,
                        'quarter': quarter_match,
                        'nl_count': len(extracted),
                        'files': extracted
                    })
                    
                    st.success(f"   🎉 Extracted {len(extracted)} NL forms into folder: {folder_name}")
                    
                    nl_nums = sorted([int(k) for k in extracted.keys()])
                    if 46 <= len(nl_nums) <= 47:
                        st.success(f"   ✅ PERFECT: {len(nl_nums)} NLs extracted!")
                else:
                    downloaded_files.append({
                        'path': out_path,
                        'name': fname,
                        'quarter': quarter_match
                    })
            else:
                downloaded_files.append({
                    'path': out_path,
                    'name': fname,
                    'quarter': quarter_match
                })
    
    return {'files': downloaded_files, 'folders': extracted_folders}

# ============================================
# STREAMLIT UI
# ============================================

def ui():
    st.set_page_config(page_title="Cholamandalam MS - ADVANCED NL Extractor", layout="wide")
    
    st.title("📄 Cholamandalam MS General Insurance Company")
    st.subheader("ADVANCED NL Extractor v2.0 - Multi-Header + Rescue")
    
    st.markdown("""
    ### 🎯 v2.0: ADVANCED Features
    
    ✅ **Multi-Header Detection** - Handles multiple NLs on same page  
    ✅ **Smart Page Splitting** - Each NL gets only its pages  
    ✅ **Fuzzy Rescue Search** - Finds NLs without clear headers  
    ✅ **Critical NL Tracking** - NL-22, 28, 38, 40, 45 (must find)  
    ✅ **Content-Based Matching** - Uses keywords when headers unclear  
    ✅ **Selenium Support** - Loads JavaScript-heavy pages  
    
    ### 📋 Detection Rules
    
    **Rule 1**: Detect ALL NL headers on each page (multi-header support)  
    **Rule 2**: If multiple NLs on same page → each gets only that page  
    **Rule 3**: Otherwise → NL gets pages until next NL starts  
    **Rule 4**: Missing critical NLs → rescue via keyword search  
    """)
    
    if not SELENIUM_AVAILABLE:
        st.warning("⚠️ Selenium not installed! Install with: `pip install selenium`")
    else:
        st.success("✅ Selenium is available")
    
    st.success("🚀 **ADVANCED MODE: Multi-header + Fuzzy rescue!**")
    
    st.divider()
    
    # Sidebar
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        st.markdown("### 📁 Download Location")
        use_custom_path = st.checkbox("Use custom download path", value=False)
        
        if use_custom_path:
            custom_path = st.text_input("Custom download path", value=DEFAULT_DOWNLOAD_ROOT)
            DOWNLOAD_ROOT = custom_path
        else:
            DOWNLOAD_ROOT = DEFAULT_DOWNLOAD_ROOT
        
        st.caption(f"📍 Current: `{DOWNLOAD_ROOT}`")
        st.info(f"🎯 Target: {MIN_NL}-{MAX_NL} NLs per quarter")
        st.warning(f"🔴 Critical: {', '.join(map(str, CRITICAL_NLS))}")
        
        try:
            os.makedirs(DOWNLOAD_ROOT, exist_ok=True)
            st.success("✅ Download location ready")
        except Exception as e:
            st.error(f"❌ Cannot create location: {e}")
        
        st.divider()
        
        tenures = [
            "2025-2026", "2024-2025", "2023-2024", "2022-2023",
            "2021-2022", "2020-2021", "2019-2020", "2018-2019"
        ]
        
        year = st.selectbox("📅 Select Financial Year", tenures)
        quarters = st.multiselect("📊 Select Quarter(s)", ["Q1", "Q2", "Q3", "Q4"])
        
        st.divider()
        
        use_selenium = st.checkbox("🤖 Use Selenium (recommended)", value=True)
        debug_mode = st.checkbox("🐛 Debug Mode", value=True)
        
        st.divider()
        
        st.markdown("### 📖 Detection Method")
        st.markdown("""
        **Pass 1**: Multi-header detection  
        **Pass 2**: Page range assignment  
        **Pass 3**: Fuzzy rescue for missing critical NLs  
        **Result**: 46-47 clean NL files
        """)
    
    # Main content
    col1, col2 = st.columns([2, 1])
    
    with col1:
        if st.button("⬇️ Download & Extract (Advanced)", type="primary", use_container_width=True):
            if not quarters:
                st.warning("⚠️ Please select at least one quarter.")
            else:
                with st.spinner("🔄 Processing with ADVANCED detection..."):
                    result = fetch_and_download(
                        year, quarters, DOWNLOAD_ROOT,
                        debug=debug_mode, use_selenium=use_selenium
                    )
                    st.session_state.result = result
                    st.session_state.download_root = DOWNLOAD_ROOT
                
                if DEBUG_MESSAGES:
                    with st.expander("🔍 Debug Log", expanded=False):
                        st.code("\n".join(DEBUG_MESSAGES))
    
    with col2:
        if st.button("🔄 Clear Results", use_container_width=True):
            if 'result' in st.session_state:
                del st.session_state.result
            st.rerun()
    
    # Display results
    if 'result' in st.session_state and st.session_state.result:
        result = st.session_state.result
        files = result['files']
        folders = result['folders']
        download_root = st.session_state.get('download_root', DOWNLOAD_ROOT)
        
        total_items = len(files) + len(folders)
        
        if total_items > 0:
            st.balloons()
            st.success(f"🎉 Processing complete!")
            st.info(f"📁 **Files saved to:** `{download_root}`")
            
            st.divider()
            
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.metric("Total Downloads", total_items)
            with col2:
                st.metric("Extracted Folders", len(folders))
            with col3:
                total_nls = sum(f['nl_count'] for f in folders)
                st.metric("Total NL Forms", total_nls + len(files))
            with col4:
                if folders:
                    all_nls = set()
                    for folder in folders:
                        all_nls.update([int(k) for k in folder['files'].keys()])
                    critical_found = sum(1 for nl in CRITICAL_NLS if nl in all_nls)
                    st.metric("Critical NLs", f"{critical_found}/{len(CRITICAL_NLS)}")
            
            st.divider()
            
            # Display extracted folders
            if folders:
                st.subheader("📁 Extracted NL Forms (Folders)")
                st.info("💡 PDFs split using ADVANCED multi-header detection + rescue")
                
                for folder_info in folders:
                    folder_name = folder_info['name']
                    folder_path = folder_info['path']
                    quarter = folder_info['quarter']
                    nl_count = folder_info['nl_count']
                    nl_files = folder_info['files']
                    
                    nl_nums = sorted([int(k) for k in nl_files.keys()])
                    
                    # Check critical NLs
                    critical_found = [nl for nl in CRITICAL_NLS if nl in nl_nums]
                    critical_missing = [nl for nl in CRITICAL_NLS if nl not in nl_nums]
                    
                    if 46 <= nl_count <= 47 and len(critical_missing) == 0:
                        quality = "✅"
                        status_text = "PERFECT"
                    elif critical_missing:
                        quality = "🔴"
                        status_text = f"Missing critical: {critical_missing}"
                    elif nl_count < 46:
                        quality = "⚠️"
                        status_text = f"Missing {46 - nl_count}"
                    else:
                        quality = "⚠️"
                        status_text = f"{nl_count - 47} extra"
                    
                    expander_text = f"{quality} {folder_name} ({nl_count} NLs) - {status_text}"
                    
                    with st.expander(expander_text, expanded=True):
                        st.write(f"**Quarter**: {quarter}")
                        st.write(f"**NL Forms Extracted**: {nl_count}")
                        st.caption(f"**Location**: `{folder_path}`")
                        
                        if 46 <= nl_count <= 47:
                            st.success(f"✅ PERFECT: {len(nl_nums)} NLs!")
                        elif nl_count < 46:
                            st.warning(f"⚠️ Only {nl_count} NLs (missing {46 - nl_count})")
                        else:
                            st.warning(f"⚠️ {nl_count} NLs ({nl_count - 47} extra)")
                        
                        if critical_found:
                            st.success(f"✅ Critical NLs found: {critical_found}")
                        if critical_missing:
                            st.error(f"🔴 Critical NLs MISSING: {critical_missing}")
                        
                        st.markdown("---")
                        st.markdown("**Files in folder:**")
                        
                        for nl_num in nl_nums:
                            file_path = nl_files[str(nl_num)]
                            file_name = os.path.basename(file_path)
                            file_size = os.path.getsize(file_path) / 1024
                            
                            col_a, col_b, col_c = st.columns([3, 1, 1])
                            
                            with col_a:
                                icon = "🎯" if nl_num in CRITICAL_NLS else "📄"
                                st.text(f"{icon} NL-{nl_num}: {file_name}")
                            with col_b:
                                st.caption(f"{file_size:.1f} KB")
                            with col_c:
                                with open(file_path, "rb") as fh:
                                    st.download_button(
                                        label="⬇️",
                                        data=fh,
                                        file_name=file_name,
                                        mime="application/pdf",
                                        key=f"download_{folder_name}_{nl_num}"
                                    )
                        
                        st.divider()
                        col_x, col_y = st.columns([2, 1])
                        with col_x:
                            st.write("**Download entire folder as ZIP:**")
                        with col_y:
                            if os.path.exists(folder_path):
                                try:
                                    zip_data = create_zip_from_folder(folder_path)
                                    st.download_button(
                                        label="📦 Download ZIP",
                                        data=zip_data,
                                        file_name=f"{folder_name}.zip",
                                        mime="application/zip",
                                        key=f"zip_{folder_name}"
                                    )
                                except Exception as zip_error:
                                    st.error(f"ZIP error: {zip_error}")
            
            # Display individual files
            if files:
                st.divider()
                st.subheader("📄 Individual PDF Files")
                
                for file_info in files:
                    file_path = file_info['path']
                    file_name = file_info['name']
                    quarter = file_info['quarter']
                    
                    if os.path.exists(file_path):
                        file_size = os.path.getsize(file_path) / 1024
                        
                        col_a, col_b, col_c, col_d = st.columns([3, 1, 1, 1])
                        with col_a:
                            st.text(f"📄 {file_name}")
                        with col_b:
                            st.caption(quarter)
                        with col_c:
                            st.caption(f"{file_size:.1f} KB")
                        with col_d:
                            with open(file_path, "rb") as fh:
                                st.download_button(
                                    label="⬇️",
                                    data=fh,
                                    file_name=file_name,
                                    mime="application/pdf",
                                    key=f"download_single_{file_name}"
                                )
        else:
            st.warning("⚠️ No PDFs found matching your criteria.")
    
    st.divider()
    st.caption("Source: Cholamandalam MS General Insurance – ADVANCED NL Extraction v2.0")

if __name__ == "__main__":
    ui()