import os
import re
import time
from urllib.parse import urljoin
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
    from selenium.webdriver.support.select import Select
    from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException
    from selenium.webdriver.common.action_chains import ActionChains
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("⚠️ Selenium not installed. Install with: pip install selenium")

from bs4 import BeautifulSoup
import requests
import PyPDF2
import fitz  # PyMuPDF

BASE_URL = "https://www.libertyinsurance.in/products/irdai/irdaiindex"
ROOT = "https://www.libertyinsurance.in"
DOWNLOAD_ROOT = "outputs/LIBERTY_INSURANCE_PUBLIC_DISCLOSURES"

DEBUG_MESSAGES = []

# ============================================
# NL EXTRACTION FUNCTIONS (from IFFCO Tokio)
# ============================================

def extract_text_from_page(page) -> str:
    """Extract text from a PDF page using PyMuPDF"""
    try:
        return page.get_text()
    except:
        return ""

def detect_nl_number_on_page(text: str) -> str:
    """
    Detect NL number from page text
    Looks for patterns like: NL-1, NL-2, NL 1, NL1, etc.
    """
    patterns = [
        r'(?:FORM\s+)?NL[-\s]?(\d+)',  # FORM NL-1, NL-1, NL 1
        r'(?:SCHEDULE|ANNEX|DISCLOSURE)[-\s]?NL[-\s]?(\d+)',  # SCHEDULE NL-1
        r'NL[-\s]?(\d+)[-\s]?(?:FORM|SCHEDULE)?',  # NL-1 FORM
    ]
    
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1)
    
    return None

def is_nl_start_page(text: str, page_num: int, prev_nl: str = None) -> tuple[bool, str]:
    """
    Determine if a page is the start of a new NL form
    Returns: (is_start, nl_number)
    """
    nl_number = detect_nl_number_on_page(text)
    
    if nl_number:
        if prev_nl is None or nl_number != prev_nl:
            # Validate with form indicators
            form_indicators = [
                'quarter ended',
                'financial year',
                'disclosure',
                'schedule',
                'particulars',
                'details',
                'statement',
                'annexure',
                'period ended'
            ]
            
            text_lower = text.lower()
            has_form_content = any(indicator in text_lower for indicator in form_indicators)
            
            if has_form_content or page_num == 0:
                return True, nl_number
    
    return False, prev_nl

def detect_nl_boundaries(pdf_path: str, debug: bool = False, use_streamlit: bool = False) -> dict[str, list[int]]:
    """
    Smart detection of NL boundaries in consolidated PDF
    Returns: Dict mapping NL numbers to list of page indices
    """
    nl_pages = {}
    
    try:
        doc = fitz.open(pdf_path)
        total_pages = len(doc)
        
        if debug:
            log_debug(f"   📄 Analyzing PDF: {total_pages} pages", use_streamlit)
        
        current_nl = None
        current_pages = []
        
        for page_num in range(total_pages):
            page = doc[page_num]
            text = extract_text_from_page(page)
            
            is_start, detected_nl = is_nl_start_page(text, page_num, current_nl)
            
            if is_start and detected_nl:
                # Save previous NL if exists
                if current_nl and current_pages:
                    if current_nl not in nl_pages:
                        nl_pages[current_nl] = []
                    nl_pages[current_nl].extend(current_pages)
                    
                    if debug:
                        log_debug(f"      ✅ NL-{current_nl}: Pages {min(current_pages)+1}-{max(current_pages)+1} ({len(current_pages)} pages)", use_streamlit)
                
                # Start new NL
                current_nl = detected_nl
                current_pages = [page_num]
                
                if debug:
                    log_debug(f"      🆕 Found NL-{detected_nl} starting at page {page_num + 1}", use_streamlit)
            else:
                if current_nl:
                    current_pages.append(page_num)
        
        # Save last NL
        if current_nl and current_pages:
            if current_nl not in nl_pages:
                nl_pages[current_nl] = []
            nl_pages[current_nl].extend(current_pages)
            
            if debug:
                log_debug(f"      ✅ NL-{current_nl}: Pages {min(current_pages)+1}-{max(current_pages)+1} ({len(current_pages)} pages)", use_streamlit)
        
        doc.close()
        
        if debug:
            log_debug(f"   ✅ Detected {len(nl_pages)} unique NL forms", use_streamlit)
        
        return nl_pages
        
    except Exception as e:
        if debug:
            log_debug(f"   ❌ Error analyzing PDF: {e}", use_streamlit)
        return {}

def is_consolidated_pdf(pdf_path: str) -> bool:
    """
    Check if PDF is a consolidated PDF (multiple NLs as pages)
    Returns True if 2+ different NL numbers detected
    """
    try:
        nl_pages = detect_nl_boundaries(pdf_path, debug=False)
        return len(nl_pages) >= 2
    except:
        return False

def extract_nl_from_consolidated_pdf(
    pdf_path: str,
    year: str,
    quarter: str,
    download_root: str,
    debug: bool = False,
    use_streamlit: bool = False
) -> dict[str, str]:
    """
    Extract individual NL PDFs from consolidated PDF
    Returns: Dict mapping NL numbers to their extracted file paths
    """
    extracted_files = {}
    
    # Create output folder
    output_folder = f"LIBERTY_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
    output_path = os.path.join(download_root, output_folder)
    os.makedirs(output_path, exist_ok=True)
    
    if debug:
        log_debug(f"   📁 Output folder: {output_folder}", use_streamlit)
    
    # Detect NL boundaries
    nl_pages = detect_nl_boundaries(pdf_path, debug=debug, use_streamlit=use_streamlit)
    
    if not nl_pages:
        if debug:
            log_debug("   ⚠️ No NL forms detected in PDF", use_streamlit)
        return {}
    
    # Extract each NL
    try:
        pdf_reader = PyPDF2.PdfReader(pdf_path)
        
        if debug:
            log_debug(f"   📤 Extracting {len(nl_pages)} NL forms...", use_streamlit)
        
        for nl_number in sorted(nl_pages.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            pages = sorted(nl_pages[nl_number])
            
            # Create new PDF for this NL
            pdf_writer = PyPDF2.PdfWriter()
            
            # Add pages
            for page_idx in pages:
                pdf_writer.add_page(pdf_reader.pages[page_idx])
            
            # Create filename: NL_(Number)_Year_Quarter_CompanyName.pdf
            filename = f"NL_{nl_number}_{year.replace('-', '_')}_{quarter.replace(' ', '_')}_LIBERTY.pdf"
            output_file = os.path.join(output_path, filename)
            
            # Write PDF
            with open(output_file, 'wb') as output_pdf:
                pdf_writer.write(output_pdf)
            
            extracted_files[nl_number] = output_file
            
            if debug:
                log_debug(f"      ✅ NL-{nl_number} → {filename} ({len(pages)} pages)", use_streamlit)
        
        if debug:
            log_debug(f"   ✅ Extracted {len(extracted_files)} NL forms", use_streamlit)
        
        return extracted_files
        
    except Exception as e:
        if debug:
            log_debug(f"   ❌ Error extracting NLs: {e}", use_streamlit)
        return {}

def create_zip_from_folder(folder_path: str) -> BytesIO:
    """
    Create a ZIP file from a folder and return as BytesIO
    """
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
# ORIGINAL LIBERTY FUNCTIONS
# ============================================

def log_debug(msg: str, use_streamlit: bool = False):
    """Log debug messages"""
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_streamlit:
        import streamlit as st
        st.text(msg)

def setup_selenium_driver(download_to_project: bool = True):
    """Setup Selenium Chrome driver with options"""
    if not SELENIUM_AVAILABLE:
        return None
    
    # IMPORTANT: Set download directory to project folder
    download_dir = os.path.abspath(DOWNLOAD_ROOT)
    os.makedirs(download_dir, exist_ok=True)
    
    chrome_options = Options()
    chrome_options.add_argument('--headless')
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
    
    # CRITICAL: Configure Chrome to download to project folder
    prefs = {
        "download.default_directory": download_dir,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
        "plugins.always_open_pdf_externally": True  # Download PDFs instead of opening
    }
    chrome_options.add_experimental_option("prefs", prefs)
    
    # Anti-detection
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)
    
    try:
        driver = webdriver.Chrome(options=chrome_options)
        driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        
        # Enable downloads in headless mode
        driver.command_executor._commands["send_command"] = ("POST", '/session/$sessionId/chromium/send_command')
        params = {
            'cmd': 'Page.setDownloadBehavior',
            'params': {'behavior': 'allow', 'downloadPath': download_dir}
        }
        driver.execute("send_command", params)
        
        return driver
    except Exception as e:
        print(f"⚠️ Could not start Chrome driver: {e}")
        print("💡 Install ChromeDriver: https://chromedriver.chromium.org/")
        return None

def check_internet_connectivity(timeout: int = 5) -> bool:
    """Basic internet connectivity check before trying to load pages in Selenium."""
    test_urls = [
        "https://www.google.com/generate_204",
        ROOT
    ]

    for url in test_urls:
        try:
            response = requests.get(url, timeout=timeout)
            if response.status_code < 500:
                return True
        except Exception:
            continue

    return False

def safe_driver_get(driver, url: str, retries: int = 3, debug: bool = False, use_streamlit: bool = False) -> bool:
    """Load a URL with retry logic for transient browser network errors."""
    for attempt in range(1, retries + 1):
        try:
            if not check_internet_connectivity(timeout=5):
                if debug:
                    log_debug(f"   🌐 No internet connection detected (attempt {attempt}/{retries})", use_streamlit)
                if attempt < retries:
                    wait_time = min(3 * attempt, 10)
                    if debug:
                        log_debug(f"   ⏳ Retrying in {wait_time} seconds...", use_streamlit)
                    time.sleep(wait_time)
                    continue
                return False

            driver.get(url)
            return True

        except WebDriverException as e:
            error_text = str(e)
            is_network_error = (
                "ERR_INTERNET_DISCONNECTED" in error_text
                or "ERR_NAME_NOT_RESOLVED" in error_text
                or "ERR_CONNECTION_TIMED_OUT" in error_text
                or "ERR_CONNECTION_CLOSED" in error_text
            )

            if is_network_error and attempt < retries:
                wait_time = min(3 * attempt, 10)
                if debug:
                    log_debug(f"   ⚠️ Browser network error on attempt {attempt}/{retries}: {error_text.splitlines()[0]}", use_streamlit)
                    log_debug(f"   ⏳ Retrying page load in {wait_time} seconds...", use_streamlit)
                time.sleep(wait_time)
                continue

            if debug:
                log_debug(f"   ❌ Failed to load page: {error_text}", use_streamlit)
            return False

        except Exception as e:
            if debug:
                log_debug(f"   ❌ Unexpected error while loading page: {e}", use_streamlit)
            return False

    return False


def download_pdf(url: str, out_path: str, timeout: int = 60) -> bool:
    """Download a PDF via requests (used by non-browser fallback paths)."""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    try:
        r = requests.get(
            url,
            timeout=timeout,
            stream=True,
            verify=False,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        )
        if r.status_code != 200:
            return False

        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)

        # Quick PDF signature validation
        with open(out_path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except Exception:
        return False

def normalize_year_format(year: str) -> list[str]:
    """Convert year to different formats for matching"""
    formats = []
    
    # Remove FY prefix if present
    year_clean = year.replace("FY", "").replace("fy", "").strip()
    
    if "-" in year_clean:
        parts = year_clean.split("-")
        if len(parts) == 2:
            y1, y2 = parts[0].strip(), parts[1].strip()
            
            # Generate all possible formats
            formats.extend([
                f"{y1}-{y2}",           # 2024-25
                f"{y1}-20{y2}" if len(y2) == 2 else f"{y1}-{y2}",  # 2024-2025
                f"FY {y1}-{y2}",
                f"FY{y1}-{y2}",
                f"FY {y1}-20{y2}" if len(y2) == 2 else f"FY {y1}-{y2}",
                f"{y1}/{y2}",           # 2024/25
                f"{y1} {y2}",           # 2024 25
            ])
    
    return formats

def normalize_quarter_format(quarter: str) -> list[str]:
    """Convert quarter to different formats for matching"""
    quarter_lower = quarter.lower().strip()
    
    formats = [quarter_lower]
    
    # Extract number if present
    q_num = None
    if "1" in quarter_lower or "first" in quarter_lower:
        q_num = "1"
    elif "2" in quarter_lower or "second" in quarter_lower:
        q_num = "2"
    elif "3" in quarter_lower or "third" in quarter_lower:
        q_num = "3"
    elif "4" in quarter_lower or "fourth" in quarter_lower:
        q_num = "4"
    
    if q_num:
        formats.extend([
            f"quarter {q_num}",
            f"quarter{q_num}",
            f"q{q_num}",
            f"q {q_num}",
            f"qtr {q_num}",
            f"qtr{q_num}",
        ])
    
    return formats

def wait_for_download_complete(download_dir: str, timeout: int = 30, debug: bool = False, use_streamlit: bool = False):
    """Wait for download to complete by checking for .crdownload files"""
    if debug:
        log_debug(f"   ⏳ Waiting for download to complete...", use_streamlit)
    
    start_time = time.time()
    while time.time() - start_time < timeout:
        # Check for .crdownload or .tmp files (download in progress)
        downloading = False
        for fname in os.listdir(download_dir):
            if fname.endswith('.crdownload') or fname.endswith('.tmp'):
                downloading = True
                break
        
        if not downloading:
            if debug:
                log_debug(f"   ✅ Download complete!", use_streamlit)
            return True
        
        time.sleep(0.5)
    
    if debug:
        log_debug(f"   ⚠️ Download timeout", use_streamlit)
    return False


def extract_pdf_links_for_quarter(html: str, year: str, quarter: str, debug: bool = False, use_streamlit: bool = False) -> list[str]:
    """Extract PDF links from HTML for selected year/quarter when browser download is not triggered."""
    links = []
    seen = set()

    year_patterns = [p.lower() for p in normalize_year_format(year)]
    year_patterns.append(year.lower())
    quarter_patterns = [p.lower() for p in normalize_quarter_format(quarter)]

    soup = BeautifulSoup(html, "html.parser")

    # 1) Standard anchor href links.
    for a in soup.find_all("a", href=True):
        href = a.get("href", "")
        text = a.get_text(" ", strip=True)
        if ".pdf" not in href.lower():
            continue

        full_url = urljoin(ROOT, href)
        combined = f"{text} {href}".lower()
        if not any(y in combined for y in year_patterns):
            continue
        if not any(q in combined for q in quarter_patterns):
            continue

        if full_url not in seen:
            seen.add(full_url)
            links.append(full_url)

    # 2) JS/inline URLs in page source.
    raw_urls = re.findall(r'https?://[^\s"\'<>]+\.pdf(?:\?[^\s"\'<>]*)?', html, flags=re.IGNORECASE)
    raw_urls += re.findall(r'/[^\s"\'<>]+\.pdf(?:\?[^\s"\'<>]*)?', html, flags=re.IGNORECASE)

    for raw in raw_urls:
        full_url = urljoin(ROOT, raw)
        combined = full_url.lower()
        if not any(y in combined for y in year_patterns):
            continue
        if not any(q in combined for q in quarter_patterns):
            continue

        if full_url not in seen:
            seen.add(full_url)
            links.append(full_url)

    if debug:
        log_debug(f"   🔎 HTML fallback found {len(links)} PDF link(s) for {quarter}", use_streamlit)

    return links

def find_and_click_quarter_element(driver, quarter: str, year: str, debug: bool = False, use_streamlit: bool = False) -> bool:
    """Find and click on quarter tab/button/link - PROPERLY FIXED to match exact quarter only"""
    quarter_formats = normalize_quarter_format(quarter)
    
    if debug:
        log_debug(f"\n   🔍 Looking for clickable element for: {quarter}", use_streamlit)
        log_debug(f"   Searching for formats: {quarter_formats}", use_streamlit)
    
    # Get the quarter number for matching
    q_num = None
    if "1" in quarter or "first" in quarter.lower():
        q_num = "1"
    elif "2" in quarter or "second" in quarter.lower():
        q_num = "2"
    elif "3" in quarter or "third" in quarter.lower():
        q_num = "3"
    elif "4" in quarter or "fourth" in quarter.lower():
        q_num = "4"
    
    if debug:
        log_debug(f"   🎯 Looking specifically for quarter number: {q_num}", use_streamlit)
    
    # Strategy: Look for any clickable element with quarter text
    clickable_selectors = [
        # Links with quarter text
        f"//a[contains(translate(., 'QUARTER', 'quarter'), 'quarter') or contains(translate(., 'QTR', 'qtr'), 'qtr')]",
        # Buttons with quarter text
        f"//button[contains(translate(., 'QUARTER', 'quarter'), 'quarter') or contains(translate(., 'QTR', 'qtr'), 'qtr')]",
        # Divs with quarter text that might be clickable
        f"//div[contains(translate(., 'QUARTER', 'quarter'), 'quarter') or contains(translate(., 'QTR', 'qtr'), 'qtr')]",
        # List items (for tabs)
        f"//li[contains(translate(., 'QUARTER', 'quarter'), 'quarter') or contains(translate(., 'QTR', 'qtr'), 'qtr')]",
        # Any element with role=tab
        f"//*[@role='tab']",
        # Accordion elements
        f"//*[contains(@class, 'accordion')]//a",
        f"//*[contains(@class, 'accordion')]//button",
    ]
    
    # Collect all matching elements first, then filter by quarter number
    all_quarter_elements = []
    
    for selector in clickable_selectors:
        try:
            elements = driver.find_elements(By.XPATH, selector)
            
            for elem in elements:
                try:
                    elem_text = elem.text.lower().strip()
                    
                    # Only consider elements that have quarter-related keywords
                    if any(kw in elem_text for kw in ['quarter', 'qtr', 'q']):
                        all_quarter_elements.append((elem, elem_text))
                        
                except Exception as elem_error:
                    pass
        except Exception as selector_error:
            pass
    
    if debug:
        log_debug(f"   📋 Found {len(all_quarter_elements)} total quarter-related elements", use_streamlit)
        for idx, (elem, txt) in enumerate(all_quarter_elements[:10]):  # Show first 10
            log_debug(f"      [{idx}] '{txt[:60]}'", use_streamlit)
    
    # Now filter to find ONLY the element matching our specific quarter
    target_element = None
    
    for elem, elem_text in all_quarter_elements:
        # CRITICAL: Check if this element is for the EXACT quarter we want
        
        # Method 1: Check if element contains ONLY our quarter number
        # Extract all digits from the text
        digits_in_text = re.findall(r'\d+', elem_text)
        
        if debug:
            log_debug(f"   🔍 Checking: '{elem_text[:50]}' | Digits found: {digits_in_text}", use_streamlit)
        
        # If the element contains our quarter number
        if q_num in digits_in_text:
            # CRITICAL CHECK: Make sure it ONLY contains our quarter number
            # or if it has multiple numbers, our number should be the primary one
            
            # Best case: element contains ONLY our quarter number
            if digits_in_text == [q_num]:
                if debug:
                    log_debug(f"   ✅ EXACT MATCH (only digit {q_num}): '{elem_text[:60]}'", use_streamlit)
                target_element = elem
                break
            
            # Also accept if it's the first digit and text is short (likely a tab)
            elif digits_in_text[0] == q_num and len(elem_text) < 30:
                if debug:
                    log_debug(f"   ✅ LIKELY MATCH (first digit {q_num}, short text): '{elem_text[:60]}'", use_streamlit)
                target_element = elem
                break
    
    # If we found a target element, click it
    if target_element:
        try:
            # Scroll to element
            driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", target_element)
            time.sleep(0.5)
            
            # Highlight element for debugging
            if debug:
                driver.execute_script("arguments[0].style.border='3px solid red'", target_element)
                log_debug(f"   🖱️ Attempting to click the matched element...", use_streamlit)
            
            # Try regular click
            try:
                target_element.click()
                if debug:
                    log_debug(f"   ✅ Clicked successfully with regular click!", use_streamlit)
                time.sleep(3)
                return True
            except Exception as click_error:
                # Try JavaScript click if regular click fails
                try:
                    driver.execute_script("arguments[0].click();", target_element)
                    if debug:
                        log_debug(f"   ✅ Clicked successfully with JavaScript click!", use_streamlit)
                    time.sleep(3)
                    return True
                except Exception as js_error:
                    if debug:
                        log_debug(f"   ⚠️ Both click methods failed: {click_error}", use_streamlit)
                    
        except Exception as scroll_error:
            if debug:
                log_debug(f"   ⚠️ Error during click attempt: {scroll_error}", use_streamlit)
    
    if debug:
        log_debug(f"   ❌ Could not find unique element for Quarter {q_num}", use_streamlit)
    
    return False

def fetch_and_download_interactive(year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False) -> dict:
    """
    Interactive scraping for Liberty Insurance Public Disclosure block
    Returns: dict with 'files' (list of individual PDFs) and 'folders' (list of extracted NL folders)
    """
    downloaded_files = []
    extracted_folders = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    if not SELENIUM_AVAILABLE:
        log_debug("❌ Selenium is REQUIRED for this interactive website", use_streamlit)
        return {'files': [], 'folders': []}
    
    if debug:
        log_debug(f"\n🔍 Target: Year={year}, Quarters={quarters}", use_streamlit)
        log_debug(f"🎯 Strategy: Select year → Click each quarter → Wait for download → Extract NLs", use_streamlit)
        log_debug(f"📁 Download directory: {os.path.abspath(DOWNLOAD_ROOT)}", use_streamlit)
    
    driver = setup_selenium_driver(download_to_project=True)
    if not driver:
        log_debug("❌ Could not initialize Selenium driver", use_streamlit)
        return {'files': [], 'folders': []}
    
    try:
        if debug:
            log_debug(f"\n🌐 Loading page: {BASE_URL}", use_streamlit)

        page_loaded = safe_driver_get(
            driver,
            BASE_URL,
            retries=3,
            debug=debug,
            use_streamlit=use_streamlit
        )

        if not page_loaded:
            log_debug("❌ Unable to load Liberty website. Please check internet connection and try again.", use_streamlit)
            return {'files': [], 'folders': []}

        time.sleep(5)
        
        # Step 1: Find and scroll to Public Disclosure section
        if debug:
            log_debug(f"\n🔍 Step 1: Finding 'Public Disclosure' section...", use_streamlit)
        
        try:
            disclosure_elem = driver.find_element(By.XPATH, "//*[contains(translate(text(), 'PUBLICDSLORE', 'publicdslore'), 'public disclosure')]")
            driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", disclosure_elem)
            time.sleep(1)
            if debug:
                log_debug(f"   ✅ Found and scrolled to Public Disclosure section", use_streamlit)
        except:
            if debug:
                log_debug(f"   ⚠️ Public Disclosure section not found, continuing anyway", use_streamlit)
        
        # Step 2: Find and select Financial Year
        if debug:
            log_debug(f"\n🔍 Step 2: Selecting Financial Year: {year}", use_streamlit)
        
        year_formats = normalize_year_format(year)
        year_selected = False
        
        try:
            # Find all select dropdowns
            dropdowns = driver.find_elements(By.TAG_NAME, "select")
            
            for dropdown in dropdowns:
                try:
                    select = Select(dropdown)
                    options = [opt.text for opt in select.options]
                    
                    # Check if any year format matches
                    for year_fmt in year_formats:
                        for option in select.options:
                            if year_fmt.lower() in option.text.lower():
                                select.select_by_visible_text(option.text)
                                year_selected = True
                                if debug:
                                    log_debug(f"   ✅ Selected year: '{option.text}'", use_streamlit)
                                time.sleep(2)  # Wait for page to update
                                break
                        if year_selected:
                            break
                    if year_selected:
                        break
                except:
                    pass
        except Exception as e:
            if debug:
                log_debug(f"   ⚠️ Error selecting year: {e}", use_streamlit)
        
        if not year_selected and debug:
            log_debug(f"   ⚠️ Could not select year, continuing anyway", use_streamlit)
        
        # Step 3: For each quarter, find and click the element
        if debug:
            log_debug(f"\n🔍 Step 3: Processing quarters...", use_streamlit)
        
        for quarter in quarters:
            if debug:
                log_debug(f"\n{'='*70}", use_streamlit)
                log_debug(f"🎯 Processing: {quarter}", use_streamlit)
                log_debug(f"{'='*70}", use_streamlit)
            
            # Get initial file count in download directory
            initial_files = set(os.listdir(DOWNLOAD_ROOT))
            
            # Find and click the quarter element
            clicked = find_and_click_quarter_element(driver, quarter, year, debug=debug, use_streamlit=use_streamlit)
            
            if clicked:
                # Wait for download to complete
                wait_for_download_complete(DOWNLOAD_ROOT, timeout=30, debug=debug, use_streamlit=use_streamlit)
                
                # Check for new files
                time.sleep(1)  # Extra wait to ensure file is written
                current_files = set(os.listdir(DOWNLOAD_ROOT))
                new_files = current_files - initial_files
                
                if new_files:
                    if debug:
                        log_debug(f"\n   ✅ New file(s) downloaded:", use_streamlit)
                    
                    for new_file in new_files:
                        file_path = os.path.join(DOWNLOAD_ROOT, new_file)
                        
                        # Skip non-PDF files
                        if not new_file.lower().endswith('.pdf'):
                            continue
                        
                        # Check if it's a consolidated PDF
                        if debug:
                            log_debug(f"   🔍 Checking if consolidated PDF: {new_file}", use_streamlit)
                        
                        if is_consolidated_pdf(file_path):
                            if debug:
                                log_debug(f"   📄 Detected consolidated PDF with multiple NL forms", use_streamlit)
                            
                            # Extract NL forms
                            extracted = extract_nl_from_consolidated_pdf(
                                file_path,
                                year,
                                quarter,
                                DOWNLOAD_ROOT,
                                debug=debug,
                                use_streamlit=use_streamlit
                            )
                            
                            if extracted:
                                # Get the folder path
                                folder_name = f"LIBERTY_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
                                folder_path = os.path.join(DOWNLOAD_ROOT, folder_name)
                                
                                extracted_folders.append({
                                    'name': folder_name,
                                    'path': folder_path,
                                    'quarter': quarter,
                                    'nl_count': len(extracted),
                                    'files': extracted
                                })
                                
                                if debug:
                                    log_debug(f"   🎉 Extracted {len(extracted)} NL forms into folder: {folder_name}", use_streamlit)
                            else:
                                if debug:
                                    log_debug(f"   ⚠️ Could not extract NL forms, keeping original PDF", use_streamlit)
                                
                                # Create organized folder structure for single PDF
                                folder_year = year.replace("-", "_").replace("/", "_")
                                safe_quarter = quarter.replace(" ", "_")
                                new_name = f"{folder_year}_{safe_quarter}_PublicDisclosure.pdf"
                                organized_path = os.path.join(DOWNLOAD_ROOT, folder_year, new_name)
                                
                                os.makedirs(os.path.dirname(organized_path), exist_ok=True)
                                
                                try:
                                    if os.path.exists(organized_path):
                                        os.remove(organized_path)
                                    os.rename(file_path, organized_path)
                                    
                                    downloaded_files.append({
                                        'path': organized_path,
                                        'name': new_name,
                                        'quarter': quarter
                                    })
                                except Exception as move_error:
                                    if debug:
                                        log_debug(f"   ⚠️ Error organizing file: {move_error}", use_streamlit)
                                    downloaded_files.append({
                                        'path': file_path,
                                        'name': new_file,
                                        'quarter': quarter
                                    })
                        else:
                            if debug:
                                log_debug(f"   📄 Single PDF (not consolidated)", use_streamlit)
                            
                            # Create organized folder structure
                            folder_year = year.replace("-", "_").replace("/", "_")
                            safe_quarter = quarter.replace(" ", "_")
                            new_name = f"{folder_year}_{safe_quarter}_PublicDisclosure.pdf"
                            organized_path = os.path.join(DOWNLOAD_ROOT, folder_year, new_name)
                            
                            os.makedirs(os.path.dirname(organized_path), exist_ok=True)
                            
                            try:
                                if os.path.exists(organized_path):
                                    os.remove(organized_path)
                                os.rename(file_path, organized_path)
                                
                                if debug:
                                    log_debug(f"   📁 Organized to: {organized_path}", use_streamlit)
                                
                                downloaded_files.append({
                                    'path': organized_path,
                                    'name': new_name,
                                    'quarter': quarter
                                })
                            except Exception as move_error:
                                if debug:
                                    log_debug(f"   ⚠️ Error organizing file: {move_error}", use_streamlit)
                                downloaded_files.append({
                                    'path': file_path,
                                    'name': new_file,
                                    'quarter': quarter
                                })
                else:
                    if debug:
                        log_debug(f"   ⚠️ No new files detected after click", use_streamlit)
                        log_debug(f"   🔄 Trying HTML link fallback for {quarter}", use_streamlit)

                    fallback_links = extract_pdf_links_for_quarter(
                        driver.page_source,
                        year,
                        quarter,
                        debug=debug,
                        use_streamlit=use_streamlit
                    )

                    for idx, pdf_url in enumerate(fallback_links, start=1):
                        temp_name = f"fallback_{quarter.replace(' ', '_')}_{idx}_{int(time.time() * 1000)}.pdf"
                        temp_path = os.path.join(DOWNLOAD_ROOT, temp_name)

                        if download_pdf(pdf_url, temp_path):
                            if debug:
                                log_debug(f"   ✅ Fallback downloaded: {pdf_url}", use_streamlit)

                            if is_consolidated_pdf(temp_path):
                                extracted = extract_nl_from_consolidated_pdf(
                                    temp_path,
                                    year,
                                    quarter,
                                    DOWNLOAD_ROOT,
                                    debug=debug,
                                    use_streamlit=use_streamlit
                                )

                                if extracted:
                                    folder_name = f"LIBERTY_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
                                    folder_path = os.path.join(DOWNLOAD_ROOT, folder_name)
                                    extracted_folders.append({
                                        'name': folder_name,
                                        'path': folder_path,
                                        'quarter': quarter,
                                        'nl_count': len(extracted),
                                        'files': extracted
                                    })
                                    continue

                            folder_year = year.replace("-", "_").replace("/", "_")
                            safe_quarter = quarter.replace(" ", "_")
                            new_name = f"{folder_year}_{safe_quarter}_PublicDisclosure.pdf"
                            organized_path = os.path.join(DOWNLOAD_ROOT, folder_year, new_name)
                            os.makedirs(os.path.dirname(organized_path), exist_ok=True)

                            try:
                                if os.path.exists(organized_path):
                                    os.remove(organized_path)
                                os.rename(temp_path, organized_path)
                                downloaded_files.append({
                                    'path': organized_path,
                                    'name': new_name,
                                    'quarter': quarter
                                })
                            except Exception:
                                downloaded_files.append({
                                    'path': temp_path,
                                    'name': os.path.basename(temp_path),
                                    'quarter': quarter
                                })
                        else:
                            if debug:
                                log_debug(f"   ⚠️ Fallback download failed: {pdf_url}", use_streamlit)
            else:
                if debug:
                    log_debug(f"   ⚠️ Could not click {quarter} element", use_streamlit)

                fallback_links = extract_pdf_links_for_quarter(
                    driver.page_source,
                    year,
                    quarter,
                    debug=debug,
                    use_streamlit=use_streamlit
                )

                for idx, pdf_url in enumerate(fallback_links, start=1):
                    temp_name = f"fallback_noclick_{quarter.replace(' ', '_')}_{idx}_{int(time.time() * 1000)}.pdf"
                    temp_path = os.path.join(DOWNLOAD_ROOT, temp_name)
                    if download_pdf(pdf_url, temp_path):
                        if is_consolidated_pdf(temp_path):
                            extracted = extract_nl_from_consolidated_pdf(
                                temp_path,
                                year,
                                quarter,
                                DOWNLOAD_ROOT,
                                debug=debug,
                                use_streamlit=use_streamlit
                            )
                            if extracted:
                                folder_name = f"LIBERTY_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
                                folder_path = os.path.join(DOWNLOAD_ROOT, folder_name)
                                extracted_folders.append({
                                    'name': folder_name,
                                    'path': folder_path,
                                    'quarter': quarter,
                                    'nl_count': len(extracted),
                                    'files': extracted
                                })
                                continue

                        folder_year = year.replace("-", "_").replace("/", "_")
                        safe_quarter = quarter.replace(" ", "_")
                        new_name = f"{folder_year}_{safe_quarter}_PublicDisclosure.pdf"
                        organized_path = os.path.join(DOWNLOAD_ROOT, folder_year, new_name)
                        os.makedirs(os.path.dirname(organized_path), exist_ok=True)
                        try:
                            if os.path.exists(organized_path):
                                os.remove(organized_path)
                            os.rename(temp_path, organized_path)
                            downloaded_files.append({
                                'path': organized_path,
                                'name': new_name,
                                'quarter': quarter
                            })
                        except Exception:
                            downloaded_files.append({
                                'path': temp_path,
                                'name': os.path.basename(temp_path),
                                'quarter': quarter
                            })
        
        if debug:
            log_debug(f"\n{'='*70}", use_streamlit)
            log_debug(f"✅ Total items processed:", use_streamlit)
            log_debug(f"   📄 Single PDFs: {len(downloaded_files)}", use_streamlit)
            log_debug(f"   📁 NL Folders: {len(extracted_folders)}", use_streamlit)
            total_nls = sum(f['nl_count'] for f in extracted_folders)
            log_debug(f"   🎯 Total NL Forms: {total_nls + len(downloaded_files)}", use_streamlit)
            log_debug(f"{'='*70}", use_streamlit)
        
    except Exception as e:
        if debug:
            log_debug(f"❌ Error during scraping: {e}", use_streamlit)
        import traceback
        if debug:
            log_debug(f"Traceback: {traceback.format_exc()}", use_streamlit)
    
    finally:
        if driver:
            driver.quit()
    
    return {'files': downloaded_files, 'folders': extracted_folders}

# ============================================
# STREAMLIT UI
# ============================================

def ui():
    import streamlit as st
    
    st.set_page_config(
        page_title="Liberty Insurance Public Disclosure Downloader with NL Extraction",
        layout="wide"
    )
    
    st.title("📄 Liberty Insurance")
    st.subheader("Public Disclosure (NL) Downloader with Smart Extraction")
    
    st.markdown("""
    ✔ Select **Financial Year**  
    ✔ Select **Quarter(s)**  
    ✔ **Automatically detects** consolidated PDFs  
    ✔ **Extracts individual NL forms** from consolidated PDFs  
    ✔ Downloads as **organized folder** or **single PDF**  
    ✔ Exact quarter matching (won't download wrong quarters)
    """)
    
    st.info("🆕 **New Feature**: Automatically extracts individual NL forms (NL-1, NL-2, etc.) from consolidated PDFs!")
    
    if not SELENIUM_AVAILABLE:
        st.error("⚠️ Selenium is REQUIRED for this interactive website!")
        st.code("pip install selenium", language="bash")
        st.info("After installing Selenium, also install ChromeDriver")
        st.markdown("[Download ChromeDriver](https://chromedriver.chromium.org/)")
        return
    
    st.success("✅ Selenium is available")
    
    st.divider()
    
    # Sidebar for configuration
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        st.markdown("### 📁 Download Location")
        st.caption(f"📍 Current: `{os.path.abspath(DOWNLOAD_ROOT)}`")
        
        try:
            os.makedirs(DOWNLOAD_ROOT, exist_ok=True)
            st.success("✅ Download location ready")
        except Exception as e:
            st.error(f"❌ Cannot create download location: {e}")
        
        st.divider()
        
        st.markdown("### 📖 How it works")
        st.markdown("""
        1. Selenium opens the website
        2. Selects financial year
        3. Clicks exact quarter tabs
        4. Downloads disclosure PDFs
        5. Detects if PDF contains multiple NL forms
        6. Extracts each NL as separate PDF
        7. Organizes in named folders
        8. Provides ZIP download option
        """)
    
    # Main content
    tenures = [
        "2025-26", "2024-25", "2023-24", "2022-23",
        "2021-22", "2020-21", "2019-20", "2018-19"
    ]
    
    col1, col2 = st.columns(2)
    
    with col1:
        year = st.selectbox("📅 Select Financial Year", tenures, index=1)
    
    with col2:
        quarters = st.multiselect(
            "📊 Select Quarter(s)", 
            ["Quarter 1", "Quarter 2", "Quarter 3", "Quarter 4"],
            help="Now correctly downloads ONLY the quarters you select!"
        )
    
    debug_mode = st.checkbox("🐛 Debug Mode (shows detailed processing logs)", value=True)
    
    col_a, col_b = st.columns([3, 1])
    
    with col_a:
        download_btn = st.button("⬇️ Download & Extract PDFs", type="primary", use_container_width=True)
    
    with col_b:
        if st.button("🔄 Clear Results", use_container_width=True):
            if 'result' in st.session_state:
                del st.session_state.result
            st.rerun()
    
    if download_btn:
        if not quarters:
            st.warning("⚠️ Please select at least one quarter")
        else:
            with st.spinner(f"🔄 Processing {year} - {', '.join(quarters)}..."):
                result = fetch_and_download_interactive(
                    year, quarters,
                    debug=debug_mode,
                    use_streamlit=debug_mode
                )
                st.session_state.result = result
                
                if debug_mode and DEBUG_MESSAGES:
                    with st.expander("🔍 Debug Logs", expanded=False):
                        st.code("\n".join(DEBUG_MESSAGES), language="text")
    
    # Display results
    if 'result' in st.session_state and st.session_state.result:
        result = st.session_state.result
        files = result['files']
        folders = result['folders']
        
        total_items = len(files) + len(folders)
        
        if total_items > 0:
            st.balloons()
            st.success(f"🎉 Processing complete!")
            
            # Show download location
            st.info(f"📁 **Files saved to:** `{os.path.abspath(DOWNLOAD_ROOT)}`")
            
            st.divider()
            
            # Summary metrics
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("Total Downloads", total_items)
            with col2:
                st.metric("Extracted NL Folders", len(folders))
            with col3:
                total_nls = sum(f['nl_count'] for f in folders)
                st.metric("Total NL Forms", total_nls + len(files))
            
            st.divider()
            
            # Display extracted NL folders
            if folders:
                st.subheader("📁 Extracted NL Forms (Folders)")
                st.info("💡 These consolidated PDFs were automatically split into individual NL forms")
                
                for folder_info in folders:
                    folder_name = folder_info['name']
                    folder_path = folder_info['path']
                    quarter = folder_info['quarter']
                    nl_count = folder_info['nl_count']
                    nl_files = folder_info['files']
                    
                    with st.expander(f"📂 {folder_name} ({nl_count} NL forms)", expanded=True):
                        st.write(f"**Quarter**: {quarter}")
                        st.write(f"**NL Forms Extracted**: {nl_count}")
                        st.caption(f"**Location**: `{folder_path}`")
                        
                        # List all NL files
                        st.markdown("**Files in folder:**")
                        for nl_num in sorted(nl_files.keys(), key=lambda x: int(x) if x.isdigit() else 999):
                            file_path = nl_files[nl_num]
                            file_name = os.path.basename(file_path)
                            
                            if os.path.exists(file_path):
                                file_size = os.path.getsize(file_path) / 1024  # KB
                                
                                col_a, col_b, col_c = st.columns([3, 1, 1])
                                
                                with col_a:
                                    st.text(f"📄 NL-{nl_num}: {file_name}")
                                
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
                        
                        # Option to download entire folder as ZIP
                        st.divider()
                        
                        col_x, col_y = st.columns([2, 1])
                        
                        with col_x:
                            st.write("**Download entire folder as ZIP:**")
                        
                        with col_y:
                            if os.path.exists(folder_path):
                                zip_data = create_zip_from_folder(folder_path)
                                st.download_button(
                                    label="📦 Download ZIP",
                                    data=zip_data,
                                    file_name=f"{folder_name}.zip",
                                    mime="application/zip",
                                    key=f"zip_{folder_name}"
                                )
            
            # Display individual PDF files
            if files:
                st.divider()
                st.subheader("📄 Individual PDF Files")
                
                for file_info in files:
                    file_path = file_info['path']
                    file_name = file_info['name']
                    quarter = file_info['quarter']
                    
                    if os.path.exists(file_path):
                        file_size = os.path.getsize(file_path) / 1024  # KB
                        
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
            st.info("💡 Tip: Enable debug mode to see detailed processing logs.")
    
    st.divider()
    st.caption("Source: Liberty Insurance – Public Disclosures | Enhanced with NL Extraction")

if __name__ == "__main__":
    ui()