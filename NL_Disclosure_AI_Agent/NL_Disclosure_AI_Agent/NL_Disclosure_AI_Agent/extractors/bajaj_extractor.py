import os
import re
import time
from urllib.parse import urljoin

# Try importing selenium, fall back to requests if not available
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service

    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import TimeoutException
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("[WARN] Selenium not installed. Install with: pip install selenium")

from bs4 import BeautifulSoup
import requests

BASE_URL = "https://www.bajajgeneralinsurance.com/about-us/financial-information.html"
ROOT = "https://www.bajajgeneralinsurance.com"
DOWNLOAD_ROOT = "outputs/BAJAJ_GENERAL_INSURANCE_PUBLIC_DISCLOSURES"


DEBUG_MESSAGES = []

def log_debug(msg: str, use_streamlit: bool = False):
    """Log debug messages"""
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_streamlit:
        import streamlit as st
        st.text(msg)

def setup_selenium_driver(headless: bool = True):
    """Setup Selenium Chrome driver with options"""
    if not SELENIUM_AVAILABLE:
        return None
   
    chrome_options = Options()
    if headless:
        chrome_options.add_argument('--headless')  # Run in background
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
   
    # Anti-detection
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)
   
    try:
        driver = webdriver.Chrome(options=chrome_options)
       
        # Hide webdriver property
        driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
       
        return driver
    except Exception as e:
        print(f"[WARN] Could not start Chrome driver: {e}")
        print("[TIP] Install ChromeDriver: https://chromedriver.chromium.org/")
        return None

def interact_with_page_selectors(driver, year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False):
    """
    CRITICAL: Interact with the page's year/quarter selectors to filter content
    This ensures we only see PDFs for the selected year and quarters
    """
    try:
        # Wait for page to load
        time.sleep(3)
       
        # 1. SELECT FINANCIAL YEAR
        if debug:
            log_debug(f"[?] Selecting year: {year}", use_streamlit)
       
        try:
            # Find all select dropdowns
            selects = driver.find_elements(By.TAG_NAME, "select")
           
            if debug:
                log_debug(f"   Found {len(selects)} select elements", use_streamlit)
           
            # Try the 3rd select (index 2) which is typically the year selector
            year_select = None
            if len(selects) >= 3:
                year_select = selects[2]
           
            if year_select:
                options = year_select.find_elements(By.TAG_NAME, "option")
                for opt in options:
                    opt_text = opt.text.strip()
                    # Match year patterns
                    if year in opt_text or year.replace("-", "-20") in opt_text or year.replace("-20", "-") in opt_text:
                        if debug:
                            log_debug(f"   [OK] Selecting year option: {opt_text}", use_streamlit)
                        opt.click()
                        # Trigger change event
                        driver.execute_script("arguments[0].dispatchEvent(new Event('change', { bubbles: true }));", year_select)
                        time.sleep(3)  # Wait for AJAX to load new content
                        break
        except Exception as e:
            if debug:
                log_debug(f"   [WARN] Could not select year: {e}", use_streamlit)
       
        # 2. CLICK QUARTER TABS
        quarter_map = {
            "Q1": ["Quarter 1", "Q1", "Apr-Jun", "April-June"],
            "Q2": ["Quarter 2", "Q2", "Jul-Sep", "July-September"],
            "Q3": ["Quarter 3", "Q3", "Oct-Dec", "October-December"],
            "Q4": ["Quarter 4", "Q4", "Jan-Mar", "January-March"]
        }
       
        for quarter in quarters:
            if debug:
                log_debug(f"\n[STATS] Selecting quarter: {quarter}", use_streamlit)
           
            quarter_variants = quarter_map.get(quarter, [quarter])
           
            clicked = False
            for variant in quarter_variants:
                try:
                    # Try to find and click the quarter tab/button
                    elements = driver.find_elements(By.XPATH, f"//*[contains(text(), '{variant}')]")
                   
                    for elem in elements:
                        if elem.tag_name in ['a', 'li', 'button', 'div', 'span']:
                            try:
                                # Check if it's clickable
                                if elem.is_displayed():
                                    elem.click()
                                    if debug:
                                        log_debug(f"   [OK] Clicked: {variant}", use_streamlit)
                                    clicked = True
                                    time.sleep(2)  # Wait for tab content to load
                                    break
                            except:
                                continue
                   
                    if clicked:
                        break
                except Exception as e:
                    if debug:
                        log_debug(f"   [WARN] Could not click {variant}: {e}", use_streamlit)
                    continue
           
            if not clicked and debug:
                log_debug(f"   [WARN] Could not find clickable element for {quarter}", use_streamlit)
       
        # 3. EXPAND ANY ACCORDIONS
        try:
            accordions = driver.find_elements(By.CSS_SELECTOR, ".accordion, [role='tab'], button.expand, .collapsible")
            if accordions and debug:
                log_debug(f"\n[?] Found {len(accordions)} expandable sections", use_streamlit)
           
            for accordion in accordions[:10]:
                try:
                    if accordion.is_displayed():
                        driver.execute_script("arguments[0].click();", accordion)
                        time.sleep(0.3)
                except:
                    pass
        except Exception as e:
            if debug:
                log_debug(f"   [WARN] Could not expand accordions: {e}", use_streamlit)
       
        # 4. SCROLL TO TRIGGER LAZY LOADING
        if debug:
            log_debug(f"\n[?] Scrolling to load dynamic content", use_streamlit)
       
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(2)
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(1)
       
    except Exception as e:
        if debug:
            log_debug(f"[ERROR] Error interacting with page: {e}", use_streamlit)

def fetch_page_with_selenium(url: str, year: str, quarters: list[str], wait_time: int = 10, debug: bool = False, use_streamlit: bool = False):
    """Fetch page using Selenium with enhanced waiting and proper year/quarter selection"""
    driver = setup_selenium_driver(headless=True)
   
    if not driver:
        if debug:
            log_debug("[ERROR] Selenium not available, falling back to requests", use_streamlit)
        return None
   
    try:
        if debug:
            log_debug(f"[WEB] Loading page with Selenium...", use_streamlit)
       
        driver.get(url)
       
        # CRITICAL: Interact with year/quarter selectors
        interact_with_page_selectors(driver, year, quarters, debug, use_streamlit)
       
        # Additional wait for AJAX content to load
        time.sleep(wait_time)
       
        # Wait for PDF links to be present
        try:
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "a[href*='.pdf']"))
            )
        except TimeoutException:
            if debug:
                log_debug(f"[WARN] Timeout waiting for PDF links", use_streamlit)

       
        # Get rendered HTML
        html = driver.page_source
       
        if debug:
            log_debug(f"[OK] Page loaded, HTML size: {len(html):,} bytes", use_streamlit)
       
        driver.quit()
        return html
       
    except Exception as e:
        if debug:
            log_debug(f"[ERROR] Selenium error: {e}", use_streamlit)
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

def download_pdf(url: str, out_path: str, debug: bool = False, use_streamlit: bool = False) -> bool:
    """Download PDF file"""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
   
    if debug:
        log_debug(f"  [IN] Downloading: {url}", use_streamlit)
   
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Referer": ROOT
        }
       
        r = requests.get(url, headers=headers, timeout=60, stream=True, verify=False, allow_redirects=True)
       
        if r.status_code != 200:
            if debug:
                log_debug(f"  [ERROR] HTTP {r.status_code}", use_streamlit)
            return False
       
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
       
        valid = is_pdf(out_path)
        if debug:
            log_debug(f"  {'[OK]' if valid else '[ERROR]'} PDF valid: {valid}", use_streamlit)
       
        if not valid and os.path.exists(out_path):
            os.remove(out_path)
       
        return valid
       
    except Exception as e:
        if debug:
            log_debug(f"  [ERROR] Error: {e}", use_streamlit)
        return False

def normalize_quarter(quarter: str) -> list[str]:
    """Convert quarter format to various patterns"""
    patterns = [quarter.lower()]
   
    # Map Q1, Q2, Q3, Q4 to various patterns
    quarter_map = {
        "q1": ["q1", "quarter 1", "first quarter", "apr-jun", "april-june", "apr", "jun"],
        "q2": ["q2", "quarter 2", "second quarter", "jul-sep", "july-september", "jul", "sep"],
        "q3": ["q3", "quarter 3", "third quarter", "oct-dec", "october-december", "oct", "dec"],
        "q4": ["q4", "quarter 4", "fourth quarter", "jan-mar", "january-march", "jan", "mar"]
    }
   
    return quarter_map.get(quarter.lower(), [quarter.lower()])

def normalize_year(year: str) -> list[str]:
    """Convert year format to various patterns"""
    patterns = [year.lower()]
   
    # Handle FY 2024-25, 2024-25, etc.
    if "-" in year:
        parts = year.split("-")
        if len(parts) == 2:
            y1, y2 = parts[0], parts[1]
           
            # Ensure y2 is 2-digit
            if len(y2) == 4:
                y2_short = y2[-2:]
            else:
                y2_short = y2
           
            # Add various formats
            patterns.extend([
                f"{y1}-{y2_short}",           # 2024-25
                f"{y1}-{y2}",                 # 2024-2025 (if y2 was 4-digit)
                f"{y1}-20{y2_short}",         # 2024-2025
                f"FY {y1}-{y2_short}",        # FY 2024-25
                f"FY{y1}-{y2_short}",         # FY2024-25
                f"FY {y1}-20{y2_short}",      # FY 2024-2025
                f"FY{y1}-20{y2_short}",       # FY2024-2025
                f"{y1}_{y2_short}",           # 2024_25
                f"{y1}{y2_short}",            # 202425
                y1,                           # 2024
            ])
   
    return [p.lower() for p in patterns]

def validate_link_year_quarter(link_text: str, link_href: str, year: str, quarters: list[str], debug: bool = False) -> tuple[bool, str]:
    """
    STRICT validation: Check if link belongs to the exact year and one of the selected quarters
    Returns: (is_valid, matched_quarter)
    """
    combined = (link_text + " " + link_href).lower()
   
    # 1. VALIDATE YEAR
    year_patterns = normalize_year(year)
    year_match = any(pattern in combined for pattern in year_patterns)
   
    if not year_match:
        return False, None
   
    # 2. VALIDATE QUARTER
    matched_quarter = None
    for q in quarters:
        quarter_patterns = normalize_quarter(q)
        if any(pattern in combined for pattern in quarter_patterns):
            matched_quarter = q
            break
   
    if not matched_quarter:
        return False, None
   
    return True, matched_quarter

def fetch_and_download(year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False, use_selenium: bool = True) -> list[str]:
    """
    Main scraping function with Selenium support and STRICT year/quarter validation
    """
    downloaded_files = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
   
    if debug:
        log_debug(f"\n[SEARCH] Searching for: Year={year}, Quarters={quarters}", use_streamlit)
        if use_selenium and SELENIUM_AVAILABLE:
            log_debug(f"[BOT] Using Selenium (JavaScript rendering enabled)", use_streamlit)
        else:
            log_debug(f"[NET] Using requests (no JavaScript rendering)", use_streamlit)
   
    # Try Selenium first if available and requested
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        html_content = fetch_page_with_selenium(BASE_URL, year, quarters, wait_time=8, debug=debug, use_streamlit=use_streamlit)
   
    # Fall back to requests if Selenium failed or not available
    if not html_content:
        if debug:
            log_debug(f"[NET] Fetching page with requests (no year/quarter filtering)...", use_streamlit)
            log_debug(f"[WARN] WARNING: Without Selenium, validation will be less accurate!", use_streamlit)
       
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
                log_debug(f"[OK] Page fetched (Status: {r.status_code})", use_streamlit)
        except Exception as e:
            if debug:
                log_debug(f"[ERROR] Failed to fetch: {e}", use_streamlit)
            return []
   
    if debug:
        log_debug(f"[FILE] HTML size: {len(html_content):,} bytes", use_streamlit)
   
    # Save debug HTML
    debug_path = os.path.join(DOWNLOAD_ROOT, "debug_page_selenium.html")
    os.makedirs(os.path.dirname(debug_path), exist_ok=True)
    with open(debug_path, "w", encoding="utf-8") as f:
        f.write(html_content)
   
    if debug:
        log_debug(f"[SAVE] Saved HTML to: {debug_path}", use_streamlit)
   
    soup = BeautifulSoup(html_content, "html.parser")
   
    # Find all links
    all_links = soup.find_all("a", href=True)
   
    if debug:
        log_debug(f"\n[STATS] Found {len(all_links)} total links", use_streamlit)
   
    if len(all_links) == 0:
        if debug:
            log_debug(f"\n[WARN] WARNING: No links found on page!", use_streamlit)
            log_debug(f"This likely means:", use_streamlit)
            log_debug(f"  1. Content is JavaScript-rendered and Selenium is needed", use_streamlit)
            log_debug(f"  2. Website is blocking automated access", use_streamlit)
            log_debug(f"  3. Page structure has completely changed", use_streamlit)
        return []
   
    # Find ALL PDF links first for debugging
    all_pdf_links = []
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
       
        if ".pdf" in href.lower():
            all_pdf_links.append({
                "text": text,
                "href": href
            })
   
    if debug:
        log_debug(f"\n[?] Found {len(all_pdf_links)} total PDF links", use_streamlit)
        if all_pdf_links:
            log_debug(f"\n[LIST] All PDF links found:", use_streamlit)
            for i, link in enumerate(all_pdf_links[:20], 1):
                log_debug(f"  {i}. {link['text'][:80]}", use_streamlit)
                log_debug(f"     {link['href'][:100]}", use_streamlit)
   
    # STRICT VALIDATION: Only match PDFs that have BOTH correct year AND correct quarter
    validated_links = []
    skipped_links = []
   
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
       
        # Check if it's a PDF link
        if ".pdf" not in href.lower():
            continue
       
        # Skip stewardship reports
        if "stewardship" in (text + " " + href).lower():
            skipped_links.append({"text": text, "reason": "stewardship report"})
            continue
       
        # STRICT validation
        is_valid, matched_quarter = validate_link_year_quarter(text, href, year, quarters, debug)
       
        if is_valid:
            validated_links.append({
                "text": text,
                "href": href,
                "quarter": matched_quarter
            })
        else:
            skipped_links.append({"text": text, "reason": "year/quarter mismatch"})
   
    if debug:
        log_debug(f"\n[TARGET] STRICT VALIDATION RESULTS:", use_streamlit)
        log_debug(f"   [OK] Validated: {len(validated_links)} links", use_streamlit)
        log_debug(f"   [ERROR] Skipped: {len(skipped_links)} links", use_streamlit)
       
        if validated_links:
            log_debug(f"\n[LIST] Links to download:", use_streamlit)
            for i, link in enumerate(validated_links, 1):
                log_debug(f"  {i}. [{link['quarter']}] {link['text'][:60]}", use_streamlit)
                log_debug(f"     {link['href'][:80]}", use_streamlit)
       
        if skipped_links and debug:
            log_debug(f"\n[?][?] Skipped links (first 10):", use_streamlit)
            for i, link in enumerate(skipped_links[:10], 1):
                log_debug(f"  {i}. {link['text'][:60]} - {link['reason']}", use_streamlit)
   
    # Download validated PDFs
    for link in validated_links:
        text = link["text"]
        href = link["href"]
        matched_quarter = link["quarter"]
       
        # Build URL
        full_url = urljoin(ROOT, href)
       
        # Get filename
        fname = href.split("/")[-1].split("?")[0]
        if not fname or not fname.endswith(".pdf"):
            # Create descriptive filename
            safe_year = year.replace("-", "_")
            safe_text = text[:30].replace(' ', '_').replace('/', '_').replace('\\', '_')
            fname = f"{safe_year}_{matched_quarter}_{safe_text}.pdf"
       
        out_path = os.path.join(DOWNLOAD_ROOT, year.replace("-", "_"), matched_quarter, fname)
       
        if debug:
            log_debug(f"\n[DOWN] Downloading [{matched_quarter}]: {text[:50]}", use_streamlit)
            log_debug(f"   URL: {full_url}", use_streamlit)
            log_debug(f"   Path: {out_path}", use_streamlit)
       
        if download_pdf(full_url, out_path, debug=debug, use_streamlit=use_streamlit):
            downloaded_files.append(out_path)
   
    if debug:
        log_debug(f"\n{'='*60}", use_streamlit)
        log_debug(f"[OK] Successfully downloaded {len(downloaded_files)} / {len(validated_links)} PDFs", use_streamlit)
        log_debug(f"{'='*60}", use_streamlit)
   
    return downloaded_files


# ========================================
# NEW ENHANCED FUNCTIONALITY BELOW
# ========================================

def extract_nl_number(text: str, href: str) -> str:
    """
    Extract NL number from link text or href
    Looks for patterns like: NL-1, NL-2, NL 1, NL1, etc.
    """
    combined = text + " " + href
    
    # Pattern 1: NL-XX or NL XX or NLXX
    match = re.search(r'NL[-\s]?(\d+)', combined, re.IGNORECASE)
    if match:
        return match.group(1)
    
    # Pattern 2: Look for "Quarterly" or similar + number
    match = re.search(r'(?:quarterly|quarter|disclosure)[-\s]?(\d+)', combined, re.IGNORECASE)
    if match:
        return match.group(1)
    
    # Pattern 3: Just extract any number if NL is nearby
    if 'nl' in combined.lower():
        match = re.search(r'(\d+)', combined)
        if match:
            return match.group(1)
    
    return "Unknown"


def get_nl_metadata(year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False, use_selenium: bool = True) -> dict:
    """
    Get metadata for all available NLs without downloading
    Returns: dict with NL information for user selection
    """
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    if debug:
        log_debug(f"\n[SEARCH] Fetching NL metadata for: Year={year}, Quarters={quarters}", use_streamlit)
    
    # Fetch page HTML
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        html_content = fetch_page_with_selenium(BASE_URL, year, quarters, wait_time=8, debug=debug, use_streamlit=use_streamlit)
    
    if not html_content:
        try:
            import urllib3
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
            r = requests.get(BASE_URL, headers=headers, timeout=60, verify=False)
            r.raise_for_status()
            html_content = r.text
        except Exception as e:
            if debug:
                log_debug(f"[ERROR] Failed to fetch: {e}", use_streamlit)
            return {}
    
    soup = BeautifulSoup(html_content, "html.parser")
    all_links = soup.find_all("a", href=True)
    
    nl_metadata = {}
    
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
        
        if ".pdf" not in href.lower():
            continue
        
        if "stewardship" in (text + " " + href).lower():
            continue
        
        is_valid, matched_quarter = validate_link_year_quarter(text, href, year, quarters, debug)
        
        if is_valid:
            nl_number = extract_nl_number(text, href)
            
            if nl_number not in nl_metadata:
                nl_metadata[nl_number] = {
                    'nl_number': nl_number,
                    'links': [],
                    'quarter': matched_quarter,
                    'year': year
                }
            
            nl_metadata[nl_number]['links'].append({
                'text': text,
                'href': href,
                'quarter': matched_quarter
            })
    
    if debug:
        log_debug(f"\n[OK] Found {len(nl_metadata)} unique NLs", use_streamlit)
        for nl_num, data in nl_metadata.items():
            log_debug(f"  NL-{nl_num}: {len(data['links'])} files ({data['quarter']})", use_streamlit)
    
    return nl_metadata


def download_nl_batch(nl_metadata: dict, year: str, selected_nls: list[str] = None, debug: bool = False, use_streamlit: bool = False) -> dict:
    """
    Download NLs in batch with proper folder organization and naming
    
    Args:
        nl_metadata: Metadata dictionary from get_nl_metadata()
        year: Financial year (e.g., "2024-25")
        selected_nls: List of NL numbers to download (None = download all)
        debug: Enable debug logging
        use_streamlit: Enable streamlit logging
    
    Returns:
        dict: {nl_number: [downloaded_file_paths]}
    """
    downloaded_by_nl = {}
    
    # Filter NLs to download
    nls_to_download = nl_metadata.keys() if selected_nls is None else selected_nls
    
    if debug:
        log_debug(f"\n[DOWN] Starting batch download for {len(nls_to_download)} NLs", use_streamlit)
    
    for nl_num in nls_to_download:
        if nl_num not in nl_metadata:
            if debug:
                log_debug(f"[WARN] NL-{nl_num} not found in metadata, skipping", use_streamlit)
            continue
        
        nl_data = nl_metadata[nl_num]
        quarter = nl_data['quarter']
        
        # Create folder: Bajaj_Year_Quarter
        folder_name = f"Bajaj_{year.replace('-', '_')}_{quarter}"
        folder_path = os.path.join(DOWNLOAD_ROOT, folder_name)
        os.makedirs(folder_path, exist_ok=True)
        
        if debug:
            log_debug(f"\n[FOLDER] Processing NL-{nl_num} -> {folder_name}", use_streamlit)
        
        downloaded_files = []
        
        for idx, link in enumerate(nl_data['links'], 1):
            text = link['text']
            href = link['href']
            
            # Build full URL
            full_url = urljoin(ROOT, href)
            
            # Create filename: NL_(NL Number)_Year_Quarter_CompanyName
            # Extract a clean description from the link text
            clean_text = re.sub(r'[^\w\s-]', '', text)[:50]  # Remove special chars, limit length
            clean_text = clean_text.strip().replace(' ', '_')
            
            filename = f"NL_{nl_num}_{year.replace('-', '_')}_{quarter}_BajajGeneral"
            
            # If multiple files for same NL, add index
            if len(nl_data['links']) > 1:
                filename += f"_{idx}"
            
            filename += ".pdf"
            
            out_path = os.path.join(folder_path, filename)
            
            if debug:
                log_debug(f"  [{idx}/{len(nl_data['links'])}] Downloading: {text[:40]}", use_streamlit)
                log_debug(f"      URL: {full_url}", use_streamlit)
                log_debug(f"      File: {filename}", use_streamlit)
            
            if download_pdf(full_url, out_path, debug=debug, use_streamlit=use_streamlit):
                downloaded_files.append(out_path)
                if debug:
                    log_debug(f"      [OK] Saved successfully", use_streamlit)
            else:
                if debug:
                    log_debug(f"      [ERROR] Download failed", use_streamlit)
        
        downloaded_by_nl[nl_num] = downloaded_files
        
        if debug:
            log_debug(f"  [OK] NL-{nl_num}: Downloaded {len(downloaded_files)}/{len(nl_data['links'])} files", use_streamlit)
    
    # Summary
    total_files = sum(len(files) for files in downloaded_by_nl.values())
    if debug:
        log_debug(f"\n{'='*60}", use_streamlit)
        log_debug(f"[OK] BATCH DOWNLOAD COMPLETE", use_streamlit)
        log_debug(f"    Total NLs: {len(downloaded_by_nl)}", use_streamlit)
        log_debug(f"    Total Files: {total_files}", use_streamlit)
        log_debug(f"{'='*60}", use_streamlit)
    
    return downloaded_by_nl


# Streamlit UI
def ui():
    import streamlit as st
   
    st.set_page_config(page_title="Bajaj General Insurance Scraper", layout="wide")
   
    st.title("📄 Bajaj General Insurance NL Downloader")
    st.subheader("Enhanced with Batch Download & Smart Naming")
   
    if not SELENIUM_AVAILABLE:
        st.error("⚠️ Selenium not installed!")
        st.code("pip install selenium", language="bash")
        st.info("After installing Selenium, also install ChromeDriver")
        st.markdown("[Download ChromeDriver](https://chromedriver.chromium.org/)")
        return
   
    st.success("✅ Selenium is available")
   
    # Sidebar for configuration
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        tenures = [
            "2025-26", "2024-25", "2023-24", "2022-23",
            "2021-22", "2020-21", "2019-20", "2018-19"
        ]
        
        year = st.selectbox("📅 Select Financial Year", tenures)
        quarters = st.multiselect("📊 Select Quarter(s)", ["Q1", "Q2", "Q3", "Q4"], default=["Q3"])
        
        use_selenium = st.checkbox("🤖 Use Selenium", value=True, help="Recommended for accurate results")
        debug_mode = st.checkbox("🐛 Debug Mode", value=True, help="Show detailed logs")
    
    # Main content area
    st.markdown("---")
    
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.markdown("### 🔍 Step 1: Discover Available NLs")
        if st.button("🔍 Fetch Available NLs", type="primary", use_container_width=True):
            if not quarters:
                st.warning("⚠️ Please select at least one quarter")
            else:
                with st.spinner("🔄 Fetching NL metadata..."):
                    nl_metadata = get_nl_metadata(
                        year, quarters,
                        debug=debug_mode,
                        use_streamlit=debug_mode,
                        use_selenium=use_selenium
                    )
                    
                    # Store in session state
                    st.session_state.nl_metadata = nl_metadata
                    st.session_state.year = year
                    st.session_state.quarters = quarters
                
                if debug_mode and DEBUG_MESSAGES:
                    with st.expander("📋 Debug Logs", expanded=False):
                        st.code("\n".join(DEBUG_MESSAGES), language="text")
    
    with col2:
        st.markdown("### 📥 Step 2: Download NLs")
        
        # Check if metadata exists
        if 'nl_metadata' not in st.session_state or not st.session_state.nl_metadata:
            st.info("👈 First, fetch available NLs from Step 1")
        else:
            nl_metadata = st.session_state.nl_metadata
            year = st.session_state.year
            
            st.success(f"✅ Found {len(nl_metadata)} NLs")
            
            # Display available NLs
            nl_list = sorted(nl_metadata.keys(), key=lambda x: int(x) if x.isdigit() else 999)
            
            st.markdown("**Available NLs:**")
            nl_display = ", ".join([f"NL-{nl}" for nl in nl_list])
            st.info(nl_display)
            
            # Download options
            download_option = st.radio(
                "Select download option:",
                ["Download All NLs", "Download Selected NLs"],
                horizontal=True
            )
            
            selected_nls = None
            if download_option == "Download Selected NLs":
                selected_nls = st.multiselect(
                    "Select NLs to download:",
                    nl_list,
                    format_func=lambda x: f"NL-{x}",
                    default=nl_list[:1] if nl_list else []
                )
            
            if st.button("📥 Download NLs", type="primary", use_container_width=True):
                nls_to_download = selected_nls if download_option == "Download Selected NLs" else None
                
                if download_option == "Download Selected NLs" and not selected_nls:
                    st.warning("⚠️ Please select at least one NL")
                else:
                    with st.spinner(f"📥 Downloading NLs..."):
                        downloaded_by_nl = download_nl_batch(
                            nl_metadata,
                            year,
                            selected_nls=nls_to_download,
                            debug=debug_mode,
                            use_streamlit=debug_mode
                        )
                        
                        # Store results
                        st.session_state.downloaded_by_nl = downloaded_by_nl
                    
                    if debug_mode and DEBUG_MESSAGES:
                        with st.expander("📋 Download Logs", expanded=False):
                            st.code("\n".join(DEBUG_MESSAGES), language="text")
    
    # Display download results
    st.markdown("---")
    
    if 'downloaded_by_nl' in st.session_state and st.session_state.downloaded_by_nl:
        st.markdown("### ✅ Download Results")
        
        downloaded_by_nl = st.session_state.downloaded_by_nl
        total_files = sum(len(files) for files in downloaded_by_nl.values())
        
        st.success(f"🎉 Successfully downloaded {total_files} files across {len(downloaded_by_nl)} NLs")
        
        # Display by NL
        for nl_num in sorted(downloaded_by_nl.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            files = downloaded_by_nl[nl_num]
            
            with st.expander(f"📋 NL-{nl_num} ({len(files)} files)", expanded=True):
                for file_path in files:
                    fname = os.path.basename(file_path)
                    
                    col_a, col_b = st.columns([4, 1])
                    
                    with col_a:
                        st.text(f"📄 {fname}")
                    
                    with col_b:
                        if os.path.exists(file_path):
                            with open(file_path, "rb") as fh:
                                st.download_button(
                                    label="⬇️",
                                    data=fh,
                                    file_name=fname,
                                    mime="application/pdf",
                                    key=f"download_{nl_num}_{fname}"
                                )


# CLI Mode
if __name__ == "__main__":
    import sys
   
    if len(sys.argv) > 1:
        # CLI mode
        if len(sys.argv) < 3:
            print("Usage: python script.py <year> <quarters>")
            print("Example: python script.py 2024-25 Q1,Q2,Q3")
            sys.exit(1)
       
        year = sys.argv[1]
        quarters = sys.argv[2].split(",")
       
        print(f"\n{'='*60}")
        print(f"Bajaj General Insurance Scraper - Enhanced CLI Mode")
        print(f"Year: {year}, Quarters: {quarters}")
        print(f"{'='*60}\n")
        
        # Get NL metadata
        print("[1/2] Fetching available NLs...")
        nl_metadata = get_nl_metadata(year, quarters, debug=True, use_selenium=True)
        
        if not nl_metadata:
            print("\n[ERROR] No NLs found!")
            sys.exit(1)
        
        print(f"\n[OK] Found {len(nl_metadata)} NLs")
        for nl_num in sorted(nl_metadata.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            print(f"  - NL-{nl_num}: {len(nl_metadata[nl_num]['links'])} files")
        
        # Download all NLs
        print("\n[2/2] Downloading all NLs...")
        downloaded_by_nl = download_nl_batch(nl_metadata, year, debug=True)
        
        print(f"\n{'='*60}")
        print(f"[OK] Download Complete!")
        print(f"{'='*60}")
        
        for nl_num, files in downloaded_by_nl.items():
            print(f"\nNL-{nl_num}:")
            for f in files:
                print(f"  ✓ {f}")
    else:
        # Streamlit UI mode
        ui()