import os
import re
import time
from urllib.parse import urljoin, unquote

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
    print("⚠️ Selenium not installed. Install with: pip install selenium")

from bs4 import BeautifulSoup
import requests

try:
    import PyPDF2
except ImportError:
    PyPDF2 = None

BASE_URL = "https://kshema.co/public-disclosures/"
ROOT = "https://www.kshema.co"
DOWNLOAD_ROOT = "outputs/KSHEMA_GENERAL_INSURANCE_PUBLIC_DISCLOSURES"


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
        print(f"⚠️ Could not start Chrome driver: {e}")
        print("💡 Install ChromeDriver: https://chromedriver.chromium.org/")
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
            log_debug(f"📅 Selecting year: {year}", use_streamlit)
       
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
                            log_debug(f"   ✅ Selecting year option: {opt_text}", use_streamlit)
                        opt.click()
                        # Trigger change event
                        driver.execute_script("arguments[0].dispatchEvent(new Event('change', { bubbles: true }));", year_select)
                        time.sleep(3)  # Wait for AJAX to load new content
                        break
        except Exception as e:
            if debug:
                log_debug(f"   ⚠️ Could not select year: {e}", use_streamlit)
       
        # 2. CLICK QUARTER TABS
        quarter_map = {
            "Q1": ["Quarter 1", "Q1", "Apr-Jun", "April-June"],
            "Q2": ["Quarter 2", "Q2", "Jul-Sep", "July-September"],
            "Q3": ["Quarter 3", "Q3", "Oct-Dec", "October-December"],
            "Q4": ["Quarter 4", "Q4", "Jan-Mar", "January-March"]
        }
       
        for quarter in quarters:
            if debug:
                log_debug(f"\n📊 Selecting quarter: {quarter}", use_streamlit)
           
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
                                        log_debug(f"   ✅ Clicked: {variant}", use_streamlit)
                                    clicked = True
                                    time.sleep(2)  # Wait for tab content to load
                                    break
                            except:
                                continue
                   
                    if clicked:
                        break
                except Exception as e:
                    if debug:
                        log_debug(f"   ⚠️ Could not click {variant}: {e}", use_streamlit)
                    continue
           
            if not clicked and debug:
                log_debug(f"   ⚠️ Could not find clickable element for {quarter}", use_streamlit)
       
        # 3. EXPAND ANY ACCORDIONS
        try:
            accordions = driver.find_elements(By.CSS_SELECTOR, ".accordion, [role='tab'], button.expand, .collapsible")
            if accordions and debug:
                log_debug(f"\n🔘 Found {len(accordions)} expandable sections", use_streamlit)
           
            for accordion in accordions[:10]:
                try:
                    if accordion.is_displayed():
                        driver.execute_script("arguments[0].click();", accordion)
                        time.sleep(0.3)
                except:
                    pass
        except Exception as e:
            if debug:
                log_debug(f"   ⚠️ Could not expand accordions: {e}", use_streamlit)
       
        # 4. SCROLL TO TRIGGER LAZY LOADING
        if debug:
            log_debug(f"\n📜 Scrolling to load dynamic content", use_streamlit)
       
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(2)
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(1)
       
    except Exception as e:
        if debug:
            log_debug(f"❌ Error interacting with page: {e}", use_streamlit)

def fetch_page_with_selenium(url: str, year: str, quarters: list[str], wait_time: int = 10, debug: bool = False, use_streamlit: bool = False):
    """Fetch page using Selenium with enhanced waiting and proper year/quarter selection"""
    driver = setup_selenium_driver(headless=True)
   
    if not driver:
        if debug:
            log_debug("❌ Selenium not available, falling back to requests", use_streamlit)
        return None
   
    try:
        if debug:
            log_debug(f"🌐 Loading page with Selenium...", use_streamlit)
       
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
                log_debug(f"⚠️ Timeout waiting for PDF links", use_streamlit)

       
        # Get rendered HTML
        html = driver.page_source
       
        if debug:
            log_debug(f"✅ Page loaded, HTML size: {len(html):,} bytes", use_streamlit)
       
        driver.quit()
        return html
       
    except Exception as e:
        if debug:
            log_debug(f"❌ Selenium error: {e}", use_streamlit)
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
        log_debug(f"  📥 Downloading: {url}", use_streamlit)
   
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Referer": ROOT
        }
       
        r = requests.get(url, headers=headers, timeout=60, stream=True, verify=False, allow_redirects=True)
       
        if r.status_code != 200:
            if debug:
                log_debug(f"  ❌ HTTP {r.status_code}", use_streamlit)
            return False
       
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
       
        valid = is_pdf(out_path)
        if debug:
            log_debug(f"  {'✅' if valid else '❌'} PDF valid: {valid}", use_streamlit)
       
        if not valid and os.path.exists(out_path):
            os.remove(out_path)
       
        return valid
       
    except Exception as e:
        if debug:
            log_debug(f"  ❌ Error: {e}", use_streamlit)
        return False

def normalize_quarter(quarter: str) -> list[str]:
    """Convert quarter format to various patterns"""
    patterns = [quarter.lower()]
   
    # Map Q1, Q2, Q3, Q4 to various patterns
    quarter_map = {
        "q1": ["q1", "quarter 1", "quarter1", "first quarter", "apr-jun", "april-june", "apr", "jun", "april", "june"],
        "q2": ["q2", "quarter 2", "quarter2", "second quarter", "jul-sep", "july-september", "jul", "sep", "july", "september"],
        "q3": ["q3", "quarter 3", "quarter3", "third quarter", "oct-dec", "october-december", "oct", "dec", "october", "december"],
        "q4": ["q4", "quarter 4", "quarter4", "fourth quarter", "jan-mar", "january-march", "jan", "mar", "january", "march"]
    }
   
    return quarter_map.get(quarter.lower(), [quarter.lower()])

def normalize_year(year: str) -> list[str]:
    """
    FIXED: Convert year format to various patterns with improved matching
    Now handles edge cases better and prevents false matches
    """
    patterns = set()  # Use set to avoid duplicates
    
    # Always add the original year
    patterns.add(year.lower())
   
    # Handle FY 2024-25, 2024-25, etc.
    if "-" in year:
        parts = year.split("-")
        if len(parts) == 2:
            y1, y2 = parts[0].strip(), parts[1].strip()
            
            # Ensure y1 is 4-digit
            if len(y1) == 2:
                y1 = "20" + y1
            
            # Ensure y2 is handled correctly
            if len(y2) == 4:
                y2_short = y2[-2:]
                y2_full = y2
            elif len(y2) == 2:
                y2_short = y2
                y2_full = "20" + y2
            else:
                y2_short = y2
                y2_full = y2
           
            # Add various formats
            patterns.add(f"{y1}-{y2_short}")           # 2024-25
            patterns.add(f"{y1}-{y2_full}")            # 2024-2025
            patterns.add(f"fy {y1}-{y2_short}")        # fy 2024-25
            patterns.add(f"fy{y1}-{y2_short}")         # fy2024-25
            patterns.add(f"fy {y1}-{y2_full}")         # fy 2024-2025
            patterns.add(f"fy{y1}-{y2_full}")          # fy2024-2025
            patterns.add(f"{y1}_{y2_short}")           # 2024_25
            patterns.add(f"{y1}{y2_short}")            # 202425
            
            # Also add just the first year for partial matching
            patterns.add(y1)                           # 2024
   
    return list(patterns)

def extract_year_from_text(text: str) -> str | None:
    """
    FIXED: Extract year from text using regex patterns
    Returns the first matching year pattern found
    """
    text_lower = text.lower()
    
    # Pattern 1: FY YYYY-YY or FY YYYY-YYYY
    match = re.search(r'fy\s*(\d{4})-(\d{2,4})', text_lower)
    if match:
        y1 = match.group(1)
        y2 = match.group(2)
        if len(y2) == 2:
            return f"{y1}-{y2}"
        else:
            return f"{y1}-{y2[-2:]}"
    
    # Pattern 2: YYYY-YY or YYYY-YYYY
    match = re.search(r'(\d{4})-(\d{2,4})', text_lower)
    if match:
        y1 = match.group(1)
        y2 = match.group(2)
        if len(y2) == 2:
            return f"{y1}-{y2}"
        else:
            return f"{y1}-{y2[-2:]}"
    
    # Pattern 3: YYYYYY (e.g., 202425)
    match = re.search(r'(20\d{2})(\d{2})', text_lower)
    if match:
        y1 = match.group(1)
        y2 = match.group(2)
        return f"{y1}-{y2}"
    
    # Pattern 4: Just YYYY
    match = re.search(r'(20\d{2})', text_lower)
    if match:
        return match.group(1)
    
    return None

def validate_link_year_quarter(link_text: str, link_href: str, year: str, quarters: list[str], debug: bool = False) -> tuple[bool, str]:
    """
    FIXED: STRICT validation with improved year matching logic
    Returns: (is_valid, matched_quarter)
    """
    combined = (link_text + " " + link_href).lower()
   
    # Skip stewardship reports early
    if "stewardship" in combined:
        return False, None
    
    # 1. VALIDATE YEAR - IMPROVED LOGIC
    year_patterns = normalize_year(year)
    
    # Extract the year from the link
    extracted_year = extract_year_from_text(combined)
    
    # Method 1: Direct pattern matching
    year_match_direct = any(pattern in combined for pattern in year_patterns)
    
    # Method 2: Extracted year comparison
    year_match_extracted = False
    if extracted_year:
        # Normalize both years for comparison
        target_year_normalized = year.replace("-", "").replace("20", "").strip()
        extracted_year_normalized = extracted_year.replace("-", "").replace("20", "").strip()
        
        # Check if they match (accounting for different formats)
        if target_year_normalized in extracted_year_normalized or extracted_year_normalized in target_year_normalized:
            year_match_extracted = True
        
        # Also check if the extracted year matches any of our patterns
        if extracted_year.lower() in [p.lower() for p in year_patterns]:
            year_match_extracted = True
    
    # Accept if either method matches
    year_match = year_match_direct or year_match_extracted
    
    if not year_match:
        if debug and extracted_year:
            log_debug(f"      ❌ Year mismatch: expected {year}, found {extracted_year}", False)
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
   
    # 3. ADDITIONAL VALIDATION: Check for year conflicts
    # If we found a year in the text, make sure it's not a DIFFERENT year
    if extracted_year:
        # Get the base years for comparison
        target_base = year.split("-")[0] if "-" in year else year
        extracted_base = extracted_year.split("-")[0] if "-" in extracted_year else extracted_year
        
        # Remove "20" prefix for comparison if present
        target_base = target_base.replace("20", "") if len(target_base) == 4 else target_base
        extracted_base = extracted_base.replace("20", "") if len(extracted_base) == 4 else extracted_base
        
        # Check if they're different years
        if len(target_base) >= 2 and len(extracted_base) >= 2:
            if target_base[-2:] != extracted_base[-2:]:
                if debug:
                    log_debug(f"      ❌ Year conflict: target={year}, extracted={extracted_year}", False)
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
        log_debug(f"\n🔍 Searching for: Year={year}, Quarters={quarters}", use_streamlit)
        if use_selenium and SELENIUM_AVAILABLE:
            log_debug(f"🤖 Using Selenium (JavaScript rendering enabled)", use_streamlit)
        else:
            log_debug(f"📡 Using requests (no JavaScript rendering)", use_streamlit)
   
    # Try Selenium first if available and requested
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        html_content = fetch_page_with_selenium(BASE_URL, year, quarters, wait_time=8, debug=debug, use_streamlit=use_streamlit)
   
    # Fall back to requests if Selenium failed or not available
    if not html_content:
        if debug:
            log_debug(f"📡 Fetching page with requests (no year/quarter filtering)...", use_streamlit)
            log_debug(f"⚠️ WARNING: Without Selenium, validation will be less accurate!", use_streamlit)
       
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
                log_debug(f"✅ Page fetched (Status: {r.status_code})", use_streamlit)
        except Exception as e:
            if debug:
                log_debug(f"❌ Failed to fetch: {e}", use_streamlit)
            return []
   
    if debug:
        log_debug(f"📄 HTML size: {len(html_content):,} bytes", use_streamlit)
   
    # Save debug HTML
    debug_path = os.path.join(DOWNLOAD_ROOT, "debug_page_selenium.html")
    os.makedirs(os.path.dirname(debug_path), exist_ok=True)
    with open(debug_path, "w", encoding="utf-8") as f:
        f.write(html_content)
   
    if debug:
        log_debug(f"💾 Saved HTML to: {debug_path}", use_streamlit)
   
    soup = BeautifulSoup(html_content, "html.parser")
   
    # Find all links
    all_links = soup.find_all("a", href=True)
   
    if debug:
        log_debug(f"\n📊 Found {len(all_links)} total links", use_streamlit)
   
    if len(all_links) == 0:
        if debug:
            log_debug(f"\n⚠️ WARNING: No links found on page!", use_streamlit)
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
        log_debug(f"\n📑 Found {len(all_pdf_links)} total PDF links", use_streamlit)
        if all_pdf_links:
            log_debug(f"\n📋 All PDF links found (showing first 20):", use_streamlit)
            for i, link in enumerate(all_pdf_links[:20], 1):
                extracted_year = extract_year_from_text(link['text'] + " " + link['href'])
                log_debug(f"  {i}. {link['text'][:80]}", use_streamlit)
                log_debug(f"     URL: {link['href'][:100]}", use_streamlit)
                if extracted_year:
                    log_debug(f"     Detected Year: {extracted_year}", use_streamlit)
   
    # STRICT VALIDATION: Only match PDFs that have BOTH correct year AND correct quarter
    # FIXED: Use a set to track unique URLs and prevent duplicates
    seen_urls = set()
    validated_links = []
    skipped_links = []
   
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
       
        # Check if it's a PDF link
        if ".pdf" not in href.lower():
            continue
       
        # DUPLICATE CHECK: Skip if we've already seen this URL
        full_url = urljoin(ROOT, href)
        if full_url in seen_urls:
            continue
        
        # Skip stewardship reports
        if "stewardship" in (text + " " + href).lower():
            skipped_links.append({"text": text, "reason": "stewardship report"})
            continue
       
        # STRICT validation
        is_valid, matched_quarter = validate_link_year_quarter(text, href, year, quarters, debug)
       
        if is_valid:
            seen_urls.add(full_url)  # Mark as seen
            validated_links.append({
                "text": text,
                "href": href,
                "quarter": matched_quarter
            })
        else:
            extracted_year = extract_year_from_text(text + " " + href)
            reason = f"year/quarter mismatch (found year: {extracted_year})" if extracted_year else "year/quarter mismatch"
            skipped_links.append({"text": text, "reason": reason})
   
    if debug:
        log_debug(f"\n🎯 STRICT VALIDATION RESULTS:", use_streamlit)
        log_debug(f"   ✅ Validated: {len(validated_links)} unique links", use_streamlit)
        log_debug(f"   ❌ Skipped: {len(skipped_links)} links", use_streamlit)
       
        if validated_links:
            log_debug(f"\n📋 Links to download:", use_streamlit)
            for i, link in enumerate(validated_links, 1):
                log_debug(f"  {i}. [{link['quarter']}] {link['text'][:60]}", use_streamlit)
                log_debug(f"     {link['href'][:80]}", use_streamlit)
       
        if skipped_links and debug:
            log_debug(f"\n⏭️ Skipped links (first 15):", use_streamlit)
            for i, link in enumerate(skipped_links[:15], 1):
                log_debug(f"  {i}. {link['text'][:60]}", use_streamlit)
                log_debug(f"     Reason: {link['reason']}", use_streamlit)
   
    # Download validated PDFs
    for idx, link in enumerate(validated_links, start=1):
        text = link["text"]
        href = link["href"]
        matched_quarter = link["quarter"]
       
        # Build URL
        full_url = urljoin(ROOT, href)
       
        folder_path = os.path.join(DOWNLOAD_ROOT, year.replace("-", "_"), matched_quarter)
        os.makedirs(folder_path, exist_ok=True)

        # Download to temp, then rename with NL extracted from PDF content.
        temp_filename = f"__tmp_{idx}_{int(time.time() * 1000)}.pdf"
        temp_path = os.path.join(folder_path, temp_filename)
       
        if debug:
            log_debug(f"\n⬇️ Downloading [{matched_quarter}]: {text[:50]}", use_streamlit)
            log_debug(f"   URL: {full_url}", use_streamlit)
            log_debug(f"   Temp: {temp_path}", use_streamlit)
       
        if download_pdf(full_url, temp_path, debug=debug, use_streamlit=use_streamlit):
            nl_from_text = extract_nl_number(text, href)
            nl_from_pdf = extract_nl_number_from_pdf(temp_path)
            final_nl = (nl_from_pdf or nl_from_text or "UNKNOWN").upper()
            final_nl = re.sub(r'[^0-9A-Z_]+', '', final_nl) or "UNKNOWN"

            if final_nl == "UNKNOWN":
                if debug:
                    log_debug("   ⚠️ Skipping file: NL could not be identified from PDF/text", use_streamlit)
                try:
                    if os.path.exists(temp_path):
                        os.remove(temp_path)
                except Exception:
                    pass
                continue

            final_filename = f"NL_{final_nl}_{year.replace('-', '_')}_{matched_quarter}_Kshema.pdf"
            final_path = build_unique_output_path(folder_path, final_filename)

            try:
                os.replace(temp_path, final_path)
                downloaded_files.append(final_path)
                if debug:
                    log_debug(f"   ✅ Final: {os.path.basename(final_path)}", use_streamlit)
                    if nl_from_pdf:
                        log_debug(f"   🔎 NL from PDF: {nl_from_pdf}", use_streamlit)
            except Exception as rename_err:
                if debug:
                    log_debug(f"   ❌ Rename failed: {rename_err}", use_streamlit)
                try:
                    if os.path.exists(temp_path):
                        os.remove(temp_path)
                except Exception:
                    pass
   
    if debug:
        log_debug(f"\n{'='*60}", use_streamlit)
        log_debug(f"✅ Successfully downloaded {len(downloaded_files)} / {len(validated_links)} PDFs", use_streamlit)
        log_debug(f"{'='*60}", use_streamlit)
   
    return downloaded_files


# ========================================
# NEW ENHANCED FUNCTIONALITY BELOW
# ========================================

def extract_nl_number(text: str, href: str) -> str:
    """
    FIXED: Extract NL number from link text or href with improved logic
    
    Looks for explicit patterns in this priority order:
    1. "NL-XX" or "NL XX" or "NL_XX" format (HIGHEST PRIORITY)
    2. "Disclosure XX" or "Public Disclosure XX"
    3. Numbers in the actual filename structure (context-aware)
    
    Returns the NL number as string, or "Unknown" if not found
    """
    decoded_text = unquote(text or "")
    decoded_href = unquote(href or "")
    combined = decoded_text + " " + decoded_href
    
    # Pattern 1: Explicit NL-XX / NL-XXA / NL XX / NL_XX format (HIGHEST PRIORITY)
    # Matches: "NL-45", "NL 45", "NL45", "NL_45", "NL-9A"
    match = re.search(r'\bNL\s*[-_:]?\s*(\d{1,3}[A-Z]?)\b', combined, re.IGNORECASE)
    if match:
        candidate = match.group(1).upper()
        m = re.match(r'^(\d{1,3})([A-Z]?)$', candidate)
        if m:
            num = int(m.group(1))
            suffix = m.group(2)
            if 1 <= num <= 47:
                return f"{num}{suffix}"
    
    # Pattern 2: Look for "Disclosure XX" or "Public Disclosure XX"
    # Matches: "Public Disclosure 45", "Disclosure 45"
    match = re.search(r'(?:public\s+)?disclosure\s*[-_:]?\s*(\d{1,3}[A-Z]?)', combined, re.IGNORECASE)
    if match:
        candidate = match.group(1).upper()
        m = re.match(r'^(\d{1,3})([A-Z]?)$', candidate)
        if m:
            num = int(m.group(1))
            suffix = m.group(2)
            if 1 <= num <= 47:
                return f"{num}{suffix}"
    
    # Pattern 3: Context-aware number extraction from filename
    # Extract the actual filename from the href
    filename = decoded_href.split('/')[-1].split('?')[0].lower()
    
    # Look for numbers in the filename part of the URL
    # Example: "/wp-content/uploads/2024/12/NL28_Q3_2024-25.pdf"
    # We want to extract "28" from "NL28" not "2024"
    
    # First, try to find numbers immediately after common prefixes
    filename_match = re.search(r'\bnl\s*[-_]?\s*(\d{1,3}[a-z]?)\b', filename, re.IGNORECASE)
    if filename_match:
        candidate = filename_match.group(1).upper()
        m = re.match(r'^(\d{1,3})([A-Z]?)$', candidate)
        if m:
            num = int(m.group(1))
            suffix = m.group(2)
            if 1 <= num <= 47:
                return f"{num}{suffix}"
    
    # If still not found, look for standalone numbers in filename
    # But be more intelligent about excluding years
    # No robust NL marker found.
    return "Unknown"


def extract_nl_number_from_pdf(pdf_path: str, max_pages: int = 2) -> str | None:
    """Extract authoritative NL number directly from PDF content."""
    if PyPDF2 is None:
        return None

    try:
        with open(pdf_path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            page_count = min(len(reader.pages), max_pages)
            text_parts = []

            for i in range(page_count):
                try:
                    text_parts.append(reader.pages[i].extract_text() or "")
                except Exception:
                    continue

        sample_text = "\n".join(text_parts)
        if not sample_text.strip():
            return None

        patterns = [
            r'\bFORM\s+NL[-_\s]?(\d+[A-Z]?)\b',
            r'\bNL[-_\s]?(\d+[A-Z]?)\b',
        ]

        for pattern in patterns:
            match = re.search(pattern, sample_text, flags=re.IGNORECASE)
            if match:
                candidate = match.group(1).upper().strip()
                m = re.match(r'^(\d{1,3})([A-Z]?)$', candidate)
                if not m:
                    continue
                num = int(m.group(1))
                suffix = m.group(2)
                if 1 <= num <= 47:
                    return f"{num}{suffix}"

        return None
    except Exception:
        return None


def build_unique_output_path(folder_path: str, filename: str) -> str:
    """Return a non-colliding file path for filename in folder_path."""
    target_path = os.path.join(folder_path, filename)
    if not os.path.exists(target_path):
        return target_path

    stem, ext = os.path.splitext(filename)
    dup_idx = 1
    while True:
        candidate = os.path.join(folder_path, f"{stem}__dup{dup_idx}{ext}")
        if not os.path.exists(candidate):
            return candidate
        dup_idx += 1


def get_nl_metadata(year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False, use_selenium: bool = True) -> dict:
    """
    Get metadata for all available NLs without downloading
    Returns: dict with NL information for user selection
    
    CRITICAL LOGIC: Keep source NL identity stable and do not reassign NL numbers.
    """
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    if debug:
        log_debug(f"\n🔍 Fetching NL metadata for: Year={year}, Quarters={quarters}", use_streamlit)
    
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
                log_debug(f"❌ Failed to fetch: {e}", use_streamlit)
            return {}
    
    soup = BeautifulSoup(html_content, "html.parser")
    all_links = soup.find_all("a", href=True)
    
    # Use a set to track unique URLs and prevent duplicates
    seen_urls = set()
    # Temporary list to store validated links
    validated_links_list = []
    
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
        
        if ".pdf" not in href.lower():
            continue
        
        # DUPLICATE CHECK
        full_url = urljoin(ROOT, href)
        if full_url in seen_urls:
            continue
        
        if "stewardship" in (text + " " + href).lower():
            continue
        
        is_valid, matched_quarter = validate_link_year_quarter(text, href, year, quarters, debug)
        
        if is_valid:
            seen_urls.add(full_url)  # Mark as seen
            
            # Try to extract NL number from text/href
            nl_number = extract_nl_number(text, href)

            # Hard filter: only keep actual NL disclosure links.
            if nl_number == "Unknown":
                if debug:
                    log_debug(f"  ⏭️ Skipping non-NL link: {text[:60]}", use_streamlit)
                    log_debug(f"     URL: {href[:80]}", use_streamlit)
                continue
            
            # Debug: Show what NL number was extracted
            if debug:
                log_debug(f"  📌 Extracted NL-{nl_number} from: {text[:60]}", use_streamlit)
                log_debug(f"     URL: {href[:80]}", use_streamlit)
            
            validated_links_list.append({
                'text': text,
                'href': href,
                'quarter': matched_quarter,
                'extracted_nl': nl_number
            })
    
    # Sort links to ensure deterministic ordering
    validated_links_list.sort(key=lambda x: (x['quarter'], x['text'], x['href']))
    
    nl_metadata = {}
    # Keep extracted NL code as primary key and aggregate links instead of overwriting.
    for link in validated_links_list:
        extracted_nl = (link['extracted_nl'] or "Unknown").upper()

        # Should not happen due filter above, but guard anyway.
        if extracted_nl == "UNKNOWN":
            continue
        nl_key = extracted_nl

        if nl_key not in nl_metadata:
            nl_metadata[nl_key] = {
                'nl_number': nl_key,
                'links': [],
                'year': year
            }

        nl_metadata[nl_key]['links'].append({
            'text': link['text'],
            'href': link['href'],
            'quarter': link['quarter']
        })

        if debug:
            log_debug(f"  ✅ Mapped NL-{nl_key} to: {link['text'][:50]}", use_streamlit)
    
    if debug:
        log_debug(f"\n✅ Found {len(nl_metadata)} unique NL keys", use_streamlit)
        for nl_num in sorted(nl_metadata.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            data = nl_metadata[nl_num]
            quarters_present = sorted({l['quarter'] for l in data['links']})
            log_debug(f"  NL-{nl_num}: {len(data['links'])} file(s) across {quarters_present}", use_streamlit)
    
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
        log_debug(f"\n⬇️ Starting batch download for {len(nls_to_download)} NLs", use_streamlit)
    
    for nl_num in nls_to_download:
        if nl_num not in nl_metadata:
            if debug:
                log_debug(f"⚠️ NL-{nl_num} not found in metadata, skipping", use_streamlit)
            continue
        
        nl_data = nl_metadata[nl_num]
        base_nl = nl_data.get('nl_number', nl_num)
        
        if debug:
            log_debug(f"\n📁 Processing NL-{nl_num}", use_streamlit)
        
        downloaded_files = []
        
        for idx, link in enumerate(nl_data['links'], 1):
            text = link['text']
            href = link['href']
            quarter = link['quarter']

            # Create folder: Kshema_Year_Quarter (based on each link's quarter)
            folder_name = f"Kshema_{year.replace('-', '_')}_{quarter}"
            folder_path = os.path.join(DOWNLOAD_ROOT, folder_name)
            os.makedirs(folder_path, exist_ok=True)
            
            # Build full URL
            full_url = urljoin(ROOT, href)

            # Download to a temporary file first; final NL is derived from PDF content.
            temp_filename = f"__tmp_nl_{base_nl}_{idx}_{int(time.time() * 1000)}.pdf"
            temp_path = os.path.join(folder_path, temp_filename)
            
            if debug:
                log_debug(f"  Downloading NL-{nl_num}: {text[:40]}", use_streamlit)
                log_debug(f"      URL: {full_url}", use_streamlit)
                log_debug(f"      Temp: {temp_filename}", use_streamlit)
            
            if download_pdf(full_url, temp_path, debug=debug, use_streamlit=use_streamlit):
                detected_nl = extract_nl_number_from_pdf(temp_path)
                final_nl = (detected_nl or str(base_nl)).upper()
                final_nl = re.sub(r'[^0-9A-Z_]+', '', final_nl)
                if not final_nl:
                    final_nl = str(base_nl).upper()

                if final_nl.startswith("UNKNOWN"):
                    if debug:
                        log_debug("      ⚠️ Skipping file: NL could not be identified", use_streamlit)
                    try:
                        if os.path.exists(temp_path):
                            os.remove(temp_path)
                    except Exception:
                        pass
                    continue

                final_filename = f"NL_{final_nl}_{year.replace('-', '_')}_{quarter}_Kshema.pdf"
                final_path = build_unique_output_path(folder_path, final_filename)

                try:
                    os.replace(temp_path, final_path)
                    downloaded_files.append(final_path)
                    if debug:
                        log_debug(f"      ✅ Final: {os.path.basename(final_path)}", use_streamlit)
                        if detected_nl:
                            log_debug(f"      🔎 NL from PDF: {detected_nl}", use_streamlit)
                        else:
                            log_debug(f"      ⚠️ NL not found in PDF, used fallback: {base_nl}", use_streamlit)
                except Exception as rename_err:
                    if debug:
                        log_debug(f"      ❌ Rename failed: {rename_err}", use_streamlit)
                    try:
                        if os.path.exists(temp_path):
                            os.remove(temp_path)
                    except Exception:
                        pass
            else:
                if debug:
                    log_debug(f"      ❌ Download failed", use_streamlit)
        
        downloaded_by_nl[nl_num] = downloaded_files
        
        if debug:
            log_debug(f"  ✅ NL-{nl_num}: Downloaded {len(downloaded_files)}/{len(nl_data['links'])} files", use_streamlit)
    
    # Summary
    total_files = sum(len(files) for files in downloaded_by_nl.values())
    if debug:
        log_debug(f"\n{'='*60}", use_streamlit)
        log_debug(f"✅ BATCH DOWNLOAD COMPLETE", use_streamlit)
        log_debug(f"    Total NLs: {len(downloaded_by_nl)}", use_streamlit)
        log_debug(f"    Total Files: {total_files}", use_streamlit)
        log_debug(f"{'='*60}", use_streamlit)
    
    return downloaded_by_nl


# Streamlit UI
def ui():
    import streamlit as st
   
    st.set_page_config(page_title="Kshema General Insurance Scraper", layout="wide")
   
    st.title("📄 Kshema General Insurance NL Downloader")
    st.subheader("Enhanced with Batch Download & Duplicate Prevention")
   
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
            "2025-26", "2024-25", "2023-24", "2022-23", "2021-22"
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
            
            total_files = sum(len(data['links']) for data in nl_metadata.values())
            st.success(f"✅ Found {len(nl_metadata)} NLs ({total_files} unique files)")
            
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
        print(f"Kshema General Insurance Scraper - Enhanced CLI Mode")
        print(f"Year: {year}, Quarters: {quarters}")
        print(f"{'='*60}\n")
        
        # Get NL metadata
        print("[1/2] Fetching available NLs...")
        nl_metadata = get_nl_metadata(year, quarters, debug=True, use_selenium=True)
        
        if not nl_metadata:
            print("\n❌ No NLs found!")
            sys.exit(1)
        
        total_files = sum(len(data['links']) for data in nl_metadata.values())
        print(f"\n✅ Found {len(nl_metadata)} NLs ({total_files} unique files)")
        for nl_num in sorted(nl_metadata.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            print(f"  - NL-{nl_num}: {len(nl_metadata[nl_num]['links'])} files")
        
        # Download all NLs
        print("\n[2/2] Downloading all NLs...")
        downloaded_by_nl = download_nl_batch(nl_metadata, year, debug=True)
        
        print(f"\n{'='*60}")
        print(f"✅ Download Complete!")
        print(f"{'='*60}")
        
        for nl_num, files in downloaded_by_nl.items():
            print(f"\nNL-{nl_num}:")
            for f in files:
                print(f"  ✓ {f}")
    else:
        # Streamlit UI mode
        ui()