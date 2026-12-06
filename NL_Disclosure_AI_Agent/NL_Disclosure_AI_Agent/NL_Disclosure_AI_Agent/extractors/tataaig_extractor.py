import os
import re
import time
from urllib.parse import urljoin

try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import TimeoutException, ElementClickInterceptedException
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("⚠️ Selenium not installed. Install with: pip install selenium")

from bs4 import BeautifulSoup
import requests

BASE_URL = "https://www.tataaig.com/public-disclosures"
ROOT = "https://www.tataaig.com"
DOWNLOAD_ROOT = "outputs/TATA_AIG_NL_FORMS"

DEBUG_MESSAGES = []

def log_debug(msg: str, use_streamlit: bool = False):
    """Log debug messages"""
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_streamlit:
        import streamlit as st
        st.text(msg)

def setup_selenium_driver(headless: bool = True):
    """Setup Selenium Chrome driver"""
    if not SELENIUM_AVAILABLE:
        return None
   
    chrome_options = Options()
    if headless:
        chrome_options.add_argument('--headless')
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)
   
    try:
        driver = webdriver.Chrome(options=chrome_options)
        driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        return driver
    except Exception as e:
        print(f"⚠️ Could not start Chrome driver: {e}")
        return None

def select_year_on_page(driver, target_year: str, debug: bool = False, use_streamlit: bool = False):
    """
    IMPROVED: Better year selection with multiple retry strategies
    """
    try:
        if debug:
            log_debug(f"\n📅 Attempting to select year: {target_year}", use_streamlit)
        
        # Wait for page to be fully loaded
        time.sleep(3)
        
        # STRATEGY 1: Try to find and click the dropdown trigger
        year_clicked = False
        
        # Multiple XPath strategies to find the year selector/dropdown
        year_finder_strategies = [
            # Look for elements with year-like text (YYYY-YY format)
            "//div[contains(@class, 'select') or contains(@class, 'dropdown')]//div[contains(text(), '-')]",
            "//div[contains(text(), '2025-26') or contains(text(), '2024-25')]",
            "//span[contains(text(), '2025-26') or contains(text(), '2024-25')]",
            # Look for select-like components
            "//*[contains(@class, 'select-selected') or contains(@class, 'dropdown-toggle')]",
            # Generic approach - any clickable element with year format
            "//*[contains(text(), '-') and string-length(text()) < 20]",
        ]
        
        current_year_elem = None
        for strategy_idx, xpath in enumerate(year_finder_strategies):
            try:
                elements = driver.find_elements(By.XPATH, xpath)
                if debug:
                    log_debug(f"   Strategy {strategy_idx + 1}: Found {len(elements)} candidates", use_streamlit)
                
                for elem in elements:
                    try:
                        text = elem.text.strip()
                        # Check if it looks like a year (YYYY-YY or YYYY-YYYY format)
                        if re.search(r'\d{4}\s*-\s*\d{2,4}', text):
                            current_year_elem = elem
                            if debug:
                                log_debug(f"   ✅ Found year display: '{text}' using strategy {strategy_idx + 1}", use_streamlit)
                            break
                    except:
                        continue
                
                if current_year_elem:
                    break
            except:
                continue
        
        # Try to click the dropdown trigger
        if current_year_elem:
            try:
                # Scroll into view
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", current_year_elem)
                time.sleep(1)
                
                # Try regular click first
                try:
                    current_year_elem.click()
                    year_clicked = True
                except:
                    # Fallback to JavaScript click
                    driver.execute_script("arguments[0].click();", current_year_elem)
                    year_clicked = True
                
                time.sleep(2)  # Wait for dropdown to appear
                
                if debug:
                    log_debug(f"   ✅ Clicked year selector to open dropdown", use_streamlit)
            except Exception as e:
                if debug:
                    log_debug(f"   ⚠️ Could not click year selector: {e}", use_streamlit)
        else:
            if debug:
                log_debug(f"   ⚠️ Could not find year selector element", use_streamlit)
            # Try alternative: look for any dropdown or select element
            try:
                dropdowns = driver.find_elements(By.XPATH, "//*[contains(@class, 'select') or contains(@class, 'dropdown')]")
                if dropdowns and debug:
                    log_debug(f"   Found {len(dropdowns)} potential dropdown elements", use_streamlit)
                    for dd in dropdowns[:3]:  # Try first 3
                        try:
                            dd.click()
                            time.sleep(2)
                            year_clicked = True
                            break
                        except:
                            continue
            except:
                pass
        
        # STRATEGY 2: Find and click the target year option
        found_target = False
        if year_clicked or True:  # Always try to find target year
            time.sleep(1)
            
            # Generate multiple patterns for the target year
            target_year_patterns = [
                target_year,
                target_year.replace("-", " - "),
                target_year.replace("-", "- "),
                target_year.replace("-", " -"),
            ]
            
            # Also try with full year format if abbreviated
            if "-" in target_year:
                parts = target_year.split("-")
                if len(parts) == 2 and len(parts[1]) == 2:
                    # Convert 2024-25 to 2024-2025
                    full_year = f"{parts[0]}-20{parts[1]}"
                    target_year_patterns.append(full_year)
            
            if debug:
                log_debug(f"   Searching for year patterns: {target_year_patterns}", use_streamlit)
            
            for pattern_idx, pattern in enumerate(target_year_patterns):
                try:
                    # Look for clickable elements containing the target year
                    year_options = driver.find_elements(
                        By.XPATH, 
                        f"//*[contains(text(), '{pattern}') and not(ancestor::script) and not(ancestor::style)]"
                    )
                    
                    if debug and year_options:
                        log_debug(f"   Found {len(year_options)} elements with pattern '{pattern}'", use_streamlit)
                    
                    for option in year_options:
                        try:
                            option_text = option.text.strip()
                            
                            # Check if this is actually a year option (not just random text)
                            if pattern in option_text and len(option_text) < 30:
                                # Check if element is visible and clickable
                                if option.is_displayed():
                                    if debug:
                                        log_debug(f"   ✅ Found clickable target year: '{option_text}'", use_streamlit)
                                    
                                    # Scroll into view
                                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", option)
                                    time.sleep(0.5)
                                    
                                    # Try to click
                                    try:
                                        option.click()
                                    except:
                                        driver.execute_script("arguments[0].click();", option)
                                    
                                    time.sleep(5)  # CRITICAL: Wait for page to reload
                                    
                                    found_target = True
                                    if debug:
                                        log_debug(f"   ✅ Successfully selected year: {target_year}", use_streamlit)
                                    break
                        except Exception as e:
                            if debug and pattern_idx == 0:  # Only log on first pattern to avoid spam
                                log_debug(f"   Could not click option: {e}", use_streamlit)
                            continue
                    
                    if found_target:
                        break
                        
                except Exception as e:
                    if debug:
                        log_debug(f"   Error with pattern '{pattern}': {e}", use_streamlit)
                    continue
            
            if not found_target and debug:
                log_debug(f"   ⚠️ Could not find or click target year: {target_year}", use_streamlit)
                log_debug(f"   ⚠️ This may mean the year doesn't exist or the dropdown structure changed", use_streamlit)
        
        return found_target
        
    except Exception as e:
        if debug:
            log_debug(f"   ❌ Year selection error: {e}", use_streamlit)
            import traceback
            log_debug(f"{traceback.format_exc()}", use_streamlit)
        return False

def expand_quarter_sections(driver, year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False):
    """
    IMPROVED: Better quarter section expansion with more robust searching
    """
    try:
        if debug:
            log_debug(f"\n🔘 Expanding quarter sections for {quarters} in year {year}", use_streamlit)
        
        # Parse year
        year_parts = year.split("-")
        if len(year_parts) != 2:
            if debug:
                log_debug(f"   ⚠️ Invalid year format: {year}", use_streamlit)
            return
        
        y1, y2 = year_parts[0], year_parts[1]
        
        for quarter in quarters:
            quarter_num = quarter.replace("Q", "").strip()
            
            if debug:
                log_debug(f"\n   🔍 Looking for Quarter {quarter_num} in year {year}", use_streamlit)
            
            # Multiple pattern variations for quarter headings
            quarter_patterns = [
                f"Q{quarter_num} {y1}- {y2}",      # With space after dash
                f"Q{quarter_num} {y1}-{y2}",       # No space
                f"Q {quarter_num} {y1}- {y2}",     # Space after Q
                f"Q {quarter_num} {y1}-{y2}",
                f"Q{quarter_num} ({y1}- {y2})",    # With parentheses
                f"Q{quarter_num} ({y1}-{y2})",
            ]
            
            section_found = False
            
            for pattern_idx, pattern in enumerate(quarter_patterns):
                try:
                    # Find elements containing the quarter pattern
                    quarter_elements = driver.find_elements(
                        By.XPATH, 
                        f"//*[contains(text(), '{pattern}') and not(ancestor::script)]"
                    )
                    
                    if quarter_elements:
                        if debug:
                            log_debug(f"   ✅ Pattern '{pattern}' found {len(quarter_elements)} matches", use_streamlit)
                        
                        for qe_idx, qelem in enumerate(quarter_elements):
                            try:
                                # Scroll to the quarter heading
                                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", qelem)
                                time.sleep(0.5)
                                
                                # Now look for "Public Disclosures" near this element
                                # Try multiple strategies
                                
                                # Strategy 1: Look in following siblings
                                pub_disc_xpaths = [
                                    f"(//*[contains(text(), '{pattern}')])[{qe_idx + 1}]/following::*[contains(text(), 'Public Disclosures')][1]",
                                    f"(//*[contains(text(), '{pattern}')])[{qe_idx + 1}]/following-sibling::*[contains(text(), 'Public Disclosures')][1]",
                                    f"(//*[contains(text(), '{pattern}')])[{qe_idx + 1}]//following::button[contains(text(), 'Public Disclosures')][1]",
                                    f"(//*[contains(text(), '{pattern}')])[{qe_idx + 1}]//following::*[contains(@class, 'disclosure') or contains(text(), 'Disclosure')][1]",
                                ]
                                
                                for xpath in pub_disc_xpaths:
                                    try:
                                        pub_disc_elements = driver.find_elements(By.XPATH, xpath)
                                        
                                        for pd_elem in pub_disc_elements:
                                            try:
                                                if pd_elem.is_displayed():
                                                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", pd_elem)
                                                    time.sleep(0.3)
                                                    
                                                    # Try to click
                                                    try:
                                                        pd_elem.click()
                                                    except:
                                                        driver.execute_script("arguments[0].click();", pd_elem)
                                                    
                                                    time.sleep(2)
                                                    section_found = True
                                                    
                                                    if debug:
                                                        log_debug(f"   ✅ Expanded Public Disclosures for Q{quarter_num}", use_streamlit)
                                                    break
                                            except:
                                                continue
                                        
                                        if section_found:
                                            break
                                    except:
                                        continue
                                
                                if section_found:
                                    break
                                    
                            except Exception as e:
                                if debug and qe_idx == 0:
                                    log_debug(f"   Could not process element: {e}", use_streamlit)
                                continue
                        
                        if section_found:
                            break
                            
                except Exception as e:
                    if debug and pattern_idx < 2:  # Only log first few attempts
                        log_debug(f"   Error with pattern '{pattern}': {e}", use_streamlit)
                    continue
            
            if not section_found:
                if debug:
                    log_debug(f"   ⚠️ Could not expand Q{quarter_num} - section may not exist or already expanded", use_streamlit)
                
                # Try a generic "click all public disclosures buttons" approach
                try:
                    all_pub_disc = driver.find_elements(By.XPATH, "//*[contains(text(), 'Public Disclosures')]")
                    if debug:
                        log_debug(f"   Trying to click {len(all_pub_disc)} 'Public Disclosures' buttons", use_streamlit)
                    
                    for pd in all_pub_disc[:5]:  # Limit to first 5 to avoid too many clicks
                        try:
                            if pd.is_displayed():
                                driver.execute_script("arguments[0].click();", pd)
                                time.sleep(1)
                        except:
                            pass
                except:
                    pass
        
    except Exception as e:
        if debug:
            log_debug(f"   ❌ Error expanding sections: {e}", use_streamlit)

def fetch_page_with_selenium(url: str, year: str, quarters: list[str], wait_time: int = 10, debug: bool = False, use_streamlit: bool = False):
    """Fetch page using Selenium with proper year selection"""
    driver = setup_selenium_driver(headless=True)
   
    if not driver:
        if debug:
            log_debug("❌ Selenium not available", use_streamlit)
        return None
   
    try:
        if debug:
            log_debug(f"\n{'='*60}", use_streamlit)
            log_debug(f"🌐 Loading page: {url}", use_streamlit)
            log_debug(f"🎯 Target: Year={year}, Quarters={quarters}", use_streamlit)
            log_debug(f"{'='*60}", use_streamlit)
       
        driver.get(url)
        time.sleep(5)  # Initial page load
        
        # Wait for body
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # CRITICAL: Select the target year
        year_selected = select_year_on_page(driver, year, debug, use_streamlit)
        
        if not year_selected and debug:
            log_debug(f"\n⚠️ WARNING: Year selection may have failed!", use_streamlit)
            log_debug(f"⚠️ Will attempt to proceed but data may be incorrect", use_streamlit)
        
        # Additional wait after year selection
        time.sleep(3)
        
        # Expand quarter sections
        expand_quarter_sections(driver, year, quarters, debug, use_streamlit)
        
        # Scroll to load all content
        if debug:
            log_debug(f"\n📜 Scrolling to load all content", use_streamlit)
        
        for scroll_pos in [0, 0.25, 0.5, 0.75, 1.0, 0.5, 0]:
            driver.execute_script(f"window.scrollTo(0, document.body.scrollHeight * {scroll_pos});")
            time.sleep(1)
        
        # Additional wait for any lazy-loaded content
        time.sleep(wait_time)
        
        # Get the HTML
        html = driver.page_source
        
        if debug:
            log_debug(f"\n✅ Page captured: {len(html):,} bytes", use_streamlit)
            
            # Verify content
            for quarter in quarters:
                q_num = quarter.replace("Q", "")
                q_pattern = f"Q{q_num} {year}"
                q_count = html.count(q_pattern)
                log_debug(f"🔍 '{q_pattern}' appears {q_count} times in HTML", use_streamlit)
            
            # Count NL forms
            nl_count = len(re.findall(r'\bNL[-\s]?\d{1,2}\b', html, re.I))
            pdf_count = html.count('.pdf')
            
            log_debug(f"📊 Content found:", use_streamlit)
            log_debug(f"   NL patterns: {nl_count}", use_streamlit)
            log_debug(f"   .pdf links: {pdf_count}", use_streamlit)
       
        driver.quit()
        return html
       
    except Exception as e:
        if debug:
            log_debug(f"❌ Selenium error: {e}", use_streamlit)
            import traceback
            log_debug(f"{traceback.format_exc()}", use_streamlit)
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
   
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Referer": ROOT
        }
       
        r = requests.get(url, headers=headers, timeout=60, stream=True, verify=False, allow_redirects=True)
       
        if r.status_code != 200:
            return False
       
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
       
        valid = is_pdf(out_path)
        
        if not valid and os.path.exists(out_path):
            os.remove(out_path)
       
        return valid
       
    except Exception as e:
        return False

def normalize_year_for_matching(year: str) -> list[str]:
    """Generate year patterns for matching in HTML"""
    patterns = []
    
    if "-" in year:
        parts = year.split("-")
        if len(parts) == 2:
            y1 = parts[0]
            y2 = parts[1] if len(parts[1]) == 2 else parts[1][-2:]
            
            # Add all possible formatting variations
            patterns.extend([
                f"{y1}-{y2}",
                f"{y1}- {y2}",     # With space after dash
                f"{y1} - {y2}",    # With spaces around dash
                f"{y1}_{y2}",
                f"{y1} {y2}",
            ])
    
    return patterns

def extract_nl_forms_from_quarter(soup, year: str, quarter: str, debug: bool = False, use_streamlit: bool = False):
    """
    IMPROVED: Better extraction with flexible quarter matching
    """
    quarter_num = quarter.replace("Q", "").strip()
    year_patterns = normalize_year_for_matching(year)
    
    if debug:
        log_debug(f"\n🔍 Searching HTML for: Q{quarter_num} in year {year}", use_streamlit)
        log_debug(f"   Year patterns to match: {year_patterns}", use_streamlit)
    
    nl_forms = {}
    found_section = False
    
    # Try each year pattern
    for year_pattern in year_patterns:
        # Try multiple quarter heading formats
        heading_patterns = [
            f"Q{quarter_num} {year_pattern}",
            f"Q {quarter_num} {year_pattern}",
            f"Q{quarter_num} ({year_pattern})",
        ]
        
        for heading_pattern in heading_patterns:
            all_elements = soup.find_all(True)
            
            for i, elem in enumerate(all_elements):
                elem_text = elem.get_text(" ", strip=True)
                
                # Case-insensitive matching
                if heading_pattern.lower() in elem_text.lower():
                    if debug:
                        log_debug(f"   ✅ Found section header: '{elem_text[:100]}'", use_streamlit)
                    
                    found_section = True
                    
                    # Look for tables after this heading (within next 50 elements)
                    for j in range(i+1, min(i+50, len(all_elements))):
                        candidate = all_elements[j]
                        
                        # Check if we've reached the next quarter section
                        candidate_text = candidate.get_text(" ", strip=True).lower()
                        if re.search(r'q\s*\d+\s+\d{4}', candidate_text) and candidate_text != elem_text.lower():
                            # Reached next quarter, stop searching
                            if debug:
                                log_debug(f"   Reached next section at element {j}", use_streamlit)
                            break
                        
                        if candidate.name == 'table':
                            table_forms = extract_nl_from_table(candidate, debug, use_streamlit)
                            
                            if table_forms:
                                if debug:
                                    log_debug(f"   📊 Found table with {len(table_forms)} NL forms", use_streamlit)
                                
                                for nl_num, (text, href) in table_forms.items():
                                    if nl_num not in nl_forms:
                                        nl_forms[nl_num] = (text, href)
                    
                    if nl_forms:
                        # Found forms for this quarter, we're done
                        break
            
            if nl_forms:
                break
        
        if nl_forms:
            break
    
    if not found_section and debug:
        log_debug(f"   ❌ Section header for Q{quarter_num} {year} NOT found in HTML", use_streamlit)
        log_debug(f"   💡 This quarter/year combination may not exist on the website", use_streamlit)
    elif found_section and not nl_forms and debug:
        log_debug(f"   ⚠️ Section found but no NL forms extracted from tables", use_streamlit)
    
    return nl_forms

def extract_nl_from_table(table, debug: bool = False, use_streamlit: bool = False):
    """
    IMPROVED: Better table parsing with more flexible NL number detection
    """
    nl_forms = {}
    rows = table.find_all("tr")
    
    for row_idx, row in enumerate(rows):
        cells = row.find_all(["td", "th"])
        
        # Need at least 2 cells (NL number and link)
        if len(cells) < 2:
            continue
        
        # Try to find NL number in any of the first few cells
        nl_num = None
        nl_text = ""
        link_href = None
        
        for cell_idx, cell in enumerate(cells[:4]):  # Check first 4 cells
            cell_text = cell.get_text(strip=True)
            
            # Look for NL number patterns
            nl_patterns = [
                r'NL[-\s]*(\d{1,2})\b',           # NL-1, NL 1, NL1
                r'\bNL[-\s]*(\d{1,2})\b',
                r'^(\d{1,2})$',                    # Just a number
            ]
            
            for pattern in nl_patterns:
                match = re.search(pattern, cell_text, re.I)
                if match:
                    potential_num = int(match.group(1))
                    if 1 <= potential_num <= 46:
                        nl_num = potential_num
                        nl_text = cell_text
                        break
            
            if nl_num:
                break
        
        if not nl_num:
            continue
        
        # Look for download link in any cell
        for cell in cells:
            link = cell.find("a", href=True)
            if link:
                href = link.get("href", "").strip()
                
                # Valid link check
                if href and href != "/" and (".pdf" in href.lower() or "/s3/" in href.lower() or "download" in href.lower()):
                    link_href = href
                    # Get description text from the cell containing the link
                    desc_text = cell.get_text(strip=True)
                    if desc_text and len(desc_text) > len(nl_text):
                        nl_text = desc_text
                    break
        
        # Store if we found both NL number and link
        if nl_num and link_href:
            if nl_num not in nl_forms:
                nl_forms[nl_num] = (nl_text, link_href)
    
    return nl_forms

def fetch_and_download(year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False, use_selenium: bool = True) -> list[str]:
    """Main function - downloads NL-1 through NL-46 forms"""
    downloaded_files = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
   
    if debug:
        log_debug(f"\n{'='*60}", use_streamlit)
        log_debug(f"🎯 DOWNLOAD REQUEST:", use_streamlit)
        log_debug(f"   Year: {year}", use_streamlit)
        log_debug(f"   Quarters: {quarters}", use_streamlit)
        log_debug(f"{'='*60}", use_streamlit)
   
    # Fetch page
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        html_content = fetch_page_with_selenium(BASE_URL, year, quarters, wait_time=10, debug=debug, use_streamlit=use_streamlit)
    
    if not html_content:
        if debug:
            log_debug(f"\n❌ Failed to fetch page", use_streamlit)
        return []
   
    # Save debug HTML
    debug_path = os.path.join(DOWNLOAD_ROOT, f"debug_{year.replace('-', '_')}_{'-'.join(quarters)}.html")
    os.makedirs(os.path.dirname(debug_path), exist_ok=True)
    with open(debug_path, "w", encoding="utf-8") as f:
        f.write(html_content)
   
    if debug:
        log_debug(f"\n💾 Debug HTML saved: {debug_path}", use_streamlit)
   
    soup = BeautifulSoup(html_content, "html.parser")
   
    # Extract NL forms for each quarter
    all_nl_forms = {}
    
    for quarter in quarters:
        if debug:
            log_debug(f"\n{'─'*60}", use_streamlit)
            log_debug(f"📊 Processing: {quarter} of {year}", use_streamlit)
            log_debug(f"{'─'*60}", use_streamlit)
        
        quarter_forms = extract_nl_forms_from_quarter(soup, year, quarter, debug=debug, use_streamlit=use_streamlit)
        
        if debug:
            if quarter_forms:
                log_debug(f"   ✅ Found {len(quarter_forms)} unique NL forms for {quarter}", use_streamlit)
                nl_nums = sorted(quarter_forms.keys())
                log_debug(f"   📋 NL numbers: {nl_nums}", use_streamlit)
            else:
                log_debug(f"   ❌ No NL forms found for {quarter}", use_streamlit)
        
        # Add forms to collection (track which quarter they came from)
        for nl_num, (text, href) in quarter_forms.items():
            if nl_num not in all_nl_forms:
                all_nl_forms[nl_num] = (text, href, quarter)
            elif debug:
                log_debug(f"   ℹ️ NL-{nl_num} already found in previous quarter, keeping first occurrence", use_streamlit)
    
    if debug:
        log_debug(f"\n{'='*60}", use_streamlit)
        log_debug(f"📊 TOTAL UNIQUE NL FORMS FOUND: {len(all_nl_forms)}", use_streamlit)
        if all_nl_forms:
            nl_numbers = sorted(all_nl_forms.keys())
            log_debug(f"📋 NL Numbers: {nl_numbers}", use_streamlit)
            log_debug(f"📈 Range: NL-{min(nl_numbers)} to NL-{max(nl_numbers)}", use_streamlit)
        else:
            log_debug(f"❌ NO NL FORMS FOUND!", use_streamlit)
            log_debug(f"💡 Possible reasons:", use_streamlit)
            log_debug(f"   1. Year/quarter doesn't exist on website yet", use_streamlit)
            log_debug(f"   2. Year selection failed (check debug log above)", use_streamlit)
            log_debug(f"   3. Quarter sections weren't properly expanded", use_streamlit)
            log_debug(f"   4. Check debug HTML file: {debug_path}", use_streamlit)
        log_debug(f"{'='*60}", use_streamlit)
    
    # Download PDFs
    for nl_num in sorted(all_nl_forms.keys()):
        text, href, quarter = all_nl_forms[nl_num]
        
        # Build full URL
        if href.startswith("http"):
            full_url = href
        elif href.startswith("/"):
            full_url = ROOT + href
        else:
            full_url = urljoin(ROOT, href)
        
        # Generate filename
        fname = href.split("/")[-1].split("?")[0]
        if not fname.lower().endswith(".pdf"):
            safe_year = year.replace("-", "_")
            fname = f"NL-{nl_num:02d}_{safe_year}_{quarter}.pdf"
        
        # Create output directory
        out_dir = os.path.join(DOWNLOAD_ROOT, year.replace("-", "_"), "_".join(quarters))
        out_path = os.path.join(out_dir, fname)
        
        if debug:
            log_debug(f"\n⬇️ NL-{nl_num:02d}: {text[:50]}", use_streamlit)
            log_debug(f"   URL: {full_url[:80]}...", use_streamlit)
        
        # Download
        if download_pdf(full_url, out_path, debug=False, use_streamlit=use_streamlit):
            downloaded_files.append(out_path)
            if debug:
                log_debug(f"   ✅ Downloaded: {fname}", use_streamlit)
        else:
            if debug:
                log_debug(f"   ❌ Download failed", use_streamlit)
    
    if debug:
        log_debug(f"\n{'='*60}", use_streamlit)
        log_debug(f"✅ DOWNLOADED: {len(downloaded_files)} / {len(all_nl_forms)} NL Forms", use_streamlit)
        log_debug(f"📁 Output directory: {os.path.join(DOWNLOAD_ROOT, year.replace('-', '_'), '_'.join(quarters))}", use_streamlit)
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
    
    NOTE: This uses the same fetch logic as the original code
    """
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    if debug:
        log_debug(f"\n🔍 Fetching NL metadata for: Year={year}, Quarters={quarters}", use_streamlit)
    
    # Use the ORIGINAL fetch logic which was working
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        html_content = fetch_page_with_selenium(BASE_URL, year, quarters, wait_time=10, debug=debug, use_streamlit=use_streamlit)
    
    if not html_content:
        if debug:
            log_debug(f"❌ Failed to fetch page", use_streamlit)
        return {}
    
    soup = BeautifulSoup(html_content, "html.parser")
    
    # Use a set to track unique URLs and prevent duplicates
    seen_urls = set()
    nl_metadata = {}
    
    # Extract NL forms for each quarter using the ORIGINAL extraction logic
    for quarter in quarters:
        if debug:
            log_debug(f"\n{'─'*60}", use_streamlit)
            log_debug(f"📊 Processing: {quarter} of {year}", use_streamlit)
            log_debug(f"{'─'*60}", use_streamlit)
        
        quarter_forms = extract_nl_forms_from_quarter(soup, year, quarter, debug=debug, use_streamlit=use_streamlit)
        
        if debug:
            if quarter_forms:
                log_debug(f"   ✅ Found {len(quarter_forms)} unique NL forms for {quarter}", use_streamlit)
                nl_nums = sorted(quarter_forms.keys())
                log_debug(f"   📋 NL numbers: {nl_nums}", use_streamlit)
            else:
                log_debug(f"   ❌ No NL forms found for {quarter}", use_streamlit)
        
        for nl_num, (text, href) in quarter_forms.items():
            # Build full URL for duplicate checking
            if href.startswith("http"):
                full_url = href
            elif href.startswith("/"):
                full_url = ROOT + href
            else:
                full_url = urljoin(ROOT, href)
            
            # Check for duplicates
            if full_url in seen_urls:
                continue
            
            seen_urls.add(full_url)
            
            nl_number = str(nl_num)
            
            # Debug: Show what NL number was extracted
            if debug:
                log_debug(f"  📌 Found NL-{nl_number}: {text[:60]}", use_streamlit)
            
            # Create or append to NL metadata
            if nl_number not in nl_metadata:
                nl_metadata[nl_number] = {
                    'nl_number': nl_number,
                    'links': [],
                    'quarter': quarter,
                    'year': year
                }
            
            nl_metadata[nl_number]['links'].append({
                'text': text,
                'href': href,
                'quarter': quarter
            })
    
    if debug:
        log_debug(f"\n✅ Found {len(nl_metadata)} unique NLs", use_streamlit)
        total_links = sum(len(data['links']) for data in nl_metadata.values())
        log_debug(f"✅ Total unique files: {total_links}", use_streamlit)
        if nl_metadata:
            for nl_num in sorted(nl_metadata.keys(), key=lambda x: int(x) if x.isdigit() else 999):
                data = nl_metadata[nl_num]
                log_debug(f"  NL-{nl_num}: {len(data['links'])} files ({data['quarter']})", use_streamlit)
        else:
            log_debug(f"\n💡 No NLs found - possible reasons:", use_streamlit)
            log_debug(f"   1. Year/quarter doesn't exist on website yet", use_streamlit)
            log_debug(f"   2. Year selection failed", use_streamlit)
            log_debug(f"   3. Try using the original 'fetch_and_download' function first to verify data exists", use_streamlit)
    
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
        quarter = nl_data['quarter']
        
        # Create folder: TataAIG_Year_Quarter
        folder_name = f"TataAIG_{year.replace('-', '_')}_{quarter}"
        folder_path = os.path.join(DOWNLOAD_ROOT, folder_name)
        os.makedirs(folder_path, exist_ok=True)
        
        if debug:
            log_debug(f"\n📁 Processing NL-{nl_num} -> {folder_name}", use_streamlit)
        
        downloaded_files = []
        
        for idx, link in enumerate(nl_data['links'], 1):
            text = link['text']
            href = link['href']
            
            # Build full URL
            if href.startswith("http"):
                full_url = href
            elif href.startswith("/"):
                full_url = ROOT + href
            else:
                full_url = urljoin(ROOT, href)
            
            # Create filename: NL_(NL Number)_Year_Quarter_CompanyName
            # Example: NL_45_2024_25_Q1_TataAIG.pdf
            filename = f"NL_{nl_num}_{year.replace('-', '_')}_{quarter}_TataAIG"
            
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
                    log_debug(f"      ✅ Saved successfully", use_streamlit)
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
   
    st.set_page_config(page_title="TATA AIG NL Forms Downloader", layout="wide")
   
    st.title("📄 TATA AIG NL Forms Downloader")
    st.subheader("Enhanced with Batch Download & Smart Naming")
   
    if not SELENIUM_AVAILABLE:
        st.error("⚠️ Selenium not installed!")
        st.code("pip install selenium", language="bash")
        return
   
    st.success("✅ Selenium available")
   
    # Sidebar for configuration
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        years = [
            "2025-26", "2024-25", "2023-24", "2022-23",
            "2021-22", "2020-21", "2019-20", "2018-19"
        ]
        
        year = st.selectbox("📅 Financial Year", years, index=1)
        quarters = st.multiselect("📊 Quarter(s)", ["Q1", "Q2", "Q3", "Q4"], default=["Q3"])
        
        use_selenium = st.checkbox("🤖 Use Selenium", value=True, help="Recommended for accurate results")
        debug_mode = st.checkbox("🐛 Debug Mode", value=True, help="Show detailed logs")
        
        st.markdown("---")
        st.info("""
        💡 **Note**: If batch download doesn't find NLs, the year selection might have failed. 
        
        The original code has the same year selection logic - both use the same `fetch_page_with_selenium` function.
        
        Make sure the year/quarter exists on the TATA AIG website first.
        """)
    
    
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
        print(f"TATA AIG Scraper - Enhanced CLI Mode")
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