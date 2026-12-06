import os
import re
import time
from urllib.parse import urljoin, unquote

# Try importing selenium, fall back to requests if not available
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("[WARN] Selenium not installed. Install with: pip install selenium")

from bs4 import BeautifulSoup
import requests

BASE_URL = "https://www.icicilombard.com/about-us/public-disclosure"
ROOT = "https://www.icicilombard.com"
DOWNLOAD_ROOT = "outputs/ICICI_LOMBARD_PUBLIC_DISCLOSURES"

DEBUG_MESSAGES = []

def log_debug(msg: str, use_streamlit: bool = False):
    """Log debug messages"""
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_streamlit:
        import streamlit as st
        st.text(msg)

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
    chrome_options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)
    
    try:
        driver = webdriver.Chrome(options=chrome_options)
        driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        return driver
    except Exception as e:
        print(f"[WARN] Could not start Chrome driver: {e}")
        print("[TIP] Install ChromeDriver: https://chromedriver.chromium.org/")
        return None

def fetch_page_with_selenium(url: str, wait_time: int = 5):
    """Fetch page using Selenium to render JavaScript"""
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

def download_file(url: str, out_path: str) -> bool:
    """Download PDF or ZIP file"""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        }
        
        r = requests.get(url, headers=headers, timeout=60, stream=True, verify=False, allow_redirects=True)
        
        if r.status_code != 200:
            return False
        
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
        
        valid = is_pdf(out_path) or is_zip(out_path)
        return valid
        
    except Exception as e:
        return False

def fetch_and_download(year_input: str, quarters: list[str], use_streamlit: bool = False, use_selenium: bool = True) -> list[str]:
    """Main scraping function with Selenium support"""
    downloaded_files = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    year = year_input.replace("FY", "").replace("fy", "").strip()
    
    log_debug(f"[SEARCH] Searching for: Year={year}, Quarters={quarters}", use_streamlit)
    
    # Try Selenium first if available
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        log_debug(f"[BOT] Using Selenium to load page...", use_streamlit)
        html_content = fetch_page_with_selenium(BASE_URL, wait_time=5)
    
    # Fall back to requests
    if not html_content:
        log_debug(f"[NET] Fetching page with requests...", use_streamlit)
        
        try:
            import urllib3
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            
            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
            }
            r = requests.get(BASE_URL, headers=headers, timeout=60, verify=False)
            r.raise_for_status()
            html_content = r.text
            log_debug(f"[OK] Page fetched successfully", use_streamlit)
        except Exception as e:
            log_debug(f"[ERROR] Failed to fetch page: {e}", use_streamlit)
            return []
    
    # Save debug HTML
    debug_path = os.path.join(DOWNLOAD_ROOT, "debug_page.html")
    os.makedirs(os.path.dirname(debug_path), exist_ok=True)
    with open(debug_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    
    soup = BeautifulSoup(html_content, "html.parser")
    all_links = soup.find_all("a", href=True)
    
    if len(all_links) == 0:
        log_debug(f"[WARN] No links found on page", use_streamlit)
        return []
    
    # Year matching patterns
    year_patterns = [
        year, year.replace("-", "_"), year.replace("-", " "), year.replace("-", ""),
        year[:4], year[-4:] if len(year) > 4 else year,
        f"FY{year}", f"FY {year}", f"FY_{year}", f"FY-{year}",
        f"fy{year}", f"fy {year}",
    ]
    
    # Quarter matching patterns
    quarter_patterns_map = {}
    for q in quarters:
        q_num = q[1]
        patterns = [
            q.upper(), q.lower(),
            f"Q{q_num}", f"Q-{q_num}", f"Q {q_num}", f"Q_{q_num}",
            f"_Q{q_num}_", f"_Q{q_num}", f"Q{q_num}_", f"-Q{q_num}-",
            f"QUARTER{q_num}", f"QUARTER {q_num}", f"QUARTER-{q_num}", f"QUARTER_{q_num}",
            f"Quarter{q_num}", f"Quarter {q_num}",
        ]
        quarter_patterns_map[q] = patterns
    
    # Find disclosure links
    disclosure_links = []
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
        
        if "disclosure" in text.lower() or "disclosure" in href.lower():
            disclosure_links.append({
                "text": text,
                "href": href,
                "text_upper": text.upper(),
                "href_upper": href.upper()
            })
    
    # Match against year and quarters
    matched_links = []
    
    for link in disclosure_links:
        text = link["text"]
        href = link["href"]
        text_upper = link["text_upper"]
        href_upper = link["href_upper"]
        
        # Skip stewardship
        if "stewardship" in text.lower():
            continue
        
        # Check year match
        year_match = any(pattern.upper() in text_upper or pattern.upper() in href_upper 
                        for pattern in year_patterns)
        
        if not year_match:
            continue
        
        # Check quarter match
        quarter_match = False
        for q in quarters:
            patterns = quarter_patterns_map[q]
            if any(pattern.upper() in text_upper or pattern.upper() in href_upper 
                   for pattern in patterns):
                quarter_match = True
                break
        
        if not quarter_match:
            continue
        
        matched_links.append(link)
    
    log_debug(f"[OK] Found {len(matched_links)} matching file(s)", use_streamlit)
    
    if matched_links:
        log_debug(f"\nMatched files:", use_streamlit)
        for i, link in enumerate(matched_links, 1):
            log_debug(f"  {i}. {link['text']}", use_streamlit)
    
    # Download matched files
    for link in matched_links:
        text = link["text"]
        href = link["href"]
        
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
        
        out_path = os.path.join(DOWNLOAD_ROOT, year.replace(" ", "_").replace("-", "_"), fname)
        
        log_debug(f"[DOWN] Downloading: {text}", use_streamlit)
        
        if download_file(full_url, out_path):
            downloaded_files.append(out_path)
            file_size = os.path.getsize(out_path) / 1024
            log_debug(f"  [OK] Saved: {fname} ({file_size:.1f} KB)", use_streamlit)
    
    log_debug(f"\n[OK] Downloaded {len(downloaded_files)} file(s) successfully", use_streamlit)
    
    return downloaded_files

def run(year: str, quarters: list[str]) -> list[str]:
    """Entry point for programmatic use"""
    return fetch_and_download(year, quarters, use_streamlit=False, use_selenium=True)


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
    
    # Pattern 3: Look for Q1, Q2, Q3, Q4 and use as NL number
    match = re.search(r'Q(\d)', combined, re.IGNORECASE)
    if match:
        return match.group(1)
    
    # Pattern 4: Just extract any number if disclosure is nearby
    if 'disclosure' in combined.lower():
        match = re.search(r'(\d+)', combined)
        if match:
            return match.group(1)
    
    return "Unknown"


def get_nl_metadata(year_input: str, quarters: list[str], use_streamlit: bool = False, use_selenium: bool = True) -> dict:
    """
    Get metadata for all available NLs without downloading
    Returns: dict with NL information for user selection
    """
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    year = year_input.replace("FY", "").replace("fy", "").strip()
    
    if use_streamlit:
        log_debug(f"\n[SEARCH] Fetching NL metadata for: Year={year}, Quarters={quarters}", use_streamlit)
    
    # Fetch page HTML
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        html_content = fetch_page_with_selenium(BASE_URL, wait_time=5)
    
    if not html_content:
        try:
            import urllib3
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
            r = requests.get(BASE_URL, headers=headers, timeout=60, verify=False)
            r.raise_for_status()
            html_content = r.text
        except Exception as e:
            log_debug(f"[ERROR] Failed to fetch: {e}", use_streamlit)
            return {}
    
    soup = BeautifulSoup(html_content, "html.parser")
    all_links = soup.find_all("a", href=True)
    
    # Year matching patterns
    year_patterns = [
        year, year.replace("-", "_"), year.replace("-", " "), year.replace("-", ""),
        year[:4], year[-4:] if len(year) > 4 else year,
        f"FY{year}", f"FY {year}", f"FY_{year}", f"FY-{year}",
        f"fy{year}", f"fy {year}",
    ]
    
    # Quarter matching patterns
    quarter_patterns_map = {}
    for q in quarters:
        q_num = q[1]
        patterns = [
            q.upper(), q.lower(),
            f"Q{q_num}", f"Q-{q_num}", f"Q {q_num}", f"Q_{q_num}",
            f"_Q{q_num}_", f"_Q{q_num}", f"Q{q_num}_", f"-Q{q_num}-",
            f"QUARTER{q_num}", f"QUARTER {q_num}", f"QUARTER-{q_num}", f"QUARTER_{q_num}",
            f"Quarter{q_num}", f"Quarter {q_num}",
        ]
        quarter_patterns_map[q] = patterns
    
    # Find and validate disclosure links
    nl_metadata = {}
    
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
        text_upper = text.upper()
        href_upper = href.upper()
        
        # Must be a disclosure link
        if not ("disclosure" in text.lower() or "disclosure" in href.lower()):
            continue
        
        # Skip stewardship
        if "stewardship" in text.lower():
            continue
        
        # Check year match
        year_match = any(pattern.upper() in text_upper or pattern.upper() in href_upper 
                        for pattern in year_patterns)
        
        if not year_match:
            continue
        
        # Check quarter match and get matched quarter
        matched_quarter = None
        for q in quarters:
            patterns = quarter_patterns_map[q]
            if any(pattern.upper() in text_upper or pattern.upper() in href_upper 
                   for pattern in patterns):
                matched_quarter = q
                break
        
        if not matched_quarter:
            continue
        
        # Extract NL number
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
    
    if use_streamlit:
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
    
    # Clean year
    year = year.replace("FY", "").replace("fy", "").strip()
    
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
        
        # Create folder: ICICILombard_Year_Quarter
        folder_name = f"ICICILombard_{year.replace('-', '_')}_{quarter}"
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
            
            # Determine file extension
            fname_from_url = href.split("/")[-1].split("?")[0]
            fname_from_url = unquote(fname_from_url)
            
            if fname_from_url.endswith('.zip'):
                file_ext = '.zip'
            else:
                file_ext = '.pdf'
            
            # Create filename: NL_(NL Number)_Year_Quarter_CompanyName
            filename = f"NL_{nl_num}_{year.replace('-', '_')}_{quarter}_ICICILombard"
            
            # If multiple files for same NL, add index
            if len(nl_data['links']) > 1:
                filename += f"_{idx}"
            
            filename += file_ext
            
            out_path = os.path.join(folder_path, filename)
            
            if debug:
                log_debug(f"  [{idx}/{len(nl_data['links'])}] Downloading: {text[:40]}", use_streamlit)
                log_debug(f"      URL: {full_url}", use_streamlit)
                log_debug(f"      File: {filename}", use_streamlit)
            
            if download_file(full_url, out_path):
                downloaded_files.append(out_path)
                if debug:
                    file_size = os.path.getsize(out_path) / 1024
                    log_debug(f"      [OK] Saved successfully ({file_size:.1f} KB)", use_streamlit)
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
    
    st.set_page_config(page_title="ICICI Lombard Public Disclosure Downloader", layout="wide")
    
    st.title("📄 ICICI Lombard General Insurance NL Downloader")
    st.subheader("Enhanced with Batch Download & Smart Naming")
    
    if not SELENIUM_AVAILABLE:
        st.warning("⚠️ Selenium not installed. Using requests (may miss dynamic content)")
        st.code("pip install selenium", language="bash")
    else:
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
                        if fname.endswith('.zip'):
                            st.text(f"📦 {fname}")
                        else:
                            st.text(f"📄 {fname}")
                    
                    with col_b:
                        if os.path.exists(file_path):
                            with open(file_path, "rb") as fh:
                                mime = "application/zip" if fname.endswith('.zip') else "application/pdf"
                                st.download_button(
                                    label="⬇️",
                                    data=fh,
                                    file_name=fname,
                                    mime=mime,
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
        print(f"ICICI Lombard Scraper - Enhanced CLI Mode")
        print(f"Year: {year}, Quarters: {quarters}")
        print(f"{'='*60}\n")
        
        # Get NL metadata
        print("[1/2] Fetching available NLs...")
        nl_metadata = get_nl_metadata(year, quarters, use_streamlit=False, use_selenium=True)
        
        if not nl_metadata:
            print("\n[ERROR] No NLs found!")
            sys.exit(1)
        
        print(f"\n[OK] Found {len(nl_metadata)} NLs")
        for nl_num in sorted(nl_metadata.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            print(f"  - NL-{nl_num}: {len(nl_metadata[nl_num]['links'])} files")
        
        # Download all NLs
        print("\n[2/2] Downloading all NLs...")
        downloaded_by_nl = download_nl_batch(nl_metadata, year, debug=True, use_streamlit=False)
        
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