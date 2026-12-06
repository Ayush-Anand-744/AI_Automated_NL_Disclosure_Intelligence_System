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
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("⚠️ Selenium not installed. Install with: pip install selenium")

from bs4 import BeautifulSoup
import requests

BASE_URL = "https://www.reliancegeneral.co.in/insurance/about-us/public-disclosure-rgi.aspx"
ROOT = "https://www.reliancegeneral.co.in"
DOWNLOAD_ROOT = "outputs/RELIANCE_GENERAL_INSURANCE_PUBLIC_DISCLOSURES"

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
    chrome_options.add_argument('--headless')  # Run in background
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
    
    try:
        driver = webdriver.Chrome(options=chrome_options)
        return driver
    except Exception as e:
        print(f"⚠️ Could not start Chrome driver: {e}")
        print("💡 Install ChromeDriver: https://chromedriver.chromium.org/")
        return None

def fetch_page_with_selenium(url: str, wait_time: int = 5):
    """Fetch page using Selenium to render JavaScript"""
    driver = setup_selenium_driver()
    
    if not driver:
        return None
    
    try:
        driver.get(url)
        time.sleep(wait_time)
        
        # Try to wait for specific elements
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
        
        # Check if it's PDF or ZIP
        valid = is_pdf(out_path) or is_zip(out_path)
        return valid
        
    except Exception as e:
        return False

def normalize_year(year: str) -> str:
    """Normalize year format - extract just the year numbers"""
    year = year.replace("FY", "").replace("fy", "").strip()
    return year

def fetch_and_download(year_input: str, quarters: list[str], use_streamlit: bool = False, use_selenium: bool = True) -> list[str]:
    """
    Main scraping function with Selenium support
    """
    downloaded_files = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []
    
    # Normalize the year
    year = normalize_year(year_input)
    
    log_debug(f"🔍 Searching for: Year={year}, Quarters={quarters}", use_streamlit)
    
    # Try Selenium first if available and requested
    html_content = None
    if use_selenium and SELENIUM_AVAILABLE:
        log_debug(f"🤖 Using Selenium to load page...", use_streamlit)
        html_content = fetch_page_with_selenium(BASE_URL, wait_time=5)
    
    # Fall back to requests if Selenium failed or not available
    if not html_content:
        log_debug(f"📡 Fetching page with requests...", use_streamlit)
        
        try:
            import urllib3
            urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
            
            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
            }
            r = requests.get(BASE_URL, headers=headers, timeout=60, verify=False)
            r.raise_for_status()
            html_content = r.text
            log_debug(f"✅ Page fetched successfully", use_streamlit)
        except Exception as e:
            log_debug(f"❌ Failed to fetch page: {e}", use_streamlit)
            return []
    
    # Save debug HTML
    debug_path = os.path.join(DOWNLOAD_ROOT, "debug_page_selenium.html")
    os.makedirs(os.path.dirname(debug_path), exist_ok=True)
    with open(debug_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    
    soup = BeautifulSoup(html_content, "html.parser")
    
    # Find all links
    all_links = soup.find_all("a", href=True)
    
    if len(all_links) == 0:
        log_debug(f"⚠️ No links found on page", use_streamlit)
        return []
    
    # First pass: Find ALL disclosure-related links
    disclosure_links = []
    for a in all_links:
        href = a.get("href", "")
        text = a.get_text(strip=True)
        
        # Check if it's a disclosure link
        if "disclosure" in text.lower() or "disclosure" in href.lower():
            disclosure_links.append({
                "text": text,
                "href": href,
                "text_upper": text.upper(),
                "href_upper": href.upper()
            })
    
    # Create year matching patterns - MUCH MORE FLEXIBLE
    year_patterns = [
        year,  # "2025-2026"
        year.replace("-", "_"),  # "2025_2026"
        year.replace("-", " "),  # "2025 2026"
        year.replace("-", ""),   # "20252026"
        year[:4],  # Just first year "2025"
        year[-4:],  # Just last year "2026"
        f"FY{year}",  # "FY2025-2026"
        f"FY {year}",  # "FY 2025-2026"
        f"FY_{year}",  # "FY_2025-2026"
        f"FY-{year}",  # "FY-2025-2026"
        f"fy{year}",  # lowercase
        f"fy {year}",
    ]
    
    # Create quarter matching patterns - MUCH MORE FLEXIBLE
    quarter_patterns_map = {}
    for q in quarters:
        q_num = q[1]  # Extract number from Q1, Q2, etc.
        patterns = [
            q.upper(),  # "Q1"
            q.lower(),  # "q1"
            f"Q{q_num}",  # "Q1"
            f"Q-{q_num}",  # "Q-1"
            f"Q {q_num}",  # "Q 1"
            f"Q_{q_num}",  # "Q_1"
            f"_Q{q_num}_",  # "_Q1_"
            f"_Q{q_num}",  # "_Q1"
            f"Q{q_num}_",  # "Q1_"
            f"-Q{q_num}-",  # "-Q1-"
            f"QUARTER{q_num}",  # "QUARTER1"
            f"QUARTER {q_num}",  # "QUARTER 1"
            f"QUARTER-{q_num}",  # "QUARTER-1"
            f"QUARTER_{q_num}",  # "QUARTER_1"
            f"Quarter{q_num}",  # "Quarter1"
            f"Quarter {q_num}",  # "Quarter 1"
        ]
        quarter_patterns_map[q] = patterns
    
    # Second pass: Match against year and quarters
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
        
        # If we reach here, we have a match!
        matched_links.append(link)
    
    log_debug(f"✅ Found {len(matched_links)} matching file(s)", use_streamlit)
    
    if matched_links:
        log_debug(f"\nMatched files:", use_streamlit)
        for i, link in enumerate(matched_links, 1):
            log_debug(f"  {i}. {link['text']}", use_streamlit)
    
    # Download matched files
    for link in matched_links:
        text = link["text"]
        href = link["href"]
        
        # Build URL
        full_url = urljoin(ROOT, href)
        
        # Get filename
        fname = href.split("/")[-1].split("?")[0]
        fname = unquote(fname)
        
        # Ensure proper extension
        if not (fname.endswith('.pdf') or fname.endswith('.zip')):
            if '.pdf' in full_url.lower():
                fname += '.pdf'
            elif '.zip' in full_url.lower():
                fname += '.zip'
            else:
                safe_text = re.sub(r'[^\w\s-]', '', text).strip().replace(' ', '_')
                fname = f"{safe_text[:50]}.zip"
        
        out_path = os.path.join(DOWNLOAD_ROOT, year.replace(" ", "_").replace("-", "_"), fname)
        
        log_debug(f"⬇️ Downloading: {text}", use_streamlit)
        
        if download_file(full_url, out_path):
            downloaded_files.append(out_path)
            file_size = os.path.getsize(out_path) / 1024
            log_debug(f"  ✅ Saved: {fname} ({file_size:.1f} KB)", use_streamlit)
    
    log_debug(f"\n✅ Downloaded {len(downloaded_files)} file(s) successfully", use_streamlit)
    
    return downloaded_files

# Streamlit UI
def ui():
    import streamlit as st
    
    st.set_page_config(page_title="Reliance General Insurance Scraper", layout="centered")
    
    st.title("📄 Reliance General Insurance Company")
    st.subheader("Public Disclosure Downloader")
    
    if not SELENIUM_AVAILABLE:
        st.error("⚠️ Selenium not installed!")
        st.code("pip install selenium", language="bash")
        st.info("After installing Selenium, also install ChromeDriver")
        st.markdown("[Download ChromeDriver](https://chromedriver.chromium.org/)")
        return
    
    st.success("✅ Selenium is available")
    
    st.markdown("""
    This tool downloads public disclosure documents from Reliance General Insurance.
    
    ✔ Uses Selenium for JavaScript rendering  
    ✔ Downloads PDFs and ZIP files  
    ✔ Flexible year and quarter matching  
    """)
    
    st.divider()
    
    tenures = [
        "2025-26", "2024-25", "2023-24", "2022-23",
        "2021-22", "2020-21", "2019-20", "2018-19"
    ]
    
    year = st.selectbox("Select Financial Year", tenures)
    quarters = st.multiselect("Select Quarter(s)", ["Q1", "Q2", "Q3", "Q4"])
    
    use_selenium = st.checkbox("🤖 Use Selenium (recommended)", value=True)
    
    if st.button("⬇️ Download Files"):
        if not quarters:
            st.warning("⚠️ Please select at least one quarter")
        else:
            with st.spinner("Scraping..."):
                files = fetch_and_download(
                    year, quarters,
                    use_streamlit=True,
                    use_selenium=use_selenium
                )
            
            if DEBUG_MESSAGES:
                with st.expander("🔍 Process Log", expanded=False):
                    st.code("\n".join(DEBUG_MESSAGES), language="text")
            
            if files:
                st.balloons()
                st.success(f"🎉 Downloaded {len(files)} file(s)")
                st.divider()
                st.subheader("📥 Download Files")
                for idx, f in enumerate(files):
                    fname = os.path.basename(f)
                    try:
                        with open(f, "rb") as fh:
                            data = fh.read()
                        
                        if fname.endswith('.zip'):
                            mime = "application/zip"
                            icon = "📦"
                        else:
                            mime = "application/pdf"
                            icon = "📄"
                        
                        st.download_button(
                            label=f"{icon} {fname}",
                            data=data,
                            file_name=fname,
                            mime=mime,
                            key=f"dl_{idx}"
                        )
                    except Exception as e:
                        st.warning(f"Failed to prepare {fname}: {e}")
            else:
                st.error("⚠️ No files found matching your criteria")
                st.info("💡 Try a different year or quarter combination")

if __name__ == "__main__":
    ui()