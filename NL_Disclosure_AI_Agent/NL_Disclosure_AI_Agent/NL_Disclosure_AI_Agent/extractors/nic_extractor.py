import os
import re
import time
import requests
import urllib3
from bs4 import BeautifulSoup
from urllib.parse import urljoin, unquote
import streamlit as st
import zipfile
import shutil

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Correct URL - using HTTPS and the right path
BASE_URL = "https://nationalinsurance.nic.co.in/about-us/public-disclosure/non-life-disclosure-forms"
ROOT = "https://nationalinsurance.nic.co.in"
DOWNLOAD_ROOT = "outputs/NIC_PUBLIC_DISCLOSURES"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Cache-Control": "max-age=0"
}

# LOGIC FUNCTIONS

def is_pdf(path: str) -> bool:
    """Check if file is a valid PDF"""
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except:
        return False

def is_zip(path: str) -> bool:
    """Check if file is a valid ZIP"""
    try:
        with open(path, "rb") as f:
            header = f.read(4)
            # ZIP files start with PK
            return header[:2] == b"PK"
    except:
        return False

def download_file(url: str, out_path: str) -> bool:
    """Download PDF or ZIP file"""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)

    try:
        time.sleep(0.5)  # Small delay to avoid rate limiting
        
        r = requests.get(
            url,
            headers=HEADERS,
            timeout=60,
            stream=True,
            verify=True
        )

        if r.status_code != 200:
            return False

        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                f.write(chunk)

        # Validate the downloaded file is either PDF or ZIP
        return is_pdf(out_path) or is_zip(out_path)
    except Exception as e:
        return False

def extract_nl_number(filename: str) -> str:
    """
    Extract NL number from filename
    Looks for patterns like: NL-1, NL-2, NL 1, NL1, etc.
    """
    # Pattern 1: NL-XX or NL XX or NLXX
    match = re.search(r'NL[-\s]?(\d+)', filename, re.IGNORECASE)
    if match:
        return match.group(1)
    
    # Pattern 2: Look for "Quarterly" or similar + number
    match = re.search(r'(?:quarterly|quarter|disclosure|form)[-\s]?(\d+)', filename, re.IGNORECASE)
    if match:
        return match.group(1)
    
    # Pattern 3: Just extract any number if NL is nearby
    if 'nl' in filename.lower():
        match = re.search(r'(\d+)', filename)
        if match:
            return match.group(1)
    
    return "Unknown"

def extract_zip_and_organize(zip_path: str, year: str, quarter: str, debug: bool = False) -> dict:
    """
    Extract ZIP file and organize NL PDFs with proper naming
    
    Returns: dict mapping NL numbers to their file paths
    """
    nl_files = {}
    
    try:
        # Create extraction directory
        extract_dir = os.path.join(os.path.dirname(zip_path), "temp_extract")
        os.makedirs(extract_dir, exist_ok=True)
        
        if debug:
            st.write(f"📦 Extracting ZIP: {os.path.basename(zip_path)}")
        
        # Extract ZIP
        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(extract_dir)
        
        # Find all PDF files recursively
        pdf_files = []
        for root, dirs, files in os.walk(extract_dir):
            for file in files:
                if file.lower().endswith('.pdf'):
                    pdf_files.append(os.path.join(root, file))
        
        if debug:
            st.write(f"   Found {len(pdf_files)} PDF files in ZIP")
        
        # Process each PDF
        for pdf_path in pdf_files:
            filename = os.path.basename(pdf_path)
            
            # Extract NL number
            nl_number = extract_nl_number(filename)
            
            if nl_number != "Unknown":
                if debug:
                    st.write(f"   📌 NL-{nl_number}: {filename}")
                
                nl_files[nl_number] = {
                    'original_path': pdf_path,
                    'original_name': filename,
                    'quarter': quarter,
                    'year': year
                }
        
        # Clean up extraction directory after processing
        # (We'll keep the files until they're copied to final location)
        
        return nl_files
        
    except zipfile.BadZipFile:
        if debug:
            st.error(f"   ❌ Invalid ZIP file: {zip_path}")
        return {}
    except Exception as e:
        if debug:
            st.error(f"   ❌ Error extracting ZIP: {e}")
        return {}

def fetch_and_download(year: str, quarters: list[str]) -> list[str]:
    downloaded_files = []

    try:
        session = requests.Session()
        session.headers.update(HEADERS)
        
        st.info(f"🔍 Fetching data from: {BASE_URL}")
        
        r = session.get(
            BASE_URL,
            timeout=60,
            verify=True,
            allow_redirects=True
        )
        r.raise_for_status()
        
        st.success("✅ Page loaded successfully!")
        
    except requests.exceptions.Timeout:
        st.error("⚠️ Connection timeout. The website is not responding.")
        return []
    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 403:
            st.error("⚠️ Access denied by the website. The site may be blocking automated requests.")
        else:
            st.error(f"⚠️ HTTP Error {e.response.status_code}: {e}")
        return []
    except requests.exceptions.ConnectionError:
        st.error("⚠️ Connection failed. Check your internet connection or the website might be down.")
        return []
    except Exception as e:
        st.error(f"⚠️ Failed to fetch page: {e}")
        return []

    soup = BeautifulSoup(r.text, "html.parser")
    
    # Find all links on the page
    all_links = soup.find_all("a", href=True)
    
    st.write(f"📄 Total links found: {len(all_links)}")
    
    # Pattern: "Public Disclosure Forms_Q1_2025-26" or "Public Disclosures_Q4_2023-24"
    for a in all_links:
        text = a.get_text(strip=True)
        href = a.get("href", "")
        
        # Must contain "Public Disclosure"
        if "public disclosure" not in text.lower():
            continue
        
        # Must match the year (e.g., "2024-25")
        if year not in text and year not in href:
            continue
        
        # Must match one of the quarters - FIXED: More flexible matching
        quarter_match = False
        matched_quarter = None
        text_upper = text.upper()
        href_upper = href.upper()
        
        for q in quarters:
            q_upper = q.upper()
            # Match Q1, Q2, Q3, Q4 anywhere in text or href
            # This handles: _Q1_, _Q1_2025, Q1_, Q1-2025, etc.
            if q_upper in text_upper or q_upper in href_upper:
                quarter_match = True
                matched_quarter = q
                break
        
        if not quarter_match:
            continue
        
        # Skip stewardship
        if "stewardship" in text.lower():
            break
        
        # Build full URL
        full_url = urljoin(ROOT, href)
        
        # Extract filename from URL
        fname = full_url.split("/")[-1].split("?")[0]
        
        # Decode URL-encoded characters (e.g., %20 -> space)
        fname = unquote(fname)
        
        # Ensure proper extension
        if not (fname.endswith('.pdf') or fname.endswith('.zip')):
            # Try to detect from URL
            if '.pdf' in full_url.lower():
                fname += '.pdf'
            elif '.zip' in full_url.lower():
                fname += '.zip'
            else:
                # Create filename from text
                fname = f"{text.replace(' ', '_').replace('/', '_')}.zip"
        
        out_path = os.path.join(DOWNLOAD_ROOT, year, fname)
        
        st.write(f"📥 Downloading: {text}")
        st.caption(f"   URL: {full_url}")
        
        if download_file(full_url, out_path):
            file_type = "ZIP" if is_zip(out_path) else "PDF"
            st.success(f"   ✅ Downloaded {file_type}: {fname}")
            
            # If it's a ZIP file, extract and organize
            if is_zip(out_path):
                nl_files = extract_zip_and_organize(out_path, year, matched_quarter, debug=True)
                
                if nl_files:
                    # Create organized folder: NIC_Year_Quarter
                    organized_folder = f"NIC_{year.replace('-', '_')}_{matched_quarter}"
                    organized_path = os.path.join(DOWNLOAD_ROOT, organized_folder)
                    os.makedirs(organized_path, exist_ok=True)
                    
                    st.write(f"   📁 Organizing files in: {organized_folder}")
                    
                    # Copy and rename each NL file
                    for nl_num, nl_data in nl_files.items():
                        src_path = nl_data['original_path']
                        
                        # Create new filename: NL_(Number)_Year_Quarter_CompanyName.pdf
                        new_filename = f"NL_{nl_num}_{year.replace('-', '_')}_{matched_quarter}_NIC.pdf"
                        dst_path = os.path.join(organized_path, new_filename)
                        
                        # Copy file
                        shutil.copy2(src_path, dst_path)
                        downloaded_files.append(dst_path)
                        
                        st.write(f"      ✅ NL-{nl_num} → {new_filename}")
                    
                    # Clean up temp extraction directory
                    extract_dir = os.path.join(os.path.dirname(out_path), "temp_extract")
                    if os.path.exists(extract_dir):
                        shutil.rmtree(extract_dir)
                    
                    st.success(f"   ✅ Organized {len(nl_files)} NL files")
                else:
                    st.warning(f"   ⚠️ No NL files found in ZIP")
                    downloaded_files.append(out_path)
            else:
                # Regular PDF file
                downloaded_files.append(out_path)
        else:
            st.warning(f"   ⚠️ Failed to download")

    return downloaded_files


# ========================================
# NEW ENHANCED FUNCTIONALITY BELOW
# ========================================

def get_nl_metadata(year: str, quarters: list[str], debug: bool = False) -> dict:
    """
    Get metadata for all available NLs without downloading
    Returns: dict with NL information for user selection
    """
    nl_metadata = {}
    
    try:
        session = requests.Session()
        session.headers.update(HEADERS)
        
        if debug:
            st.info(f"🔍 Fetching NL metadata from: {BASE_URL}")
        
        r = session.get(
            BASE_URL,
            timeout=60,
            verify=True,
            allow_redirects=True
        )
        r.raise_for_status()
        
        if debug:
            st.success("✅ Page loaded successfully!")
        
    except Exception as e:
        if debug:
            st.error(f"❌ Failed to fetch page: {e}")
        return {}

    soup = BeautifulSoup(r.text, "html.parser")
    all_links = soup.find_all("a", href=True)
    
    if debug:
        st.write(f"📄 Total links found: {len(all_links)}")
    
    # Find matching links for the year/quarters
    for a in all_links:
        text = a.get_text(strip=True)
        href = a.get("href", "")
        
        if "public disclosure" not in text.lower():
            continue
        
        if year not in text and year not in href:
            continue
        
        # Check quarter match
        matched_quarter = None
        text_upper = text.upper()
        href_upper = href.upper()
        
        for q in quarters:
            q_upper = q.upper()
            if q_upper in text_upper or q_upper in href_upper:
                matched_quarter = q
                break
        
        if not matched_quarter:
            continue
        
        if "stewardship" in text.lower():
            continue
        
        # Build full URL
        full_url = urljoin(ROOT, href)
        
        # Check if it's a ZIP file (NIC typically provides ZIP files)
        is_zip_file = '.zip' in href.lower() or '.zip' in text.lower()
        
        if debug:
            st.write(f"   ✅ Found: {text} ({matched_quarter})")
        
        # Store metadata
        # For NIC, we store the ZIP download info
        # We'll extract and process NLs during download
        if matched_quarter not in nl_metadata:
            nl_metadata[matched_quarter] = {
                'quarter': matched_quarter,
                'year': year,
                'download_link': full_url,
                'description': text,
                'is_zip': is_zip_file
            }
    
    if debug:
        st.write(f"\n✅ Found {len(nl_metadata)} quarter packages")
        for q, data in nl_metadata.items():
            file_type = "ZIP" if data['is_zip'] else "PDF"
            st.write(f"  {q}: {file_type} - {data['description']}")
    
    return nl_metadata


def download_nl_batch(nl_metadata: dict, year: str, selected_quarters: list[str] = None, debug: bool = False) -> dict:
    """
    Download NLs in batch with proper folder organization and naming
    
    For NIC, this downloads ZIP files, extracts them, and organizes NLs
    
    Args:
        nl_metadata: Metadata dictionary from get_nl_metadata()
        year: Financial year (e.g., "2024-25")
        selected_quarters: List of quarters to download (None = download all)
        debug: Enable debug logging
    
    Returns:
        dict: {quarter: {nl_number: [file_paths]}}
    """
    downloaded_by_quarter = {}
    
    # Filter quarters to download
    quarters_to_download = nl_metadata.keys() if selected_quarters is None else selected_quarters
    
    if debug:
        st.write(f"\n⬇️ Starting batch download for {len(quarters_to_download)} quarters")
    
    for quarter in quarters_to_download:
        if quarter not in nl_metadata:
            if debug:
                st.warning(f"⚠️ {quarter} not found in metadata, skipping")
            continue
        
        quarter_data = nl_metadata[quarter]
        download_url = quarter_data['download_link']
        description = quarter_data['description']
        
        if debug:
            st.write(f"\n📁 Processing {quarter}")
            st.write(f"   📥 Downloading: {description}")
        
        # Download the file (ZIP or PDF)
        fname = download_url.split("/")[-1].split("?")[0]
        fname = unquote(fname)
        
        if not (fname.endswith('.pdf') or fname.endswith('.zip')):
            fname = f"NIC_{year.replace('-', '_')}_{quarter}.zip"
        
        temp_path = os.path.join(DOWNLOAD_ROOT, "temp", fname)
        
        if download_file(download_url, temp_path):
            file_type = "ZIP" if is_zip(temp_path) else "PDF"
            
            if debug:
                st.success(f"   ✅ Downloaded {file_type}")
            
            # Extract and organize if ZIP
            if is_zip(temp_path):
                nl_files = extract_zip_and_organize(temp_path, year, quarter, debug=debug)
                
                if nl_files:
                    # Create organized folder: NIC_Year_Quarter
                    organized_folder = f"NIC_{year.replace('-', '_')}_{quarter}"
                    organized_path = os.path.join(DOWNLOAD_ROOT, organized_folder)
                    os.makedirs(organized_path, exist_ok=True)
                    
                    if debug:
                        st.write(f"   📁 Organizing {len(nl_files)} NL files")
                    
                    downloaded_by_quarter[quarter] = {}
                    
                    # Copy and rename each NL file
                    for nl_num, nl_data in nl_files.items():
                        src_path = nl_data['original_path']
                        
                        # Create new filename: NL_(Number)_Year_Quarter_CompanyName.pdf
                        new_filename = f"NL_{nl_num}_{year.replace('-', '_')}_{quarter}_NIC.pdf"
                        dst_path = os.path.join(organized_path, new_filename)
                        
                        # Copy file
                        shutil.copy2(src_path, dst_path)
                        
                        if nl_num not in downloaded_by_quarter[quarter]:
                            downloaded_by_quarter[quarter][nl_num] = []
                        
                        downloaded_by_quarter[quarter][nl_num].append(dst_path)
                        
                        if debug:
                            st.write(f"      ✅ NL-{nl_num} → {new_filename}")
                    
                    # Clean up temp extraction directory
                    extract_dir = os.path.join(os.path.dirname(temp_path), "temp_extract")
                    if os.path.exists(extract_dir):
                        shutil.rmtree(extract_dir)
                    
                    if debug:
                        st.success(f"   ✅ Organized {len(nl_files)} NL files for {quarter}")
                else:
                    if debug:
                        st.warning(f"   ⚠️ No NL files found in ZIP")
            else:
                # Regular PDF - just copy it
                organized_folder = f"NIC_{year.replace('-', '_')}_{quarter}"
                organized_path = os.path.join(DOWNLOAD_ROOT, organized_folder)
                os.makedirs(organized_path, exist_ok=True)
                
                dst_path = os.path.join(organized_path, fname)
                shutil.copy2(temp_path, dst_path)
                
                downloaded_by_quarter[quarter] = {"single_pdf": [dst_path]}
                
                if debug:
                    st.success(f"   ✅ Saved PDF: {fname}")
        else:
            if debug:
                st.error(f"   ❌ Download failed for {quarter}")
    
    # Clean up temp directory
    temp_dir = os.path.join(DOWNLOAD_ROOT, "temp")
    if os.path.exists(temp_dir):
        shutil.rmtree(temp_dir)
    
    # Summary
    total_files = sum(
        sum(len(files) for files in quarter_data.values())
        for quarter_data in downloaded_by_quarter.values()
    )
    
    if debug:
        st.write(f"\n{'='*60}")
        st.success(f"✅ BATCH DOWNLOAD COMPLETE")
        st.write(f"    Total Quarters: {len(downloaded_by_quarter)}")
        st.write(f"    Total Files: {total_files}")
        st.write(f"{'='*60}")
    
    return downloaded_by_quarter


# ENTRY POINT FOR PROGRAMMATIC USE
def run(year: str, quarters: list[str]) -> list[str]:
    return fetch_and_download(year, quarters)


# STREAMLIT UI
st.set_page_config(
    page_title="National Insurance Company NL Downloader",
    layout="wide"
)

st.title("📄 National Insurance Company NL Downloader")
st.subheader("Enhanced with ZIP Extraction & Smart Naming")

st.success("✅ System ready - Downloads and organizes NL files from ZIP archives")

# Sidebar for configuration
with st.sidebar:
    st.header("⚙️ Configuration")
    
    tenures = [
        "2025-26", "2024-25", "2023-24", "2022-23", 
        "2021-22", "2020-21", "2019-20", "2018-19"
    ]
    
    year = st.selectbox("📅 Select Financial Year", tenures)
    quarters = st.multiselect("📊 Select Quarter(s)", ["Q1", "Q2", "Q3", "Q4"])
    
    debug_mode = st.checkbox("🐛 Debug Mode", value=True, help="Show detailed logs")

# Main content area
st.markdown("---")

col1, col2 = st.columns([1, 1])

with col1:
    st.markdown("### 🔍 Step 1: Discover Available Downloads")
    if st.button("🔍 Fetch Available Downloads", type="primary", use_container_width=True):
        if not quarters:
            st.warning("⚠️ Please select at least one quarter")
        else:
            with st.spinner("🔄 Fetching download links..."):
                nl_metadata = get_nl_metadata(year, quarters, debug=debug_mode)
                
                # Store in session state
                st.session_state.nl_metadata = nl_metadata
                st.session_state.year = year
                st.session_state.quarters = quarters

with col2:
    st.markdown("### 📥 Step 2: Download & Extract NLs")
    
    # Check if metadata exists
    if 'nl_metadata' not in st.session_state or not st.session_state.nl_metadata:
        st.info("👈 First, fetch available downloads from Step 1")
    else:
        nl_metadata = st.session_state.nl_metadata
        year = st.session_state.year
        
        st.success(f"✅ Found {len(nl_metadata)} quarter packages")
        
        # Display available quarters
        quarter_list = sorted(nl_metadata.keys())
        
        st.markdown("**Available Quarters:**")
        quarter_display = ", ".join(quarter_list)
        st.info(quarter_display)
        
        if st.button("📥 Download & Extract All", type="primary", use_container_width=True):
            with st.spinner(f"📥 Downloading and extracting NLs..."):
                downloaded_by_quarter = download_nl_batch(
                    nl_metadata,
                    year,
                    selected_quarters=None,
                    debug=debug_mode
                )
                
                # Store results
                st.session_state.downloaded_by_quarter = downloaded_by_quarter

# Display download results
st.markdown("---")

if 'downloaded_by_quarter' in st.session_state and st.session_state.downloaded_by_quarter:
    st.markdown("### ✅ Download Results")
    
    downloaded_by_quarter = st.session_state.downloaded_by_quarter
    total_files = sum(
        sum(len(files) for files in quarter_data.values())
        for quarter_data in downloaded_by_quarter.values()
    )
    
    st.success(f"🎉 Successfully downloaded and organized {total_files} files across {len(downloaded_by_quarter)} quarters")
    
    # Display by quarter
    for quarter in sorted(downloaded_by_quarter.keys()):
        quarter_data = downloaded_by_quarter[quarter]
        total_nls = len(quarter_data)
        
        with st.expander(f"📋 {quarter} ({total_nls} NL forms)", expanded=True):
            for nl_num in sorted(quarter_data.keys(), key=lambda x: int(x) if x.isdigit() else 999):
                files = quarter_data[nl_num]
                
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
                                    key=f"download_{quarter}_{nl_num}_{fname}"
                                )

st.divider()
st.caption("Source: National Insurance Company – Business Performance")