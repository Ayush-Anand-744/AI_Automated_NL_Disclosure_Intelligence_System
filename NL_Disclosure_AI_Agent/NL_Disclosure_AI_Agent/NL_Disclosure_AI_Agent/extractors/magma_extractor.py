import os
import re
import time
import requests
import urllib3
from bs4 import BeautifulSoup
from urllib.parse import urljoin
import streamlit as st
import PyPDF2
import fitz  # PyMuPDF
import shutil
import zipfile
from io import BytesIO

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

BASE_URL = "https://www.magmainsurance.com/public-disclosures"
ROOT = "https://www.magmainsurance.com"

# Default download path - can be changed in sidebar
DEFAULT_DOWNLOAD_ROOT = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\MAGMA_PUBLIC_DISCLOSURES"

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

# ============================================
# NL EXTRACTION FUNCTIONS
# ============================================

def extract_text_from_page(page) -> str:
    """Extract text from a PDF page using PyMuPDF"""
    try:
        return page.get_text()
    except:
        return ""


def extract_top_text(page, lines: int = 12) -> str:
    """Extract only top lines from a page where FORM NL headers usually appear."""
    try:
        blocks = page.get_text("dict").get("blocks", [])
        rows = []
        for block in blocks:
            if "lines" not in block:
                continue
            for line in block["lines"]:
                y = line.get("bbox", [0, 0, 0, 0])[1]
                text = "".join(span.get("text", "") for span in line.get("spans", []))
                text = text.strip()
                if text:
                    rows.append((y, text))

        rows.sort(key=lambda x: x[0])
        top_lines = [t for _, t in rows[:lines]]
        return "\n".join(top_lines)
    except:
        try:
            return (page.get_text() or "")[:600]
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


def detect_nl_at_page_top(page) -> str | None:
    """Detect NL number from top-of-page FORM NL header only."""
    top_text = extract_top_text(page, lines=12)
    if not top_text or len(top_text.strip()) < 3:
        return None

    patterns = [
        r'\bFORM\s+NL[-\s]*(\d{1,2}[A-Z]?)\b',
        r'\bNL[-\s]*(\d{1,2}[A-Z]?)\b',
    ]

    for pattern in patterns:
        for match in re.finditer(pattern, top_text, flags=re.IGNORECASE):
            candidate = match.group(1).upper()
            m = re.match(r'^(\d{1,2})([A-Z]?)$', candidate)
            if not m:
                continue
            num = int(m.group(1))
            suffix = m.group(2)
            if 1 <= num <= 47:
                return f"{num}{suffix}"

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

def detect_nl_boundaries(pdf_path: str, debug: bool = False) -> dict[str, list[int]]:
    """Strict boundary detection: use top-of-page NL headers and sequential page ranges."""
    nl_pages = {}

    try:
        doc = fitz.open(pdf_path)
        total_pages = len(doc)

        if debug:
            st.write(f"   📄 Analyzing PDF: {total_pages} pages")
            st.write("   🔍 Using strict top-of-page NL boundary detection")

        raw_markers = []  # [(page_idx, nl)]
        for page_num in range(total_pages):
            detected = detect_nl_at_page_top(doc[page_num])
            if detected:
                raw_markers.append((page_num, detected))
                if debug:
                    st.write(f"      🆕 NL-{detected} header at page {page_num + 1}")

        if not raw_markers:
            doc.close()
            if debug:
                st.warning("   ⚠️ No NL headers detected at page tops")
            return {}

        # Keep only change-points to avoid splitting every page when same header repeats.
        change_points = []
        last_nl = None
        for page_idx, nl in raw_markers:
            if nl != last_nl:
                change_points.append((page_idx, nl))
                last_nl = nl

        for i, (start_page, nl_num) in enumerate(change_points):
            end_page = (change_points[i + 1][0] - 1) if i < len(change_points) - 1 else (total_pages - 1)
            if end_page < start_page:
                continue

            page_range = list(range(start_page, end_page + 1))
            nl_pages[nl_num] = page_range

            if debug:
                st.write(f"      ✅ NL-{nl_num}: Pages {start_page + 1}-{end_page + 1} ({len(page_range)} pages)")

        doc.close()

        if debug:
            st.success(f"   ✅ Detected {len(nl_pages)} unique NL forms")

        return nl_pages

    except Exception as e:
        if debug:
            st.error(f"   ❌ Error analyzing PDF: {e}")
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
    debug: bool = False
) -> dict[str, str]:
    """
    Extract individual NL PDFs from consolidated PDF
    Returns: Dict mapping NL numbers to their extracted file paths
    """
    extracted_files = {}
    
    # Create output folder
    output_folder = f"MAGMA_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
    output_path = os.path.join(download_root, output_folder)
    os.makedirs(output_path, exist_ok=True)
    
    if debug:
        st.write(f"   📁 Output folder: {output_folder}")
    
    # Detect NL boundaries
    nl_pages = detect_nl_boundaries(pdf_path, debug=debug)
    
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
        
        for nl_number in sorted(nl_pages.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            pages = sorted(nl_pages[nl_number])
            valid_pages = [p for p in pages if 0 <= p < total_pdf_pages]
            if not valid_pages:
                continue
            
            # Create new PDF for this NL
            pdf_writer = PyPDF2.PdfWriter()
            
            # Add pages
            for page_idx in valid_pages:
                try:
                    pdf_writer.add_page(pdf_reader.pages[page_idx])
                except Exception:
                    continue

            if len(pdf_writer.pages) == 0:
                continue
            
            # Create filename: NL_(Number)_Year_Quarter_CompanyName.pdf
            filename = f"NL_{nl_number}_{year.replace('-', '_')}_{quarter.replace(' ', '_')}_MAGMA.pdf"
            output_file = os.path.join(output_path, filename)
            
            # Write PDF
            with open(output_file, 'wb') as output_pdf:
                pdf_writer.write(output_pdf)
            
            extracted_files[nl_number] = output_file
            
            if debug:
                st.write(f"      ✅ NL-{nl_number} → {filename} ({len(valid_pages)} pages)")
        
        if debug:
            st.success(f"   ✅ Extracted {len(extracted_files)} NL forms")
        
        return extracted_files
        
    except Exception as e:
        if debug:
            st.error(f"   ❌ Error extracting NLs: {e}")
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
# DOWNLOAD FUNCTIONS
# ============================================

def is_pdf(path: str) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except:
        return False

def download_pdf(url: str, out_path: str) -> bool:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    try:
        time.sleep(0.5)
        r = requests.get(url, headers=HEADERS, timeout=60, stream=True, verify=True)
        if r.status_code != 200:
            return False
        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                f.write(chunk)
        return is_pdf(out_path)
    except:
        return False

def fetch_and_download(year: str, quarters: list[str], download_root: str) -> dict:
    """
    Download PDFs and extract NL forms if consolidated
    Returns: dict with 'files' (list of individual PDFs) and 'folders' (list of extracted NL folders)
    """
    downloaded_files = []
    extracted_folders = []

    try:
        session = requests.Session()
        session.headers.update(HEADERS)
        st.info(f"🔍 Fetching data from: {BASE_URL}")
        r = session.get(BASE_URL, timeout=60, verify=True, allow_redirects=True)
        r.raise_for_status()
        st.success("✅ Page loaded successfully!")
    except Exception as e:
        st.error(f"⚠️ Failed to fetch page: {e}")
        return {'files': [], 'folders': []}

    soup = BeautifulSoup(r.text, "html.parser")
    
    # Find the section for the selected year
    year_section_id = f"t_{year}"
    st.write(f"🔍 Looking for section: #{year_section_id}")
    
    # Find all h3 tags (each contains a quarter link)
    all_headings = soup.find_all("h3")
    st.write(f"📄 Found {len(all_headings)} h3 headings total")
    
    # We need to identify which headings belong to our year
    year_div = soup.find("div", id=year_section_id)
    
    if not year_div:
        st.warning(f"⚠️ Could not find year section for {year}")
        return {'files': [], 'folders': []}
    
    # Find all h3 headings within or after this year section
    current_section = year_div
    headings_in_section = []
    
    # Get all h3 elements that come after this year marker
    for elem in year_div.find_all_next():
        if elem.name == "div" and elem.get("id", "").startswith("t_"):
            # Hit the next year section, stop
            break
        if elem.name == "h3":
            headings_in_section.append(elem)
    
    st.write(f"📊 Found {len(headings_in_section)} headings in {year} section")
    
    matched_count = 0
    
    for heading in headings_in_section:
        link = heading.find("a", href=True)
        if not link:
            continue
        
        text = link.get_text(strip=True)
        
        # Check if this matches one of the selected quarters
        quarter_match = None
        for q in quarters:
            if q.lower() in text.lower():
                quarter_match = q
                break
        
        if not quarter_match:
            continue
        
        # Skip annual reports
        if "annual report" in text.lower():
            continue
        
        href = link.get("href", "")
        full_url = urljoin(ROOT, href)
        
        # Extract filename from URL
        fname = full_url.split("/")[-1]
        if not fname.endswith('.pdf'):
            # Create a clean filename
            fname = f"Public_Disclosure_{year}_{quarter_match.replace(' ', '_')}.pdf"
        
        out_path = os.path.join(download_root, year, fname)
        
        matched_count += 1
        st.write(f"📥 Matched: {text}")
        st.caption(f"   URL: {full_url}")
        
        if download_pdf(full_url, out_path):
            st.success(f"   ✅ Downloaded: {fname}")
            
            # Check if it's a consolidated PDF
            st.write(f"   🔍 Checking if consolidated PDF...")
            
            if is_consolidated_pdf(out_path):
                st.info(f"   📄 Detected consolidated PDF with multiple NL forms")
                
                # Extract NL forms
                extracted = extract_nl_from_consolidated_pdf(
                    out_path,
                    year,
                    quarter_match,
                    download_root,
                    debug=True
                )
                
                if extracted:
                    # Get the folder path
                    folder_name = f"MAGMA_{year.replace('-', '_')}_{quarter_match.replace(' ', '_')}"
                    folder_path = os.path.join(download_root, folder_name)
                    
                    extracted_folders.append({
                        'name': folder_name,
                        'path': folder_path,
                        'quarter': quarter_match,
                        'nl_count': len(extracted),
                        'files': extracted
                    })
                    
                    st.success(f"   🎉 Extracted {len(extracted)} NL forms into folder: {folder_name}")
                else:
                    st.warning(f"   ⚠️ Could not extract NL forms, keeping original PDF")
                    downloaded_files.append({
                        'path': out_path,
                        'name': fname,
                        'quarter': quarter_match
                    })
            else:
                st.info(f"   📄 Single PDF (not consolidated)")
                downloaded_files.append({
                    'path': out_path,
                    'name': fname,
                    'quarter': quarter_match
                })
        else:
            st.warning(f"   ⚠️ Failed to download")
    
    if matched_count == 0:
        st.warning(f"⚠️ No matches found for {year} {', '.join(quarters)}")

    return {'files': downloaded_files, 'folders': extracted_folders}

# ============================================
# STREAMLIT UI
# ============================================

st.set_page_config(
    page_title="Magma Insurance Public Disclosure Downloader",
    layout="wide"
)

st.title("📄 Magma Insurance")
st.subheader("Public Disclosure (NL) Downloader with Smart Extraction")

st.markdown("""
✔ Select **Financial Year (Tenure)**  
✔ Select **Quarter(s)**  
✔ **Automatically detects** consolidated PDFs  
✔ **Extracts individual NL forms** from consolidated PDFs  
✔ Downloads as **organized folder** or **single PDF**  
✔ Skips **Annual Reports**
""")

st.info("🆕 **New Feature**: Automatically extracts individual NL forms (NL-1, NL-2, etc.) from consolidated PDFs!")

st.divider()

# Sidebar for configuration
with st.sidebar:
    st.header("⚙️ Configuration")
    
    # Download path configuration
    st.markdown("### 📁 Download Location")
    
    use_custom_path = st.checkbox("Use custom download path", value=False)
    
    if use_custom_path:
        custom_path = st.text_input(
            "Custom download path",
            value=DEFAULT_DOWNLOAD_ROOT,
            help="Specify where to save downloaded files"
        )
        DOWNLOAD_ROOT = custom_path
    else:
        DOWNLOAD_ROOT = DEFAULT_DOWNLOAD_ROOT
    
    st.caption(f"📍 Current: `{DOWNLOAD_ROOT}`")
    
    # Ensure output directory exists
    try:
        os.makedirs(DOWNLOAD_ROOT, exist_ok=True)
        st.success("✅ Download location ready")
    except Exception as e:
        st.error(f"❌ Cannot create download location: {e}")
    
    st.divider()
    
    tenures = [
        "2025-2026", "2024-2025", "2023-2024", "2022-2023", 
        "2021-2022", "2020-2021", "2019-2020", "2018-2019"
    ]
    
    year = st.selectbox("📅 Select Financial Year (Tenure)", tenures)
    
    quarters = st.multiselect(
        "📊 Select Quarter(s)",
        ["1st Quarter", "2nd Quarter", "3rd Quarter", "4th Quarter"]
    )
    
    st.divider()
    
    st.markdown("### 📖 How it works")
    st.markdown("""
    1. Downloads disclosure PDFs
    2. Detects if PDF contains multiple NL forms
    3. Extracts each NL as separate PDF
    4. Organizes in named folders
    5. Provides ZIP download option
    """)

# Main content
col1, col2 = st.columns([2, 1])

with col1:
    if st.button("⬇️ Download Public Disclosure PDF(s)", type="primary", use_container_width=True):
        if not quarters:
            st.warning("⚠️ Please select at least one quarter.")
        else:
            with st.spinner("🔄 Fetching and processing PDFs..."):
                result = fetch_and_download(year, quarters, DOWNLOAD_ROOT)
                st.session_state.result = result
                st.session_state.year = year
                st.session_state.download_root = DOWNLOAD_ROOT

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
        
        # Show download location
        st.info(f"📁 **Files saved to:** `{download_root}`")
        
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
        st.info("💡 Tip: Check the debug output above to see what was found.")

st.divider()
st.caption("Source: Magma Insurance – Public Disclosures | Enhanced with NL Extraction")