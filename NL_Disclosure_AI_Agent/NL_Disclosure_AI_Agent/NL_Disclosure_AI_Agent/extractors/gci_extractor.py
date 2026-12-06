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

BASE_URL = "https://www.generalicentralinsurance.com/about-us/financial-information#publicDisclosure"
ROOT = "https://www.generalicentralinsurance.com"

# Default download path - can be changed in sidebar
DEFAULT_DOWNLOAD_ROOT = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\GCI_PUBLIC_DISCLOSURES"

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

# CRITICAL: NL number limits
MIN_NL = 1
MAX_NL = 47

DEBUG_MESSAGES = []

# ============================================
# ULTRA-STRICT NL DETECTION - TOP OF PAGE ONLY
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

def extract_top_text(page, lines: int = 10) -> str:
    """
    Extract ONLY the top portion of the page (first N lines)
    This is where 'FORM NL-X' headers appear
    """
    try:
        # Get text blocks with position info
        blocks = page.get_text("dict")["blocks"]
        
        # Sort by vertical position (y coordinate)
        text_blocks = []
        for block in blocks:
            if "lines" in block:
                for line in block["lines"]:
                    y_pos = line["bbox"][1]  # Top Y coordinate
                    line_text = ""
                    for span in line["spans"]:
                        line_text += span["text"]
                    if line_text.strip():
                        text_blocks.append((y_pos, line_text.strip()))
        
        # Sort by Y position and take top N lines
        text_blocks.sort(key=lambda x: x[0])
        top_lines = [text for _, text in text_blocks[:lines]]
        
        return "\n".join(top_lines)
    except:
        # Fallback: get first 500 characters
        try:
            full_text = page.get_text()
            return full_text[:500]
        except:
            return ""

def detect_nl_at_page_top(page, page_num: int) -> int:
    """
    STRICT detection: Look for "FORM NL-X" ONLY at the TOP of the page
    Returns NL number (int) or None
    """
    # Extract top text (first 10 lines)
    top_text = extract_top_text(page, lines=10)
    
    if not top_text or len(top_text.strip()) < 3:
        return None
    
    # STRICT patterns - must match "FORM NL-X" format exactly
    strict_patterns = [
        r'FORM\s+NL[-\s]*(\d+)',           # FORM NL-1, FORM NL 1
        r'FORM\s+NL[-\s]*(\d+[A-Z]?)',     # FORM NL-9A
        r'Form\s+NL[-\s]*(\d+)',           # Form NL-1
        r'FORM\s+NL[-\s]*(\d+)-?[A-Z]{0,2}',  # FORM NL-2-B-PL
    ]
    
    for pattern in strict_patterns:
        matches = re.finditer(pattern, top_text, re.IGNORECASE)
        for match in matches:
            nl_str = match.group(1)
            
            # Extract numeric part only
            numeric_match = re.match(r'(\d+)', nl_str)
            if numeric_match:
                nl_num = int(numeric_match.group(1))
                
                # Range check
                if MIN_NL <= nl_num <= MAX_NL:
                    # Additional validation: check if this is NOT a page number
                    context_before = top_text[max(0, match.start() - 30):match.start()]
                    if not any(word in context_before.lower() for word in ['page', 'pg', 'p.']):
                        return nl_num
    
    return None

def is_continuation_page(text: str) -> bool:
    """
    Check if page is a continuation (no FORM NL header)
    """
    top_portion = text[:300].lower()
    
    # Should NOT have "FORM NL" at top
    if re.search(r'form\s+nl[-\s]*\d+', top_portion, re.IGNORECASE):
        return False
    
    # Should have continuation indicators
    continuation_indicators = [
        'continued', 'contd', '...continued', 'continuation',
        'total', 'sub-total', 'grand total',
        'particulars', 'description', 'sr. no', 'serial',
        'amount', 'rupees', 'crores', 'lakhs'
    ]
    
    return any(ind in top_portion for ind in continuation_indicators)

def detect_nl_boundaries_strict(pdf_path: str, debug: bool = False, use_streamlit: bool = False):
    """
    ULTRA-STRICT detection: Only trust "FORM NL-X" at page tops
    """
    nl_pages = {}
    
    try:
        doc = fitz.open(pdf_path)
        total_pages = len(doc)
        
        if debug:
            log_debug(f"   📄 Analyzing PDF: {total_pages} pages", use_streamlit)
            log_debug(f"   🔍 Using STRICT top-of-page detection", use_streamlit)
        
        current_nl = None
        page_texts = {}
        
        # PASS 1: Scan all pages for FORM NL headers at tops
        nl_start_pages = {}  # Maps NL number -> first page it appears
        
        for page_num in range(total_pages):
            page = doc[page_num]
            full_text = extract_text_from_page(page)
            page_texts[page_num] = full_text
            
            # Detect NL at top of page
            detected_nl = detect_nl_at_page_top(page, page_num)
            
            if detected_nl:
                if detected_nl not in nl_start_pages:
                    nl_start_pages[detected_nl] = page_num
                    if debug:
                        log_debug(f"      🆕 FORM NL-{detected_nl} detected at page {page_num + 1}", use_streamlit)
        
        if debug:
            log_debug(f"   ✅ PASS 1: Found {len(nl_start_pages)} distinct FORM NL headers", use_streamlit)
            log_debug(f"   📋 NL numbers: {sorted(nl_start_pages.keys())}", use_streamlit)
        
        # PASS 2: Build page ranges for each NL
        nl_list_sorted = sorted(nl_start_pages.items(), key=lambda x: x[1])  # Sort by page number
        
        for i, (nl_num, start_page) in enumerate(nl_list_sorted):
            # Determine end page
            if i < len(nl_list_sorted) - 1:
                # End is one page before next NL starts
                next_nl_start = nl_list_sorted[i + 1][1]
                end_page = next_nl_start - 1
            else:
                # Last NL goes to end of document
                end_page = total_pages - 1
            
            # Assign pages
            pages = list(range(start_page, end_page + 1))
            nl_pages[nl_num] = pages
            
            if debug:
                log_debug(f"      ✅ NL-{nl_num}: pages {start_page + 1}-{end_page + 1} ({len(pages)} pages)", use_streamlit)
        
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
                    log_debug(f"   💡 Missing: Review PDF manually for forms without clear headers", use_streamlit)
                else:
                    log_debug(f"   ⚠️  {len(nl_nums)} NLs (expected 46-47)", use_streamlit)
                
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
    """Check if PDF has multiple NLs (>= threshold)"""
    try:
        nl_pages = detect_nl_boundaries_strict(pdf_path, debug=False)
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
    Extract individual NL PDFs from consolidated PDF using STRICT detection
    Returns: Dict mapping NL numbers to their extracted file paths
    """
    extracted_files = {}
    
    # Create output folder
    output_folder = f"GCI_{year.replace('-', '_')}_{quarter.replace(' ', '_')}"
    output_path = os.path.join(download_root, output_folder)
    
    # Handle permission errors
    try:
        if os.path.exists(output_path):
            # Try to remove and recreate
            try:
                shutil.rmtree(output_path)
            except PermissionError:
                # If can't delete, use alternative folder
                import random
                output_folder = f"GCI_{year.replace('-', '_')}_{quarter.replace(' ', '_')}_{random.randint(1000, 9999)}"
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
    
    # Detect NL boundaries using STRICT detection
    nl_pages = detect_nl_boundaries_strict(pdf_path, debug=debug, use_streamlit=True)
    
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
            
            # Create filename: NL_(Number)_Year_Quarter_CompanyName.pdf
            filename = f"NL_{nl_number}_{year.replace('-', '_')}_{quarter.replace(' ', '_')}_GCI.pdf"
            output_file = os.path.join(output_path, filename)
            
            # Write PDF with retry on permission error
            try:
                with open(output_file, 'wb') as output_pdf:
                    pdf_writer.write(output_pdf)
            except PermissionError:
                # Try alternative filename
                filename = f"NL_{nl_number}_{year.replace('-', '_')}_{quarter.replace(' ', '_')}_GCI_{int(time.time())}.pdf"
                output_file = os.path.join(output_path, filename)
                with open(output_file, 'wb') as output_pdf:
                    pdf_writer.write(output_pdf)
            
            # Verify file was created and is valid
            if os.path.exists(output_file) and os.path.getsize(output_file) > 0:
                extracted_files[str(nl_number)] = output_file
                
                if debug:
                    st.write(f"      ✅ NL-{nl_number} → {filename} ({len(valid_pages)} pages)")
        
        if debug:
            st.success(f"   ✅ Extracted {len(extracted_files)} NL forms")
            
            # Quality check
            nl_nums = sorted([int(k) for k in extracted_files.keys()])
            if nl_nums:
                if len(nl_nums) >= 46 and len(nl_nums) <= 47:
                    st.success(f"   ✅ PERFECT: {len(nl_nums)} NLs!")
                elif len(nl_nums) < 46:
                    st.warning(f"   ⚠️ Only {len(nl_nums)} NLs (expected 46-47)")
                    st.info(f"   💡 Tip: Some forms may not have clear 'FORM NL-X' headers")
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


def normalize_for_match(value: str) -> str:
    """Normalize strings for robust quarter/year matching across text and URLs."""
    if not value:
        return ""
    normalized = value.lower()
    normalized = normalized.replace("-", " ").replace("_", " ").replace("/", " ")
    normalized = normalized.replace("(", " ").replace(")", " ")
    normalized = re.sub(r"\s+", " ", normalized).strip()
    return normalized

def fetch_and_download(year: str, quarters: list[str], download_root: str) -> dict:
    """
    Download PDFs and extract NL forms if consolidated
    Returns: dict with 'files' (list of individual PDFs) and 'folders' (list of extracted NL folders)
    """
    downloaded_files = []
    extracted_folders = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []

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
    
    # Find all links
    all_links = soup.find_all("a", href=True)
    st.write(f"📄 Found {len(all_links)} links total")
    
    matched_count = 0
    seen_urls = set()
    
    # Map quarter names to patterns
    quarter_map = {
        "1st Quarter": ["1st quarter", "first quarter", "q1", "apr jun", "april june"],
        "2nd Quarter": ["2nd quarter", "second quarter", "q2", "jul sep", "july september"],
        "3rd Quarter": ["3rd quarter", "third quarter", "q3", "oct dec", "october december"],
        "4th Quarter": ["4th quarter", "fourth quarter", "q4", "jan mar", "january march"],
    }

    year_variants = {
        year,
        year.replace("-", " "),
        year.replace("-", "_"),
        year.replace("-", ""),
    }
    
    for link in all_links:
        text = link.get_text(strip=True)
        href = link.get("href", "")
        norm_text = normalize_for_match(text)
        norm_href = normalize_for_match(href)
        combined_text = f"{norm_text} {norm_href}".strip()
        
        # Year may appear in either href or visible text with mixed separators.
        if not any(v and (v in href or normalize_for_match(v) in combined_text) for v in year_variants):
            continue
        
        # Check if this matches one of the selected quarters
        quarter_match = None
        for q in quarters:
            variants = quarter_map.get(q, [q])
            if any(normalize_for_match(variant) in combined_text for variant in variants):
                quarter_match = q
                break
        
        if not quarter_match:
            continue
        
        # Make sure it's a PDF link (even when query string exists)
        if '.pdf' not in href.lower():
            continue
        
        full_url = urljoin(ROOT, href)

        # Avoid duplicate downloads from repeated nav/footer links.
        if full_url in seen_urls:
            continue
        seen_urls.add(full_url)
        
        # Extract filename
        fname = full_url.split("/")[-1]
        if not fname.endswith('.pdf'):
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
                
                # Extract NL forms using STRICT detection
                extracted = extract_nl_from_consolidated_pdf(
                    out_path,
                    year,
                    quarter_match,
                    download_root,
                    debug=False
                )
                
                if extracted:
                    # Get the folder path
                    folder_name = f"GCI_{year.replace('-', '_')}_{quarter_match.replace(' ', '_')}"
                    folder_path = os.path.join(download_root, folder_name)
                    
                    extracted_folders.append({
                        'name': folder_name,
                        'path': folder_path,
                        'quarter': quarter_match,
                        'nl_count': len(extracted),
                        'files': extracted
                    })
                    
                    st.success(f"   🎉 Extracted {len(extracted)} NL forms into folder: {folder_name}")
                    
                    # Show quality metrics
                    nl_nums = sorted([int(k) for k in extracted.keys()])
                    if 46 <= len(nl_nums) <= 47:
                        st.success(f"   ✅ PERFECT: {len(nl_nums)} NLs extracted!")
                    elif len(nl_nums) < 46:
                        st.warning(f"   ⚠️ Only {len(nl_nums)} NLs extracted (expected 46-47)")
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
        preview_candidates = []
        for link in all_links:
            text = link.get_text(strip=True)
            href = link.get("href", "")
            combined = f"{normalize_for_match(text)} {normalize_for_match(href)}"
            if '.pdf' in href.lower() and any(normalize_for_match(v) in combined for v in year_variants):
                preview_candidates.append((text or "[no text]", href))
            if len(preview_candidates) >= 5:
                break

        if preview_candidates:
            st.info("ℹ️ Found year-matching PDF candidates (first 5):")
            for t, h in preview_candidates:
                st.caption(f"• {t} -> {h}")

    return {'files': downloaded_files, 'folders': extracted_folders}

# ============================================
# STREAMLIT UI
# ============================================

st.set_page_config(
    page_title="Generali Central Insurance - STRICT NL Extractor",
    layout="wide"
)

st.title("📄 Generali Central Insurance")
st.subheader("STRICT NL Extractor v3.0 - Top-of-Page Detection")

st.markdown("""
### 🎯 v3.0: ULTRA-STRICT Approach

✅ **Top-of-Page Detection** - Only trusts "FORM NL-X" at page tops  
✅ **No False Positives** - Ignores page numbers and body text  
✅ **Sequential Assignment** - Each NL gets pages until next NL starts  
✅ **Permission Handling** - Automatic retry on file locks  
✅ **Clean Separation** - Each NL file contains ONLY its pages  

### 📋 Detection Rules

**Primary Rule**: Must find "FORM NL-(Number)" in top 10 lines  
**Validation**: Cross-check it's not a page number reference  
**Boundaries**: NL ends one page before next NL starts  
**Range**: Only NL 1-47 are valid

### 🔧 Fixes Applied

- ❌ **Fixed**: NL-38 containing NL-21 → Now strict boundary detection  
- ❌ **Fixed**: NL-12 with extra pages → Sequential assignment  
- ❌ **Fixed**: NL-22 containing NL-9A → Top-only detection  
- ❌ **Fixed**: NL-1 with NL-2-B-PL → Proper page ranges  
- ❌ **Fixed**: Permission errors → Auto-retry mechanism
""")

st.success("🎯 **STRICT MODE: Only 'FORM NL-X' headers at page tops!**")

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
    st.info(f"🎯 Target: {MIN_NL}-{MAX_NL} NLs per quarter")
    
    # Ensure output directory exists
    try:
        os.makedirs(DOWNLOAD_ROOT, exist_ok=True)
        st.success("✅ Download location ready")
    except Exception as e:
        st.error(f"❌ Cannot create download location: {e}")
    
    st.divider()
    
    st.markdown("### 📖 Detection Method")
    st.markdown("""
    **Step 1**: Extract top 10 lines of each page  
    **Step 2**: Search for "FORM NL-X" pattern  
    **Step 3**: Validate it's not a page number  
    **Step 4**: Assign pages sequentially  
    **Step 5**: Create individual PDFs
    """)

tenures = [
    "2025-26", "2024-25", "2023-24", "2022-23", 
    "2021-22", "2020-21", "2019-20", "2018-19"
]

col1, col2 = st.columns(2)

with col1:
    year = st.selectbox("📅 Select Financial Year (Tenure)", tenures)

with col2:
    quarters = st.multiselect(
        "📊 Select Quarter(s)",
        ["1st Quarter", "2nd Quarter", "3rd Quarter", "4th Quarter"]
    )

# Main content
col_a, col_b = st.columns([3, 1])

with col_a:
    if st.button("⬇️ Download & Extract (Strict)", type="primary", use_container_width=True):
        if not quarters:
            st.warning("⚠️ Please select at least one quarter.")
        else:
            with st.spinner("🔄 Processing with STRICT top-of-page detection..."):
                result = fetch_and_download(year, quarters, DOWNLOAD_ROOT)
                st.session_state.result = result
                st.session_state.year = year
                st.session_state.download_root = DOWNLOAD_ROOT
            
            # Show debug log if available
            if DEBUG_MESSAGES:
                with st.expander("🔍 Debug Log", expanded=False):
                    st.code("\n".join(DEBUG_MESSAGES))

with col_b:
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
            if total_nls >= 46 and total_nls <= 47:
                st.success("✅ Perfect!")
            elif total_nls > 47:
                st.warning(f"⚠️ {total_nls - 47} extra")
            elif total_nls < 46:
                st.warning(f"⚠️ Missing {46 - total_nls}")
        
        st.divider()
        
        # Display extracted NL folders
        if folders:
            st.subheader("📁 Extracted NL Forms (Folders)")
            st.info("💡 PDFs split using STRICT 'FORM NL-X' header detection")
            
            for folder_info in folders:
                folder_name = folder_info['name']
                folder_path = folder_info['path']
                quarter = folder_info['quarter']
                nl_count = folder_info['nl_count']
                nl_files = folder_info['files']
                
                nl_nums = sorted([int(k) for k in nl_files.keys()])
                
                # Quality indicator
                if 46 <= nl_count <= 47:
                    quality = "✅"
                    status_text = "PERFECT"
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
                    
                    # Quality assessment
                    if 46 <= nl_count <= 47:
                        st.success(f"✅ PERFECT: {nl_count} NLs extracted!")
                    elif nl_count < 46:
                        st.warning(f"⚠️ Only {nl_count} NLs (missing {46 - nl_count})")
                        st.info("💡 Some forms may lack clear 'FORM NL-X' headers. Check original PDF.")
                    else:
                        st.warning(f"⚠️ {nl_count} NLs ({nl_count - 47} extra detected)")
                    
                    st.markdown("---")
                    st.markdown("**Files in folder:**")
                    
                    # List all NL files
                    for nl_num in nl_nums:
                        file_path = nl_files[str(nl_num)]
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
st.caption("Source: Generali Central Insurance – Public Disclosures | STRICT NL Extraction v3.0")