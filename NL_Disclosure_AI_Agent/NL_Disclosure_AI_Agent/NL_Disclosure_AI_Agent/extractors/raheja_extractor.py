import os
import re
import time
import traceback
from urllib.parse import urljoin

try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False

from bs4 import BeautifulSoup
import requests

BASE_URL = "https://www.rahejaqbe.com/public-disclosures"
ROOT = "https://www.rahejaqbe.com"
DOWNLOAD_ROOT = "outputs/RAHEJA_PUBLIC_DISCLOSURES"
DEBUG_MESSAGES = []


# --------------------------- helpers ---------------------------
def log_debug(msg: str, use_streamlit: bool = False):
    DEBUG_MESSAGES.append(msg)
    print(msg)
    if use_streamlit:
        import streamlit as st
        st.text(msg)


def setup_selenium_driver():
    if not SELENIUM_AVAILABLE:
        return None

    chrome_options = Options()
    chrome_options.add_argument("--headless")  # stable
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("--window-size=1920,1080")

    chrome_options.add_argument("--disable-blink-features=AutomationControlled")
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option("useAutomationExtension", False)

    try:
        driver = webdriver.Chrome(options=chrome_options)
        driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        return driver
    except Exception as e:
        print(f"⚠️ Could not start Chrome driver: {e}")
        return None


def normalize_fy_display_patterns(year: str):
    """Generate all possible year format patterns for flexibility across different websites."""
    year_clean = year.replace("FY", "").replace("fy", "").strip()
    year_clean = year_clean.replace("—", "-").replace("–", "-")

    m = re.match(r"^\s*(\d{4})\s*-\s*(\d{2,4})\s*$", year_clean)
    if not m:
        # If it doesn't match the expected pattern, return the input as-is
        return [year.strip().lower()]

    y1 = m.group(1)
    y2 = m.group(2)
    y2_full = ("20" + y2) if len(y2) == 2 else y2
    y2_short = y2_full[-2:]

    # Generate extensive patterns for maximum compatibility
    patterns = [
        # With FY prefix (for sites like GoDigit)
        f"FY {y1}-{y2_short}", f"FY {y1}-{y2_full}",
        f"FY {y1} - {y2_short}", f"FY {y1} - {y2_full}",
        f"FY {y1}–{y2_short}", f"FY {y1}–{y2_full}",
        f"FY {y1} – {y2_short}", f"FY {y1} – {y2_full}",
        f"FY{y1}-{y2_short}", f"FY{y1}-{y2_full}",
        # Without FY prefix (for sites like Raheja)
        f"{y1}-{y2_short}", f"{y1}-{y2_full}",
        f"{y1} - {y2_short}", f"{y1} - {y2_full}",
        f"{y1}–{y2_short}", f"{y1}–{y2_full}",
        f"{y1} – {y2_short}", f"{y1} – {y2_full}",
        # With just year numbers and spaces
        f"{y1} {y2_short}", f"{y1} {y2_full}",
        # Original input as-is
        year.strip(),
    ]
    
    return [p.lower() for p in patterns]


def quarter_regex(quarter: str):
    m = re.search(r"[1-4]", quarter)
    if not m:
        return re.compile(r"$^")
    q = m.group()
    return re.compile(rf"\b(quarter\s*{q}|q\s*{q}|q-\s*{q})\b", re.I)


def extract_quarter_number(quarter: str):
    """Extract quarter number from string like 'Quarter 1', 'Q2', etc."""
    m = re.search(r"[1-4]", quarter)
    return int(m.group()) if m else None


def is_pdf(path: str) -> bool:
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-"
    except:
        return False


def download_pdf(url: str, out_path: str, debug: bool, use_streamlit: bool) -> bool:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    try:
        headers = {"User-Agent": "Mozilla/5.0", "Referer": ROOT}
        r = requests.get(url, headers=headers, timeout=60, stream=True, verify=False, allow_redirects=True)
        if r.status_code != 200:
            if debug:
                log_debug(f"  ❌ HTTP {r.status_code} for {url}", use_streamlit)
            return False

        with open(out_path, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)

        ok = is_pdf(out_path)
        if debug:
            log_debug(f"  {'✅' if ok else '❌'} Saved: {os.path.basename(out_path)}", use_streamlit)
        return ok
    except Exception as e:
        if debug:
            log_debug(f"  ❌ Download error: {e}", use_streamlit)
        return False


def extract_pdfs(scope: BeautifulSoup):
    """Extract PDF URLs from anchors + data-* attributes."""
    found = []
    for a in scope.find_all("a", href=True):
        href = (a.get("href") or "").strip()
        text = (a.get_text(strip=True) or "").strip()
        if ".pdf" in href.lower():
            found.append((text, href))

    for tag in scope.find_all(True):
        for attr in ("data-href", "data-url", "data-src"):
            val = tag.get(attr)
            if isinstance(val, str) and ".pdf" in val.lower():
                text = (tag.get_text(strip=True) or "").strip()
                found.append((text, val.strip()))

    # de-dup by href
    uniq = []
    seen = set()
    for t, h in found:
        if h not in seen:
            seen.add(h)
            uniq.append((t, h))
    return uniq


# --------------------------- CORE FIX: strict FY + strict Quarter + NL-only ---------------------------
def fetch_page_with_selenium_and_get_fy_container(url: str, selected_year: str, selected_quarters: list[str], wait_time: int, debug: bool, use_streamlit: bool):
    """
    Clicks selected FY accordion AND quarter accordions, then returns (html, fy_container_id).
    fy_container_id is taken from the FY accordion link fragment (#something).
    """
    driver = setup_selenium_driver()
    if not driver:
        return None, None

    fy_container_id = None

    try:
        if debug:
            log_debug("🌐 Loading page with Selenium...", use_streamlit)

        driver.get(url)
        time.sleep(3)  # Increased wait time for page to fully load
        WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.TAG_NAME, "body")))

        # Generate all possible year patterns
        fy_patterns = normalize_fy_display_patterns(selected_year)
        
        if debug:
            log_debug(f"🔍 Looking for year patterns: {fy_patterns[:5]}...", use_streamlit)

        # Try to find FY accordion - search all clickable elements, not just <a> tags
        fy_link = None
        all_clickable = driver.find_elements(By.XPATH, "//a | //button | //div[@role='button'] | //div[@role='tab']")
        
        for elem in all_clickable:
            try:
                t = (elem.text or "").strip().lower()
                if t and any(p in t for p in fy_patterns):
                    fy_link = elem
                    if debug:
                        log_debug(f"🎯 Found year match: '{elem.text.strip()}'", use_streamlit)
                    break
            except:
                continue

        if debug:
            log_debug(f"🔎 FY accordion for {selected_year}: {'FOUND' if fy_link else 'NOT FOUND'}", use_streamlit)

        if fy_link:
            # Try to get container ID from various attributes
            try:
                href = (fy_link.get_attribute("href") or "")
                if "#" in href:
                    frag = href.split("#")[-1].strip()
                    if frag:
                        fy_container_id = frag
                
                # Also check data-bs-target, aria-controls
                if not fy_container_id:
                    for attr in ['data-bs-target', 'data-target', 'aria-controls']:
                        val = fy_link.get_attribute(attr)
                        if val:
                            fy_container_id = val.lstrip('#')
                            break
            except:
                pass

            # Click the FY accordion
            try:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", fy_link)
                time.sleep(0.5)
                driver.execute_script("arguments[0].click();", fy_link)
                time.sleep(2)  # Wait for accordion to expand
                
                if debug:
                    log_debug(f"✅ Clicked FY accordion", use_streamlit)
            except Exception as e:
                if debug:
                    log_debug(f"⚠️ Error clicking FY accordion: {e}", use_streamlit)

        # NOW CLICK QUARTER ACCORDIONS
        for quarter in selected_quarters:
            qre = quarter_regex(quarter)
            quarter_link = None
            
            # Search all clickable elements for quarter
            all_clickable = driver.find_elements(By.XPATH, "//a | //button | //div[@role='button'] | //div[@role='tab']")
            
            for elem in all_clickable:
                try:
                    t = (elem.text or "").strip()
                    if t and qre.search(t):
                        quarter_link = elem
                        if debug:
                            log_debug(f"🎯 Found quarter match: '{t}'", use_streamlit)
                        break
                except:
                    continue
            
            if quarter_link:
                if debug:
                    log_debug(f"🔎 Clicking quarter accordion: {quarter}", use_streamlit)
                try:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", quarter_link)
                    time.sleep(0.5)
                    driver.execute_script("arguments[0].click();", quarter_link)
                    time.sleep(2)  # Wait for quarter accordion to expand
                except Exception as e:
                    if debug:
                        log_debug(f"  ⚠️ Could not click quarter accordion: {e}", use_streamlit)
            else:
                if debug:
                    log_debug(f"⚠️ Quarter accordion not found: {quarter}", use_streamlit)

        # Additional scrolling to ensure content is loaded
        driver.execute_script("window.scrollBy(0, 1000);")
        time.sleep(1)
        driver.execute_script("window.scrollBy(0, -500);")
        time.sleep(wait_time)

        html = driver.page_source
        if debug:
            log_debug(f"✅ Page loaded, HTML size: {len(html):,} bytes", use_streamlit)
            log_debug(f"🧩 FY container id: {fy_container_id}", use_streamlit)

        driver.quit()
        return html, fy_container_id

    except Exception as e:
        if debug:
            log_debug(f"❌ Selenium error: {e}", use_streamlit)
            log_debug(f"Traceback: {traceback.format_exc()}", use_streamlit)
        try:
            driver.quit()
        except:
            pass
        return None, None


def find_quarter_container_within(fy_scope: BeautifulSoup, quarter: str, debug: bool = False, use_streamlit: bool = False):
    """
    IMPROVED: Within FY scope, find the EXACT quarter container by:
    1. Looking for divs/sections with IDs or classes that match quarter patterns
    2. Finding header-like elements (h2, h3, h4, button, etc.) with quarter text
    3. Ensuring PDFs are WITHIN that container's scope, not from siblings
    """
    qre = quarter_regex(quarter)
    quarter_num = extract_quarter_number(quarter)
    
    if debug:
        log_debug(f"  🔍 Searching for quarter {quarter_num} container...", use_streamlit)

    # Strategy 1: Look for container with ID/class matching quarter
    for tag in fy_scope.find_all(['div', 'section', 'article']):
        tag_id = (tag.get('id') or '').lower()
        tag_class = ' '.join(tag.get('class', [])).lower()
        combined = f"{tag_id} {tag_class}"
        
        if qre.search(combined):
            pdfs = extract_pdfs(tag)
            if pdfs:
                if debug:
                    log_debug(f"  ✅ Found container by ID/class: {tag.name} (id={tag_id[:50]}, class={tag_class[:50]})", use_streamlit)
                return tag, pdfs

    # Strategy 2: Look for header elements (h1-h6, button, div with role=button/tab)
    # that contain quarter text, then get their next sibling container or parent
    header_tags = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'button', 'a']
    
    for tag in fy_scope.find_all(header_tags):
        text = (tag.get_text(" ", strip=True) or "")
        
        # Must match quarter pattern EXACTLY and not contain other quarters
        if not qre.search(text):
            continue
            
        # Verify it's ONLY this quarter (not a heading containing multiple quarters)
        other_quarters = [f"quarter {i}" for i in range(1, 5) if i != quarter_num]
        other_quarters.extend([f"q{i}" for i in range(1, 5) if i != quarter_num])
        other_quarters.extend([f"q-{i}" for i in range(1, 5) if i != quarter_num])
        
        text_lower = text.lower()
        if any(oq in text_lower for oq in other_quarters):
            continue  # This heading mentions multiple quarters, skip it
        
        if debug:
            log_debug(f"  📍 Found quarter header: {tag.name} - '{text[:80]}'", use_streamlit)
        
        # Try to find the associated content container
        # Method 1: If it's a button/link with data-bs-target or href=#something
        target_id = None
        if tag.name in ['button', 'a']:
            for attr in ['data-bs-target', 'data-target', 'aria-controls']:
                target_id = (tag.get(attr, '') or '').lstrip('#')
                if target_id:
                    break
            
            if not target_id and tag.get('href', '').startswith('#'):
                target_id = tag.get('href').lstrip('#')
        
        if target_id:
            target_container = fy_scope.find(id=target_id)
            if target_container:
                pdfs = extract_pdfs(target_container)
                if pdfs:
                    if debug:
                        log_debug(f"  ✅ Found container via target ID: {target_id}", use_streamlit)
                    return target_container, pdfs
        
        # Method 2: Look at next siblings
        next_sib = tag.find_next_sibling()
        for _ in range(3):  # Check up to 3 next siblings
            if next_sib and next_sib.name in ['div', 'section', 'article']:
                pdfs = extract_pdfs(next_sib)
                if pdfs:
                    if debug:
                        log_debug(f"  ✅ Found container via next sibling", use_streamlit)
                    return next_sib, pdfs
            if next_sib:
                next_sib = next_sib.find_next_sibling()
            else:
                break
        
        # Method 3: Look at parent's next sibling (for nested headers)
        if tag.parent:
            parent_next = tag.parent.find_next_sibling()
            if parent_next and parent_next.name in ['div', 'section', 'article']:
                pdfs = extract_pdfs(parent_next)
                if pdfs:
                    if debug:
                        log_debug(f"  ✅ Found container via parent's next sibling", use_streamlit)
                    return parent_next, pdfs

    # Strategy 3: Fallback - find any container with quarter text and PDFs inside
    # But be more strict - the container itself should have quarter in its text
    for tag in fy_scope.find_all(['div', 'section']):
        # Get immediate text (not nested deep)
        immediate_text = ''.join([str(s) for s in tag.contents if isinstance(s, str)])
        if not immediate_text.strip():
            # Try getting text from direct children headers
            for child in tag.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6'], recursive=False):
                immediate_text += child.get_text(" ", strip=True)
        
        if qre.search(immediate_text):
            pdfs = extract_pdfs(tag)
            if pdfs:
                if debug:
                    log_debug(f"  ✅ Found container via fallback search", use_streamlit)
                return tag, pdfs

    if debug:
        log_debug(f"  ❌ No container found for {quarter}", use_streamlit)
    
    return None, []


def filter_only_nl_forms(pdfs):
    """
    Keep ONLY NL-1..NL-46 files based on text or href.
    """
    nl_re = re.compile(r"\bnl\s*[-_ ]?\s*(\d{1,2})\b", re.I)
    keep = []
    for text, href in pdfs:
        combined = f"{text} {href}".lower()
        m = nl_re.search(combined)
        if not m:
            continue
        n = int(m.group(1))
        if 1 <= n <= 46:
            keep.append((text, href, n))

    # De-dupe by NL number (prefer first occurrence)
    best = {}
    for text, href, n in keep:
        if n not in best:
            best[n] = (text, href, n)

    # Return sorted NL-1..NL-46 that exist
    return [best[n] for n in sorted(best.keys())]


def fetch_and_download(year: str, quarters: list[str], debug: bool = False, use_streamlit: bool = False, use_selenium: bool = True) -> list[str]:
    downloaded = []
    global DEBUG_MESSAGES
    DEBUG_MESSAGES = []

    if debug:
        log_debug(f"\n🔍 Searching for: Year={year}, Quarters={quarters}", use_streamlit)
        log_debug(f"🤖 Selenium: {use_selenium and SELENIUM_AVAILABLE}", use_streamlit)

    html = None
    fy_container_id = None

    if use_selenium and SELENIUM_AVAILABLE:
        html, fy_container_id = fetch_page_with_selenium_and_get_fy_container(
            BASE_URL, year, quarters, wait_time=5, debug=debug, use_streamlit=use_streamlit
        )

    if not html:
        if debug:
            log_debug("📡 Falling back to requests...", use_streamlit)
        r = requests.get(BASE_URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=60, verify=False)
        r.raise_for_status()
        html = r.text

    os.makedirs(DOWNLOAD_ROOT, exist_ok=True)
    with open(os.path.join(DOWNLOAD_ROOT, "debug_page.html"), "w", encoding="utf-8") as f:
        f.write(html)

    soup = BeautifulSoup(html, "html.parser")

    # ------------------ HARD FY SCOPE ------------------
    fy_scope = None
    
    # Try to find FY container by ID
    if fy_container_id:
        fy_scope = soup.find(id=fy_container_id) or soup.find(id=re.compile(re.escape(fy_container_id), re.I))
    
    # If not found by ID, try finding by year patterns in the HTML
    if not fy_scope:
        if debug:
            log_debug("🔍 Trying to find FY scope by content search...", use_streamlit)
        
        fy_patterns = normalize_fy_display_patterns(year)
        
        # Look for containers that might hold the year's data
        for container in soup.find_all(['div', 'section', 'article']):
            container_text = container.get_text(" ", strip=True).lower()
            container_id = (container.get('id') or '').lower()
            container_class = ' '.join(container.get('class', [])).lower()
            
            # Check if year pattern matches
            for pattern in fy_patterns:
                if pattern in container_text or pattern in container_id or pattern in container_class:
                    # Verify this container has PDFs
                    if extract_pdfs(container):
                        fy_scope = container
                        if debug:
                            log_debug(f"✅ Found FY scope by pattern match: {pattern}", use_streamlit)
                        break
            
            if fy_scope:
                break

    if debug:
        log_debug(f"🧩 FY scoped container: {'YES' if fy_scope else 'NO'}", use_streamlit)

    if not fy_scope:
        if debug:
            log_debug("⚠️ Cannot find FY container. Trying whole page as fallback...", use_streamlit)
        # As a last resort, use the whole page but be very strict with quarter filtering
        fy_scope = soup

    # ------------------ Quarter -> NL PDFs ------------------
    all_selected_quarter_nl = []

    for quarter in quarters:
        if debug:
            log_debug(f"\n🧭 Searching quarter container within FY: {quarter}", use_streamlit)

        q_container, pdfs_in_quarter = find_quarter_container_within(fy_scope, quarter, debug=debug, use_streamlit=use_streamlit)

        if debug:
            log_debug(f"📦 Quarter container found: {'YES' if q_container else 'NO'}", use_streamlit)
            log_debug(f"📑 PDFs found in quarter container: {len(pdfs_in_quarter)}", use_streamlit)

        if not pdfs_in_quarter:
            continue

        nl_pdfs = filter_only_nl_forms(pdfs_in_quarter)

        if debug:
            log_debug(f"✅ NL PDFs detected (NL-1..NL-46): {len(nl_pdfs)}", use_streamlit)
            if nl_pdfs:
                for item in nl_pdfs[:10]:
                    log_debug(f"  NL-{item[2]} | {item[1][:100]}", use_streamlit)

        all_selected_quarter_nl.extend(nl_pdfs)

    # De-dupe across quarters by NL number
    nl_map = {}
    for text, href, n in all_selected_quarter_nl:
        if n not in nl_map:
            nl_map[n] = (text, href, n)

    final_list = [nl_map[n] for n in sorted(nl_map.keys())]

    if debug:
        log_debug(f"\n🎯 FINAL NL count after FY+Quarter scoping + NL filter: {len(final_list)}", use_streamlit)

    # If user wants exactly 46, warn when missing
    # (Some quarters might have fewer published; but you asked "46", so we at least enforce upper bound.)
    if len(final_list) > 46:
        final_list = final_list[:46]

    # Download
    for (text, href, n) in final_list:
        if href.startswith("http"):
            full_url = href
        elif href.startswith("/"):
            full_url = ROOT + href
        else:
            full_url = urljoin(ROOT, href)

        fname = href.split("/")[-1].split("?")[0]
        if not fname.lower().endswith(".pdf"):
            safe_year = year.replace("FY", "").strip().replace("-", "_").replace(" ", "")
            safe_q = "_".join([q.replace(" ", "_") for q in quarters])
            fname = f"{safe_year}_{safe_q}_NL-{n}.pdf"

        out_dir = os.path.join(DOWNLOAD_ROOT, year.replace("-", "_").replace(" ", ""), "_".join([q.replace(" ", "_") for q in quarters]))
        out_path = os.path.join(out_dir, fname)

        if debug:
            log_debug(f"⬇️ Downloading NL-{n}: {fname}", use_streamlit)

        if download_pdf(full_url, out_path, debug=debug, use_streamlit=use_streamlit):
            downloaded.append(out_path)

    if debug:
        log_debug(f"\n✅ Downloaded {len(downloaded)} PDFs", use_streamlit)

    return downloaded


# ========================================
# NEW ENHANCED FUNCTIONALITY BELOW
# ========================================

def extract_nl_number(text: str, href: str) -> str:
    """
    Extract NL number from link text or href
    Looks for patterns like: NL-1, NL-2, NL 1, NL1, etc.
    """
    combined = text + " " + href
    
    # Pattern: NL-XX or NL XX or NLXX
    match = re.search(r'\bnl\s*[-_ ]?\s*(\d{1,2})\b', combined, re.IGNORECASE)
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
        log_debug(f"\n🔍 Fetching NL metadata for: Year={year}, Quarters={quarters}", use_streamlit)
    
    # Fetch page HTML
    html = None
    fy_container_id = None
    
    if use_selenium and SELENIUM_AVAILABLE:
        html, fy_container_id = fetch_page_with_selenium_and_get_fy_container(
            BASE_URL, year, quarters, wait_time=5, debug=debug, use_streamlit=use_streamlit
        )
    
    if not html:
        try:
            r = requests.get(BASE_URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=60, verify=False)
            r.raise_for_status()
            html = r.text
        except Exception as e:
            if debug:
                log_debug(f"❌ Failed to fetch: {e}", use_streamlit)
            return {}
    
    soup = BeautifulSoup(html, "html.parser")
    
    # Find FY scope
    fy_scope = None
    if fy_container_id:
        fy_scope = soup.find(id=fy_container_id) or soup.find(id=re.compile(re.escape(fy_container_id), re.I))
    
    if not fy_scope:
        fy_patterns = normalize_fy_display_patterns(year)
        for container in soup.find_all(['div', 'section', 'article']):
            container_text = container.get_text(" ", strip=True).lower()
            container_id = (container.get('id') or '').lower()
            container_class = ' '.join(container.get('class', [])).lower()
            
            for pattern in fy_patterns:
                if pattern in container_text or pattern in container_id or pattern in container_class:
                    if extract_pdfs(container):
                        fy_scope = container
                        break
            
            if fy_scope:
                break
    
    if not fy_scope:
        fy_scope = soup
    
    # Collect NL metadata by quarter
    nl_metadata = {}
    seen_urls = set()  # Prevent duplicates
    
    for quarter in quarters:
        q_container, pdfs_in_quarter = find_quarter_container_within(fy_scope, quarter, debug=debug, use_streamlit=use_streamlit)
        
        if not pdfs_in_quarter:
            continue
        
        nl_pdfs = filter_only_nl_forms(pdfs_in_quarter)
        
        for text, href, nl_num in nl_pdfs:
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
        total_files = sum(len(data['links']) for data in nl_metadata.values())
        log_debug(f"✅ Total unique files: {total_files}", use_streamlit)
        for nl_num in sorted(nl_metadata.keys(), key=lambda x: int(x) if x.isdigit() else 999):
            data = nl_metadata[nl_num]
            log_debug(f"  NL-{nl_num}: {len(data['links'])} files ({data['quarter']})", use_streamlit)
    
    return nl_metadata


def download_nl_batch(nl_metadata: dict, year: str, selected_nls: list[str] = None, debug: bool = False, use_streamlit: bool = False) -> dict:
    """
    Download NLs in batch with proper folder organization and naming
    
    Args:
        nl_metadata: Metadata dictionary from get_nl_metadata()
        year: Financial year (e.g., "2024-2025")
        selected_nls: List of NL numbers to download (None = download all)
        debug: Enable debug logging
        use_streamlit: Enable streamlit logging
    
    Returns:
        dict: {nl_number: [downloaded_file_paths]}
    """
    downloaded_by_nl = {}
    
    # Clean year
    year_clean = year.replace("FY", "").replace("fy", "").strip()
    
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
        
        # Create folder: Raheja_Year_Quarter
        folder_name = f"Raheja_{year_clean.replace('-', '_').replace(' ', '')}_{quarter.replace(' ', '')}"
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
            filename = f"NL_{nl_num}_{year_clean.replace('-', '_').replace(' ', '')}_{quarter.replace(' ', '')}_Raheja"
            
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


# --------------------------- Streamlit UI ---------------------------
def ui():
    import streamlit as st
    try:
        st.set_page_config(page_title="Raheja NL Downloader", layout="wide")
        st.title("📄 Raheja NL Public Disclosure Downloader")
        st.subheader("Enhanced with Batch Download & Smart Naming")

        if not SELENIUM_AVAILABLE:
            st.error("⚠️ Selenium not installed!")
            st.code("pip install selenium", language="bash")
            return
        
        st.success("✅ Selenium is available")

        # Sidebar for configuration
        with st.sidebar:
            st.header("⚙️ Configuration")
            
            years = [
                "2025-2026", "2024-2025", "2023-2024", "2022-2023",
                "2021-2022", "2020-2021", "2019-2020", "2018-2019",
            ]
            year = st.selectbox("📅 Select Financial Year", years)
            quarters = st.multiselect("📊 Select Quarter(s)", ["Quarter 1", "Quarter 2", "Quarter 3", "Quarter 4"])
            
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

    except Exception as e:
        st.error("❌ App crashed. Here's the real error:")
        st.code(str(e))
        st.code(traceback.format_exc())


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1:
        # CLI mode
        if len(sys.argv) < 3:
            print("Usage: python script.py <year> <quarters>")
            print("Example: python script.py 2024-2025 Quarter1,Quarter2,Quarter3")
            sys.exit(1)
        
        year = sys.argv[1]
        quarters = sys.argv[2].split(",")
        
        print(f"\n{'='*60}")
        print(f"Raheja Scraper - Enhanced CLI Mode")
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