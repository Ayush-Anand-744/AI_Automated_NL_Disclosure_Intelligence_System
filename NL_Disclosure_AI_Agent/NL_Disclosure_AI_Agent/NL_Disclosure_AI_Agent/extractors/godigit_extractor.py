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

BASE_URL = "https://www.godigit.com/financials"
ROOT = "https://www.godigit.com"
DOWNLOAD_ROOT = "outputs/GO_DIGIT_PUBLIC_DISCLOSURES"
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
    """Used only to find the FY accordion link by visible text."""
    year_clean = year.replace("FY", "").replace("fy", "").strip()
    year_clean = year_clean.replace("—", "-").replace("–", "-")

    m = re.match(r"^\s*(\d{4})\s*-\s*(\d{2,4})\s*$", year_clean)
    if not m:
        return [year.strip().lower()]

    y1 = m.group(1)
    y2 = m.group(2)
    y2_full = ("20" + y2) if len(y2) == 2 else y2
    y2_short = y2_full[-2:]

    return [p.lower() for p in [
        f"FY {y1}-{y2_short}", f"FY {y1}-{y2_full}",
        f"FY {y1} - {y2_short}", f"FY {y1} - {y2_full}",
        f"FY {y1}–{y2_short}", f"FY {y1}–{y2_full}",
        f"FY {y1} – {y2_short}", f"FY {y1} – {y2_full}",
    ]]


def quarter_regex(quarter: str):
    m = re.search(r"[1-4]", quarter)
    if not m:
        return re.compile(r"$^")
    q = m.group()
    return re.compile(rf"\b(quarter\s*{q}|q\s*{q})\b", re.I)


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
        time.sleep(2)
        WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.TAG_NAME, "body")))

        # Click FY accordion
        fy_patterns = normalize_fy_display_patterns(selected_year)

        fy_link = None
        for a in driver.find_elements(By.TAG_NAME, "a"):
            t = (a.text or "").strip().lower()
            if t and any(p in t for p in fy_patterns):
                fy_link = a
                break

        if debug:
            log_debug(f"🔎 FY accordion for {selected_year}: {'FOUND' if fy_link else 'NOT FOUND'}", use_streamlit)

        if fy_link:
            href = (fy_link.get_attribute("href") or "")
            if "#" in href:
                frag = href.split("#")[-1].strip()
                if frag:
                    fy_container_id = frag

            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", fy_link)
            time.sleep(0.3)
            driver.execute_script("arguments[0].click();", fy_link)
            time.sleep(1.5)

        # NOW CLICK QUARTER ACCORDIONS
        for quarter in selected_quarters:
            qre = quarter_regex(quarter)
            quarter_link = None
            
            for a in driver.find_elements(By.TAG_NAME, "a"):
                t = (a.text or "").strip()
                if t and qre.search(t):
                    quarter_link = a
                    break
            
            if quarter_link:
                if debug:
                    log_debug(f"🔎 Clicking quarter accordion: {quarter}", use_streamlit)
                try:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", quarter_link)
                    time.sleep(0.3)
                    driver.execute_script("arguments[0].click();", quarter_link)
                    time.sleep(1.5)
                except Exception as e:
                    if debug:
                        log_debug(f"  ⚠️ Could not click quarter accordion: {e}", use_streamlit)

        driver.execute_script("window.scrollBy(0, 1000);")
        time.sleep(0.8)
        driver.execute_script("window.scrollBy(0, -700);")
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
        
        text_lower = text.lower()
        if any(oq in text_lower for oq in other_quarters):
            continue  # This heading mentions multiple quarters, skip it
        
        if debug:
            log_debug(f"  📍 Found quarter header: {tag.name} - '{text[:80]}'", use_streamlit)
        
        # Try to find the associated content container
        # Method 1: If it's a button/link with data-bs-target or href=#something
        target_id = None
        if tag.name in ['button', 'a']:
            target_id = tag.get('data-bs-target', '').lstrip('#')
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
    if fy_container_id:
        fy_scope = soup.find(id=fy_container_id) or soup.find(id=re.compile(re.escape(fy_container_id), re.I))

    if debug:
        log_debug(f"🧩 FY scoped container: {'YES' if fy_scope else 'NO'}", use_streamlit)

    if not fy_scope:
        # If FY scope fails, STOP. Because otherwise you'll download random years again.
        if debug:
            log_debug("❌ Cannot scope to FY container. Refusing to scan whole page (prevents random-year downloads).", use_streamlit)
        return []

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


# --------------------------- Streamlit UI ---------------------------
def ui():
    import streamlit as st
    try:
        st.set_page_config(page_title="GoDigit NL Downloader", layout="centered")
        st.title("📄 GoDigit NL Public Disclosure Downloader")
        st.subheader("Downloads ONLY NL-1..NL-46 for selected FY + Quarter")

        years = [
            "FY 2025-2026", "FY 2024-2025", "FY 2023-2024", "FY 2022-2023",
            "FY 2021-2022", "FY 2020-2021", "FY 2019-2020", "FY 2018-2019",
        ]
        year = st.selectbox("Select Financial Year", years)
        quarters = st.multiselect("Select Quarter(s)", ["Quarter 1", "Quarter 2", "Quarter 3", "Quarter 4"])

        use_selenium = st.checkbox("🤖 Use Selenium (recommended)", value=True)
        debug_mode = st.checkbox("🐛 Debug Mode", value=True)

        if st.button("⬇️ Download NL PDFs"):
            if not quarters:
                st.warning("Select at least one quarter.")
                return

            with st.spinner("Scraping..."):
                files = fetch_and_download(year, quarters, debug=debug_mode, use_streamlit=True, use_selenium=use_selenium)

            if DEBUG_MESSAGES:
                with st.expander("🔍 Debug Logs", expanded=True):
                    st.code("\n".join(DEBUG_MESSAGES), language="text")

            if files:
                st.success(f"✅ Downloaded {len(files)} NL PDFs")
                for i, fpath in enumerate(files):
                    fname = os.path.basename(fpath)
                    with open(fpath, "rb") as fh:
                        st.download_button(
                            label=f"📥 {fname}",
                            data=fh.read(),
                            file_name=fname,
                            mime="application/pdf",
                            key=f"dl_{i}",
                        )
            else:
                st.error("⚠️ 0 NL PDFs downloaded.")
                st.info("This script refuses to download random years. Check Debug Logs + debug_page.html in outputs.")

    except Exception as e:
        st.error("❌ App crashed. Here's the real error:")
        st.code(str(e))
        st.code(traceback.format_exc())


if __name__ == "__main__":
    ui()