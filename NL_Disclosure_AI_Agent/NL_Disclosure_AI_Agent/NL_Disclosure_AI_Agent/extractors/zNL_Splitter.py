import os
import re
import time
import zipfile
from io import BytesIO

import fitz          # PyMuPDF
import PyPDF2
import streamlit as st
import streamlit.components.v1 as components
import base64

try:
    from PyPDF2.errors import DependencyError
except Exception:
    class DependencyError(Exception):
        pass

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────

MIN_NL       = 1
MAX_NL       = 47
CRITICAL_NLS = [22, 28, 38, 40, 45]   # must be present in every disclosure PDF

# Content signatures used to rescue NLs that lack a clear header
_SIGNATURES = {
    22: ['equity', 'shareholding', 'pattern', 'promoter'],
    28: ['management', 'expenses', 'operating'],
    38: ['related party', 'transactions', 'rpt'],
    40: ['investment', 'schedule', 'portfolio'],
    45: ['policy', 'complaints', 'grievances'],
}

# ─────────────────────────────────────────────────────────────────────────────
# PDF TEXT HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _page_full_text(page) -> str:
    try:
        return page.get_text()
    except Exception:
        return ""


def _page_top_text(page, lines: int = 15) -> str:
    """Return the first `lines` text rows of a page, sorted by vertical position."""
    try:
        rows = []
        for block in page.get_text("dict")["blocks"]:
            for ln in block.get("lines", []):
                y   = ln["bbox"][1]
                txt = "".join(sp["text"] for sp in ln["spans"]).strip()
                if txt:
                    rows.append((y, txt))
        rows.sort(key=lambda x: x[0])
        return "\n".join(t for _, t in rows[:lines])
    except Exception:
        try:
            return page.get_text()[:800]
        except Exception:
            return ""


# ─────────────────────────────────────────────────────────────────────────────
# NL HEADER DETECTION
# ─────────────────────────────────────────────────────────────────────────────

_NL_PATTERNS = [
    r'FORM\s+NL[-\s]*(\d+)',
    r'FORM\s+NL[-\s]*(\d+[A-Z]?)',
    r'Form\s+NL[-\s]*(\d+)',
    r'FORM\s+NL[-\s]*(\d+)-?[A-Z]{0,2}',
]


def _nls_on_page(page) -> list:
    """
    Return sorted list of NL numbers found in the top of a page.
    Only counts the first occurrence of each NL number (no duplicates).
    """
    top = _page_top_text(page, lines=15)
    if not top or len(top.strip()) < 3:
        return []

    found = []
    for pat in _NL_PATTERNS:
        for m in re.finditer(pat, top, re.IGNORECASE):
            nm = re.match(r'(\d+)', m.group(1))
            if not nm:
                continue
            n = int(nm.group(1))
            if MIN_NL <= n <= MAX_NL:
                # Reject if preceded by "page", "pg", "p." (it's a page-number ref)
                ctx = top[max(0, m.start() - 30): m.start()].lower()
                if not any(w in ctx for w in ['page', 'pg', 'p.']):
                    if n not in found:
                        found.append(n)
    return sorted(found)


def _fuzzy_match(text: str, nl_num: int) -> int:
    """Return keyword-match score for content-based rescue of a critical NL."""
    if nl_num not in _SIGNATURES:
        return 0
    tl = text.lower()
    return sum(1 for kw in _SIGNATURES[nl_num] if kw in tl)


# ─────────────────────────────────────────────────────────────────────────────
# CORE SPLITTING LOGIC  (3-pass algorithm)
# ─────────────────────────────────────────────────────────────────────────────

def detect_nl_pages(doc, progress_cb=None) -> dict:
    """
    Analyse a PyMuPDF document and return a mapping  {nl_number: [page_indices]}.

    Pass 1 — scan every page for FORM NL-X headers, keeping only the FIRST
              occurrence of each NL number so there are no duplicates.
    Pass 2 — assign consecutive page ranges: each NL owns pages from its first
              page up to (but not including) the next NL's first page.
    Pass 3 — fuzzy-rescue any critical NLs still missing by content keywords.
    """
    total        = len(doc)
    page_texts   = {}
    page_nl_map  = {}        # page_idx -> [nl_nums newly seen on this page]
    nl_first_seen = {}       # nl_num   -> page_idx of first occurrence

    # ── PASS 1 ───────────────────────────────────────────────────────────────
    for pn in range(total):
        if progress_cb:
            progress_cb(pn / total * 0.6)          # 0 – 60 % of progress bar
        pg              = doc[pn]
        page_texts[pn]  = _page_full_text(pg)
        detected        = _nls_on_page(pg)
        new_nls         = []
        for n in detected:
            if n not in nl_first_seen:
                nl_first_seen[n] = pn
                new_nls.append(n)
        if new_nls:
            page_nl_map[pn] = new_nls

    # ── PASS 2 ───────────────────────────────────────────────────────────────
    nl_pages = {}
    nl_starts = sorted(
        [(pn, n) for pn, nls in page_nl_map.items() for n in nls],
        key=lambda x: (x[0], x[1])
    )

    for i, (sp, n) in enumerate(nl_starts):
        if i < len(nl_starts) - 1:
            nsp = nl_starts[i + 1][0]
            # Multi-header on same page → each NL gets only that one page
            ep  = sp if nsp == sp else nsp - 1
        else:
            ep = total - 1
        nl_pages[n] = list(range(sp, ep + 1))

    # ── PASS 3: rescue missing critical NLs ──────────────────────────────────
    missing_critical = [n for n in CRITICAL_NLS if n not in nl_pages]
    assigned_pages   = {p for pages in nl_pages.values() for p in pages}

    for mn in missing_critical:
        best_p, best_s = None, 0
        for pn, text in page_texts.items():
            if pn in assigned_pages:
                continue
            s = _fuzzy_match(text, mn)
            if s >= 2 and s > best_s:
                best_s, best_p = s, pn
        if best_p is not None:
            nl_pages[mn]       = [best_p]
            assigned_pages.add(best_p)

    if progress_cb:
        progress_cb(0.65)

    return nl_pages


# ─────────────────────────────────────────────────────────────────────────────
# BUILD IN-MEMORY PDF BYTES FOR ONE NL
# ─────────────────────────────────────────────────────────────────────────────

def build_nl_pdf(source_pdf_bytes: bytes, page_indices: list) -> bytes:
    """
    Extract `page_indices` from `source_pdf_bytes` and return new PDF bytes.

    Primary path: PyPDF2 (kept intact for normal files)
    Fallback path: PyMuPDF only when PyPDF2 fails specifically due to AES /
    missing PyCryptodome dependency.
    """
    if not page_indices:
        return b""

    # ── PRIMARY PATH: keep original PyPDF2 logic ────────────────────────────
    try:
        reader = PyPDF2.PdfReader(BytesIO(source_pdf_bytes))
        writer = PyPDF2.PdfWriter()
        total  = len(reader.pages)

        for pi in sorted(page_indices):
            if 0 <= pi < total:
                try:
                    writer.add_page(reader.pages[pi])
                except Exception:
                    pass

        if len(writer.pages) == 0:
            return b""

        buf = BytesIO()
        writer.write(buf)
        return buf.getvalue()

    except DependencyError as e:
        err_text = str(e).lower()
        if "pycryptodome is required for aes algorithm" not in err_text:
            raise

    except Exception as e:
        err_text = str(e).lower()
        if "pycryptodome is required for aes algorithm" not in err_text and "aes algorithm" not in err_text:
            raise

    # ── FALLBACK PATH: only for AES dependency issue ────────────────────────
    try:
        src_doc = fitz.open(stream=source_pdf_bytes, filetype="pdf")
        out_doc = fitz.open()
        total   = len(src_doc)

        for pi in sorted(page_indices):
            if 0 <= pi < total:
                try:
                    out_doc.insert_pdf(src_doc, from_page=pi, to_page=pi)
                except Exception:
                    pass

        if len(out_doc) == 0:
            src_doc.close()
            out_doc.close()
            return b""

        pdf_bytes = out_doc.tobytes()
        out_doc.close()
        src_doc.close()
        return pdf_bytes

    except Exception as fallback_error:
        raise RuntimeError(
            "Failed to split AES-encrypted PDF. Install PyCryptodome using: "
            "pip install pycryptodome"
        ) from fallback_error


# ─────────────────────────────────────────────────────────────────────────────
# BUILD ZIP OF ALL NL PDFs
# ─────────────────────────────────────────────────────────────────────────────

def build_zip(nl_pdf_map: dict, ctag: str, ytag: str, qtag: str) -> bytes:
    """
    nl_pdf_map: {nl_number (int): pdf_bytes}
    Files inside the ZIP are named:  NL_(01–47)_(Year)_(Quarter)_(Company).pdf
    Returns ZIP bytes.
    """
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for nl_num, pdf_bytes in sorted(nl_pdf_map.items()):
            fname = f"NL_{nl_num:02d}_{ytag}_{qtag}_{ctag}.pdf"
            zf.writestr(fname, pdf_bytes)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# AUTO-EXTRACT DOWNLOAD  (JSZip in the browser)
# ─────────────────────────────────────────────────────────────────────────────

def render_auto_extract_button(zip_bytes: bytes, nl_count: int) -> None:
    """
    Embeds a small HTML+JS component that:
      1. Receives the ZIP as a base64 string
      2. Uses JSZip (CDN) to decompress it in the browser
      3. Triggers one <a download> click per PDF — each file lands directly
         in the user's Downloads folder, unzipped, with the correct name.

    The user sees a single 'Download All PDFs (Auto-Extract)' button.
    """
    zip_b64 = base64.b64encode(zip_bytes).decode()

    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
      <script src="https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js"></script>
      <style>
        body {{ margin: 0; font-family: sans-serif; }}
        #btn {{
          display: block;
          width: 100%;
          padding: 0.6rem 1rem;
          background: #1f77b4;
          color: white;
          border: none;
          border-radius: 6px;
          font-size: 1rem;
          cursor: pointer;
          font-weight: 600;
          letter-spacing: 0.02em;
        }}
        #btn:hover {{ background: #155a8a; }}
        #btn:disabled {{ background: #888; cursor: not-allowed; }}
        #status {{ margin-top: 8px; font-size: 0.85rem; color: #444; text-align: center; }}
      </style>
    </head>
    <body>
      <button id="btn" onclick="extractAndDownload()">
        ⬇️ &nbsp;Download All {nl_count} PDFs — Auto-Extract to Downloads
      </button>
      <div id="status"></div>

      <script>
        const ZIP_B64 = "{zip_b64}";

        async function extractAndDownload() {{
          const btn    = document.getElementById("btn");
          const status = document.getElementById("status");
          btn.disabled = true;
          btn.textContent = "⏳  Extracting…";

          try {{
            // Decode base64 → Uint8Array
            const binary = atob(ZIP_B64);
            const bytes  = new Uint8Array(binary.length);
            for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);

            const zip   = await JSZip.loadAsync(bytes);
            const files = Object.keys(zip.files).filter(n => !zip.files[n].dir);

            status.textContent = `Downloading ${{files.length}} files…`;

            for (let i = 0; i < files.length; i++) {{
              const name    = files[i];
              const content = await zip.files[name].async("blob");
              const url     = URL.createObjectURL(content);
              const a       = document.createElement("a");
              a.href        = url;
              a.download    = name;
              document.body.appendChild(a);
              a.click();
              document.body.removeChild(a);
              // Small delay between downloads so the browser doesn't block them
              await new Promise(r => setTimeout(r, 350));
              URL.revokeObjectURL(url);
              status.textContent = `Downloaded ${{i + 1}} / ${{files.length}} — ${{name}}`;
            }}

            btn.textContent = `✅  All ${{files.length}} PDFs downloaded!`;
            status.textContent = "Check your Downloads folder — each PDF is already extracted.";
          }} catch (err) {{
            btn.disabled    = false;
            btn.textContent = "⬇️  Download All PDFs — Auto-Extract to Downloads";
            status.textContent = "❌ Error: " + err.message;
            console.error(err);
          }}
        }}
      </script>
    </body>
    </html>
    """
    components.html(html, height=100)


# ─────────────────────────────────────────────────────────────────────────────
# QUALITY BADGE
# ─────────────────────────────────────────────────────────────────────────────

def _quality_badge(nl_count: int, critical_missing: list) -> tuple:
    if 46 <= nl_count <= 47 and not critical_missing:
        return "✅", "PERFECT", "success"
    elif critical_missing:
        return "🔴", f"Missing critical NLs: {critical_missing}", "error"
    elif nl_count < 46:
        return "⚠️", f"Only {nl_count} NLs detected (expected 46-47)", "warning"
    else:
        return "⚠️", f"{nl_count} NLs (expected 46-47)", "warning"


# ─────────────────────────────────────────────────────────────────────────────
# STREAMLIT  UI
# ─────────────────────────────────────────────────────────────────────────────

def main():
    st.set_page_config(
        page_title="NL PDF Splitter",
        page_icon="📄",
        layout="wide",
    )

    # ── Header ────────────────────────────────────────────────────────────────
    st.title("📄 NL Disclosure PDF Splitter")
    st.markdown(
        "Upload a **consolidated public-disclosure PDF** and get back "
        "**individual NL PDFs** (NL-1 through NL-47) — one file per form."
    )

    st.divider()

    # ── Sidebar: settings & legend ────────────────────────────────────────────
    with st.sidebar:
        st.header("⚙️ Settings")

        company_tag = st.text_input(
            "Company tag (used in filenames)",
            value="COMPANY",
            help="e.g. GCI, CHOLA, STAR_HEALTH — appears in every output filename.",
        )
        year_tag = st.text_input(
            "Financial Year",
            value="2025-2026",
            help="e.g. 2025-2026",
        )
        quarter_tag = st.text_input(
            "Quarter",
            value="Q3",
            help="e.g. Q1, Q2, Q3, Q4",
        )

        st.divider()
        st.markdown("### 📋 How it works")
        st.markdown(
            """
**Pass 1** — Scans the top of every page for `FORM NL-XX` headers.  
First occurrence of each NL wins; repeats are ignored → **no duplicates**.

**Pass 2** — Each NL gets all pages from its header until the next NL starts.  
If two NLs share a page, each gets only that page.

**Pass 3** — Keyword rescue for critical NLs (22, 28, 38, 40, 45) that  
occasionally lack a clear header.
            """
        )

        st.divider()
        st.markdown("### 🏷️ Output filename format")
        st.code(f"NL_01 … NL_47_{year_tag}_{quarter_tag}_{company_tag}.pdf")

        st.divider()
        st.markdown("### 🎯 Quality targets")
        st.info("46–47 NL files per quarter")
        st.warning(f"Critical NLs: {', '.join(map(str, CRITICAL_NLS))}")

    # ── Upload ────────────────────────────────────────────────────────────────
    uploaded = st.file_uploader(
        "Drop your consolidated PDF here",
        type=["pdf"],
        help="The file should contain all NL forms (NL-1 to NL-47) in one PDF.",
    )

    if not uploaded:
        st.info("👆 Upload a consolidated NL disclosure PDF to get started.")
        st.stop()

    # Read once into memory — we use it in two places (fitz + PyPDF2)
    pdf_bytes = uploaded.read()

    st.success(f"✅ Loaded **{uploaded.name}** ({len(pdf_bytes) / 1024:.0f} KB)")

    # ── Run detection ─────────────────────────────────────────────────────────
    if st.button("🔍 Detect & Split NL Forms", type="primary", use_container_width=True):

        progress = st.progress(0.0, text="Scanning PDF pages…")

        try:
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        except Exception as e:
            st.error(f"❌ Could not open PDF: {e}")
            st.stop()

        nl_page_map = detect_nl_pages(doc, progress_cb=lambda v: progress.progress(v))
        doc.close()

        if not nl_page_map:
            progress.empty()
            st.error(
                "❌ No `FORM NL-XX` headers found in this PDF.  \n"
                "Make sure the file is a standard IRDAI public-disclosure PDF."
            )
            st.stop()

        # Build all NL PDFs in memory
        progress.progress(0.7, text="Building individual NL PDFs…")
        nl_pdf_map   = {}
        nl_nums_found = sorted(nl_page_map.keys())

        for idx, nl_num in enumerate(nl_nums_found):
            progress.progress(0.7 + 0.25 * idx / len(nl_nums_found),
                              text=f"Building NL-{nl_num}…")
            pages  = nl_page_map[nl_num]
            pdf_b  = build_nl_pdf(pdf_bytes, pages)
            if pdf_b:
                nl_pdf_map[nl_num] = pdf_b

        progress.progress(1.0, text="Done!")
        time.sleep(0.4)
        progress.empty()

        # Store in session state so the UI persists after widget interaction
        st.session_state.nl_pdf_map   = nl_pdf_map
        st.session_state.nl_page_map  = nl_page_map
        st.session_state.company_tag  = company_tag
        st.session_state.year_tag     = year_tag
        st.session_state.quarter_tag  = quarter_tag
        st.session_state.source_name  = uploaded.name

    # ── Results ───────────────────────────────────────────────────────────────
    if "nl_pdf_map" not in st.session_state:
        st.stop()

    nl_pdf_map  = st.session_state.nl_pdf_map
    nl_page_map = st.session_state.nl_page_map
    ctag        = st.session_state.company_tag
    ytag        = st.session_state.year_tag
    qtag        = st.session_state.quarter_tag

    nl_nums          = sorted(nl_pdf_map.keys())
    nl_count         = len(nl_nums)
    critical_found   = [n for n in CRITICAL_NLS if n in nl_nums]
    critical_missing = [n for n in CRITICAL_NLS if n not in nl_nums]
    icon, status_txt, status_type = _quality_badge(nl_count, critical_missing)

    st.divider()

    # ── Quality summary ───────────────────────────────────────────────────────
    st.subheader(f"{icon} Results — {nl_count} NL forms detected")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("NL Forms Found",     nl_count)
    c2.metric("Expected",           "46–47")
    c3.metric("Critical NLs Found", f"{len(critical_found)}/{len(CRITICAL_NLS)}")
    c4.metric("Source File",        st.session_state.source_name[:28])

    if status_type == "success":
        st.success(f"✅ {status_txt}")
    elif status_type == "error":
        st.error(f"🔴 {status_txt}")
    else:
        st.warning(f"⚠️ {status_txt}")

    if critical_found:
        st.success(f"✅ Critical NLs found: {critical_found}")
    if critical_missing:
        st.error(f"🔴 Critical NLs MISSING: {critical_missing}")

    st.divider()

    # ── Bulk download — Auto-Extract (JSZip) ──────────────────────────────────
    st.subheader("📦 Download All PDFs — Auto-Extract to Downloads Folder")
    st.caption(
        "Click the button below. JSZip unpacks the archive inside your browser "
        "and saves each PDF individually — **no manual unzipping needed**."
    )

    zip_bytes = build_zip(nl_pdf_map, ctag, ytag, qtag)

    # ① Auto-extract button (JS-powered, files land unzipped in Downloads)
    render_auto_extract_button(zip_bytes, nl_count)

    # ② Fallback: plain ZIP download (for users who prefer it)
    st.markdown(" ")
    with st.expander("🗜️ Prefer a ZIP file instead? (manual unzip required)"):
        zip_name = f"NL_Forms_{ytag}_{qtag}_{ctag}.zip"
        st.download_button(
            label=f"⬇️  Download ZIP  ({len(zip_bytes)//1024} KB)",
            data=zip_bytes,
            file_name=zip_name,
            mime="application/zip",
            use_container_width=True,
        )

    st.divider()

    # ── Individual file table ─────────────────────────────────────────────────
    st.subheader("📄 Download Individual NL Files")

    # Show critical NLs first, then the rest
    priority = [n for n in nl_nums if n in CRITICAL_NLS]
    rest     = [n for n in nl_nums if n not in CRITICAL_NLS]

    for group_label, group in [("🎯 Critical NLs", priority), ("📄 All NLs", rest)]:
        if not group:
            continue
        with st.expander(group_label, expanded=(group_label.startswith("🎯"))):
            for nl_num in group:
                pdf_b   = nl_pdf_map[nl_num]
                pages   = nl_page_map[nl_num]
                # ✅ Correct naming format: NL_(Number)_(Year)_(Quarter)_(Company).pdf
                fname   = f"NL_{nl_num:02d}_{ytag}_{qtag}_{ctag}.pdf"
                size_kb = len(pdf_b) / 1024

                ca, cb, cc, cd = st.columns([2, 1, 1, 1])
                with ca:
                    marker = "🎯" if nl_num in CRITICAL_NLS else "📄"
                    st.markdown(f"{marker} **NL-{nl_num}**  `{fname}`")
                with cb:
                    st.caption(f"{len(pages)} page{'s' if len(pages) != 1 else ''}")
                with cc:
                    st.caption(f"{size_kb:.1f} KB")
                with cd:
                    st.download_button(
                        label="⬇️",
                        data=pdf_b,
                        file_name=fname,
                        mime="application/pdf",
                        key=f"dl_nl_{nl_num}",
                    )

    st.divider()

    # ── Missing NLs summary ───────────────────────────────────────────────────
    if nl_count < 47:
        all_expected = list(range(MIN_NL, MAX_NL + 1))
        missing_all  = [n for n in all_expected if n not in nl_nums]
        if missing_all:
            with st.expander(f"ℹ️ {len(missing_all)} NLs not found in this PDF"):
                st.write(
                    "These NL numbers were not detected. They may not be present "
                    "in this quarter's disclosure, or their headers may use a "
                    "non-standard format."
                )
                st.code(", ".join(f"NL-{n}" for n in missing_all))

    # ── Reset button ──────────────────────────────────────────────────────────
    st.divider()
    if st.button("🔄 Clear & Upload Another File", use_container_width=True):
        for key in ["nl_pdf_map", "nl_page_map", "company_tag",
                    "year_tag", "quarter_tag", "source_name"]:
            st.session_state.pop(key, None)
        st.rerun()

    st.caption(
        "NL PDF Splitter — 3-pass detection (header scan + page ranges + keyword rescue)"
    )


if __name__ == "__main__":
    main()