from pathlib import Path
import pdfplumber, re
base = Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3")
files = ["NL_16_2025-2026_Q3_ECGC.pdf", "NL_16_2025-2026_Q3_SHRIRAM.pdf"]
keys = ["advance","other assets","outstanding","agent","foreign","due from","policyholder","unclaimed","recovery","reserve deposit","application money","prepayment","directors","tax","gst","others","without others","total"]
out = []
for fn in files:
    p = base / fn
    out.append(f"===== {fn} =====")
    with pdfplumber.open(p) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            text = page.extract_text() or ""
            lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines() if ln.strip()]
            hit = False
            for ln in lines:
                n = ln.lower()
                if any(k in n for k in keys) and re.search(r"\d", ln):
                    if not hit:
                        out.append(f"-- page {i} --")
                        hit = True
                    out.append(ln)
Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_tmp_ecgc_shriram_lines.txt").write_text("\n".join(out), encoding="utf-8")
print("WROTE", len(out))
