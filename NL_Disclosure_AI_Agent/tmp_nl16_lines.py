import re
from pathlib import Path
import pdfplumber

TARGETS = [
    r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3\NL_16_2025-2026_Q3_AICOF.pdf",
    r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3\NL_16_2025-2026_Q3_NAVI.pdf",
    r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3\NL_16_2025-2026_Q3_SHRIRAM.pdf",
]

KEYWORDS = [
    "others", "without others", "total", "advances", "other assets",
]

MAX_PAGES = 8
OUT = Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\tmp_nl16_lines.txt")


def main():
    out_lines = []
    for pdf_path in TARGETS:
        out_lines.append(f"=== {Path(pdf_path).name} ===")
        with pdfplumber.open(pdf_path) as pdf:
            for i, page in enumerate(pdf.pages[:MAX_PAGES], start=1):
                text = page.extract_text() or ""
                for ln in text.splitlines():
                    low = ln.lower()
                    if any(k in low for k in KEYWORDS):
                        if re.search(r"\d", ln):
                            out_lines.append(f"p{i}: {ln.strip()}")
        out_lines.append("")
    OUT.write_text("\n".join(out_lines))


if __name__ == "__main__":
    main()
