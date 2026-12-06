import pdfplumber
from pathlib import Path

p = Path(r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-16\2025-2026_Q3\NL_16_2025-2026_Q3_KSHEMA.pdf")
with pdfplumber.open(str(p)) as pdf:
    print(len(pdf.pages))
    text = pdf.pages[0].extract_text() or ""
    print(text[:200])
