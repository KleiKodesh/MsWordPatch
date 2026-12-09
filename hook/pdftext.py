# pdftext.py <pdf> : print each page's text (pypdf), one line per text line.
import sys
from pypdf import PdfReader
sys.stdout.reconfigure(encoding="utf-8")
for i, p in enumerate(PdfReader(sys.argv[1]).pages):
    for line in (p.extract_text() or "").splitlines():
        if line.strip():
            print(f"p{i+1}: {line}")
