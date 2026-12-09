# pdfx.py <pdf> : x position (pt) of each "NoteN" text run on page 1, to compare footnote columns in a PDF.
import sys, re
from pypdf import PdfReader
xs = {}
def v(text, cm, tm, fd, fs):
    m = re.search(r"Note(\d+)", text or "")
    if m: xs.setdefault(int(m.group(1)), round(tm[4] * cm[0] + cm[4], 1))
PdfReader(sys.argv[1]).pages[0].extract_text(visitor_text=v)
print("pdf x:", " / ".join(str(x) for x in sorted(set(xs.values()))), f"({len(xs)} notes)")
