# notelines.py <pdf> : the text lines of page 1, words left to right (pypdf), one line of output for each line of the page.
import sys, collections
try: from pypdf import PdfReader
except ImportError:
    import subprocess; subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "pypdf"]); from pypdf import PdfReader
rows = collections.defaultdict(list)
def see(text, cm, tm, font, size):
    if text.strip(): rows[round((tm[5] * cm[3] + cm[5]) / 4)].append((tm[4] * cm[0] + cm[4], text.strip("\n")))
PdfReader(sys.argv[1]).pages[0].extract_text(visitor_text=see)
for y in sorted(rows, reverse=True): print("".join(t for _, t in sorted(rows[y], key=lambda r: r[0])))
