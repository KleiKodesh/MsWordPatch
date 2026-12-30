# vjgaps.py <pdf> [columns] : how far the last body line of each column stands above the column's first footnote line (baselines, pt).
# Body text is 11.5 pt and up, footnotes 9 to 11.5. Under 12 pt = the body runs into the footnotes. Last line: overlaps N.
import sys, collections
try: import pymupdf
except ImportError:   # the last version with a wheel for 32-bit Windows; without one pip would compile it for a quarter of an hour
    import subprocess; subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "--only-binary=:all:", "pymupdf==1.28.2"]); import pymupdf
n = int(sys.argv[2]) if len(sys.argv) > 2 else 2; L, R = 90, 506; bad = 0
for pg, page in enumerate(pymupdf.open(sys.argv[1]), 1):
    body, note = {}, {}
    for b in page.get_text("dict")["blocks"]:
        for s in (s for l in b.get("lines", ()) for s in l["spans"]):
            x0, _, x1, _ = s["bbox"]; y, size = s["origin"][1], s["size"]
            if x1 - x0 < 5 or not s["text"].strip(): continue
            c = n - 1 - min(n - 1, max(0, int(((x0 + x1) / 2 - L) / ((R - L) / n))))   # 0 = the right one, first in Hebrew
            if size >= 11.5: body[c] = max(body.get(c, 0), y)
            elif size > 9: note[c] = min(note.get(c, 9999), y)
    out = []
    for c in range(n):
        if c in body and c in note:
            g = note[c] - body[c]; bad += g < 12; out.append(f"{body[c]:.0f}/{note[c]:.0f} {g:+.0f}{' OVERLAP' if g < 12 else ''}")
        else: out.append("-")
    print(f"p{pg} " + " | ".join(out))
print("overlaps", bad)
