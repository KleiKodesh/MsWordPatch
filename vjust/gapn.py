"""gapn.py <pdf> <ncols> - per page and column (right to left): last body baseline, first footnote baseline, gap; flags overlap."""
import sys, subprocess, re, collections
GS = r"C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe"
pdf, n = sys.argv[1], int(sys.argv[2])
L, R = 90, 506   # text area x (pt)
out = subprocess.run([GS, "-q", "-dNOPAUSE", "-dBATCH", "-sDEVICE=txtwrite", "-dTextFormat=0", "-sOutputFile=-", pdf],
                     capture_output=True).stdout.decode("utf-8", "replace")
for pg, page in enumerate(re.split(r'<page[ >]', out)[1:], 1):
    body = collections.defaultdict(int); fn = {}
    for m in re.finditer(r'<span bbox="(\d+) (\d+) (\d+) (\d+)" font="[^"]*" size="([\d.]+)"', page):
        x0, y0, x1, y1, sz = map(float, m.groups())
        if x1 - x0 < 5: continue
        col = n - 1 - min(n - 1, int(((x0 + x1) / 2 - L) / ((R - L) / n)))   # 0 = rightmost (first in RTL)
        y = round(y1)
        if sz >= 11.5: body[col] = max(body[col], y)
        elif sz > 9: fn[col] = min(fn.get(col, 9999), y)
    cells = []
    for c in range(n):
        if c in body and c in fn:
            g = fn[c] - body[c]; cells.append(f"c{c+1}: {body[c]}/{fn[c]} {g:+d}{' OVERLAP' if g < 12 else ''}")
        else: cells.append(f"c{c+1}: {body.get(c) or '-'}/{fn.get(c, '-')}")
    print(f"p{pg}  " + " | ".join(cells))
