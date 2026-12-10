"""lines.py <pdf> <page> - per column (by x centre), list text line baselines (pt from top) and font size, via Ghostscript txtwrite."""
import subprocess, sys, re, collections
GS = r"C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe"
pdf, pg = sys.argv[1], sys.argv[2]
out = subprocess.run([GS, "-q", "-dNOPAUSE", "-dBATCH", "-sDEVICE=txtwrite", "-dTextFormat=0", f"-dFirstPage={pg}", f"-dLastPage={pg}",
                      "-sOutputFile=-", pdf], capture_output=True).stdout.decode("utf-8", "replace")
H = 842
rows = collections.defaultdict(list)
for m in re.finditer(r'<span bbox="(\d+) (\d+) (\d+) (\d+)" font="[^"]*" size="([\d.]+)"', out):
    x0, y0, x1, y1, sz = map(float, m.groups())
    col = "R" if (x0 + x1) / 2 > 297 else "L"
    rows[(col, round(y1))].append((x0, x1, sz))
for col in "RL":
    print("column", col)
    for (c, y), v in sorted(rows.items(), key=lambda k: k[0][1]):
        if c == col: print(f"  y={y:4d}  size={max(s for *_, s in v):4.1f}  x={min(a for a, *_ in v):.0f}-{max(b for _, b, _ in v):.0f}")
