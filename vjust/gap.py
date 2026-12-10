"""gap.py <pdf> - per page and column: last body baseline (12pt), first footnote baseline (<11pt, wide), and the gap (pt)."""
import sys, subprocess, re
pdf = sys.argv[1]
n = int(re.search(r'(\d+)', subprocess.run([r"C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe","-q","-dNODISPLAY","-dNOSAFER",
    "-c", f"({pdf.replace(chr(92),'/')}) (r) file runpdfbegin pdfpagecount = quit"], capture_output=True, text=True).stdout).group(1))
for p in range(1, n + 1):
    out = subprocess.run([sys.executable, "-I", "lines.py", pdf, str(p)], capture_output=True, text=True).stdout
    c = None; body = {}; fn = {}
    for l in out.splitlines():
        if l.startswith("column"): c = l.split()[1]; continue
        m = re.search(r'y=\s*(\d+)\s+size=\s*([\d.]+)\s+x=(\d+)-(\d+)', l)
        if not m or int(m.group(4)) - int(m.group(3)) < 10: continue
        y, sz = int(m.group(1)), float(m.group(2))
        if sz >= 11.5: body[c] = y
        elif sz > 9 and c not in fn: fn[c] = y
    row = []
    for col in "RL":
        if col in body and col in fn: row.append(f"{col}: body {body[col]} fn {fn[col]} gap {fn[col]-body[col]:+d}{'  OVERLAP' if fn[col]-body[col] < 12 else ''}")
        else: row.append(f"{col}: body {body.get(col)} fn {fn.get(col)}")
    print(f"p{p}  " + " | ".join(row))
