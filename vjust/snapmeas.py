"""snapmeas.py <pdf> <ncols> - per page and column (1 = rightmost): body first/last baseline, footnote first/last baseline,
and the distinct gaps between body baselines (shows whether extra space goes between lines or only between paragraphs)."""
import sys, subprocess, re, collections
GS = r"C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe"
pdf, n = sys.argv[1], int(sys.argv[2])
L, R = 90, 506
out = subprocess.run([GS, "-q", "-dNOPAUSE", "-dBATCH", "-sDEVICE=txtwrite", "-dTextFormat=0", "-sOutputFile=-", pdf],
                     capture_output=True).stdout.decode("utf-8", "replace")
for pg, page in enumerate(re.split(r'<page[ >]', out)[1:], 1):
    body = collections.defaultdict(set); fn = collections.defaultdict(set)
    for m in re.finditer(r'<span bbox="(\d+) (\d+) (\d+) (\d+)" font="[^"]*" size="([\d.]+)"', page):
        x0, y0, x1, y1, sz = map(float, m.groups())
        if x1 - x0 < 5 or sz <= 9: continue
        col = n - 1 - min(n - 1, int(((x0 + x1) / 2 - L) / ((R - L) / n)))
        (body if sz >= 11.5 else fn)[col].add(round(y1))
    print(f"p{pg}")
    for c in range(n):
        b = sorted(body[c]); f = sorted(fn[c])
        gaps = collections.Counter(b2 - b1 for b1, b2 in zip(b, b[1:]))
        print(f"  c{c+1}: body {b[0] if b else '-'}..{b[-1] if b else '-'} ({len(b)})  fn {f[0] if f else '-'}..{f[-1] if f else '-'}"
              f"  gaps {dict(sorted(gaps.items()))}")
