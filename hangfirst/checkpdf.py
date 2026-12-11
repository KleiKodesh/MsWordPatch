"""checkpdf.py <pdf> <plan>  -  check the hanging window in a rendered PDF (pure Python, Ghostscript renders).

plan: one spec per paragraph, in order: 'h'/'e' (Hebrew RTL / English LTR) + k digit (0 = plain hanging, not checked),
comma separated, e.g. "h0,e1,h2"; optional ":<W pt>" = expected window indent (else found from line 1's first gap). Paragraphs must not split across pages (KeepTogether).
Per window paragraph: line 1 starts at the margin, lines 2..k start where line 1's second word starts (after the first
space), lines k+1.. start at the margin. Start = right ink edge for RTL, left for LTR. Prints failures and a summary.
"""
import os, subprocess, sys, tempfile

GS = r"C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe"
DPI = 150
TOL = 4          # px at 150 dpi (~2pt)
SPACE = 7        # px: a gap at least this wide on line 1 = a space
DARK = bytes(1 if b < 128 else 0 for b in range(256))


def pages(pdf):
    d = tempfile.mkdtemp()
    subprocess.run([GS, "-q", "-dNOPAUSE", "-dBATCH", "-sDEVICE=pgmraw", f"-r{DPI}", "-dTextAlphaBits=1",
                    f"-sOutputFile={d}\\p%03d.pgm", pdf], check=True)
    for f in sorted(os.listdir(d)):
        data = open(os.path.join(d, f), "rb").read()
        # header: P5 <w> <h> 255, with optional # comment lines
        fields, pos = [], 0
        while len(fields) < 4:
            nl = data.index(b"\n", pos)
            line = data[pos:nl]; pos = nl + 1
            if not line.startswith(b"#"):
                fields += line.split()
        w, h = int(fields[1]), int(fields[2])
        yield w, h, data[pos:]


def lines_of(w, h, px):
    rows = [min(px[y * w:(y + 1) * w]) < 128 for y in range(h)]
    bands, y = [], 0
    while y < h:
        if rows[y]:
            y0 = y
            while y < h and rows[y]:
                y += 1
            bands.append((y0, y))
        y += 1
    merged = []                     # bands 1-2 px apart are one line (ascender tops split from the body)
    for b in bands:
        if merged and b[0] - merged[-1][1] <= 2:
            merged[-1] = (merged[-1][0], b[1])
        else:
            merged.append(b)
    bands = merged
    out = []
    for y0, y1 in bands:
        acc = 0
        for y in range(y0, y1):
            acc |= int.from_bytes(px[y * w:(y + 1) * w].translate(DARK), "big")
        mask = acc.to_bytes(w, "big")
        cols = [b != 0 for b in mask]
        xs = [x for x in range(w) if cols[x]]
        if xs[-1] - xs[0] < 5 and y1 - y0 < 6:
            continue                # a speck (dot of a letter on its own pixel row band), not a line
        out.append({"y0": y0, "y1": y1, "left": xs[0], "right": xs[-1], "cols": cols})
    return out


def second_word_start(line, rtl):
    cols = line["cols"]
    rng = range(line["right"], line["left"] - 1, -1) if rtl else range(line["left"], line["right"] + 1)
    gap, seen = 0, False
    for x in rng:
        if cols[x]:
            if seen and gap >= SPACE:
                return x
            seen, gap = True, 0
        elif seen:
            gap += 1
    return None


def gap_ends(line, rtl, minw=3):
    """x where ink resumes after each gap of at least minw px, in reading order."""
    cols = line["cols"]
    rng = range(line["right"], line["left"] - 1, -1) if rtl else range(line["left"], line["right"] + 1)
    out, gap = [], 0
    for x in rng:
        if cols[x]:
            if gap >= minw:
                out.append(x)
            gap = 0
        else:
            gap += 1
    return out


def main():
    pdf, plan = sys.argv[1], sys.argv[2].split(",")
    allp = []                       # paragraphs: list of lines
    for pg, (w, h, px) in enumerate(pages(pdf), 1):
        ls = lines_of(w, h, px)
        for l in ls: l["page"] = pg
        if not ls:
            continue
        pitch = sorted(b["y0"] - a["y0"] for a, b in zip(ls, ls[1:]))
        normal = pitch[len(pitch) // 4] if pitch else 0
        cur = [ls[0]]
        for a, b in zip(ls, ls[1:]):
            if b["y0"] - a["y0"] > normal * 1.25:
                allp.append(cur); cur = []
            cur.append(b)
        allp.append(cur)
    if len(allp) != len(plan):
        print(f"PARAGRAPH COUNT {len(allp)} != plan {len(plan)}"); sys.exit(2)
    margin_l = min(l["left"] for p in allp for l in p)
    margin_r = max(l["right"] for p in allp for l in p)
    fails = checked = 0
    for i, (p, spec) in enumerate(zip(allp, plan), 1):
        rtl, k = spec[0] == "h", int(spec[1])
        wpt = float(spec.split(":")[1]) if ":" in spec else None
        if k == 0:
            continue
        checked += 1
        edge = (lambda l: l["right"]) if rtl else (lambda l: l["left"])
        margin = margin_r if rtl else margin_l
        if wpt is not None:
            # Word's W (COM, line 1) as a hint, snapped to the nearest real gap end on line 1 (COM is a space off in RTL)
            hint = round(margin - wpt * DPI / 72) if rtl else round(margin + wpt * DPI / 72)
            ends = gap_ends(p[0], rtl, 6)
            near = [e for e in ends if abs(e - hint) <= 20]
            x1 = min(near, key=lambda e: abs(e - hint)) if near else hint
        else:
            x1 = second_word_start(p[0], rtl)
        bad = []
        last = len(p) - 1
        for n, l in enumerate(p):
            if n == 0:
                want = margin
            elif n <= k:
                want = x1
            else:
                want = margin
            if want is None:
                bad.append("no space on line 1"); break
            if n == last and n > k and not rtl:
                pass   # LTR last line also starts at the margin: checked normally
            # window lines start with a different letter than line 1's second word: side bearings differ by up to
            # ~3 px at 150 dpi (samelettertest.ps1: same letter -> 0..1 px), so they get 6 px
            if abs(edge(l) - want) > (6 if 0 < n <= k else TOL):
                bad.append(f"line {n + 1} at {edge(l)} want {want}")
        if bad:
            fails += 1
            print(f"FAIL para {i} ({spec}) page {p[0]['page']} y {p[0]['y0']}: " + "; ".join(bad))
    print(f"checked {checked} window paragraphs, {fails} failures")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
