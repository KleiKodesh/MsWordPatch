"""One table of all versions from the results-*/results.txt of a run, then every failure.  summary.py <folder> <out.md>"""
import pathlib, sys
root, out = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2])
runs = {}
for d in sorted(p for p in root.iterdir() if p.is_dir()):
    f = d / "results.txt"
    b = d / "build.txt"
    rows = [l.split("|", 3) for l in f.read_text("utf-8").splitlines()] if f.exists() else []
    runs[d.name.replace("titlebar-", "")] = (b.read_text("utf-8-sig").strip() if b.exists() else "not installed", rows)
parts = []
for _, rows in runs.values():
    for r in rows:
        if r[0] in ("PASS", "FAIL", "SKIP") and r[1] not in parts: parts.append(r[1])
md = ["| Word | build | " + " | ".join(parts) + " |", "|---" * (len(parts) + 2) + "|"]
for name, (build, rows) in runs.items():
    cells = []
    for p in parts:
        n = {s: sum(r[0] == s and r[1] == p for r in rows) for s in ("PASS", "FAIL", "SKIP")}
        cells.append("not tested" if not (n["PASS"] or n["FAIL"]) else ("FAIL %d of %d" % (n["FAIL"], n["PASS"] + n["FAIL"]) if n["FAIL"] else "pass %d" % n["PASS"]) + (", %d skipped" % n["SKIP"] if n["SKIP"] else ""))
    md.append(f"| {name} | {build} | " + " | ".join(cells) + " |")
fails = {}
for name, (_, rows) in runs.items():
    for r in rows:
        if r[0] in ("FAIL", "SKIP"): fails.setdefault((r[0], r[1], r[2]), []).append((name, r[3]))
md += ["", "## Failed and skipped checks", ""]
for (state, part, check), where in sorted(fails.items()):
    md.append(f"- **{state} {part}: {check}** ({len(where)} of {len(runs)})")
    md += [f"  - {n}: {t[:500]}" for n, t in where]
out.write_text("\n".join(md) + "\n", "utf-8")
