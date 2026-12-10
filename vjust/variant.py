"""variant.py <in> <out> <ltr 0|1> <latin 0|1> - flip direction and/or map Hebrew letters to Latin."""
import sys, zipfile, re
src, dst, ltr, lat = sys.argv[1], sys.argv[2], sys.argv[3] == "1", sys.argv[4] == "1"
tr = str.maketrans("אבגדהוזחטיכךלמםנןסעפףצץקרשת", "abgdhozhtikklmmnnsappccqrst")
zi = zipfile.ZipFile(src); zo = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
for it in zi.infolist():
    b = zi.read(it.filename)
    if it.filename.endswith(".xml"):
        s = b.decode("utf-8")
        if ltr: s = re.sub(r'<w:(bidi|rtlGutter)(\s+w:val="[^"]*")?/>', "", s)
        if lat: s = s.translate(tr)
        b = s.encode("utf-8")
    zo.writestr(it, b)
zo.close()
