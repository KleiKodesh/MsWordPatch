"""mkeng.py <in.docx> <out.docx> - English/LTR copy: drop bidi/rtl marks, map Hebrew letters to Latin."""
import sys, zipfile, re
src, dst = sys.argv[1], sys.argv[2]
heb = "אבגדהוזחטיכךלמםנןסעפףצץקרשת"
lat = "abgdhozhtikklmmnnsappccqrst"
tr = str.maketrans(heb, lat)
zi = zipfile.ZipFile(src); zo = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
for it in zi.infolist():
    b = zi.read(it.filename)
    if it.filename.endswith(".xml"):
        s = b.decode("utf-8")
        s = re.sub(r'<w:(bidi|rtl|rtlGutter|cs|bidiVisual)(\s+w:val="[^"]*")?/>', "", s)
        s = s.replace('w:lang w:bidi="he-IL"', 'w:lang').translate(tr)
        b = s.encode("utf-8")
    zo.writestr(it, b)
zo.close(); print("wrote", dst)
