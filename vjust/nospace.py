"""nospace.py <in.docx> <out.docx> <after_twips> - copy with the default paragraph space-after changed."""
import sys, zipfile
src, dst, after = sys.argv[1], sys.argv[2], sys.argv[3]
with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        b = zi.read(it.filename)
        if it.filename == 'word/styles.xml':
            b = b.decode().replace('<w:spacing w:after="160"', f'<w:spacing w:after="{after}"', 1).encode()
        zo.writestr(it, b)
