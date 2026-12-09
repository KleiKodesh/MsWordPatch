import zipfile, sys, os
out = sys.argv[1]
os.makedirs(out, exist_ok=True)
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
CT = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
</Types>'''
RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''
DRELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
</Relationships>'''

def fld(instr):
    return (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>?</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
def p(inner): return f'<w:p><w:pPr><w:bidi/></w:pPr>{inner}</w:p>'
def t(s): return f'<w:r><w:t xml:space="preserve">{s}</w:t></w:r>'

def build(name, body, footnotes='', sect=''):
    fn = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {W}>
<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>{footnotes}</w:footnotes>'''
    doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}<w:sectPr>{sect}</w:sectPr></w:body></w:document>'
    with zipfile.ZipFile(os.path.join(out, name), 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT); z.writestr('_rels/.rels', RELS)
        z.writestr('word/_rels/document.xml.rels', DRELS)
        z.writestr('word/document.xml', doc); z.writestr('word/footnotes.xml', fn)

vals = list(range(385, 405)) + [399, 400, 401, 499, 500, 799, 800, 999, 1000, 1393]
# 1) SEQ / = fields with hebrew1/hebrew2
body = ''
for v in vals:
    body += p(t(f'V{v} H1[') + fld(f'SEQ a \\r {v} \\* hebrew1') + t('] H2[') + fld(f'SEQ b \\r {v} \\* hebrew2')
              + t('] EQ[') + fld(f'= {v} \\* hebrew1') + t(']'))
build('seq.docx', body)

# 2) footnotes, hebrew1 numbering starting at 385
body = ''; fns = ''
for i in range(25):
    fid = i + 1
    body += p(t(f'N{385+i} ') + f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{fid}"/></w:r>'
)
    fns += f'<w:footnote w:id="{fid}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>{t(" x")}</w:p></w:footnote>'
# bookmarks on refs
body = body.replace('<w:footnoteReference w:id="', '<w:footnoteReference w:id="')
build('footnotes.docx', body, fns, '<w:footnotePr><w:numFmt w:val="hebrew1"/><w:numStart w:val="385"/></w:footnotePr>')

# 3) page numbers: PAGE field, hebrew1, start 385, 20 pages
body = ''
for i in range(20):
    body += p(t(f'N{385+i} P[') + fld('PAGE \\* hebrew1') + t('] PR[') + fld(f'PAGEREF bm{i} \\* hebrew1') + t(']')
              + f'<w:bookmarkStart w:id="{i}" w:name="bm{i}"/><w:bookmarkEnd w:id="{i}"/>')
    if i < 19: body += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
build('pages.docx', body, '', '<w:pgNumType w:fmt="hebrew1" w:start="385"/>')
print('ok')
