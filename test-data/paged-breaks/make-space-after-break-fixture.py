# Writes space-after-break-v1.docx: pages that begin after a paragraph holding only a page break, which has 10 pt of space after it; the first
# paragraph of each has a little more space before it than the last. The space after stays on the break's page (LibreOffice flowfrm.cxx
# SwFlowFrame::CalcUpperSpace), so the page starts are the same whatever the layout's pass size (layoutGolden.mjs: the sides head and tiny).
import os
import zipfile

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def paragraph(content, before, after):
    return f'<w:p><w:pPr><w:spacing w:before="{before}" w:after="{after}"/></w:pPr><w:r>{content}</w:r></w:p>'


body = ''
for group in range(16):
    body += paragraph(f'<w:t>start {group}</w:t>', group * 20, 0)
    body += ''.join(paragraph(f'<w:t>group {group} line {line}</w:t>', 0, 0) for line in range(70))
    body += paragraph('<w:br w:type="page"/>', 0, 200)
body += '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr>'

parts = {
    '[Content_Types].xml': f'{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    '_rels/.rels': f'{HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    'word/document.xml': f'{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>',
}
target = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'space-after-break-v1.docx')
with zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as package:
    for name, content in parts.items():
        package.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), content)
