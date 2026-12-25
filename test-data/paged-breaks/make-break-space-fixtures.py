# Writes break-space-14-v1.docx and break-space-15-v1.docx (Word 2010's and Word 2013's compatibility mode), for breakEndCheck.mjs: each page after
# the first begins with "Snn", after a paragraph of a page break alone with 10 pt after it. S01 has no space before, S02 has 5 pt (less than the 10),
# S03 has 22 (more). S04 is the same as S03 but with 30 pt after the break's paragraph. LibreOffice draws all of them at the top margin (24.2, its PDF).
# And break-space-before-14/15-v1.docx: the break's paragraph itself has 22 pt before it (S01), 22 before and 10 after (S02), and the same before a
# paragraph with 5 pt (S03) and with 36 pt (S04) before it. S05 stands after two such paragraphs.
import os
import zipfile

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
PACKAGE = 'http://schemas.openxmlformats.org/package/2006'
OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml'


def paragraph(content, before, after):
    return f'<w:p><w:pPr><w:spacing w:before="{before}" w:after="{after}"/></w:pPr><w:r>{content}</w:r></w:p>'


SECTION = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="700" w:footer="700" w:gutter="0"/></w:sectPr>'

BREAK = '<w:br w:type="page"/>'


def pages(rows):
    body = paragraph('<w:t>S00</w:t>', 0, 0)
    for number, (breaks, before) in enumerate(rows, 1):
        body += ''.join(paragraph(BREAK, *spaces) for spaces in breaks) + paragraph(f'<w:t>S{number:02}</w:t>', before, 0) + paragraph('<w:t>next</w:t>', 0, 0)
    return body + SECTION


FILES = {
    'break-space': pages([([(0, 200)], 0), ([(0, 200)], 100), ([(0, 200)], 440), ([(0, 600)], 440)]),
    'break-space-before': pages([([(440, 0)], 0), ([(440, 200)], 0), ([(440, 200)], 100), ([(440, 200)], 720), ([(440, 200), (440, 200)], 0)]),
}
for (name, body), mode in ((file, mode) for file in FILES.items() for mode in (14, 15)):
    parts = {
        '[Content_Types].xml': f'{HEAD}<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{WORD}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{WORD}.settings+xml"/></Types>',
        '_rels/.rels': f'{HEAD}<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>',
        'word/_rels/document.xml.rels': f'{HEAD}<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/settings" Target="settings.xml"/></Relationships>',
        'word/settings.xml': f'{HEAD}<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>',
        'word/document.xml': f'{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>',
    }
    target = os.path.join(os.path.dirname(os.path.abspath(__file__)), f'{name}-{mode}-v1.docx')
    with zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as package:
        for name, content in parts.items():
            package.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), content)
