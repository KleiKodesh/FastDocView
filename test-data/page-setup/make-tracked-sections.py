"""tracked-sections-v1.docx: two sections, each with a tracked change of its own (w:sectPrChange, ECMA-376 Part 1 17.13.5.32) from other paper and two columns.
   section-tail-v1.docx: paragraphs after the last section break and no w:sectPr for them (Word always writes one; other writers may not).
   python3 make-tracked-sections.py (read by scripts/word-section-probe.ps1)"""
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
MARGINS = '<w:pgMar w:top="1000" w:right="1100" w:bottom="1200" w:left="1300" w:header="708" w:footer="708" w:gutter="0"/>'
def section(number, change=True):
    old = f'<w:sectPrChange w:id="{number}" w:author="Probe" w:date="2020-01-01T00:00:00Z"><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>{MARGINS}<w:cols w:num="2" w:space="300"/></w:sectPr></w:sectPrChange>' if change else ''
    return f'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>{MARGINS}<w:cols w:space="720"/>{old}</w:sectPr>'
def paragraph(text, properties=''): return f'<w:p>{f"<w:pPr>{properties}</w:pPr>" if properties else ""}<w:r><w:t>{text}</w:t></w:r></w:p>'
def package(name, body):
    parts = {'[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
             '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
             'word/document.xml': f'<w:document {W}><w:body>{body}</w:body></w:document>'}
    with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), name), 'w', zipfile.ZIP_DEFLATED) as target:
        for part, text in parts.items(): target.writestr(zipfile.ZipInfo(part, (1980, 1, 1, 0, 0, 0)), HEAD + text, zipfile.ZIP_DEFLATED)
package('tracked-sections-v1.docx', paragraph('First', section(1)) + paragraph('Second') + section(2))
package('section-tail-v1.docx', paragraph('First', section(1, False)) + paragraph('Tail one') + paragraph('Tail two'))
