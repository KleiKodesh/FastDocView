"""Sections whose w:orient disagrees with the paper's sides: 1 higher than wide with w:orient="landscape", 2 wider than high without it, 3 as Word writes a portrait page.
   python3 make-orient-disagrees.py (read by scripts/word-layout-probe.ps1)"""
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
def section(size): return f'<w:sectPr><w:pgSz {size}/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
def ends(text, size): return f'<w:p><w:pPr>{section(size)}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>'
body = ends('Flag landscape, sides portrait', 'w:w="12240" w:h="15840" w:orient="landscape"') + ends('No flag, sides landscape', 'w:w="15840" w:h="12240"') + '<w:p><w:r><w:t>Portrait</w:t></w:r></w:p>' + section('w:w="12240" w:h="15840"')
parts = {'[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
         '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
         'word/document.xml': f'<w:document {W}><w:body>{body}</w:body></w:document>'}
with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'orient-disagrees-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
    for name, text in parts.items(): package.writestr(zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0)), HEAD + text, zipfile.ZIP_DEFLATED)
