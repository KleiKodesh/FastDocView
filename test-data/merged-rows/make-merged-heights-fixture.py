# merged-heights-v1.docx: a merged cell higher than its rows: which of them is made higher? Rows of no height, of "at least" and "exactly" ones at each place, merges that overlap, one at a row's end.
# scripts/word-merged-heights-probe.ps1 has Word tell each row's place and save the .doc and .rtf of it.   python3 make-merged-heights-fixture.py
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
p = lambda text: f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
def cell(text, merge=None, lines=1, align=''):
    body = ''.join(p(f'{text}{i + 1 if lines > 1 else ""}') for i in range(lines)) if text else '<w:p/>'
    return f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{merge and "<w:vMerge" + (" w:val=" + chr(34) + "restart" + chr(34) if merge == "first" else "") + "/>" or ""}{align and f"<w:vAlign w:val={chr(34)}{align}{chr(34)}/>"}</w:tcPr>{body}</w:tc>'
def row(*cells, height=None):
    rule = '' if height is None else f'<w:trPr><w:trHeight w:val="{abs(height)}" w:hRule="{"exact" if height < 0 else "atLeast"}"/></w:trPr>'
    return f'<w:tr>{rule}{"".join(cells)}</w:tr>'
line = '<w:tblBorders>' + ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
def table(name, *rows):
    count = rows[0].count('<w:tc>')
    return p('case-' + name) + f'<w:tbl><w:tblPr><w:tblW w:w="{2000 * count}" w:type="dxa"/>{line}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{"".join("<w:gridCol w:w=" + chr(34) + "2000" + chr(34) + "/>" for _ in range(count))}</w:tblGrid>{"".join(rows)}</w:tbl>'
def three(name, heights, align=''):
    return table(name, *(row(cell(name + 'M' if i == 0 else '', 'first' if i == 0 else 'on', 8 if i == 0 else 1), cell(f'{name}{i + 1}', align=align), height=h) for i, h in enumerate(heights)))
body = ''.join([
    three('auto', [None] * 3), three('last', [None, None, 600]), three('mid', [None, 600, None]), three('first', [600, None, None]), three('all', [400, 400, 400]), three('exact', [-400, None, None]),
    three('exactlast', [None, None, -400]), three('middle', [None, None, 600], 'center'),
    table('inner', row(cell('innerM', 'first', 8), cell('inner1'), cell('innera')), row(cell('', 'on'), cell('innerN', 'first', 4), cell('innerb')), row(cell('', 'on'), cell('', 'on'), cell('innerc'))),
    table('short', row(cell('shortM', 'first', 8), cell('shortN', 'first', 5), cell('shorta')), row(cell('', 'on'), cell('', 'on'), cell('shortb')), row(cell('', 'on'), cell('short3'), cell('shortc'))),
    table('step', row(cell('stepM', 'first', 5), cell('step1'), cell('stepa')), row(cell('', 'on'), cell('stepN', 'first', 5), cell('stepb')), row(cell('step3'), cell('', 'on'), cell('stepc'))),
    p('end')])
types = HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + ''.join(f'<Override PartName="/word/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>' for part, kind in (('document', 'document.main'), ('settings', 'settings'), ('styles', 'styles'))) + '</Types>'
office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="{office}/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
parts = {'[Content_Types].xml': types, '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([('settings', 'settings.xml'), ('styles', 'styles.xml')]),
         'word/document.xml': HEAD + f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="31680"/><w:pgMar w:top="720" w:right="1440" w:bottom="720" w:left="1440" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>',
         'word/settings.xml': HEAD + f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
         'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>'}
with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'merged-heights-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
    for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2026, 12, 31, 0, 0, 0)), text)
