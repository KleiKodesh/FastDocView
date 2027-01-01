# hidden-paragraphs-v1.docx: how much room does a paragraph with hidden text take (w:vanish)? Between two lines named a0, a1 ... stand: text and mark hidden; text hidden alone; no text, the mark hidden; text shown, the mark
# hidden; text and mark hidden, 10 pt before and 20 after; the same in neighbours that have those spaces too; two of them, one after the other; a hidden and a shown run. The same in a cell (c..), a cell with a hidden paragraph
# alone, and in the header (h..). The .odt is LibreOffice's, hidden-paragraphs-word-v1.doc and .rtf are Word's (scripts/word-hidden-paragraphs-probe.ps1).   python3 make-hidden-paragraphs-fixture.py
import os, zipfile
here = os.path.dirname(os.path.abspath(__file__))
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
def p(text='', spacing=''): return f'<w:p><w:pPr>{spacing}</w:pPr>' + (f'<w:r><w:t>{text}</w:t></w:r>' if text else '') + '</w:p>'
lines = lambda name, count: ''.join(p(f'{name}{i}') for i in range(count))
borders = '<w:tblBorders>' + ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
def table(rows, widths):
    return (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/>{borders}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{"".join(f"<w:gridCol w:w=%s/>" % chr(34).join(["", str(width), ""]) for width in widths)}</w:tblGrid>'
            + ''.join(f'<w:tr><w:trPr>{properties}</w:trPr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{more}</w:tcPr>{cell}</w:tc>' for width, (more, cell) in zip(widths, cells)) + '</w:tr>' for properties, cells in rows) + '</w:tbl>')
def q(text, hidden='', mark=False, more=''):
    """`hidden`: which runs of `text` (split by |) are, "1" each; `mark`: the paragraph's."""
    runs = ''.join('<w:r><w:rPr>' + '<w:vanish/>' * (hidden[k:k + 1] == '1') + f'</w:rPr><w:t xml:space="preserve">{part}</w:t></w:r>' for k, part in enumerate(text.split('|')) if part)
    return f'<w:p><w:pPr>{more}<w:rPr>{"<w:vanish/>" * mark}</w:rPr></w:pPr>{runs}</w:p>'
space = '<w:spacing w:before="200" w:after="400"/>'
def all(n, spaces=''):
    cases = [q('X', '1', True), q('X', '1'), q('', '', True), q(f'{n}v', '', True), q('X', '1', True, space), q('X', '1', True) * 2, q(f'X|{n}w', '10')]
    return ''.join(q(f'{n}{k}', more=spaces) + case for k, case in enumerate(cases)) + q(f'{n}7', more=spaces) + q(f'{n}8', more=space) + q('X', '1', True, space) + q(f'{n}9', more=space) + q(f'{n}end')
bodies = {'hidden-paragraphs': all('a') + table([('', [('', all('c')), ('', p('d0'))]), ('', [('', q('X', '1', True)), ('', p('d1'))]), ('', [('', q('X', '1')), ('', p('d2'))]), ('', [('', p('d')), ('', p('d3'))])], (3000, 3000)) + p('end')}
headers = {'hidden-paragraphs': all('h')}
# hidden-style-paragraphs-v1.docx: hidden by a style, as Word's "z-Top of Form". Between s0, s1 ...: text and mark by the paragraph's style; the text shown again; the mark shown again; both by a character style; by the paragraph's
# style, 10 pt before and 20 after; the same with a line below. Then one before a table, one between two tables and one after them. Last a style separator: a heading's text in the line of the text after it.
styled = lambda runs, mark='', more='': f'<w:p><w:pPr><w:pStyle w:val="Hid"/>{more}<w:rPr>{mark}</w:rPr></w:pPr>{runs}</w:p>'
run = lambda text, look='': f'<w:r><w:rPr>{look}</w:rPr><w:t>{text}</w:t></w:r>'
SHOWN, BYSTYLE = '<w:vanish w:val="0"/>', '<w:rStyle w:val="HidRun"/>'
line = '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="FF0000"/></w:pBdr>'
cases = [styled(run('X')), styled(run('shown', SHOWN)), styled(run('X'), SHOWN), f'<w:p><w:pPr><w:rPr>{BYSTYLE}</w:rPr></w:pPr>{run("X", BYSTYLE)}</w:p>', styled(run('X'), more=space), styled(run('X'), more=line + space)]
one = lambda text: table([('', [('', p(text))])], (3000,))
bodies['hidden-style-paragraphs'] = ''.join(p(f's{k}') + case for k, case in enumerate(cases)) + p(f's{len(cases)}') + p('end') + styled(run('X')) + one('t0') + styled(run('X')) + one('t1') + styled(run('X')) + p('t2') + '<w:p><w:pPr><w:pStyle w:val="Big"/><w:rPr><w:vanish/><w:specVanish/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Head. </w:t></w:r></w:p>' + p('body')
hidden_styles = ('<w:style w:type="paragraph" w:customStyle="1" w:styleId="Big"><w:name w:val="Big"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>'
                 '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Hid"><w:name w:val="Hid"/><w:basedOn w:val="Normal"/><w:rPr><w:vanish/></w:rPr></w:style>'
                 '<w:style w:type="character" w:customStyle="1" w:styleId="HidRun"><w:name w:val="HidRun"/><w:rPr><w:vanish/></w:rPr></w:style>')
relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
for name, body in bodies.items():
    has_header = name in headers
    kinds = ('document', 'settings', 'styles') + (('header',) if has_header else ())
    parts = {'[Content_Types].xml': HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
             + ''.join(f'<Override PartName="/word/{kind}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}{".main" if kind == "document" else ""}+xml"/>' for kind in kinds) + '</Types>',
             '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([(kind, kind + '.xml') for kind in kinds[1:]]),
             'word/document.xml': HEAD + f'<w:document {W}><w:body>{body}<w:sectPr>' + ('<w:headerReference w:type="default" r:id="rId3"/>' if has_header else '')
             + '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
             'word/settings.xml': HEAD + f'<w:settings {W}><w:compat>{"<w:doNotUseHTMLParagraphAutoSpacing/>" if has_header else ""}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
             'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>' + (hidden_styles if 'style' in name else '') + '</w:styles>'}
    if has_header: parts['word/header.xml'] = HEAD + f'<w:hdr {W}>' + headers[name] + '</w:hdr>'
    with zipfile.ZipFile(os.path.join(here, f'{name}-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2027, 1, 1, 0, 0, 0)), text)
