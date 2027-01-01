# high-rows-*.docx: a row of 60 lines, higher than a page, after 20 paragraphs and three rows of 2 lines: does it begin under them or on a page of its own? Its row and the others may not be split (w:cantSplit), but for
# "...-splits". tied: a cell over all rows, with 4 lines; tied-long: that cell has 90 lines, every row 2, so the last one is as high as the rest; plain: no cell over them; first: the high row is the table's first;
# tied-second: the high row begins a second cell over two rows. nested-caret-v1.docx: a cell that ends with an empty paragraph after a table, one with 10 pt before and after it too, and the row under each.
# header-spaces-v1.docx: two paragraphs (6 pt before, 10 after) in the header of a document that adds two spaces up.   python3 make-high-rows-fixtures.py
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
start, on = '<w:vMerge w:val="restart"/>', '<w:vMerge/>'
def rows(heights, over=0, cant='<w:cantSplit/>', second=None):
    out = []
    for i, height in enumerate(heights):
        cells = [('', lines(f'r{i}l', height))]
        if over: cells.insert(0, (start, lines('M', over)) if i == 0 else (on, p()))
        if second is not None: cells.append((start, lines('N', 3)) if i == second else (on, p()) if i == second + 1 else ('', p('n')))
        out.append((cant, cells))
    return table(out, (2000,) * len(out[0][1]))
high = (2, 2, 2, 60, 2)
bodies = {f'high-rows-{name}': lines('p', 20) + body + p('end') for name, body in {
    'tied': rows(high, 4), 'tied-splits': rows(high, 4, ''), 'tied-long': rows((2,) * 5, 90), 'tied-long-splits': rows((2,) * 5, 90, ''), 'plain': rows(high), 'plain-splits': rows(high, 0, ''), 'first': rows((60, 2), 4), 'tied-second': rows(high, 4, second=3)}.items()}
inner = table([('', [('', p('n')), ('', p('m'))])], (900, 900)); space = '<w:spacing w:before="200" w:after="200"/>'
bodies['nested-caret'] = table([('', [('', cell), ('', p('x' + name))]) for name, cell in (('plain', p('k')), ('nested', inner + p()), ('under', p('k')), ('spaced', inner + p('', space)), ('last', p('k')))], (3000, 3000)) + p('end')
bodies['header-spaces'] = p('text')
# header-contextual: four paragraphs of one style, 10 pt before and 20 after, the first three with contextual spacing; header-frame: a framed paragraph between the first and the second. Their .doc, .rtf and .odt are LibreOffice's
around = '<w:spacing w:before="200" w:after="400"/>'; headers = {'header-spaces': p('headA', '<w:spacing w:before="120" w:after="200"/>') + p('headB', '<w:spacing w:before="120" w:after="200"/>'),
    'header-contextual': ''.join(p(f'head{name}', around + '<w:contextualSpacing/>' * (name != 'D')) for name in 'ABCD'),
    'header-frame': p('headA', around) + p('framed', '<w:framePr w:w="2000" w:hSpace="180" w:wrap="around" w:vAnchor="text" w:hAnchor="text" w:x="4000" w:y="1"/>' + around) + p('headB', around) + p('headC', around)}
# header-borders: three paragraphs in one box, the last of them red, then one without; 5 pt before each, 10 after
box = lambda color: '<w:pBdr>' + ''.join(f'<w:{side} w:val="single" w:sz="8" w:space="{6 if side in ("left", "right") else 4}" w:color="{color}"/>' for side in ('top', 'left', 'bottom', 'right')) + '</w:pBdr><w:spacing w:before="100" w:after="200"/>'
headers['header-borders'] = ''.join(p(f'head{name}', box(color)) for name, color in zip('ABC', ('000000', '000000', 'FF0000'))) + p('headD', '<w:spacing w:before="100" w:after="200"/>')
for name in headers: bodies[name] = p('text')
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
             'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style></w:styles>'}
    if has_header: parts['word/header.xml'] = HEAD + f'<w:hdr {W}>' + headers[name] + '</w:hdr>'
    with zipfile.ZipFile(os.path.join(here, f'{name}-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2027, 1, 1, 0, 0, 0)), text)
