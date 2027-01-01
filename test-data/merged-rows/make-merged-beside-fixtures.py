# merged-beside-*.docx: cells merged down side by side, that begin and end in different rows none of which may be split (w:cantSplit), after some paragraphs: which rows stand on which page, and how high is each? The last
# row under a cell takes what the cell needs (LibreOffice tabfrm.cxx lcl_CalcMinRowHeight). begins: a second cell begins among the rows of the first; ends: one ends there; both; three: three columns of them over four pages;
# goes-past: a cell goes on past the last row of one over a page's end.
# paged-view/playwright/tiedRowsCheck.mjs has LibreOffice's rows a page.   python3 make-merged-beside-fixtures.py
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
def rows(heights, columns):
    """`columns`: the merged cells of each, (first row, rows, lines)."""
    out = []
    for i, height in enumerate(heights):
        cells = []
        for c, merges in zip('abc', columns):
            one = next((merge for merge in merges if merge[0] <= i < merge[0] + merge[1]), None)
            cells.append(('', p()) if one is None else (start, lines(f'{c}M{i}l', one[2])) if one[0] == i else (on, p()))
        out.append(('<w:cantSplit/>', cells + [('', lines(f'ar{i}l', height))]))
    return table(out, (1800,) * len(out[0][1]))
bodies = {f'merged-beside-{name}': lines('p', before) + body + p('end') for name, before, body in (
    ('begins', 30, rows((1, 1, 3, 6, 1, 2), [[(2, 4, 8)], [(0, 5, 40)]])),
    ('ends', 30, rows((6, 3, 6, 2, 2, 3), [[(2, 3, 24)], [(2, 2, 16)]])),
    ('both', 44, rows((6, 2, 2, 2, 1, 1, 2, 1), [[(1, 4, 3), (5, 2, 4)], [(0, 4, 32), (4, 4, 3)]])),
    ('three', 38, rows((2, 2, 2, 1, 2, 2, 1, 6, 6, 1, 3, 2, 3, 3, 2, 3, 6, 3), [[(0, 5, 10), (5, 4, 3), (9, 3, 3), (12, 6, 1)], [(1, 3, 1), (4, 5, 40), (9, 6, 48), (15, 3, 3)], [(0, 2, 4), (2, 5, 20), (7, 3, 3), (10, 4, 32), (14, 4, 32)]])),
    ('goes-past', 20, rows((1, 1, 1, 4, 5, 2, 2, 1, 1, 1, 2, 1, 1, 6, 1, 5, 1, 2, 2, 2, 1, 1), [[(0, 3, 13), (3, 15, 60), (18, 3, 2)], [(0, 2, 3), (2, 12, 13), (14, 8, 28)], [(0, 3, 4), (3, 8, 3), (12, 10, 2)]])))}
relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
for name, body in bodies.items():
    kinds = ('document', 'settings', 'styles')
    parts = {'[Content_Types].xml': HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
             + ''.join(f'<Override PartName="/word/{kind}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}{".main" if kind == "document" else ""}+xml"/>' for kind in kinds) + '</Types>',
             '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([(kind, kind + '.xml') for kind in kinds[1:]]),
             'word/document.xml': HEAD + f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
             'word/settings.xml': HEAD + f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
             'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style></w:styles>'}
    with zipfile.ZipFile(os.path.join(here, f'{name}-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2027, 1, 1, 0, 0, 0)), text)
