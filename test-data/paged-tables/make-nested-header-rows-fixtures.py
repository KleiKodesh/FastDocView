# nested-header-*.docx: a table in a cell whose header rows (w:tblHeader) are to be made again on each page it goes on to, or not: 30 lines, then an outer table of one row that may be split with 90 inner rows.
# one: one header row; two: two of them; both: the outer table has a header row too; text: text over the inner table in its cell; deep: the inner table in a table in a cell; beside: a second cell with 70 lines;
# plain: the same rows not in a cell. merged-foot: no header row; a cell over six rows of 7 lines that may not be split, its 40 lines beside them: which lines Word draws round it at the page's foot.
# python3 make-nested-header-rows-fixtures.py
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
p = lambda text: f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
lines = lambda name, count: ''.join(p(f'{name}{i}') for i in range(count))
borders = '<w:tblBorders>' + ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
def table(rows, widths):
    grid = ''.join(f'<w:gridCol w:w="{width}"/>' for width in widths)
    return (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/>{borders}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>'
            + ''.join(f'<w:tr><w:trPr>{properties}</w:trPr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{more}</w:tcPr>{cell}</w:tc>' for width, (more, cell) in zip(widths, cells)) + '</w:tr>' for properties, cells in rows) + '</w:tbl>')
cell = lambda content: ('', content)
header = '<w:tblHeader/>'
def inner(headers, rows=90, name='r'): return table([(header, [cell(p(f'H{i}')), cell(p(f'K{i}'))]) for i in range(headers)] + [('', [cell(p(f'{name}{i}')), cell(p(f's{i}'))]) for i in range(rows)], (1500, 1500))
outer = lambda content, more=(): table([*more, ('', [cell(content)])], (6000,))
cases = {
    'one': outer(inner(1) + p('')), 'two': outer(inner(2) + p('')), 'both': outer(inner(1) + p(''), [(header, [cell(p('OUTER'))])]), 'text': outer(p('over') + inner(1) + p('under')),
    'deep': outer(table([('', [cell(inner(1) + p(''))])], (4500,)) + p('')), 'beside': table([('', [cell(inner(1) + p('')), cell(lines('b', 70))])], (4000, 3000)), 'plain': inner(1),
    'merged-foot': table([('<w:cantSplit/>', [('<w:vMerge w:val="restart"/>', lines('M', 40)) if i == 0 else ('<w:vMerge/>', '<w:p/>'), cell(lines(f'r{i}l', 7))]) for i in range(6)], (3000, 3000)),
}
for name, body in cases.items():
    relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
    kinds = ('document', 'settings', 'styles')
    parts = {'[Content_Types].xml': HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
             + ''.join(f'<Override PartName="/word/{kind}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}{".main" if kind == "document" else ""}+xml"/>' for kind in kinds) + '</Types>',
             '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([(kind, kind + '.xml') for kind in kinds[1:]]),
             'word/document.xml': HEAD + f'<w:document {W}><w:body>{lines("p", 30)}{body}{p("end")}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
             'word/settings.xml': HEAD + f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
             'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>'}
    with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), f'nested-header-{name}-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2026, 12, 31, 0, 0, 0)), text)
