# cut-lines-*.docx: which lines close the cells a page's end cuts, at the foot of the page and at the top of the next, and how far below the last line of text? A table of two columns after 30 paragraphs; its second row has 30
# lines and may be split. single: one line all round; inside: 2.25 pt outside, 0.5 pt dotted inside; outer: no line inside; bottom: as single, the cut row's first cell names a red one of 1.5 pt below and a blue one above;
# none: no line at all; merged: a cell over all rows, which may not be split, 1.5 pt red below it; rows: no line inside, and the page ends between two rows; long: the same over three pages; rtl, nested: below; header: as inside, with a header row that repeats.
# paged-view/playwright/cutLinesCheck.mjs.   python3 make-cut-lines-fixtures.py
import os, zipfile
here = os.path.dirname(os.path.abspath(__file__))
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
def p(text='', spacing=''): return f'<w:p><w:pPr>{spacing}</w:pPr>' + (f'<w:r><w:t>{text}</w:t></w:r>' if text else '') + '</w:p>'
lines = lambda name, count: ''.join(p(f'{name}{i}') for i in range(count))
def border(name, outer, inner):
    side = lambda side, look: '' if look is None else f'<w:{side} w:val="{look[0]}" w:sz="{look[1]}" w:space="0" w:color="{look[2]}"/>'
    return f'<w:{name}>' + ''.join(side(one, outer) for one in ('top', 'left', 'bottom', 'right')) + side('insideH', inner) + side('insideV', inner) + f'</w:{name}>'
def table(rows, widths, borders):
    return (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/>{borders}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{"".join(f"<w:gridCol w:w=%s/>" % chr(34).join(["", str(width), ""]) for width in widths)}</w:tblGrid>'
            + ''.join(f'<w:tr><w:trPr>{properties}</w:trPr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{more}</w:tcPr>{cell}</w:tc>' for width, (more, cell) in zip(widths, cells)) + '</w:tr>' for properties, cells in rows) + '</w:tbl>')
start, on = '<w:vMerge w:val="restart"/>', '<w:vMerge/>'
thin, thick, dotted = ('single', 4, '000000'), ('single', 18, '000000'), ('dotted', 4, '000000')
plain = lambda first='': [('', [('', lines('a', 3)), ('', lines('b', 3))]), ('', [(first, lines('cut', 30)), ('', lines('short', 5))]), ('', [('', lines('c', 3)), ('', lines('d', 3))])]
red = '<w:tcBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="0000FF"/><w:bottom w:val="single" w:sz="12" w:space="0" w:color="FF0000"/></w:tcBorders>'
short = [('<w:cantSplit/>', [('', lines(f'a{i}l', 3)), ('', lines(f'b{i}l', 3))]) for i in range(10)]
merged = [('<w:cantSplit/>', [(start + red, lines('M', 28)) if i == 0 else (on + red, p()), ('', lines(f'b{i}l', 3))]) for i in range(8)]
bodies = {f'cut-lines-{name}': lines('p', 30) + table(rows, (2400, 2400), border('tblBorders', outer, inner)) + p('end') for name, rows, outer, inner in (
    ('single', plain(), thin, thin), ('inside', plain(), thick, dotted), ('outer', plain(), thick, None), ('bottom', plain(red), thin, thin), ('none', plain(), None, None), ('merged', merged, thin, thin),
    ('rows', short, thick, None), ('long', [('<w:cantSplit/>', [('', lines(f'a{i}l', 3)), ('', lines(f'b{i}l', 3))]) for i in range(40)], thick, None), ('header', [('<w:tblHeader/>', [('', p('h1')), ('', p('h2'))])] + plain(), thick, dotted))}
# right to left: 3 pt red on the side w:left names, 3 pt blue on the one w:right names, no line between the columns; nested: a table with a thick frame alone in a cell of one with a thin one and dotted inner lines
sides = '<w:tblBorders><w:top w:val="single" w:sz="18" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="24" w:space="0" w:color="FF0000"/><w:bottom w:val="single" w:sz="18" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="24" w:space="0" w:color="0000FF"/></w:tblBorders>'
bodies['cut-lines-rtl'] = lines('p', 30) + table(plain(), (2400, 2400), sides).replace('<w:tblPr>', '<w:tblPr><w:bidiVisual/>') + p('end')
inner = table([('', [('', lines('n', 2)), ('', lines('m', 2))]), ('', [('', lines('o', 2)), ('', lines('q', 2))])], (1500, 1500), border('tblBorders', thick, None))
bodies['cut-lines-nested'] = table([('', [('', inner + p('under')), ('', p('b0'))]), ('', [('', p('a1')), ('', p('b1'))])], (3600, 2400), border('tblBorders', thin, dotted)) + p('end')
# thick: 6 pt dashed lines everywhere, the page ends between two rows; thick-over: the same beside a cell over all rows, which goes on: the lines whole at the foot and at the head, and none on a letter
fat, over = ('dashed', 48, 'FF0000'), [('<w:cantSplit/>', [(start if i == 0 else on, lines('M', 30) if i == 0 else p()), ('', lines(f'b{i}l', 3))]) for i in range(12)]
bodies |= {f'cut-lines-{name}': lines('p', 30) + table(rows, (2400, 2400), border('tblBorders', fat, fat)) + p('end') for name, rows in (('thick', short), ('thick-over', over))}
# inner: a blue table in a cell of a red one, both 1.5 pt: each part is closed, the blue one inside the red one. cut: a row of it is cut; rows: the page ends between two of its rows; deep: a third one in it, 0.5 pt
blue, redline, hair = ('single', 12, '0000FF'), ('single', 12, 'FF0000'), ('single', 4, '000000')
into = lambda cell: lines('p', 30) + table([('', [('', p('before') + cell + p('after')), ('', lines('s', 3))])], (3200, 1600), border('tblBorders', redline, redline)) + p('end')
within = lambda rows: table(rows, (1400, 1400), border('tblBorders', blue, blue))
bodies |= {'cut-lines-inner-cut': into(within([('', [('', lines('a', 2)), ('', lines('b', 2))]), ('', [('', lines('x', 30)), ('', lines('y', 5))])])), 'cut-lines-inner-rows': into(within(short)),
           'cut-lines-inner-deep': into(within([('', [('', p('in') + table([('', [('', lines('q', 30))])], (1000,), border('tblBorders', hair, hair)) + p('out')), ('', lines('y', 3))])]))}
# low: the page ends between two rows beside a cell over all of them whose text goes on lower than the last one there, which reaches down to it; inner-low: that in a cell
low = [('<w:cantSplit/>', [(start if i == 0 else on, lines('M', 40) if i == 0 else p()), ('', lines(f'b{i}l', 3 if i < 4 else 15))]) for i in range(7)]
bodies |= {'cut-lines-low': lines('p', 30) + table(low, (2400, 2400), border('tblBorders', redline, redline)) + p('end'), 'cut-lines-inner-low': into(within(low))}
# inner-stair: as inner-low, with a third cell, over the rows of the first page alone: it ends with the last one there, as low
stair = [(properties, [(start if i in (0, 4) else on, p('A' + str(i)) if i in (0, 4) else p())] + cells) for i, (properties, cells) in enumerate(low)]
bodies['cut-lines-inner-stair'] = into(table(stair, (800, 1000, 1000), border('tblBorders', blue, blue)))
# inner-wide: as inner-low, the inner table wider than its cell, with lines of 4.5 pt and a ground in each cell; the next cell's text stands beside all of it
ground = lambda fill: f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>'
wide = table([(properties, [(more + ground('FFFFAA'), first), ('' + ground('CCE5FF'), second)]) for properties, ((more, first), (_, second)) in low], (1400, 2600), border('tblBorders', ('single', 36, '0000FF'), ('single', 36, '0000FF')))
bodies['cut-lines-inner-wide'] = lines('p', 30) + table([('', [('', p('before') + wide + p('after')), (ground('DDFFDD'), lines('s', 50))])], (3200, 2400), border('tblBorders', ('single', 36, 'C00000'), ('single', 36, 'C00000'))) + p('end')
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
