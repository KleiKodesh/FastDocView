# footnote-tables-v1.docx: tables in footnotes, one narrower and one wider than the text area; their widths are "auto", their columns say how wide they are.
# rtl-tables-v1.docx: narrow tables in a right-to-left section, right-to-left (bidiVisual) and not, with each w:jc and with an indent; rtl-tables-15-v1.docx: the same as Word 2013 and later lay it out.
# wide-places-v1.docx: tables wider than the text area (540 pt in 468), their width stated or only their columns', with each w:jc, left-to-right and right-to-left; wide-places-v1.rtf: rows as wide with \\trql, \\trqc, \\trqr.
# off-paper-v1.docx: tables of 600 pt, more than the paper holds beside the margin, right-to-left and not, in a left-to-right section; off-paper-rtl-v1.docx (and -14-, as Word 2010 lays it out): in a right-to-left one; wide-rtl-v1.docx,
# near-rtl-v1.docx: tables of 480 and 440 pt there, with an indent of 36 pt inwards and outwards too.
# python3 make-table-place-fixtures.py
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
def paragraph(text, inner='', bidi=False): return f'<w:p>{"<w:pPr><w:bidi/></w:pPr>" if bidi else ""}{inner}<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'
def table(texts, widths, before='', after=''):
    line = '<w:tblBorders>' + ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
    margins = '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
    return (f'<w:tbl><w:tblPr>{before}<w:tblW w:w="0" w:type="auto"/>{after}{line}<w:tblLayout w:type="fixed"/>{margins}</w:tblPr><w:tblGrid>' + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid><w:tr>'
            + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>{paragraph(t)}</w:tc>' for t, w in zip(texts, widths)) + '</w:tr></w:tbl>')
def save(name, body, section='', footnotes=None, mode=14):
    kinds = [('document', 'document.main'), ('settings', 'settings'), ('styles', 'styles')] + ([('footnotes', 'footnotes')] if footnotes else [])
    types = HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + ''.join(f'<Override PartName="/word/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>' for part, kind in kinds) + '</Types>'
    office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="{office}/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
    page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
    parts = {'[Content_Types].xml': types, '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([(part, part + '.xml') for part, _ in kinds[1:]]),
             'word/document.xml': HEAD + f'<w:document {W}><w:body>{body}<w:sectPr>{page}{section}</w:sectPr></w:body></w:document>',
             'word/settings.xml': HEAD + f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>',
             'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>'}
    if footnotes: parts['word/footnotes.xml'] = HEAD + f'<w:footnotes {W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>{footnotes}</w:footnotes>'
    with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), name), 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2026, 12, 31, 0, 0, 0)), text)
reference = lambda n: f'<w:r><w:footnoteReference w:id="{n}"/></w:r>'
note = lambda n, name, widths: f'<w:footnote w:id="{n}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> note {n}</w:t></w:r></w:p>{table([name + "A", name + "B", name + "C"], widths)}{paragraph("after")}</w:footnote>'
save('footnote-tables-v1.docx', paragraph('one', reference(1)) + paragraph('two', reference(2)), footnotes=note(1, 'narrow', [2000, 3000, 1500]) + note(2, 'wide', [4000, 4400, 2400]))
cases = [('plain', '', ''), ('left', '<w:jc w:val="left"/>', ''), ('center', '<w:jc w:val="center"/>', ''), ('right', '<w:jc w:val="right"/>', ''), ('indent', '<w:tblInd w:w="720" w:type="dxa"/>', '')]
body = ''.join(paragraph(f'{kind}-{name}', bidi=True) + table([f'{kind}{name}A', f'{kind}{name}B'], [2400, 1800], before, after)
               for kind, before in (('bidi', '<w:bidiVisual/>'), ('ltr', '')) for name, after, _ in cases) + paragraph('end', bidi=True)
for mode, name in (14, 'rtl-tables-v1.docx'), (15, 'rtl-tables-15-v1.docx'): save(name, body, '<w:bidi/>', mode=mode)
stated = '<w:tblW w:w="10800" w:type="dxa"/>'
def wide(kind, before, name, after, how):
    text = table([f'{kind}{name}{how}A', f'{kind}{name}{how}B'], [6000, 4800], before, after)
    return paragraph(f'{kind}-{name}-{how}') + (text.replace('<w:tblW w:w="0" w:type="auto"/>', stated) if how == 'stated' else text)
save('wide-places-v1.docx', ''.join(wide(kind, before, name, after, how) for kind, before in (('ltr', ''), ('bidi', '<w:bidiVisual/>')) for name, after, _ in cases[1:4] for how in ('stated', 'columns')) + paragraph('end'))
line = ''.join(rf'\clbrdr{side}\brdrs\brdrw10 ' for side in 'tlbr')
rows = ''.join(rf'\pard\plain\fs20 {name}\par\trowd{word}\trgaph108\trleft0{direction}{line}\cellx6000{line}\cellx10800\pard\plain\fs20\intbl {name}A\cell {name}B\cell\row' + '\n'
               for direction, kind in (('', 'ltr'), (r'\rtlrow', 'rtl')) for name, word in ((kind + 'left', r'\trql'), (kind + 'center', r'\trqc'), (kind + 'right', r'\trqr')))
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'wide-places-v1.rtf'), 'w', newline='\n') as out:
    out.write(r'{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440' + '\n' + rows + r'\pard\plain end\par}')
def far(name, columns, places, section='', mode=15):
    save(name, ''.join(paragraph(f'{kind}-{place}', bidi=bool(section)) + table([f'{kind}{place}{cell}' for cell in 'ABC'], columns, before, after).replace('<w:tblW w:w="0" w:type="auto"/>', f'<w:tblW w:w="{sum(columns)}" w:type="dxa"/>')
                       for kind, before in (('ltr', ''), ('bidi', '<w:bidiVisual/>')) for place, after in places) + paragraph('end', bidi=bool(section)), section, mode=mode)
places = [(name, after) for name, after, _ in cases[:1] + cases[2:4]]
indents = [('indent', cases[4][1]), ('minus', '<w:tblInd w:w="-720" w:type="dxa"/>')]
far('off-paper-v1.docx', [4000] * 3, places)
far('off-paper-rtl-v1.docx', [4000] * 3, places + indents, '<w:bidi/>')
far('off-paper-rtl-14-v1.docx', [4000] * 3, places, '<w:bidi/>', mode=14)
far('wide-rtl-v1.docx', [3200] * 3, places + indents, '<w:bidi/>')
far('near-rtl-v1.docx', [2933] * 3, places + indents, '<w:bidi/>')
