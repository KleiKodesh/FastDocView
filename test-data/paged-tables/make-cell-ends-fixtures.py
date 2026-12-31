# cell-ends-v1.docx, .rtf: how high a row is by the paragraph its first cell ends with: an empty one alone, after text, larger than the text, several, after a table in the cell, and rows with nothing in them.
# The second cell names the row ("xmark"): from one name to the next is the row's height.   python3 make-cell-ends-fixtures.py
import os, zipfile
here = os.path.dirname(os.path.abspath(__file__))
# (name, what the cell holds: a text, '' for an empty paragraph, 'T' a table of one row, (text, half points) a size of its own)
cases = [('plain', ['k']), ('mark', ['a', 'b', '']), ('nothing', ['']), ('two', ['', '']), ('three', ['c', '', '', '']), ('nested', ['T', '']), ('nestedk', ['T', 'k']), ('nestedtwo', ['T', '', '']), ('textnested', ['a', 'T', '']),
         ('nestedbig', ['T', ('', 40)]), ('big', ['a', ('', 40)]), ('bigalone', [('', 40)]), ('last', ['k'])]
split = lambda one: one if isinstance(one, tuple) else (one, 20)
# .docx
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
def p(text, size=20): run = f'<w:rPr><w:sz w:val="{size}"/></w:rPr>'; return f'<w:p><w:pPr>{run}</w:pPr>' + (f'<w:r>{run}<w:t>{text}</w:t></w:r>' if text else '') + '</w:p>'
borders = '<w:tblBorders>' + ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
def table(rows, widths):
    return (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/>{borders}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{"".join(f"<w:gridCol w:w=%s/>" % chr(34).join(["", str(width), ""]) for width in widths)}</w:tblGrid>'
            + ''.join('<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{cell}</w:tc>' for width, cell in zip(widths, row)) + '</w:tr>' for row in rows) + '</w:tbl>')
inner = table([(p('n'), p('m'))], (900, 900))
body = table([(''.join(inner if one == 'T' else p(*split(one)) for one in cell), p('x' + name)) for name, cell in cases] + [(p(''), p(''))] * 2, (3000, 3000)) + p('end')
relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
kinds = ('document', 'settings', 'styles')
parts = {'[Content_Types].xml': HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
         + ''.join(f'<Override PartName="/word/{kind}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}{".main" if kind == "document" else ""}+xml"/>' for kind in kinds) + '</Types>',
         '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([(kind, kind + '.xml') for kind in kinds[1:]]),
         'word/document.xml': HEAD + f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
         'word/settings.xml': HEAD + f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
         'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style></w:styles>'}
with zipfile.ZipFile(os.path.join(here, 'cell-ends-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
    for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2027, 1, 1, 0, 0, 0)), text)
# .rtf: the paragraph a cell ends with is ended by \cell alone, without \par
line = ''.join(rf'\clbrdr{side}\brdrs\brdrw10' for side in 'tlbr')
definition = lambda edges: r'\trowd\trgaph108' + ''.join(line + rf'\cellx{edge}' for edge in edges)
nested = r'\pard\plain\intbl\itap2\fs20 n\nestcell m\nestcell{\*\nesttableprops' + definition((900, 1800)) + r'\nestrow}{\nonesttables\par}'
def cell(content):
    out = ''
    for i, one in enumerate(content):
        if one == 'T': out += nested; continue
        text, size = split(one)
        out += rf'\pard\plain\intbl\itap1\fs{size} {text}' + (r'\par' if i < len(content) - 1 else r'\cell') + '\n'
    return out
rows = ''.join(definition((3000, 6000)) + '\n' + cell(content) + cell(['x' + name]) + r'\row' + '\n' for name, content in cases) + (definition((3000, 6000)) + '\n' + cell(['']) + cell(['']) + r'\row' + '\n') * 2
with open(os.path.join(here, 'cell-ends-v1.rtf'), 'w', newline='\n') as out:
    out.write(r'{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440' + '\n' + rows + r'\pard\plain\fs20 end\par}')
