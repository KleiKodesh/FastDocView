# auto-space-v1.docx: where the "auto" space before and after a paragraph (w:beforeAutospacing, w:afterAutospacing: 14 pt) counts for nothing: first in the document, first and last in a cell, in a list, beside a nested
# table, in a content control. auto-space-off-v1.docx: the same with w:doNotUseHTMLParagraphAutoSpacing. Each row's second cell holds a plain paragraph. python3 make-auto-space-fixture.py
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
AUTO = '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/>'
LIST = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
def p(text, properties=AUTO): return f'<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>'
borders = '<w:tblBorders>' + ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
def table(rows, width=4000):
    return (f'<w:tbl><w:tblPr><w:tblW w:w="{2 * width}" w:type="dxa"/>{borders}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="{width}"/><w:gridCol w:w="{width}"/></w:tblGrid>'
            + ''.join('<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{cell}</w:tc>' for cell in row) + '</w:tr>' for row in rows) + '</w:tbl>')
sdt = lambda inner: f'<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>{inner}</w:sdtContent></w:sdt>'
cases = [('one', p('one')), ('two', p('two') + p('twoB')), ('list', p('list', LIST + AUTO)), ('lists', p('lists', LIST + AUTO) + p('listsB', LIST + AUTO)), ('mark', '<w:bookmarkStart w:id="1" w:name="m"/>' + p('mark') + '<w:bookmarkEnd w:id="1"/>'),
         ('nested', table([(p('nested'), p('n', ''))], 1500) + p('nestedB')), ('control', sdt(p('control'))), ('controls', sdt(p('controls') + p('controlsB'))), ('plain', p('plain', '')), ('empty', p('') + p('emptyB') + p(''))]
body = p('first') + p('second') + table([(cell, p('x' + name, '')) for name, cell in cases]) + p('after') + p('end', '')
def save(name, off):
    office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    kinds = [('document', 'document.main'), ('settings', 'settings'), ('styles', 'styles'), ('numbering', 'numbering')]
    relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="{office}/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
    parts = {'[Content_Types].xml': HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + ''.join(f'<Override PartName="/word/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>' for part, kind in kinds) + '</Types>',
             '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([(part, part + '.xml') for part, _ in kinds[1:]]),
             'word/document.xml': HEAD + f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
             'word/settings.xml': HEAD + f'<w:settings {W}><w:compat>{"<w:doNotUseHTMLParagraphAutoSpacing/>" if off else ""}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
             'word/styles.xml': HEAD + f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>',
             'word/numbering.xml': HEAD + f'<w:numbering {W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'}
    with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), name), 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2026, 12, 31, 0, 0, 0)), text)
save('auto-space-v1.docx', False)
save('auto-space-off-v1.docx', True)
