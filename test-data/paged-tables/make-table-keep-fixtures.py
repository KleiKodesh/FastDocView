"""Tables whose rows keep with the next (Word's table keep), for word-pdf.yml (paragraphInfo: Word's page of every paragraph) and
the app's live check (notebook-live only_page_layout reads table-keep-v1.docx). Run: python make-table-keep-fixtures.py"""
import zipfile

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
PACKAGE = 'http://schemas.openxmlformats.org/package/2006'
OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
TYPES = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
SECTION = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
           'w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')
KEEP = '<w:keepNext/>'
# no borders and no cell margins above and below, said on each table: a row is a line of text high in Word and in every reader
PLAIN_CELLS = ('<w:tblW w:w="0" w:type="auto"/><w:tblBorders>' + ''.join(f'<w:{side} w:val="nil"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
               + '</w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/></w:tblCellMar>')


def write(path, body, normal='', styles='', mode=15):
    """normal: the default paragraph style's pPr; mode: Word's compatibility mode (None: no settings.xml, Word reads it as 12)."""
    parts = {
        'word/document.xml': f'{HEAD}<w:document {W}><w:body>{body}{SECTION}</w:body></w:document>',
        'word/styles.xml': f'{HEAD}<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
                           '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>'
                           f'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr>{normal}</w:pPr></w:style>'
                           '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
                           '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>'
                           f'</w:tblCellMar></w:tblPr></w:style>{styles}</w:styles>',
    }
    if mode is not None:
        parts['word/settings.xml'] = (f'{HEAD}<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" '
                                      f'w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>')
    kinds = [name[5:-4] for name in parts if name != 'word/document.xml']
    parts['[Content_Types].xml'] = (f'{HEAD}<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                                    f'<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{TYPES}.document.main+xml"/>'
                                    + ''.join(f'<Override PartName="/word/{kind}.xml" ContentType="{TYPES}.{kind}+xml"/>' for kind in kinds) + '</Types>')
    parts['_rels/.rels'] = f'{HEAD}<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>'
    parts['word/_rels/document.xml.rels'] = (f'{HEAD}<Relationships xmlns="{PACKAGE}/relationships">'
                                             + ''.join(f'<Relationship Id="rId{i + 1}" Type="{OFFICE}/{kind}" Target="{kind}.xml"/>' for i, kind in enumerate(kinds)) + '</Relationships>')
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as package:
        for name in sorted(parts, key=lambda n: (n != '[Content_Types].xml', n)):
            entry = zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0))
            entry.compress_type = zipfile.ZIP_DEFLATED
            package.writestr(entry, parts[name])


def paragraph(text, properties=''):
    return f'<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>'


def table(name, rows, lines, properties='', style='', bidi=''):
    """`rows` rows; the first cell holds `lines` paragraphs, each with `properties`, the second cell one plain paragraph."""
    row = lambda i: ('<w:tr><w:tc>' + ''.join(paragraph(f'{name} row {i} line {line}', properties + bidi) for line in range(lines))
                     + f'</w:tc><w:tc>{paragraph(f"{name} row {i} side", bidi)}</w:tc></w:tr>')
    return (f'<w:tbl><w:tblPr>{style}{"<w:bidiVisual/>" if bidi else ""}{PLAIN_CELLS}</w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>'
            + ''.join(row(i) for i in range(rows)) + '</w:tbl>')


# 1: LibreOffice's tdf91083_tableKeep2 layout: two lines of text, a paragraph that keeps, a kept table taller than a page.
# 2: 22 lines of text, then a kept table taller than a page. Right to left; also without a compatibility mode.
BIDI = '<w:bidi/>'
two_tables = (paragraph('One text 0', BIDI) + paragraph('One text 1', BIDI) + paragraph('One title', KEEP + BIDI) + table('One', 40, 2, KEEP, bidi=BIDI)
              + paragraph('One after', BIDI) + paragraph('Two text 0', '<w:pageBreakBefore/>' + BIDI) + ''.join(paragraph(f'Two text {i}', BIDI) for i in range(1, 22))
              + table('Two', 40, 2, KEEP, bidi=BIDI) + paragraph('Two after', BIDI))
write('table-keep-v1.docx', two_tables)
write('table-keep-no-mode-v1.docx', two_tables, mode=None)

# where the keep comes from: each case 22 lines of text on a new page, then its table. Short: fits on a page, not below the text;
# tall: taller than a page; Many: 70 rows (LibreOffice's emulation never keeps more than 64)
styles = ('<w:style w:type="paragraph" w:styleId="Kept"><w:name w:val="Kept"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/></w:pPr></w:style>'
          '<w:style w:type="table" w:styleId="KeepTable"><w:name w:val="KeepTable"/><w:basedOn w:val="TableNormal"/><w:pPr><w:keepNext/></w:pPr></w:style>')
KEPT, TABLE_STYLE = '<w:pStyle w:val="Kept"/>', '<w:tblStyle w:val="KeepTable"/>'
cases = [('ShortPlain', 48, 1, '', ''), ('ShortDirect', 48, 1, KEEP, ''), ('ShortStyle', 48, 1, KEPT, ''), ('ShortTableStyle', 48, 1, '', TABLE_STYLE),
         ('TallPlain', 40, 2, '', ''), ('TallDirect', 40, 2, KEEP, ''), ('TallStyle', 40, 2, KEPT, ''), ('TallTableStyle', 40, 2, '', TABLE_STYLE),
         ('ManyDirect', 70, 1, KEEP, '')]
write('table-keep-sources-v1.docx', ''.join(
    ''.join(paragraph(f'{name} text {i}', '<w:pageBreakBefore/>' if i == 0 else '') for i in range(22))
    + table(name, rows, lines, properties, style) + paragraph(f'{name} after') for name, rows, lines, properties, style in cases), styles=styles)

# what Word asks of a row, and a kept table after a paragraph that keeps (a title): each case on a new page, `lines` lines of text, its
# titles, its table; rows as (paragraphs of the first cell, paragraphs of the second cell, row properties), a paragraph = its pPr.
# A page holds 60 lines, so a table of 60 rows fits alone and not below a title. With and without compatibility mode 15.
K, P = [KEEP], ['']
def rows_table(name, rows):
    cell = lambda i, side, items: '<w:tc>' + ''.join(paragraph(f'{name} row {i}{side}', item) for item in items) + '</w:tc>'
    return (f'<w:tbl><w:tblPr>{PLAIN_CELLS}</w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>'
            + ''.join(f'<w:tr>{properties}' + cell(i, '', first) + cell(i, ' side', second) + '</w:tr>' for i, (first, second, properties) in enumerate(rows)) + '</w:tbl>')
keeping, plain = (K, P, ''), (P, P, '')
rules = [('SecondCell', 22, 0, [(P, K, '')] * 48), ('SecondLine', 22, 0, [(['', KEEP], ['', ''], '')] * 24), ('FirstLine', 22, 0, [([KEEP, ''], ['', ''], '')] * 24),
         ('AllButLast', 22, 0, [keeping] * 47 + [plain]), ('AllButMiddle', 22, 0, [keeping] * 24 + [plain] + [keeping] * 23), ('FirstRows', 22, 0, [keeping] * 20 + [plain] * 28),
         ('PlainHeader', 22, 0, [(P, P, '<w:trPr><w:tblHeader/></w:trPr>')] + [keeping] * 47), ('TallAllButLast', 22, 0, [keeping] * 79 + [plain]),
         ('TitleShort', 22, 1, [keeping] * 48), ('TitleFull', 22, 1, [keeping] * 60), ('TitleTall', 22, 1, [keeping] * 64), ('TwoTitlesTall', 22, 2, [keeping] * 80),
         ('TopTitleTall', 0, 1, [keeping] * 80), ('TopTitleShort', 0, 1, [keeping] * 48), ('TopTall', 0, 0, [keeping] * 80), ('TitleTallPlain', 58, 1, [plain] * 80),
         ('LineTall', 1, 0, [keeping] * 80), ('ManyPages', 22, 0, [keeping] * 130)]
def rules_body():
    body = ''
    for name, lines, titles, rows in rules:
        body += ''.join(paragraph(f'{name} text {i}', '<w:pageBreakBefore/>' if i == 0 else '') for i in range(lines))
        body += ''.join(paragraph(f'{name} title {i}', KEEP + ('<w:pageBreakBefore/>' if lines == 0 and i == 0 else '')) for i in range(titles))
        if lines == 0 and titles == 0: body += paragraph(f'{name} text 0', '<w:pageBreakBefore/>').replace(f'{name} text 0', f'{name} break').replace('</w:r></w:p>', '<w:br w:type="page"/></w:r></w:p>')
        body += rows_table(name, rows) + paragraph(f'{name} after')
    return body
write('table-keep-rules-v1.docx', rules_body())
write('table-keep-rules-no-mode-v1.docx', rules_body(), mode=None)

# the default paragraph style keeps with the next: does a paragraph naming a style that does not exist (or is of another type) get it?
write('unknown-style-keep-v1.docx',
      paragraph('no style') + paragraph('unknown style', '<w:pStyle w:val="Missing"/>') + paragraph('style not based on Normal', '<w:pStyle w:val="Alone"/>')
      + paragraph('character style id', '<w:pStyle w:val="Letters"/>') + paragraph('end'), normal=KEEP,
      styles='<w:style w:type="paragraph" w:styleId="Alone"><w:name w:val="Alone"/></w:style><w:style w:type="character" w:styleId="Letters"><w:name w:val="Letters"/></w:style>')
