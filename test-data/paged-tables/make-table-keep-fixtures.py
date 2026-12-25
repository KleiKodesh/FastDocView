"""Tables whose rows keep with the next (Word's table keep), for word-pdf.yml (textPages: Word's page of every text) and
playwright/wordPagesCheck.mjs; the app's live check (notebook-live only_page_layout) opens table-keep-v2.docx and
table-keep-no-mode-v2.docx. A file whose bytes change gets the next version number. Run: python make-table-keep-fixtures.py"""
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


def write(path, body, normal='', styles='', mode=15, defaults='', normal_run='', section=SECTION, compat=''):
    """normal: the default paragraph style's pPr (normal_run: its rPr); defaults: the document defaults' pPr; mode: Word's compatibility mode (None: none is written, and no settings.xml without `compat`; Word reads it as 12)."""
    parts = {
        'word/document.xml': f'{HEAD}<w:document {W}><w:body>{body}{section}</w:body></w:document>',
        'word/styles.xml': f'{HEAD}<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
                           '<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault>'
                           + (f'<w:pPrDefault><w:pPr>{defaults}</w:pPr></w:pPrDefault>' if defaults else '<w:pPrDefault/>') + '</w:docDefaults>'
                           f'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr>{normal}</w:pPr>{f"<w:rPr>{normal_run}</w:rPr>" if normal_run else ""}</w:style>'
                           '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
                           '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>'
                           f'</w:tblCellMar></w:tblPr></w:style>{styles}</w:styles>',
    }
    if mode is not None or compat:
        setting = '' if mode is None else f'<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/>'
        parts['word/settings.xml'] = f'{HEAD}<w:settings {W}><w:compat>{compat}{setting}</w:compat></w:settings>'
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
write('table-keep-v2.docx', two_tables)
write('table-keep-no-mode-v2.docx', two_tables, mode=None)

# where the keep comes from: each case 22 lines of text on a new page, then its table. Short: fits on a page, not below the text;
# tall: taller than a page; Many: 70 rows (LibreOffice's emulation never keeps more than 64)
styles = ('<w:style w:type="paragraph" w:styleId="Kept"><w:name w:val="Kept"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/></w:pPr></w:style>'
          '<w:style w:type="table" w:styleId="KeepTable"><w:name w:val="KeepTable"/><w:basedOn w:val="TableNormal"/><w:pPr><w:keepNext/></w:pPr></w:style>')
KEPT, TABLE_STYLE = '<w:pStyle w:val="Kept"/>', '<w:tblStyle w:val="KeepTable"/>'
cases = [('ShortPlain', 48, 1, '', ''), ('ShortDirect', 48, 1, KEEP, ''), ('ShortStyle', 48, 1, KEPT, ''), ('ShortTableStyle', 48, 1, '', TABLE_STYLE),
         ('TallPlain', 40, 2, '', ''), ('TallDirect', 40, 2, KEEP, ''), ('TallStyle', 40, 2, KEPT, ''), ('TallTableStyle', 40, 2, '', TABLE_STYLE),
         ('ManyDirect', 70, 1, KEEP, '')]
sources = ''.join(
    ''.join(paragraph(f'{name} text {i}', '<w:pageBreakBefore/>' if i == 0 else '') for i in range(22))
    + table(name, rows, lines, properties, style) + paragraph(f'{name} after') for name, rows, lines, properties, style in cases)
write('table-keep-sources-v2.docx', sources, styles=styles)
write('table-keep-sources-no-mode-v1.docx', sources, styles=styles, mode=None)

# the keep in the document defaults: the cells' paragraphs have only that; the text outside turns it off in its style, or is in
# a style that turns it off in the last case's cells
free = '<w:pStyle w:val="Free"/>'
free_style = '<w:style w:type="paragraph" w:styleId="Free"><w:name w:val="Free"/><w:pPr><w:keepNext w:val="0"/></w:pPr></w:style>'
def defaults_body():
    return ''.join(''.join(paragraph(f'{name} text {i}', free + ('<w:pageBreakBefore/>' if i == 0 else '')) for i in range(22))
                   + table(name, rows, 1, properties) + paragraph(f'{name} after', free)
                   for name, rows, properties in [('DefaultShort', 48, ''), ('DefaultTall', 80, ''), ('DefaultOff', 48, free)])
write('table-keep-defaults-v1.docx', defaults_body(), styles=free_style, defaults=KEEP)
write('table-keep-defaults-no-mode-v1.docx', defaults_body(), styles=free_style, defaults=KEEP, mode=None)

# what Word asks of a row, and a kept table after a paragraph that keeps (a title): each case on a new page, `lines` lines of text, its
# titles, its table; rows as (paragraphs of the first cell, paragraphs of the second cell, row properties), a paragraph = its pPr.
# A page holds 60 lines, so a table of 60 rows fits alone and not below a title. In compatibility modes 11, 12, 14, 15 and none.
K, P = [KEEP], ['']
HEADER = '<w:trPr><w:tblHeader/></w:trPr>'
NESTED, NESTED_FREE, EMPTY = 'nested', 'nested free', '<!--empty-->'       # a table of one keeping (not keeping) row in place of a paragraph; a paragraph without text
def rows_table(name, rows):
    def item(i, side, properties):
        if properties in (NESTED, NESTED_FREE):
            return (f'<w:tbl><w:tblPr>{PLAIN_CELLS}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>'
                    + paragraph(f'{name} inner {i}', KEEP if properties == NESTED else '') + '</w:tc></w:tr></w:tbl>')
        if EMPTY in properties: return f'<w:p><w:pPr>{properties.replace(EMPTY, "")}</w:pPr></w:p>'
        return paragraph(f'{name} row {i}{side}', properties)
    def cell(i, side, items):
        if items is None: return ''
        width = '<w:tcW w:w="4500" w:type="dxa"/>'
        if items[0].startswith('<w:vMerge'): width, items = width + items[0], items[1:]
        return f'<w:tc><w:tcPr>{width}</w:tcPr>' + ''.join(item(i, side, one) for one in items) + '</w:tc>'
    # a first cell without text: the row is named by its second cell
    named_by_second = lambda first: any(EMPTY in one for one in first)
    return (f'<w:tbl><w:tblPr>{PLAIN_CELLS}</w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>'
            + ''.join(f'<w:tr>{"" if properties == "merge" else properties}' + cell(i, '', first) + cell(i, '' if named_by_second(first) else ' side', second) + '</w:tr>'
                      for i, (first, second, properties) in enumerate(rows)) + '</w:tbl>')
keeping, plain = (K, P, ''), (P, P, '')
rules = [('SecondCell', 22, 0, [(P, K, '')] * 48), ('SecondLine', 22, 0, [(['', KEEP], ['', ''], '')] * 24), ('FirstLine', 22, 0, [([KEEP, ''], ['', ''], '')] * 24),
         ('AllButLast', 22, 0, [keeping] * 47 + [plain]), ('AllButMiddle', 22, 0, [keeping] * 24 + [plain] + [keeping] * 23), ('FirstRows', 22, 0, [keeping] * 20 + [plain] * 28),
         ('PlainHeader', 22, 0, [(P, P, HEADER)] + [keeping] * 47), ('TallAllButLast', 22, 0, [keeping] * 79 + [plain]),
         ('TitleShort', 22, 1, [keeping] * 48), ('TitleFull', 22, 1, [keeping] * 60), ('TitleTall', 22, 1, [keeping] * 64), ('TwoTitlesTall', 22, 2, [keeping] * 80),
         ('TopTitleTall', 0, 1, [keeping] * 80), ('TopTitleShort', 0, 1, [keeping] * 48), ('TopTall', 0, 0, [keeping] * 80), ('TitleTallPlain', 58, 1, [plain] * 80),
         ('LineTall', 1, 0, [keeping] * 80), ('ManyPages', 22, 0, [keeping] * 130),
         # the group a keep makes, against the page: exactly a page, with and without the title, and the line after it
         ('Exact', 22, 0, [keeping] * 60), ('TitleExact', 22, 1, [keeping] * 59), ('TitleOneLess', 22, 1, [keeping] * 58),
         # a table that keeps only in part, after a title: the last row free, the first rows kept (fitting on a page and not)
         ('TitleAllButLast', 22, 1, [keeping] * 47 + [plain]), ('TitleFullLast', 22, 1, [keeping] * 59 + [plain]), ('TitleTallLast', 22, 1, [keeping] * 79 + [plain]),
         ('TitleFirstRows', 45, 1, [keeping] * 20 + [plain] * 28), ('TitleTallFirst', 22, 1, [keeping] * 70 + [plain] * 20), ('TitleFirstRowPlain', 22, 1, [plain] + [keeping] * 70),
         # repeated header rows that do not keep: one or two of them, a table taller than a page, after a title; and one that does
         ('TwoHeaders', 22, 0, [(P, P, HEADER)] * 2 + [keeping] * 46), ('TallHeader', 22, 0, [(P, P, HEADER)] + [keeping] * 79), ('TitleHeader', 22, 1, [(P, P, HEADER)] + [keeping] * 40),
         ('TitleTallHeader', 22, 1, [(P, P, HEADER)] + [keeping] * 79), ('KeptHeader', 22, 0, [(K, P, HEADER)] + [keeping] * 47),
         # the first cell: a table nested first in it, an empty paragraph (keeping or not), none of its own (w:gridBefore), a merged one going on
         ('NestedFirst', 22, 0, [([NESTED, KEEP], ['', ''], '')] * 16), ('EmptyKeeps', 22, 0, [([EMPTY + KEEP], P, '')] * 48), ('EmptyPlain', 22, 0, [([EMPTY], K, '')] * 48),
         ('GridBefore', 22, 0, [(K, None, '<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="4500" w:type="dxa"/></w:trPr>')] * 48),
         ('MergedKeeps', 22, 0, [(['<w:vMerge w:val="restart"/>', KEEP], P, 'merge'), (['<w:vMerge/>', EMPTY + KEEP], P, 'merge')] * 24),
         ('MergedPlain', 22, 0, [(['<w:vMerge w:val="restart"/>', KEEP], P, 'merge'), (['<w:vMerge/>', EMPTY], P, 'merge')] * 24)]
def rules_body(cases):
    body = ''
    for name, lines, titles, rows in cases:
        body += ''.join(paragraph(f'{name} text {i}', '<w:pageBreakBefore/>' if i == 0 else '') for i in range(lines))
        body += ''.join(paragraph(f'{name} title {i}', KEEP + ('<w:pageBreakBefore/>' if lines == 0 and i == 0 else '')) for i in range(titles))
        if lines == 0 and titles == 0: body += paragraph(f'{name} text 0', '<w:pageBreakBefore/>').replace(f'{name} text 0', f'{name} break').replace('</w:r></w:p>', '<w:br w:type="page"/></w:r></w:p>')
        body += rows_table(name, rows) + paragraph(f'{name} after')
    return body
for mode, label in ((11, 'mode-11-v1'), (12, 'mode-12-v1'), (14, 'mode-14-v1'), (15, 'mode-15-v2'), (None, 'no-mode-v2')):
    write(f'table-keep-rules-{label}.docx', rules_body(rules), mode=mode)

# more of the same: a nested table first in the cells of a table that does not fit; repeated header rows before rows that keep not at all
# or in part, at a page's last line and after a title there; and titles before kept tables in two columns
HEAD_ROW, KEPT_HEAD = (P, P, HEADER), (K, P, HEADER)
more = [('NestedLong', 22, 0, [([NESTED, KEEP], ['', ''], '')] * 24), ('NestedAlone', 22, 0, [([NESTED, ''], ['', ''], '')] * 24),
        ('HeaderFree', 59, 0, [HEAD_ROW] + [plain] * 10), ('TwoHeadersFree', 58, 0, [HEAD_ROW] * 2 + [plain] * 10), ('KeptHeaderFree', 59, 0, [KEPT_HEAD] + [plain] * 10),
        ('RowFree', 59, 0, [plain] * 11), ('TitleHeaderFree', 58, 1, [HEAD_ROW] + [plain] * 10), ('HeaderFirstRows', 45, 0, [HEAD_ROW] + [keeping] * 20 + [plain] * 28),
        ('TitleHeaderFirstRows', 45, 1, [HEAD_ROW] + [keeping] * 20 + [plain] * 28), ('TitleHeaderTallFirst', 22, 1, [HEAD_ROW] + [keeping] * 70 + [plain] * 20),
        ('TitleHeaderFull', 22, 1, [HEAD_ROW] + [keeping] * 59), ('TitleHeaderExact', 22, 1, [HEAD_ROW] + [keeping] * 58)]
# the nested table first in the cell does not keep, the paragraph after it does
write('table-keep-nested-v1.docx', rules_body([('NestedFree', 22, 0, [([NESTED_FREE, KEEP], ['', ''], '')] * 24)]))
two_columns = SECTION.replace('</w:sectPr>', '<w:cols w:num="2" w:space="720"/></w:sectPr>')
# one cell a row there, so every row is a line high in a column too
in_columns = [(name, lines, titles, [(first, None, properties) for first, _, properties in rows]) for name, lines, titles, rows in rules
              if name in ('SecondCell', 'AllButLast', 'PlainHeader', 'TallAllButLast', 'TitleShort', 'TitleFull', 'TitleTall', 'TwoTitlesTall', 'TopTitleTall', 'TopTall')]
for mode, label in ((15, 'v1'), (None, 'no-mode-v1')):
    write(f'table-keep-more-rules-{label}.docx', rules_body(more), mode=mode)
    write(f'table-keep-columns-{"v2" if mode else "no-mode-v2"}.docx', rules_body(in_columns).replace('w:w="4500"', 'w:w="2000"'), mode=mode, section=two_columns)

# the cases that tell the rules apart, for Word to save in its other formats (word-pdf.yml saveAs doc rtf odt, which opens them again
# in Word): table-keep-formats-*-word-v1.doc / .rtf / .odt are those files
KS = ['<w:pStyle w:val="KeepStyle"/>']
formats = [('Kept', 22, 0, [keeping] * 48), ('KeptByStyle', 22, 0, [(KS, P, '')] * 48), ('Over64Rows', 22, 0, [keeping] * 130),
           *(one for one in rules if one[0] in ('SecondCell', 'AllButLast', 'PlainHeader', 'TitleFull', 'TitleTall', 'TitleShort'))]
keep_style = f'<w:style w:type="paragraph" w:styleId="KeepStyle"><w:name w:val="KeepStyle"/><w:basedOn w:val="Normal"/><w:pPr>{KEEP}</w:pPr></w:style>'
write('table-keep-formats-mode-15-v1.docx', rules_body(formats), styles=keep_style)
write('table-keep-formats-no-mode-v1.docx', rules_body(formats), styles=keep_style, mode=None)

# the default paragraph style keeps with the next: does a paragraph naming a style that does not exist (or is of another type) get it?
write('unknown-style-keep-v1.docx',
      paragraph('no style') + paragraph('unknown style', '<w:pStyle w:val="Missing"/>') + paragraph('style not based on Normal', '<w:pStyle w:val="Alone"/>')
      + paragraph('character style id', '<w:pStyle w:val="Letters"/>') + paragraph('end'), normal=KEEP,
      styles='<w:style w:type="paragraph" w:styleId="Alone"><w:name w:val="Alone"/></w:style><w:style w:type="character" w:styleId="Letters"><w:name w:val="Letters"/></w:style>')

# the default paragraph style sets font, size, spacing, line height, indents and alignment, the document defaults others: which does a
# paragraph naming no paragraph style get, in the text and in a cell of a table with a style of its own?
styled = ('<w:style w:type="character" w:styleId="Letters2"><w:name w:val="Letters2"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Alone"><w:name w:val="Alone"/></w:style>'
          '<w:style w:type="table" w:styleId="Look"><w:name w:val="Look"/><w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:style>')
named = [('no style', ''), ('unknown style', 'NotThere'), ('character style id', 'Letters2'), ('table style id', 'Look'), ('style not based on Normal', 'Alone')]
as_style = lambda one: f'<w:pStyle w:val="{one}"/>' if one else ''
write('unknown-style-format-v1.docx', ''.join(paragraph(f'text {name}', as_style(style)) for name, style in named)
      + f'<w:tbl><w:tblPr><w:tblStyle w:val="Look"/>{PLAIN_CELLS}</w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>'
      + ''.join(f'<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>{paragraph(f"cell {name}", as_style(style))}</w:tc></w:tr>' for name, style in named) + '</w:tbl>' + paragraph('end'),
      normal='<w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/><w:ind w:left="720" w:firstLine="360"/><w:jc w:val="right"/>', styles=styled,
      normal_run='<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/>')

# repeated header rows that leave little or no room under them, rows that may not split and rows taller than the page: 43 lines a page.
# A row is (header, keeps, may not split, lines); every line of a table is "<case> line <n>", counted over the table; each case starts a
# page, after `texts` lines. HeadersKeep and Mixed are what the layout's random test found (tableKeepCheck.mjs): pages without end.
def lines_table(name, rows):
    body, line = '', 0
    for header, keeps, whole, count in rows:
        flags = ('<w:cantSplit/>' if whole else '') + ('<w:tblHeader/>' if header else '')
        body += (f'<w:tr>{f"<w:trPr>{flags}</w:trPr>" if flags else ""}<w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>'
                 + ''.join(paragraph(f'{name} line {line + i}', KEEP if keeps == 'K' or keeps == ('F' if i == 0 else 'S') else '') for i in range(count)) + '</w:tc></w:tr>')
        line += count
    return f'<w:tbl><w:tblPr>{PLAIN_CELLS}</w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>{body}</w:tbl>'
def rows_of(text):
    """'H' header, 'K' keeps ('F' its first line only, 'S' all but the first), 'W' whole (may not split), then the number of lines; 'x3' after it: three such rows."""
    rows = []
    for one in text.split():
        row, _, times = one.partition('x')
        flags = row.rstrip('0123456789')
        rows += [('H' in flags, next((one for one in 'KFS' if one in flags), ''), 'W' in flags, int(row[len(flags):]))] * int(times or 1)
    return rows
tall_headers = [('HeadersKeep', 0, 'HK5 HK5 K1x2 K19 K1x3 K5 K1x2 K28 K1x8'), ('HeadersKeepText', 23, 'HK5 H5 K1x2 K19 K1x3 K5 K1x2 K28 K1x18'),
                ('HeaderPage', 0, 'H43 1x10'), ('HeaderPageText', 5, 'H43 1x10'), ('HeaderTaller', 0, 'H50 1x10'), ('TwoHeadersPage', 0, 'H22 H21 1x10'),
                ('HeaderLineLeft', 0, 'H42 1x10'), ('HeaderSplit', 0, 'H42 3 1x10'), ('HeaderWhole', 0, 'H42 W3 1x10'), ('HeaderKeeps', 0, 'H42 K1x3 1x10'),
                ('HeaderWholeLater', 0, 'H30 1x5 W20 1x5 W14 1x5 W13 1x3'), ('HeaderSplitTall', 0, 'H30 1x5 60 1x5'), ('HeaderWholeTall', 0, 'H5 1x5 W60 1x5'),
                ('HeaderKeepTall', 0, 'H10 1x5 K1x40 1x5'),
                ('Mixed', 1, 'H6 HK6 1x5 58 1x4 42 1 38 1x11 18 1x5 20 1x6 11 53 1x3 54 1x12 49 1x2 36 1')]
short_page = SECTION.replace('w:h="16838"', 'w:h="12880"')
# more of it: rows that keep and are higher than what is left of the page, with and without header rows; what follows a page without them
more_headers = [('KeptRow', 0, '1x30 K20 1x10'), ('KeptRowInChain', 0, 'K1x30 K20 K1x10 1x3'), ('KeptRowTall', 0, '1x30 K60 1x5'), ('PlainRow', 0, '1x30 20 1x10'),
                ('KeptRowAfterKept', 0, '1x25 K1x5 K20 1x10'), ('PlainRowAfterKept', 0, '1x25 K1x5 20 1x10'), ('WholeRowTall', 0, '1x30 W60 1x5'),
                ('HeaderKeptRow', 0, 'H30 1x5 K20 1x5'), ('HeaderKeptRowTall', 0, 'H30 1x5 K60 1x5'), ('HeaderPageLong', 0, 'H43 1x60'), ('HeaderKeepsLater', 0, 'H42 1x2 K1x3 1x3'),
                ('HeaderWholeEnd', 0, 'H30 1x5 W20'), ('HeaderWholeFull', 0, 'H30 1x5 W20 1x23'), ('HeaderWholeOver', 0, 'H30 1x5 W20 1x24'), ('HeaderWholeTallEnd', 0, 'H5 1x5 W60'),
                ('HeaderWholeTwice', 0, 'H30 1x5 W20 W30 1x5'), ('HeadersKept', 0, 'HK30 HK5 1x3 W10 1x5')]
def tall_headers_body(tall_headers=tall_headers):
    return ''.join((''.join(paragraph(f'{name} text {i}', '<w:pageBreakBefore/>' if i == 0 else '') for i in range(texts)) if texts
                    else paragraph(f'{name} break', '<w:pageBreakBefore/>').replace('</w:r></w:p>', '<w:br w:type="page"/></w:r></w:p>'))
                   + lines_table(name, rows_of(rows)) + paragraph(f'{name} after') for name, texts, rows in tall_headers)
write('table-keep-tall-headers-v1.docx', tall_headers_body(), section=short_page)
write('table-keep-tall-headers-no-mode-v1.docx', tall_headers_body(), section=short_page, mode=None)
write('table-keep-more-headers-v1.docx', tall_headers_body(more_headers), section=short_page)
write('table-keep-more-headers-no-mode-v1.docx', tall_headers_body(more_headers), section=short_page, mode=None)
# which paragraphs of a row keep it whole; rows that may not split in a chain, before the last row, cut more than once; the text after
part_rows = [('FirstLineKeeps', 0, '1x30 F20 1x10'), ('OtherLinesKeep', 0, '1x30 S20 1x10'), ('FirstInChain', 0, 'K1x30 F20 K1x10 1x3'), ('WholeInChain', 0, 'K1x30 KW20 K1x10 1x3'),
             ('LastKept', 0, '1x30 K20'), ('LastFirstKeeps', 0, '1x30 F20'), ('LastWhole', 0, '1x30 W20'), ('WholeAfterKept', 0, '1x25 K1x5 W20 1x10'), ('HeaderFirstLine', 0, 'H30 1x5 F20 1x5'),
             ('HeaderWholeTwice', 0, 'H30 1x5 W100 1x5'), ('HeaderKeptTwice', 0, 'H30 1x5 K100 1x5'), ('HeaderWholeRest', 0, 'H30 1x5 W50 1x5'), ('HeaderWholeRestFits', 0, 'H30 1x5 W56'),
             ('HeaderTallerLong', 0, 'H50 1x60'), ('KeptPair', 0, '1x20 K15 K15 1x10'), ('KeptPairTall', 0, '1x20 K25 K25 1x10')]
for mode, name in (15, '-v1'), (14, '-mode-14-v1'), (None, '-no-mode-v1'):
    write(f'table-keep-part-rows{name}.docx', tall_headers_body(part_rows), section=short_page, mode=mode)

# for all four formats (Word saves the others, as above): a table's last row that keeps, against the text after the table; and first cells
# merged into the one above, whose own hidden paragraph decides (the second cell says the opposite)
merged = lambda properties, second: [(['<w:vMerge w:val="restart"/>', properties], [second], 'merge'), (['<w:vMerge/>', EMPTY + properties], [second], 'merge')] * 24
last_rows = [('LastKeeps', 22, 0, [plain] * 37 + [keeping]), ('LastTwoKeep', 22, 0, [plain] * 36 + [keeping] * 2), ('AllKeepFit', 22, 0, [keeping] * 38),
             ('AllKeepOneMore', 22, 0, [keeping] * 39), ('LastPlain', 22, 0, [keeping] * 37 + [plain]), ('OneRow', 59, 0, [keeping]),
             ('MergedFirstKeeps', 22, 0, merged(KEEP, '')), ('MergedFirstPlain', 22, 0, merged('', KEEP))]
write('table-keep-last-rows-v1.docx', rules_body(last_rows))
write('table-keep-last-rows-no-mode-v1.docx', rules_body(last_rows), mode=None)

# the mark of a paragraph that ends with a break, a line of its own on the next page or none: before a table, before text, before a table
# whose paragraph holds the break alone, after a column break; and text after a paragraph with a page break before, which has no line
# above it. 46 one-line rows or paragraphs, a page holds 43. splitPgBreakAndParaMark: the mark always moves to the next page
def with_break(name, kind='page', text=True):
    return paragraph(f'{name} break', '<w:pageBreakBefore/>').replace('</w:r></w:p>', f'<w:br w:type="{kind}"/></w:r></w:p>') if text else (
        paragraph(f'{name} break', '<w:pageBreakBefore/>') + f'<w:p><w:r><w:br w:type="{kind}"/></w:r></w:p>')
lines_of = lambda name, count=46: ''.join(paragraph(f'{name} line {i}') for i in range(count))
marks = (with_break('BreakTable') + table('BreakTable', 46, 1) + paragraph('BreakTable after') + with_break('BreakText') + lines_of('BreakText')
         + with_break('AloneTable', text=False) + table('AloneTable', 46, 1) + paragraph('AloneTable after')
         + with_break('AloneText', text=False) + lines_of('AloneText')
         + with_break('ColumnTable', 'column') + table('ColumnTable', 46, 1) + paragraph('ColumnTable after') + with_break('ColumnText', 'column') + lines_of('ColumnText')
         + paragraph('BreakBefore line 0', '<w:pageBreakBefore/>') + ''.join(paragraph(f'BreakBefore line {i}') for i in range(1, 46)))
write('break-mark-v2.docx', marks, section=short_page)
write('break-mark-mode-14-v2.docx', marks, section=short_page, mode=14)
write('break-mark-no-mode-v2.docx', marks, section=short_page, mode=None)
write('break-mark-split-v2.docx', marks, section=short_page, compat='<w:splitPgBreakAndParaMark/>')
# Word's own saves of break-mark-v2.docx (word-pdf.yml saveAs, run 51083933017: break-mark-v2.word.doc / .rtf / .odt) with the setting of that line
# changed by hand, no save of Word's: .patched.*
def patched(source, path, was, now, at=None):
    data = open(source, 'rb').read()
    at = data.index(was) if at is None else at
    assert data[at:at + len(was)] == was, f'{source}: not the bytes to patch'
    open(path, 'wb').write(data[:at] + now + data[at + len(was):])
# the Dop's copts bit fSplitPgBreakAndParaMark off (Dop2000 offset 512, bit 27: byte 515, 0x08; the Dop is in the table stream at fcDop)
patched('break-mark-v2.word.doc', 'break-mark-no-split-v2.patched.doc', b'\xfd', b'\xf5', 0x1cae6)
# a Dop too short to hold that bit: the FIB's lcbDop 694 -> 500
patched('break-mark-v2.word.doc', 'break-mark-short-dop-v2.patched.doc', b'\xb6\x02', b'\xf4\x01', 0x396)
patched('break-mark-v2.word.rtf', 'break-mark-no-split-v2.patched.rtf', b'\\jexpand\\', b'\\jexpand\\spltpgpar\\')
# what decides whether .docx has that line: the break in the text's run or its own, the size of the text and of the mark, the setting
def run_break(name, own_run, size='', mark=''):
    sized = lambda content: f'<w:r>{f"<w:rPr>{size}</w:rPr>" if size else ""}{content}</w:r>'
    text, br = f'<w:t>{name} break</w:t>', '<w:br w:type="page"/>'
    return (f'<w:p><w:pPr><w:pageBreakBefore/>{f"<w:rPr>{mark}</w:rPr>" if mark else ""}</w:pPr>' + (sized(text) + sized(br) if own_run else sized(text + br)) + '</w:p>')
BIG = '<w:sz w:val="36"/>'
run_cases = [('SameRun', False, '', ''), ('OwnRun', True, '', ''), ('SameBig', False, BIG, ''), ('OwnBig', True, BIG, ''), ('OwnBigMark', True, BIG, BIG)]
break_runs = ''.join(run_break(name, *rest) + lines_of(name) for name, *rest in run_cases) + run_break('OwnTable', True) + table('OwnTable', 46, 1) + paragraph('OwnTable after')
SPLIT = '<w:splitPgBreakAndParaMark/>'
write('break-runs-v1.docx', break_runs, section=short_page)
write('break-runs-no-mode-v1.docx', break_runs, section=short_page, mode=None)
write('break-runs-mode-12-split-v1.docx', break_runs, section=short_page, mode=12, compat=SPLIT)
write('break-runs-mode-14-split-v1.docx', break_runs, section=short_page, mode=14, compat=SPLIT)
# (what Word does with the setting where no mode, 11 or 15 is said, and with the setting off)
write('break-runs-no-mode-split-v1.docx', break_runs, section=short_page, mode=None, compat=SPLIT)
write('break-runs-mode-11-split-v1.docx', break_runs, section=short_page, mode=11, compat=SPLIT)
write('break-runs-split-v1.docx', break_runs, section=short_page, compat=SPLIT)
write('break-runs-mode-14-split-off-v1.docx', break_runs, section=short_page, mode=14, compat='<w:splitPgBreakAndParaMark w:val="0"/>')
# the break at a section's and the document's end, a column break (on a page without columns: a page break), and the break in another inline element
def end_break(name, kind='page', section=''): return f'<w:p><w:pPr><w:pageBreakBefore/>{section}</w:pPr><w:r><w:t>{name} break</w:t><w:br w:type="{kind}"/></w:r></w:p>'
continuous = short_page.replace('<w:sectPr>', '<w:sectPr><w:type w:val="continuous"/>')
break_ends = (end_break('ColumnBreak', 'column') + lines_of('ColumnBreak') + end_break('ColumnBreakTable', 'column') + table('ColumnBreakTable', 46, 1) + paragraph('ColumnBreakTable after')
              + end_break('SectionEnd', section=short_page) + lines_of('SectionEnd') + paragraph('SectionEnd last', '<w:pageBreakBefore/>')
              + end_break('Continuous', section=short_page) + lines_of('Continuous').replace('</w:p>', '</w:p>', 1) + f'<w:p><w:pPr>{continuous}</w:pPr><w:r><w:t>Continuous after</w:t></w:r></w:p>'
              + end_break('Twice') + end_break('TwiceNext').replace('<w:pageBreakBefore/>', '') + lines_of('TwiceNext') + end_break('DocumentEnd'))
write('break-ends-v1.docx', break_ends, section=short_page)
write('break-ends-mode-14-split-v1.docx', break_ends, section=short_page, mode=14, compat=SPLIT)
# what itself starts a page right after such a break: a paragraph with a page break before, a section; after a paragraph with text and after one that holds the break only
def alone_break(name, section=''): return paragraph(f'{name} text', '<w:pageBreakBefore/>') + f'<w:p><w:pPr>{section}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>'
before_lines = lambda name: lines_of(name).replace('<w:pPr></w:pPr>', '<w:pPr><w:pageBreakBefore/></w:pPr>', 1)
break_starts = (end_break('TextThenBefore') + before_lines('TextThenBefore') + alone_break('AloneThenBefore') + before_lines('AloneThenBefore')
                + alone_break('AloneSection', short_page) + lines_of('AloneSection') + paragraph('AloneSection last', '<w:pageBreakBefore/>')
                + end_break('TextTableBefore') + table('TextTableBefore', 46, 1, '<w:pageBreakBefore/>').replace('<w:pageBreakBefore/>', '@', 1).replace('<w:pageBreakBefore/>', '').replace('@', '<w:pageBreakBefore/>') + paragraph('TextTableBefore after'))
write('break-starts-v1.docx', break_starts, section=short_page)
write('break-starts-mode-14-split-v1.docx', break_starts, section=short_page, mode=14, compat=SPLIT)

# rows by their own rules, 43 lines a page: a row that may split goes on in the middle of a paragraph (no widow control, no lines kept together);
# a row of a fixed height does not split; a keeping row with a cell merged down stays on the page where the next row does not fit; a title
# over a table of more than 64 rows, or over rows that keep by their style, stands alone when the table does not fit under it
def rule_table(name, rows):
    """rows of (text of the first cell, its paragraph's properties, row properties, second cell's w:vMerge or None); a text of several lines is one paragraph."""
    def row(text, properties, row_properties, merge):
        runs = '<w:br/>'.join(f'<w:t>{one}</w:t>' for one in text.split('|'))
        second = '' if merge is None else f'<w:vMerge{" w:val=" + chr(34) + "restart" + chr(34) if merge == "restart" else ""}/>'
        return (f'<w:tr>{f"<w:trPr>{row_properties}</w:trPr>" if row_properties else ""}<w:tc><w:p><w:pPr>{properties}</w:pPr><w:r>{runs}</w:r></w:p></w:tc>'
                f'<w:tc><w:tcPr>{second}</w:tcPr><w:p/></w:tc></w:tr>')
    return f'<w:tbl><w:tblPr>{PLAIN_CELLS}</w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>{"".join(row(*one) for one in rows)}</w:tbl>'
def rule_case(name, rows, texts=0, title=False):
    rows = [(one[0].replace('*', f'{name} row {i}'), *one[1:]) for i, one in enumerate(rows)]
    return (paragraph(f'{name} text 0', '<w:pageBreakBefore/>') + ''.join(paragraph(f'{name} text {i}') for i in range(1, texts + 1))
            + (paragraph(f'{name} title 0', KEEP) if title else '') + rule_table(name, rows) + paragraph(f'{name} after'))
line, keeping_line = ('*', '', '', None), ('*', KEEP, '', None)
row_rules = (rule_case('Widow', [line] * 41 + [('*|b|c', '', '', None)] + [line] * 42)
             + rule_case('KeptLines', [line] * 40 + [('*|b|c|d', '<w:keepLines/>', '', None)] + [line] * 42)
             + rule_case('FixedHeight', [line] * 30 + [('*', '', '<w:trHeight w:val="4600" w:hRule="exact"/>', None)] + [line] * 5)
             + rule_case('LeastHeight', [line] * 30 + [('*', '', '<w:trHeight w:val="4600" w:hRule="atLeast"/>', None)] + [line] * 5)
             + rule_case('MergedDown', [line] * 38 + [('*', KEEP, '', 'restart'), ('*|b|c|d|e|f', '', '<w:cantSplit/>', 'goes on')] + [line] * 5)
             + rule_case('NotMerged', [line] * 38 + [('*', KEEP, '', None), ('*|b|c|d|e|f', '', '<w:cantSplit/>', None)] + [line] * 5)
             + rule_case('TitleOver64', [keeping_line] * 70, 10, True) + rule_case('TitleUpTo64', [keeping_line] * 64, 10, True)
             + rule_case('TitleByStyle', [('*', '<w:pStyle w:val="Kept"/><w:spacing w:after="0"/>', '', None)] * 60, 10, True)
             + rule_case('TitleByStyleOnly', [('*', '<w:pStyle w:val="Kept"/>', '', None)] * 60, 10, True))
kept_style = '<w:style w:type="paragraph" w:styleId="Kept"><w:name w:val="Kept"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/></w:pPr></w:style>'
write('table-row-rules-v1.docx', row_rules, section=short_page, styles=kept_style)
write('table-row-rules-no-mode-v1.docx', row_rules, section=short_page, styles=kept_style, mode=None)
# header rows only, and more of them than LibreOffice's import takes as header rows (10: DomainMapperTableHandler.cxx)
write('table-header-rows-v1.docx', rule_case('AllHeaders', [('*', '', '<w:tblHeader/>', None)] * 60) + rule_case('TenHeaders', [('*', '', '<w:tblHeader/>', None)] * 10 + [line] * 60)
      + rule_case('ElevenHeaders', [('*', '', '<w:tblHeader/>', None)] * 11 + [line] * 60), section=short_page)
