# Page and column breaks at the end of a paragraph, alone in it, two in a row and in a table cell, for
# paged-view/playwright/breakEndCheck.mjs: every line is one word, "L01", "L02", ..., that must be drawn on exactly one page.
#   python make-break-end-fixtures.py        (writes break-end-<case>-v1.docx / .rtf / .odt beside it)
# A4 on purpose: its text width is no whole number of 1/64 px, where Chromium places the later pages a hair to the left of
# their computed place (pagedFlow.ts .paged-mark-line); Letter paper hides that.
# The .doc files are the .docx ones saved by Word (.github/workflows/word-pdf.yml, saveAs doc).
import base64, os, re, zipfile
here = os.path.dirname(os.path.abspath(__file__))
PAGE, COLUMN = 'page', 'column'
# a paragraph: a list of words and breaks; a table: ('table', rows of cells of paragraphs); 'long': a paragraph over several pages
LONG = ' '.join(['word'] * 1500)
CASES = {
    'one': [['L01'], ['L02', PAGE], ['L03'], ['L04']],
    'alone': [['L01'], [PAGE], ['L02'], ['L03']],
    'two': [['L01'], ['L02', PAGE, PAGE], ['L03'], ['L04'], [PAGE, PAGE], ['L05'], [PAGE], [PAGE], ['L06']],
    'cell': [['L01'], ('table', [[[['L02', PAGE], ['L03']], [['L04']]], [[[PAGE]], [['L05', PAGE]]]]), ['L06', PAGE], ['L07']],
    'column': [['L01'], ['L02', COLUMN], ['L03'], ['L04']],
    'table-after': [['L01', PAGE], ('table', [[[['L02']], [['L03']]]]), ['L04']],
    'long': [['L01 ' + LONG + ' L02', PAGE], ['L03'], ['L04']],
    'middle': [['L01', PAGE, 'L02', PAGE], ['L03']],
    # two in a row at the document's start and inside the text; a page and a column break beside each other
    'two-start': [[PAGE, PAGE, 'L01'], ['L02']],
    # a paragraph that begins with a break, at a page's top each time
    'leading': [[PAGE, 'L01'], ['L02', PAGE], [PAGE, 'L03'], [PAGE], [PAGE, 'L04']],
    'two-middle': [['L01', PAGE, PAGE, 'L02'], ['L03']],
    'mixed': [['L01', PAGE, COLUMN, 'L02'], ['L03', COLUMN, PAGE, 'L04'], ['L05', PAGE], [COLUMN], ['L06']],
}
# two text columns: the second break ends the page
COLUMNS = {'columns': [['L01', COLUMN], ['L02', COLUMN], ['L03'], ['L04']],
           'columns-mixed': [['L01', PAGE, COLUMN, 'L02'], ['L03', COLUMN, PAGE, 'L04'], ['L05']]}

# the same text without any formatting of its own (Word's Normal style as it is): the HTML has no span around it
UNSTYLED = {'unstyled': [['L01'], ['L02', PAGE], ['L03'], ['L04', COLUMN], ['L05']]}
# a picture before the break, alone in the paragraph: P is a 60 px picture
PICTURE = 'picture'
PICTURES = {'picture-first': [[PICTURE, PAGE, 'L01'], ['L02'], [PICTURE, PAGE], ['L03']],
            'picture': [['L01'], [PICTURE, PAGE], ['L02'], [PICTURE, PAGE, PICTURE], ['L03'], ['L04', PICTURE, PAGE], ['L05']]}

# blanks and points between the last letter and the break, the ordinary way to type; a tab before a break; a paragraph that hangs
# into the margin (INDENTED: twips)
BLANKS = {'space': [['L01 ', PAGE], ['L02 ', PAGE, 'L03'], ['L04  ', COLUMN, ' L05'], ['L06']],
          'nikud': [['L01 \u05E9\u05B8\u05C1\u05DC\u05D5\u05B9\u05DD\u05B8', PAGE], ['L02'], ['L03 \u05D0\u05B8 ', PAGE, 'L04'], ['L05']],
          'tab': [['L01\t', PAGE], ['L02'], ['\t', PAGE, '\tL03'], ['L04']]}
INDENTED = {'indent': (-720, [['L01', PAGE], ['L02'], ['L03', PAGE, 'L04'], ['L05']])}

# a run of blanks alone after the break; a break inside a run ('\f') of a right-to-left paragraph, the text after it begins with a space
BLANKS['blanks'] = [['L01 ', PAGE, ' '], ['L02']]
RTL = {'rtl-space': [['L01 \f L02'], ['L03']]}

# at the document's start one break, and two at the start of a section on a new page (SECTION: the paragraph ends its section)
SECTION = 'section'
STARTS = {'start-one': [[PAGE, 'L01'], ['L02']], 'section-start': [['L01', SECTION], [PAGE, PAGE, 'L02'], ['L03']],
          # a break inside the result of a field (FIELD: begin, code, separate; FIELD_END)
          'field': [['L01 ', 'FIELD', 'L02 \f L03', 'FIELD_END'], ['L04']]}
FIELDS = {'FIELD': '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> QUOTE "x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>',
          'FIELD_END': '<w:r><w:fldChar w:fldCharType="end"/></w:r>'}
SECTION_END = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'

def docx(name, body, columns, is_styled=True, indent=0, is_rtl=False):
    run = '' if not is_styled else '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/></w:rPr>'
    def text(i):
        if '\f' in i: return '<w:br w:type="page"/>'.join(map(text, i.split('\f')))
        return '<w:tab/>'.join(f'<w:t xml:space="preserve">{part}</w:t>' if part != part.strip() else f'<w:t>{part}</w:t>' if part else '' for part in i.split('\t'))
    def paragraph(items):
        return '<w:p><w:pPr>' + ('<w:bidi/>' if is_rtl else '') + '<w:spacing w:before="0" w:after="0"/>' + (f'<w:ind w:left="{indent}"/>' if indent else '') + (SECTION_END if SECTION in items else '') + '</w:pPr>' + ''.join(
            FIELDS[i] if i in FIELDS else '' if i == SECTION else
            f'<w:r>{run}<w:br w:type="{i}"/></w:r>' if i in (PAGE, COLUMN) else f'<w:r>{run}{DRAWING}</w:r>' if i == PICTURE else f'<w:r>{run}{text(i)}</w:r>' for i in items) + '</w:p>'
    def block(b):
        if isinstance(b, list): return paragraph(b)
        return ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
                + ''.join('<w:tr>' + ''.join('<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + ''.join(map(paragraph, cell)) + '</w:tc>' for cell in row) + '</w:tr>' for row in b[1]) + '</w:tbl>')
    cols = '<w:cols w:num="2" w:space="720"/>' if columns else ''
    document = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
                + ''.join(map(block, body)) + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
                + cols + '</w:sectPr></w:body></w:document>')
    has_pictures = '<w:drawing>' in document
    pictures = {'word/_rels/document.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/dot.png"/></Relationships>',
                'word/media/dot.png': DOT} if has_pictures else {}
    package(name + '.docx', {
        '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + ('<Default Extension="png" ContentType="image/png"/>' if has_pictures else '') + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
        '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
        'word/document.xml': document, **pictures})

DRAWING = ('<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="571500" cy="571500"/><wp:docPr id="1" name="Picture"/>'
           '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
           '<pic:nvPicPr><pic:cNvPr id="1" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
           '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="571500" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>')
# a grey pixel
DOT = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGNoAAAAggCBd81ytgAAAABJRU5ErkJggg==')

def package(name, parts):
    with zipfile.ZipFile(os.path.join(here, name), 'w', zipfile.ZIP_DEFLATED) as z:
        for part, text in parts.items():
            info = zipfile.ZipInfo(part, (2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_STORED if part == 'mimetype' else zipfile.ZIP_DEFLATED
            z.writestr(info, text)

def rtf(name, body, columns, indent=0):
    word = lambda i: '\\page ' if i == PAGE else '\\column ' if i == COLUMN else ''.join('\\tab ' if c == '\t' else c if ord(c) < 128 else f'\\u{ord(c)}?' for c in i)
    def block(b):
        if isinstance(b, list): return '\\pard\\plain' + (f'\\li{indent}' if indent else '') + '\\f0\\fs28 ' + ''.join(map(word, b)) + '\\par\n'
        return ''.join('\\trowd\\cellx4000\\cellx8000\n' + ''.join('\\pard\\plain\\intbl\\f0\\fs28 ' + '\\par '.join(''.join(map(word, p)) for p in cell) + '\\cell\n' for cell in row) + '\\row\n' for row in b[1])
    with open(os.path.join(here, name + '.rtf'), 'w', newline='\n') as f:
        f.write('{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Times New Roman;}}\\paperw11906\\paperh16838\\margl1440\\margr1440\\margt1440\\margb1440'
                + ('\\cols2\\colsx720' if columns else '') + '\n' + ''.join(map(block, body)) + '}')

# .odt has no break inside a paragraph: a break belongs to the paragraph, before it or after it (fo:break-after)
def odt(name, body, indent=0):
    side = f' fo:margin-left="{indent / 1440:.3f}in"' if indent else ''
    inner = lambda i: re.sub(' (?= |$)', '<text:s/>', i).replace('\t', '<text:tab/>')
    styles = ''.join(f'<style:style style:name="After{k}" style:family="paragraph"><style:paragraph-properties fo:break-after="{k}"{side}/><style:text-properties style:font-name="Times New Roman" fo:font-size="14pt"/></style:style>' for k in (PAGE, COLUMN))
    styles += f'<style:style style:name="Text" style:family="paragraph">{f"<style:paragraph-properties{side}/>" if side else ""}<style:text-properties style:font-name="Times New Roman" fo:font-size="14pt"/></style:style>'
    def paragraph(items):
        breaks = [i for i in items if i in (PAGE, COLUMN)]
        return f'<text:p text:style-name="{"After" + breaks[0] if breaks else "Text"}">' + ''.join(inner(i) for i in items if i not in (PAGE, COLUMN)) + '</text:p>'
    def block(b):
        if isinstance(b, list): return paragraph(b)
        return '<table:table table:name="T"><table:table-column table:number-columns-repeated="2"/>' + ''.join('<table:table-row>' + ''.join('<table:table-cell>' + ''.join(map(paragraph, cell)) + '</table:table-cell>' for cell in row) + '</table:table-row>' for row in b[1]) + '</table:table>'
    ns = ' '.join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{u}:1.0"' for p, u in (('office', 'office'), ('style', 'style'), ('text', 'text'), ('table', 'table'), ('fo', 'xsl-fo-compatible'), ('svg', 'svg-compatible')))
    head = '<?xml version="1.0" encoding="UTF-8"?>'
    fonts = '<office:font-face-decls><style:font-face style:name="Times New Roman" svg:font-family="\'Times New Roman\'"/></office:font-face-decls>'
    package(name + '.odt', {
        'mimetype': 'application/vnd.oasis.opendocument.text',
        'META-INF/manifest.xml': head + '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        'content.xml': head + f'<office:document-content {ns} office:version="1.3">{fonts}<office:automatic-styles>{styles}</office:automatic-styles><office:body><office:text>' + ''.join(map(block, body)) + '</office:text></office:body></office:document-content>',
        'styles.xml': head + f'<office:document-styles {ns} office:version="1.3"><office:automatic-styles><style:page-layout style:name="P"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2.54cm"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="P"/></office:master-styles></office:document-styles>'})

for case, body in {**CASES, **COLUMNS}.items():
    name, columns = f'break-end-{case}-v1', case in COLUMNS
    docx(name, body, columns)
    rtf(name, body, columns)
    if case in ('one', 'alone', 'cell', 'column', 'table-after', 'long'): odt(name, body)
for case, body in {**UNSTYLED, **PICTURES}.items(): docx(f'break-end-{case}-v1', body, False, case != 'unstyled')
for case, (indent, body) in {**{k: (0, b) for k, b in BLANKS.items()}, **INDENTED}.items():
    docx(f'break-end-{case}-v1', body, False, True, indent)
    rtf(f'break-end-{case}-v1', body, False, indent)
    # an .odt break is the paragraph's own: the text after it in the same paragraph is a paragraph of its own here
    split = [part for items in body for part in ([items[:2]] + [items[2:]] if len(items) > 2 else [items])]
    odt(f'break-end-{case}-v1', split, indent)
for case, body in RTL.items(): docx(f'break-end-{case}-v1', body, False, is_rtl=True)
# a page break in two columns with no column break beside it
docx('break-end-columns-page-v1', [['L01', PAGE, 'L02'], ['L03', PAGE], ['L04']], True)
for case, body in STARTS.items(): docx(f'break-end-{case}-v1', body, False)
