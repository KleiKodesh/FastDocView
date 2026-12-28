# Contextual spacing (w:contextualSpacing) between two paragraphs, a page for each case: contextual-spacing-v1.docx, and the same with Word's compatibility option
# that adds the spaces up instead of taking the larger (doNotUseHTMLParagraphAutoSpacing): contextual-spacing-add-v1.docx.
# Every line is exactly 20 pt and every paragraph one word, <case><letter>: the space between two is the distance of their lines less 20 pt, in Word
# (scripts/word-contextual-spacing-probe.ps1), in LibreOffice (its PDF) and in a browser alike. S and T stand around the pair, of another style, without spaces.
import sys, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
BOX = '<w:pBdr>' + ''.join(f'<w:{side} w:val="single" w:sz="8" w:space="1" w:color="000000"/>' for side in ('top', 'left', 'bottom', 'right')) + '</w:pBdr>'

def p(text, before=0, after=0, contextual=None, style='One', list_=False, page=False, box=False, section=None):
    """before / after: points, 'auto', or None (nothing said)."""
    def side(name, value): return '' if value is None else f' w:{name}Autospacing="1"' if value == 'auto' else f' w:{name}="{int(value * 20)}"'
    return ('<w:p><w:pPr>' + (f'<w:pStyle w:val="{style}"/>' if style else '') + ('<w:pageBreakBefore/>' if page else '')
            + ('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' if list_ else '') + (BOX if box else '')
            + f'<w:spacing{side("before", before)}{side("after", after)} w:line="400" w:lineRule="exact"/>'
            + ('' if contextual is None else f'<w:contextualSpacing w:val="{int(contextual)}"/>')
            + ('' if section is None else f'<w:sectPr><w:type w:val="{section}"/>{PAGE}</w:sectPr>') + f'</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>')

def table(*cells, across=False):
    rows = [cells] if across else [(cell,) for cell in cells]
    return ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + '<w:gridCol w:w="3000"/>' * len(rows[0]) + '</w:tblGrid>'
            + ''.join('<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{cell}</w:tc>' for cell in row) + '</w:tr>' for row in rows) + '</w:tbl>')

cases = []
def case(name, body): cases.append((name, body))
def pair(name, a, b): case(name, lambda t: p(t + 'A', **a) + p(t + 'B', **b))
BOTH = dict(both=(True, True), first=(True, None), second=(None, True), none=(None, None))

# which of the two has it, the same style and another; the space after of the first smaller and larger than the space before of the second
for kind, styles in dict(same=('One', 'One'), other=('One', 'Two')).items():
    for size, after in dict(small=10, large=18).items():
        for who, (one, two) in BOTH.items():
            pair(f'{kind}{size}{who}', dict(before=6, after=after, contextual=one, style=styles[0]), dict(before=14, after=4, contextual=two, style=styles[1]))
# the second one's space after is not the first one's: what was taken back
pair('unequalzero', dict(after=0, contextual=True), dict(after=10, contextual=True))
pair('unequalmore', dict(after=4, contextual=True), dict(after=16, contextual=True))
pair('unequalless', dict(after=16, contextual=True), dict(after=4, contextual=True))
case('three', lambda t: p(t + 'A', 2, 6, True) + p(t + 'B', 3, 15, True) + p(t + 'C', 4, 9, True))
case('lastout', lambda t: p(t + 'A', 2, 6, True) + p(t + 'B', 3, 15, True) + p(t + 'C', 4, 9, style='Two'))
# the setting and the spaces from the style; taken off again by one of them; no style named, and Normal named by one alone
pair('bystyle', dict(before=None, after=None, style='Tight'), dict(before=None, after=None, style='Tight'))
pair('bystylespaced', dict(before=None, after=12, style='Tight'), dict(before=16, after=None, style='Tight'))
pair('bystyleoffsecond', dict(before=None, after=None, style='Tight'), dict(before=None, after=None, style='Tight', contextual=False))
pair('nostyle', dict(after=10, contextual=True, style=None), dict(before=14, after=4, contextual=True, style=None))
pair('normalnamed', dict(after=10, contextual=True, style=None), dict(before=14, after=4, contextual=True, style='Normal'))
# automatic spacing, and in a list
for who, (one, two) in BOTH.items():
    pair(f'auto{who}', dict(before='auto', after='auto', contextual=one), dict(before='auto', after='auto', contextual=two))
pair('list', dict(before=6, after=10, contextual=True, list_=True), dict(before=14, after=4, contextual=True, list_=True))
pair('listone', dict(before=6, after=10, contextual=True, list_=True), dict(before=14, after=4, contextual=True))
pair('listsecond', dict(before=6, after=10, list_=True), dict(before=14, after=4, contextual=True, list_=True))
pair('listauto', dict(before='auto', after='auto', contextual=True, list_=True), dict(before='auto', after='auto', contextual=True, list_=True))
# one box round the two, and a box round one
pair('box', dict(before=6, after=10, contextual=True, box=True), dict(before=14, after=4, contextual=True, box=True))
pair('boxfirst', dict(before=6, after=10, contextual=True, box=True), dict(before=14, after=4, box=True))
pair('boxsecond', dict(before=6, after=10, box=True), dict(before=14, after=4, contextual=True, box=True))
pair('boxone', dict(before=6, after=10, contextual=True, box=True), dict(before=14, after=4, contextual=True))
# in a cell; from cell to cell, down and across; from the text into a table and out of it (LibreOffice: contextual spacing reaches across a cell's edge)
for who, (one, two) in BOTH.items():
    case(f'cell{who}', lambda t, one=one, two=two: table(p(t + 'A', 6, 10, one) + p(t + 'B', 14, 4, two)))
    case(f'rows{who}', lambda t, one=one, two=two: table(p(t + 'A', 6, 10, one), p(t + 'B', 14, 4, two)))
case('rowsother', lambda t: table(p(t + 'A', 6, 10, True), p(t + 'B', 14, 4, True, style='Two')))
case('acrossboth', lambda t: table(p(t + 'A', 6, 10, True), p(t + 'B', 14, 4, True), across=True))
case('acrossnone', lambda t: table(p(t + 'A', 6, 10), p(t + 'B', 14, 4), across=True))
for who in ('both', 'none'):
    on = who == 'both' or None
    case(f'into{who}', lambda t, on=on: p(t + 'A', 6, 10, on) + table(p(t + 'B', 14, 4, on)))
    case(f'outof{who}', lambda t, on=on: table(p(t + 'A', 6, 10, on)) + p(t + 'B', 14, 4, on))
# the second one at a page's top, and past a section's end
for who, (one, two) in BOTH.items():
    case(f'top{who}', lambda t, one=one, two=two: p(t + 'A', 6, 10, one) + p(t + 'B', 14, 4, two, page=True) + p(t + 'C', 0, 0, style='Two'))
# ... and where the page before is full: F leaves no room for B in any case
for who, (one, two) in BOTH.items():
    case(f'full{who}', lambda t, one=one, two=two: p(t + 'F', 570, 0, style='Two') + p(t + 'A', 6, 10, one) + p(t + 'B', 14, 4, two) + p(t + 'C', 0, 0, style='Two'))
for kind in ('continuous', 'nextPage'):
    for who in ('both', 'none'):
        on = who == 'both' or None
        case(f'section{kind.lower()}{who}', lambda t, on=on, kind=kind: p(t + 'A', 6, 10, on, section='nextPage') + p(t + 'B', 14, 4, on) + p(t + 'C', 0, 0, style='Two', section=kind))
# an empty paragraph between, of the same style
case('empty', lambda t: p(t + 'A', 6, 10, True) + p('', 7, 11, True) + p(t + 'B', 14, 4, True))

def style(id_, properties='', default=False): return f'<w:style w:type="paragraph"{" w:default=" + chr(34) + "1" + chr(34) if default else " w:customStyle=" + chr(34) + "1" + chr(34)} w:styleId="{id_}"><w:name w:val="{id_}"/>{"" if default else "<w:basedOn w:val=" + chr(34) + "Normal" + chr(34) + "/>"}{properties}</w:style>'
STYLES = (f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>' + style('Normal', default=True)
          + style('One') + style('Two') + style('Around') + style('Tight', '<w:pPr><w:spacing w:before="160" w:after="200"/><w:contextualSpacing/></w:pPr>') + '</w:styles>')
NUMBERING = f'<w:numbering {W}><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>'

def save(name, compat=''):
    # the first one is not pushed to a page of its own: the document would begin with an empty one
    body = ''.join(p(n + 'S', style='Around', page=i > 0) + make(n) + p(n + 'T', style='Around') for i, (n, make) in enumerate(cases))
    settings = f'<w:settings {W}><w:compat>{compat}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
    parts = [('styles', STYLES), ('settings', settings), ('numbering', NUMBERING)]
    with zipfile.ZipFile(name, 'w') as z:
        def add(path, text): z.writestr(zipfile.ZipInfo(path, (2026, 1, 1, 0, 0, 0)), HEAD + text, zipfile.ZIP_DEFLATED)
        add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            + f'<Override PartName="/word/document.xml" ContentType="{TYPE}document.main+xml"/>' + ''.join(f'<Override PartName="/word/{n}.xml" ContentType="{TYPE}{n}+xml"/>' for n, _ in parts) + '</Types>')
        add('_rels/.rels', f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>')
        add('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i}" Type="{REL}/{n}" Target="{n}.xml"/>' for i, (n, _) in enumerate(parts, 1)) + '</Relationships>')
        add('word/document.xml', f'<w:document {W}><w:body>{body}<w:sectPr>{PAGE}</w:sectPr></w:body></w:document>')
        for n, text in parts: add(f'word/{n}.xml', text)

if __name__ == '__main__':
    save('contextual-spacing-v1.docx')
    save('contextual-spacing-add-v1.docx', '<w:doNotUseHTMLParagraphAutoSpacing/>')
    print(len(cases), 'cases')
