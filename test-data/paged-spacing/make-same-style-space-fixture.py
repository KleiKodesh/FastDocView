# "Don't add space between paragraphs of the same style" (w:contextualSpacing, \contextualspace) on both of two paragraphs, on one, on
# none; in a box, over a table cell's edge, over a page and a section. The first paragraph of a pair has 30 pt after, the second 20 pt
# before. Word's own numbers: word-pdf.yml with paragraphInfo. -sum: the same with "Don't use HTML paragraph auto spacing".
import zipfile
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
def p(text, style=None, on=None, before=0, after=0, box=False, extra='', section='', auto=''):
    contextual = '' if on is None else '<w:contextualSpacing/>' if on else '<w:contextualSpacing w:val="0"/>'
    border = '<w:pBdr>' + ''.join(f'<w:{s} w:val="single" w:sz="8" w:space="1" w:color="auto"/>' for s in ('top', 'left', 'bottom', 'right')) + '</w:pBdr>' if box else ''
    return (f'<w:p><w:pPr>{f"<w:pStyle w:val=\"{style}\"/>" if style else ""}{extra}{border}<w:spacing w:before="{before}" w:after="{after}"{auto}/>{contextual}{section}</w:pPr>'
            f'<w:r><w:t>{text}</w:t></w:r></w:p>')
def a(text, style='Same', on=None, **k): return p(text, style, on, after=600, **k)
def b(text, style='Same', on=None, **k): return p(text, style, on, before=400, **k)
def cell(content): return f'<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{content}</w:tc>'
PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
sep = p('between')
body = sep.join([
    '',
    a('both one', on=True) + b('both two', on=True),
    a('first one', on=True) + b('first two'),
    a('second one') + b('second two', on=True),
    a('none one') + b('none two'),
    a('first, none before, one', on=True) + p('first, none before, two', 'Same'),
    a('no style one', None, True) + b('no style two', None, True),
    a('default style one', 'Normal', True) + b('default style two', None, True),
    a('two styles one', on=True) + b('two styles two', 'Other', True),
    a('from style one', 'Contextual') + b('from style two', 'Contextual'),
    a('from style, first off, one', 'Contextual', False) + b('from style, first off, two', 'Contextual'),
    a('box both one', on=True, box=True) + b('box both two', on=True, box=True),
    p('page two starts', extra='<w:pageBreakBefore/>') + a('box first one', on=True, box=True) + b('box first two', box=True),
    a('box second one', box=True) + b('box second two', on=True, box=True),
    a('box none one', box=True) + b('box none two', box=True),
    a('before the table', on=True)
    + '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
    + '<w:tr>' + cell(p('cell one', 'Same', True, 400, 600)) + cell(p('cell two', 'Same', True, 400, 600)) + '</w:tr>'
    + '<w:tr>' + cell(p('row two, one', 'Same', True, 400, 600)) + cell(p('row two, two', 'Same')) + '</w:tr>'
    + '<w:tr>' + cell(p('row three, another style', 'Other', True, 400, 600)) + cell(p('row three, two', 'Other')) + '</w:tr></w:tbl>'
    + b('after the table', on=True),
    a('section one', on=True, section=f'<w:sectPr><w:type w:val="continuous"/>{PAGE}</w:sectPr>') + b('section two', on=True),
    a('page one', on=True) + b('page two', on=True, extra='<w:pageBreakBefore/>'),
]) + p('end')
# what the first two files left open: a space before larger than the space after, automatic spacing, an unknown style, a content control,
# and tables, in the compatibility modes of Word 2013, 2010 and 2007 (the row's end mark is a paragraph of the default style)
def table(style, other):
    return ('<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
            + ''.join('<w:tr>' + ''.join(cell(c) for c in row) + '</w:tr>' for row in (
                (p(f'{style} cell one', style, True, 400, 600), p(f'{style} cell two', style, True, 400, 600)),
                (p(f'{style} row two, one', style, True, 400, 600), p(f'{style} row two, two', style)),
                (p(f'{style} row three, two paragraphs', style, True, 400, 600) + p(f'{style} the second', style, True, 400, 600), p(f'{style} row three, two', other)))) + '</w:tbl>')
AUTO_AFTER, AUTO_BEFORE = ' w:afterAutospacing="1"', ' w:beforeAutospacing="1"'
more = sep.join([
    '',
    a('first larger one', on=True) + p('first larger two', 'Same', before=800),
    a('second larger one') + p('second larger two', 'Same', True, before=800),
    a('none larger one') + p('none larger two', 'Same', before=800),
    a('auto first one', on=True, auto=AUTO_AFTER) + p('auto first two', 'Same', before=800),
    a('auto both one', on=True, auto=AUTO_AFTER) + b('auto both two', on=True, auto=AUTO_BEFORE),
    a('auto none one', auto=AUTO_AFTER) + b('auto none two', auto=AUTO_BEFORE),
    a('unknown style one', 'Missing', True) + b('unknown style two', None, True),
    '<w:sdt><w:sdtPr/><w:sdtContent>' + a('control one', on=True) + '</w:sdtContent></w:sdt>' + b('control two', on=True),
    a('table one, before', on=True, extra='<w:pageBreakBefore/>') + table('Same', 'Other') + b('table one, after', on=True),
    a('table two, before', 'Normal', True) + table('Normal', 'Other') + b('table two, after', 'Normal', True),
]) + p('end')
# the first paragraph of a page: after a page break and after a section on a new page, and over a continuous section's edge
BREAK = '<w:pageBreakBefore/>'
def section(kind): return f'<w:sectPr><w:type w:val="{kind}"/>{PAGE}</w:sectPr>'
pages = sep.join([
    b('text start', on=True, extra=BREAK),
    a('break first one', on=True) + p('break first two', 'Same', before=800, extra=BREAK),
    a('break second one') + p('break second two', 'Same', True, before=800, extra=BREAK),
    a('break other one') + p('break other two', 'Other', before=800, extra=BREAK),
    a('page section one', on=True) + p('page section ends', 'Same', True, after=600, section=section('continuous')) + p('page section two', 'Same', before=800),
    a('go on one', on=True, section=section('nextPage')) + b('go on two', on=True, section=section('continuous')) + p('go on three', 'Same', True, before=400),
]) + p('end')
STYLES = (f'<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
          + ''.join(f'<w:style w:type="paragraph" w:customStyle="1" w:styleId="{n}"><w:name w:val="{n}"/><w:basedOn w:val="Normal"/>{e}</w:style>'
                    for n, e in (('Same', ''), ('Other', ''), ('Contextual', '<w:pPr><w:contextualSpacing/></w:pPr>'))) + '</w:styles>')
def save(name, sums, body=body, mode=15):
    settings = f'<w:settings {NS}><w:compat>{"<w:doNotUseHTMLParagraphAutoSpacing/>" if sums else ""}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>'
    parts = [('document.xml', 'document.main+xml', f'<w:document {NS}><w:body>{body}<w:sectPr><w:type w:val="continuous"/>{PAGE}</w:sectPr></w:body></w:document>'),
             ('styles.xml', 'styles+xml', STYLES), ('settings.xml', 'settings+xml', settings)]
    with zipfile.ZipFile(name, 'w') as z:
        def add(path, text): z.writestr(zipfile.ZipInfo(path, (2026, 1, 1, 0, 0, 0)), HEAD + text, zipfile.ZIP_DEFLATED)
        add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            + ''.join(f'<Override PartName="/word/{n}" ContentType="{TYPE}{t}"/>' for n, t, _ in parts) + '</Types>')
        add('_rels/.rels', f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}officeDocument" Target="word/document.xml"/></Relationships>')
        add('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i}" Type="{REL}{n[:-4]}" Target="{n}"/>' for i, (n, _, _) in enumerate(parts) if i) + '</Relationships>')
        for n, _, text in parts: add('word/' + n, text)
save('same-style-space-v1.docx', False)
save('same-style-space-sum-v1.docx', True)
for mode in (15, 14, 12): save(f'same-style-space-more-{mode}-v1.docx', False, more, mode)
for mode in (15, 14): save(f'same-style-space-page-{mode}-v1.docx', False, pages, mode)
