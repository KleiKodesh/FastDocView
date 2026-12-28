#!/usr/bin/env python3
"""Framed paragraphs (w:framePr) of every kind, a document for each case, in a header, a footer and the body: what Word, LibreOffice and we do with them.
   make-frame-cases.py <folder>
Words tell what is what in a PDF: FRAMEn the framed text, text the text beside it, BODY the first line under a header. scripts/word-frame-probe.ps1 has Word print them."""
import os, re, sys, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
def p(text='', ppr='', frame=None):
    fr = f'<w:framePr {frame}/>' if frame else ''
    pr = f'<w:pPr>{fr}{ppr}</w:pPr>' if fr or ppr else ''
    rtl = '<w:rPr><w:rtl/></w:rPr>' if '<w:bidi/>' in ppr else ''
    return f'<w:p>{pr}' + (f'<w:r>{rtl}<w:t xml:space="preserve">{text}</w:t></w:r>' if text else '') + '</w:p>'
def f(text, attributes, ppr=''): return p(text, ppr, ' '.join(f'w:{a}' for a in attributes.split()))
RTL, LONG = '<w:bidi/>', ' '.join(['text goes on beside and under the frame as far as it has to'] * 6)
AROUND = 'wrap="around" vAnchor="text" hAnchor="margin" y="1"'
story = {     # in a header: the story's paragraphs
 'none': p('text line') + p(),
 'around': f('FRAME1', AROUND) + p('text line') + p(),
 'around-rtl': f('אחת', AROUND, RTL) + p('שורה של טקסט', RTL) + p('', RTL),
 'around-right': f('FRAME1', AROUND + ' xAlign="right"') + p('text line') + p(),
 'around-center': f('FRAME1', AROUND + ' xAlign="center"') + p('text line') + p(),
 'around-inside': f('FRAME1', AROUND + ' xAlign="inside"') + p('text line') + p(),
 'around-outside': f('FRAME1', AROUND + ' xAlign="outside"') + p('text line') + p(),
 'around-only-empty': f('FRAME1', AROUND + ' xAlign="center"') + p(),
 'around-long': f('FRAME1', AROUND + ' xAlign="right"') + p(LONG),
 'around-x': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="text" x="2000" y="1"') + p(LONG),
 'same-three': f('FRAME1', AROUND) + f('FRAME2', AROUND) + f('FRAME3', AROUND) + p('text line') + p(),
 'same-three-wide': f('FRAME1', AROUND) + f('FRAME2 is a longer line', AROUND) + p('text line') + p(),
 'two-kinds': f('FRAME1', AROUND) + f('FRAME2', AROUND + ' xAlign="right"') + p('text line') + p(),
 'lower': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="margin" y="600"') + p('text line') + p(),
 'higher': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="margin" y="-300"') + p('text line') + p(),
 'space': f('FRAME1', AROUND + ' hSpace="400" vSpace="200"') + p(LONG),
 'size-exact': f('FRAME1', 'w="3000" h="900" hRule="exact" ' + AROUND) + p('text line') + p(),
 'size-least': f('FRAME1', 'w="3000" h="900" ' + AROUND) + p('text line') + p(),
 'not-beside': f('FRAME1', AROUND.replace('around', 'notBeside')) + p('text line') + p(),
 'wrap-none': f('FRAME1', AROUND.replace('around', 'none')) + p('text line') + p(),
 'wrap-through': f('FRAME1', AROUND.replace('around', 'through')) + p('text line') + p(),
 'wrap-auto': f('FRAME1', AROUND.replace('around', 'auto')) + p('text line') + p(),
 'wrap-missing': f('FRAME1', 'vAnchor="text" hAnchor="margin" y="1"') + p('text line') + p(),
 'page-high': f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" x="3000" y="400"') + p('text line') + p(),
 'page-in-text': f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" x="1440" y="720"') + p('text line') + p(),
 'page-in-body': f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" x="1440" y="4000"') + p('text line') + p(),
 'margin-bottom': f('FRAME1', 'wrap="around" vAnchor="margin" hAnchor="margin" xAlign="center" yAlign="bottom"') + p('text line') + p(),
 'after-text': p('text line') + f('FRAME1', AROUND) + p('text two') + p(),
 'big-letters': f('FRAME1', AROUND, '<w:spacing w:before="100" w:after="200"/>') + p('text line') + p(),
 'indented': f('FRAME1', AROUND, '<w:ind w:left="600"/>') + p('text line') + p(),
 'inline': f('FRAME1', 'wrap="auto" vAnchor="margin" hAnchor="text" yAlign="inline"') + p('text line') + p(),
}
BOX = '<w:pBdr>' + ''.join(f'<w:{e} w:val="single" w:sz="8" w:space="4" w:color="000000"/>' for e in ('top', 'left', 'bottom', 'right')) + '</w:pBdr>'
story.update({
 'x-and-align': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="margin" x="3000" xAlign="right" y="1"') + p('text line') + p(),
 'y-and-align': f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="margin" xAlign="center" y="4000" yAlign="bottom"') + p('text line') + p(),
 'anchor-missing-y': f('FRAME1', 'wrap="around" hAnchor="margin" xAlign="center" y="3000"') + p('text line') + p(),
 'anchor-missing': f('FRAME1', 'wrap="around" hAnchor="margin" xAlign="right"') + p('text line') + p(),
 'x-text': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="text" x="2000" y="1"') + p('text line') + p(),
 'x-outside': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="margin" x="-900" y="1"') + p('text line') + p(),
 'page-right': f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" xAlign="right" yAlign="top"') + p('text line') + p(),
 'only': f('FRAME1', AROUND + ' xAlign="center"'),
 'only-left': f('FRAME1', AROUND),
 'boxed': f('FRAME1', AROUND, BOX) + p('text line') + p(),
 'boxed-wide': f('FRAME1', 'w="3000" ' + AROUND, BOX + '<w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/>') + p('text line') + p(),
 'in-control': '<w:sdt><w:sdtContent>' + f('FRAME1', AROUND) + '</w:sdtContent></w:sdt>' + p('text line') + p(),
 'from-style': p('FRAME1', '<w:pStyle w:val="Framed"/>') + p('text line') + p(),
 'style-and-own': p('FRAME1', '<w:pStyle w:val="Framed"/><w:framePr w:x="3000"/>') + p('text line') + p(),
})
body = {k: v for k, v in story.items() if k not in ('none', 'around-only-empty', 'around-inside', 'around-outside')}
body['page-end'] = ''.join(p(f'line{i}') for i in range(1, 47)) + f('FRAME1', AROUND + ' xAlign="right"') + p(LONG)
body['tall'] = ''.join(f(f'FRAME{i}', AROUND + ' xAlign="right"') for i in range(1, 9)) + p('text line') + p('text two') + p('text three')
body['before-table'] = f('FRAME1', AROUND) + '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + p('text cell') + '</w:tc></w:tr></w:tbl>' + p('text line')
body['last'] = p('text line') + f('FRAME1', AROUND + ' xAlign="right"') + p()
TYPES = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>%s</Types>'
RELS = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
STYLES = f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="Framed"><w:name w:val="Framed"/><w:pPr><w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1"/></w:pPr></w:style></w:styles>'
SETTINGS = f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
def write(path, content, where, rtl=False, mode=15, settings='', pages=1, top=1000):
    part = {'header': 'hdr', 'footer': 'ftr'}.get(where)
    ref = f'<w:{where}Reference w:type="default" r:id="rId9"/>' if part else ''
    sect = f'<w:sectPr>{ref}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="{top}" w:right="{2000 if rtl else 1440}" w:bottom="{top}" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>{"<w:bidi/>" if rtl else ""}</w:sectPr>'
    setting = SETTINGS.replace('<w:compat>', settings + '<w:compat>')
    setting = setting.replace('w:val="15"', f'w:val="{mode}"') if mode else re.sub('<w:compat>.*</w:compat>', '', setting)
    parts = {'word/styles.xml': STYLES, 'word/settings.xml': setting, 'word/document.xml': f'<w:document {W}><w:body>{(p("BODY starts here") + p("BODY second")) * pages if part else content}{sect}</w:body></w:document>'}
    rels = ''.join(f'<Relationship Id="rId{i}" Type="{R}/{k}" Target="{k}.xml"/>' for i, k in enumerate(('styles', 'settings'), 1))
    extra = ''
    if part:
        parts['word/part.xml'] = f'<w:{part} {W}>{content}</w:{part}>'
        rels += f'<Relationship Id="rId9" Type="{R}/{where}" Target="part.xml"/>'
        extra = f'<Override PartName="/word/part.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{where}+xml"/>'
    parts['[Content_Types].xml'] = TYPES % extra
    parts['_rels/.rels'] = RELS % f'<Relationship Id="rId1" Type="{R}/officeDocument" Target="word/document.xml"/>'
    parts['word/_rels/document.xml.rels'] = RELS % rels
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, xml in parts.items(): z.writestr(zipfile.ZipInfo(name, (2026, 12, 28, 0, 0, 0)), HEAD + xml)
def rtl_paragraphs(xml): return re.sub(r'(<w:framePr [^>]*/>)|<w:p>(?=<w:r>|</w:p>)', lambda m: m[1] + '<w:bidi/>' if m[1] else '<w:p><w:pPr><w:bidi/></w:pPr>', xml)
os.makedirs(sys.argv[1], exist_ok=True)
for name, content in story.items(): write(os.path.join(sys.argv[1], f'h-{name}.docx'), content, 'header')
for name in ('none', 'around', 'same-three', 'around-long', 'not-beside', 'page-in-text'): write(os.path.join(sys.argv[1], f'f-{name}.docx'), story[name], 'footer')
for name, content in body.items(): write(os.path.join(sys.argv[1], f'b-{name}.docx'), content, 'body')
for name in ('around', 'around-right', 'around-center', 'around-inside', 'x-text', 'x-outside', 'page-high', 'page-right', 'same-three', 'not-beside'):     # a right-to-left section, its margins of two sizes
    write(os.path.join(sys.argv[1], f'r-{name}.docx'), story[name], 'header', rtl=True)
    write(os.path.join(sys.argv[1], f'rb-{name}.docx'), rtl_paragraphs(story[name]), 'header', rtl=True)
BORDERS = {f'{sz}-{space}': BOX.replace('w:sz="8" w:space="4"', f'w:sz="{sz}" w:space="{space}"') for sz, space in ((4, 0), (4, 1), (8, 0), (8, 1), (8, 10), (24, 4), (48, 4))}
more = {f'box-{k}': f('FRAME1', AROUND, v) + p('text line') + p() for k, v in BORDERS.items()}
more.update({
 'box-right': f('FRAME1', AROUND + ' xAlign="right"', BOX) + p('text line', '<w:jc w:val="right"/>') + p(),
 'box-center': f('FRAME1', AROUND + ' xAlign="center"', BOX) + p('text line') + p(),
 'box-x': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="text" x="6000" y="1"', BOX) + p('text line') + p(),
 'box-page': f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" x="3000" y="400"', BOX) + p('text line') + p(),
 'last-page': p('text line') + f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" x="3000" y="4000"'),
 'last-bottom': p('text line') + f('FRAME1', 'wrap="around" vAnchor="margin" hAnchor="margin" xAlign="center" yAlign="bottom"'),
 'last-margin': p('text line') + f('FRAME1', 'wrap="around" hAnchor="margin" xAlign="right" y="3000"'),
 'last-right': p('text line') + f('FRAME1', AROUND + ' xAlign="right"'),
 'last-lower': p('text line') + f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="margin" y="600"'),
 'last-x': p('text line') + f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="margin" x="3000" y="1"'),
 'only-page': f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" x="3000" y="4000"'),
 'only-right': f('FRAME1', AROUND + ' xAlign="right"'),
 'x-outside-more': f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="margin" x="-300" y="1"') + p(LONG),
 'in-cell': '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>' + f('FRAME1', AROUND + ' xAlign="right"') + p('text cell') + '</w:tc></w:tr></w:tbl>' + p('after'),
 'in-cell-page': '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>' + f('FRAME1', 'wrap="around" vAnchor="page" hAnchor="page" x="3000" y="4000"') + p('text cell') + '</w:tc></w:tr></w:tbl>' + p('after'),
 'before-table': f('FRAME1', AROUND) + '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + p('text cell') + '</w:tc></w:tr></w:tbl>' + p(),
})
for name, content in more.items(): write(os.path.join(sys.argv[1], f'h-{name}.docx'), content, 'header')
for mode in (0, 11, 12, 14):     # Word's older modes: a header's text does not go round a frame
    for name in ('around', 'around-right', 'around-center', 'around-long', 'around-x', 'same-three', 'lower', 'not-beside', 'wrap-none', 'page-in-text', 'anchor-missing', 'only', 'boxed') if mode != 12 else ('around', 'same-three'):
        write(os.path.join(sys.argv[1], f'm{mode}-{name}.docx'), story[name], 'header', mode=mode)
for name in ('around-inside', 'around-outside'):      # on odd and even pages (e-: plain, em-: mirrored margins, ee-: headers of their own for even pages)
    page_inside = f('FRAME1', 'wrap="around" vAnchor="text" hAnchor="page" y="1" xAlign="' + name[7:] + '"') + p('text line') + p()
    for kind, settings in (('e', ''), ('em', '<w:mirrorMargins/>')):
        write(os.path.join(sys.argv[1], f'{kind}-{name}.docx'), story[name], 'header', settings=settings, pages=80)
        write(os.path.join(sys.argv[1], f'{kind}-{name}-page.docx'), page_inside, 'header', settings=settings, pages=80)
more.update({'box-space': f('FRAME1', AROUND + ' hSpace="400"', BOX) + p('text line') + p(), 'box-little-space': f('FRAME1', AROUND + ' hSpace="60"', BOX) + p('text line') + p(), 'empty': p()})
write(os.path.join(sys.argv[1], 'h-box-space.docx'), more['box-space'], 'header')
write(os.path.join(sys.argv[1], 'h-box-little-space.docx'), more['box-little-space'], 'header')
for mode in (14, 15):     # the header or footer reaches past the page's own margin (t-, u-): how high a story with a frame at its end is
    for name in ('only', 'only-left', 'only-right', 'only-page', 'last-right', 'last-page', 'around', 'empty', 'around-only-empty'):
        for where in ('header', 'footer'):
            write(os.path.join(sys.argv[1], f'{"t" if where == "header" else "u"}{mode}-{name}.docx'), {**story, **more}[name], where, mode=mode, top=400)
for name in ('around', 'around-right', 'same-three', 'not-beside'): write(os.path.join(sys.argv[1], f'fm14-{name}.docx'), story[name], 'footer', mode=14)
for name in ('around-inside', 'around-outside'): write(os.path.join(sys.argv[1], f'e14-{name}.docx'), story[name], 'header', mode=14, pages=80)
for name, direction, attributes in (('down', 'tbRl', ''), ('up', 'btLr', ''), ('down-turned', 'tbRlV', ''), ('down-left', 'tbLrV', ''), ('across', 'lrTbV', ''),      # the text of a frame runs down or up (w:textDirection)
                                    ('down-wide', 'tbRl', ' w="1000"'), ('up-wide', 'btLr', ' w="1000"'), ('down-high', 'tbRl', ' w="1000" h="2000" hRule="exact"'), ('up-high', 'btLr', ' w="1000" h="2000" hRule="exact"'), ('down-least', 'tbRl', ' h="600"')):
    frames = ''.join(f(word, 'wrap="around" vAnchor="page" hAnchor="page" x="3000" y="4000"' + attributes, f'<w:textDirection w:val="{direction}"/>') for word in ('FRAME1', 'FRAME2'))
    write(os.path.join(sys.argv[1], f'v-{name}.docx'), frames + p('text line') + p(), 'header')
write(os.path.join(sys.argv[1], 'v-in-text.docx'), f('FRAME1', AROUND + ' xAlign="right"', '<w:textDirection w:val="tbRl"/>') + p('text line') + p(), 'header')
write(os.path.join(sys.argv[1], 'v-no-frame.docx'), p('FRAME1', '<w:textDirection w:val="tbRl"/>') + p('text line') + p(), 'header')
