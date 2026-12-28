"""Documents with one red object each, to see where a program puts it: scripts/word-object-places-probe.ps1 (Word), soffice --convert-to pdf (LibreOffice).
   python scripts/make-object-cases.py <folder> [--mode <number>]
--mode: the .docx alone, in that compatibility mode (14: Word 2010, 15: Word 2013 and later), named <case>-mode<number>; without it they name no mode, which Word takes for mode 12.
Lines of 15 pt, no space between them. "low" cases: a page 400 pt square, its text from 50 to 350; "high" cases: 595 x 798, its text from 50 to 748.
Name: <kind>-<case>-<offset from its paragraph>. Kinds: front, behind (a drawing the text runs through), shape, box (with text), pic (a picture), the last three with text beside, between (a picture with text above and below only)."""
import os, re, struct, sys, zipfile, zlib

W = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
     'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
     'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"')
HEAD, PACKAGE, OFFICE = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', 'http://schemas.openxmlformats.org/package/2006', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
chunk = lambda kind, data: struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
RED = b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 8, 8, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress((b'\0' + b'\xff\0\0' * 8) * 8)) + chunk(b'IEND', b'')

ids = iter(range(1, 100000))
def thing(kind, down, height, across=100, in_cell=1):
    pt, number = 12700, next(ids)
    size = f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{80 * pt}" cy="{height * pt}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    if kind in ('pic', 'between'):
        uri, inner = 'http://schemas.openxmlformats.org/drawingml/2006/picture', (f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{number}" name="o{number}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/>'
            f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{size}</pic:spPr></pic:pic>')
    else:
        text = '<wps:txbx><w:txbxContent><w:p><w:r><w:t>b</w:t></w:r></w:p></w:txbxContent></wps:txbx>' if kind == 'box' else ''
        uri, inner = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', f'<wps:wsp><wps:cNvSpPr/><wps:spPr>{size}<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr>{text}<wps:bodyPr/></wps:wsp>'
    wrap = '<wp:wrapNone/>' if kind in ('front', 'behind') else '<wp:wrapTopAndBottom/>' if kind == 'between' else '<wp:wrapSquare wrapText="bothSides"/>'
    return (f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="5" behindDoc="{int(kind == "behind")}" locked="0" layoutInCell="{in_cell}" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{across * pt}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>{down * pt}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{80 * pt}" cy="{height * pt}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}<wp:docPr id="{number}" name="o{number}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')

EXACT = '<w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/></w:pPr>'
paragraph = lambda text, after='', before='': f'<w:p>{EXACT}{before}<w:r><w:t xml:space="preserve">{text}</w:t></w:r>{after}</w:p>'
lines = lambda first, end: ''.join(paragraph(f'line {i}') for i in range(first, end))
COLUMNS, COLUMNED = '<!-- two columns -->', '<w:cols w:num="2" w:space="400"/>'
LONG = 'words of one long paragraph over two pages ' * 25
def table(*cells, heading=''):
    width = 6000 // len(cells)
    return ('<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + f'<w:gridCol w:w="{width}"/>' * len(cells) + '</w:tblGrid><w:tr>'
            + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{cell}</w:tc>' for cell in cells) + '</w:tr></w:tbl>').replace('<w:tr>', (f'<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/><w:gridSpan w:val="{len(cells)}"/></w:tcPr>{heading}</w:tc></w:tr>' if heading else '') + '<w:tr>', 1)

low, high = (8000, 8000), (11900, 15960)
def cases():
    yield from full_cases()
    yield from three_cases()
    yield from moved_cases()
    for kind in ('front', 'behind'):
        for down, height in ((40, 60), (60, 100), (140, 60), (-400, 60)): yield f'{kind}-low-{down}', low, lines(0, 15) + paragraph('ANCHOR', thing(kind, down, height)) + lines(16, 50)
        for down in (0, 60, 100, -100, -200):
            yield f'{kind}-end-{down}', low, lines(0, 15) + paragraph(LONG + 'ANCHOR', thing(kind, down, 60)) + lines(16, 25)       # its letter in the paragraph's second part
        for down in (30, 130): yield f'{kind}-start-{down}', low, lines(0, 15) + paragraph(LONG, before=thing(kind, down, 60)) + lines(16, 25)
        for in_cell in (0, 1):
            for down in (60, 140, -400): yield f'{kind}-cell{in_cell}-{down}', low, lines(0, 15) + table(paragraph('ANCHOR', thing(kind, down, 60, 100, in_cell)), paragraph('two')) + lines(16, 50)
            # a row over two pages, the anchor on its second one; and one short row with an object higher than it
            yield f'{kind}-row{in_cell}-0', low, lines(0, 15) + table(lines(100, 110) + paragraph('ANCHOR', thing(kind, 0, 60, 100, in_cell)) + lines(111, 113), paragraph('two')) + lines(16, 30)
            # the same under a heading row of two lines, which stands on the second page again: is it the top of the row's part, or of the page's text
            yield f'{kind}-headed{in_cell}-0', low, lines(0, 13) + table(lines(100, 110) + paragraph('ANCHOR', thing(kind, 0, 60, 100, in_cell)) + lines(111, 113), paragraph('two'), heading=lines(200, 202)) + lines(16, 30)
            yield f'{kind}-short{in_cell}-20', low, lines(0, 3) + table(paragraph('ANCHOR', thing(kind, 20, 60, 100, in_cell)), paragraph('two')) + paragraph('AFTER')
    for kind in ('shape', 'box', 'pic'):
        for before in (16, 17, 27, 45): yield f'{kind}-high{before}-0', high, lines(0, before) + paragraph('ANCHOR', thing(kind, 0, 450)) + lines(before + 1, 100)
        yield f'{kind}-second-0', high, lines(0, 27) + paragraph('ANCHOR', thing(kind, 0, 450)) + lines(28, 30) + paragraph('SECOND', thing(kind, 0, 100, 250)) + lines(31, 100)
        yield f'{kind}-down-60', high, lines(0, 40) + paragraph('ANCHOR', thing(kind, 60, 100)) + lines(41, 100)

    for kind in ('pic', 'shape', 'between'):
        if kind == 'between':
            for before in (16, 17, 27, 45): yield f'{kind}-high{before}-0', high, lines(0, before) + paragraph('ANCHOR', thing(kind, 0, 450)) + lines(before + 1, 100)
            yield f'{kind}-down-60', high, lines(0, 40) + paragraph('ANCHOR', thing(kind, 60, 100)) + lines(41, 100)
        for before in (0, 20): yield f'{kind}-taller{before}-0', high, lines(0, before) + paragraph('ANCHOR', thing(kind, 0, 850)) + lines(before + 1, 100)      # higher than the paper
        yield f'{kind}-end-0', high, lines(0, 40) + paragraph(LONG + 'ANCHOR', thing(kind, 0, 450)) + lines(41, 100)                                   # its letter in the paragraph's second part
        yield f'{kind}-start-0', high, lines(0, 40) + paragraph(LONG, before=thing(kind, 0, 450)) + lines(41, 100)
        for in_cell in (0, 1): yield f'{kind}-cell{in_cell}-0', high, lines(0, 30) + table(paragraph('ANCHOR', thing(kind, 0, 450, 100, in_cell)), paragraph('two')) + lines(31, 100)
        yield f'{kind}-columns-0', high, lines(0, 27) + paragraph('ANCHOR', thing(kind, 0, 450, 20)) + lines(28, 150) + COLUMNS

# full lines above the object: moved up it makes them narrower and more, and its own line goes down with them, perhaps over the page's end (46 lines a page). <lines before it>, height
FULL = lambda i: paragraph(f'P{i} ' + 'some words that fill the line up to its end and go on ' * 9)                                                                        # five lines, six beside it
def full_cases():
    for height in (450, 150):
        for before in (20, 30, 35, 38, 40, 41, 42, 43, 44, 45): yield f'full-{before}-{height}', high, ''.join(FULL(i) for i in range(before // 5)) + lines(0, before % 5) + paragraph('ANCHOR', thing('pic', 0, height)) + lines(50, 60) + ''.join(FULL(i) for i in range(20, 30))
    yield 'full-two-300', high, ''.join(FULL(i) for i in range(6)) + paragraph('ANCHOR', thing('pic', 0, 300)) + lines(0, 8) + paragraph('SECOND', thing('pic', 0, 200, 250)) + lines(50, 60)      # two objects, the second one lower

# three objects at the column's left, of three paragraphs one after the other: aligned to it (0: by an offset of 0), overlapping allowed or not. <name>: (width, height) of each
BESIDE = 'text beside the object goes on here for a while and fills more than one line of the page, word after word. '
def three_cases():
    for name, sizes in {'room': ((80, 100),) * 3, 'justroom': ((160, 100),) * 3, 'noroom': ((180, 100),) * 3, 'firstended': ((200, 40), (180, 100), (180, 100)), 'secondshort': ((180, 120), (180, 20), (180, 60))}.items():
        for aligned in (0, 1):
            for overlap in (0, 1):
                def one(size):
                    made = thing('pic', 0, size[1], 0).replace(f'cx="{80 * 12700}"', f'cx="{size[0] * 12700}"').replace('allowOverlap="1"', f'allowOverlap="{overlap}"')
                    return made.replace('<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset>', '<wp:positionH relativeFrom="column"><wp:align>left</wp:align>') if aligned else made
                yield f'three-{name}-{"left" if aligned else "offset"}-overlap{overlap}', high, ''.join(paragraph(f'P{i} ' + BESIDE, before=one(size)) for i, size in enumerate(sizes)) + ''.join(paragraph('AFTER ' + BESIDE) for _ in range(9))

# an object moved up into its page (450 of 798: from 348 on) and what stands there: a table, notes at the foot, another object, a section that begins lower than that, lines kept together; and one higher than the text (698), not than the paper
SECTION = lambda columns: f'<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="11900" w:h="15960"/><w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="{columns}" w:space="400"/></w:sectPr></w:pPr></w:p>'
NOTE = '<w:r><w:footnoteReference w:id="2"/></w:r>'
def moved_cases():
    moved, rows = lambda across=100, height=450: thing('pic', 0, height, across), lambda count: ''.join(table(paragraph(f'cell {i}'), paragraph('two')) for i in range(count))
    for across in (0, 100, 400): yield f'moved-table-{across}', high, lines(0, 24) + rows(1).replace('</w:tr>', '</w:tr>' + ''.join(rows(1).split('</w:tblGrid>')[1].split('</w:tbl>')[0] for _ in range(4)), 1) + lines(29, 36) + paragraph('ANCHOR', moved(across)) + lines(37, 60)
    for before in (30, 36, 40): yield f'moved-notes-{before}', high, lines(0, 5) + paragraph('NOTED', NOTE) + lines(6, before) + paragraph('ANCHOR', moved()) + lines(before + 1, 60)
    yield 'moved-both-sides', high, lines(0, 30) + paragraph('ANCHOR', moved(0, 300) + moved(300, 400)) + lines(31, 60)
    for second in (100, 140): yield f'moved-two-{second}', high, lines(0, 30) + paragraph('ANCHOR', moved()) + lines(31, 33) + paragraph('SECOND', moved(second, 300)) + lines(34, 60)
    yield 'moved-section', high, lines(0, 25) + SECTION(1) + lines(26, 34) + paragraph('ANCHOR', moved(20)) + lines(35, 80) + SECTION(2) + lines(90, 95)
    for before in (0, 5, 20): yield f'moved-high-{before}', high, lines(0, before) + paragraph('ANCHOR', moved(100, 740)) + lines(before + 1, 60)
    # full lines above the section, of the page's whole width; and rows of three lines, the object's top inside one
    yield 'moved-section-full', high, ''.join(FULL(i) for i in range(5)) + SECTION(1) + lines(26, 34) + paragraph('ANCHOR', moved(20)) + lines(35, 80) + SECTION(2) + lines(90, 95)
    for across in (100, 400): yield f'moved-rows-{across}', high, lines(0, 10) + table(''.join(FULL(i) for i in range(2))) .replace('</w:tr>', '</w:tr>' + table(''.join(FULL(i) for i in range(2, 4))).split('</w:tblGrid>')[1].split('</w:tbl>')[0], 1) + lines(29, 32) + paragraph('ANCHOR', moved(across)) + lines(37, 60)
    # its letter inside a paragraph of ten lines: does the line go to the next page, or the paragraph
    for before in (2, 5, 6, 7): yield f'moved-inside-{before}', high, ''.join(FULL(i) for i in range(before)) + paragraph('BEGINS ' + 'some words that fill the line up to its end and go on ' * 9 + 'ANCHOR', moved()).replace('</w:drawing></w:r>', '</w:drawing></w:r><w:r><w:t xml:space="preserve"> ' + 'and more words that fill the line up to its end and go on ' * 9 + '</w:t></w:r>', 1) + lines(50, 60)
    yield 'moved-kept', high, ''.join(FULL(i) for i in range(7)) + lines(0, 4) + ''.join(paragraph(f'kept {i}').replace('<w:pPr>', '<w:pPr><w:keepNext/>') for i in range(2)) + paragraph('ANCHOR', moved()) + lines(50, 60)

# .rtf: what \\shpleft / \\shptop count from when the words (\\shpbx*, \\shpby*) and the properties (posrelh, posrelv) differ, and which of \\shpfblwtxt and fBehindDocument tells the layer
def rtf_cases():
    words = lambda across, down, ignore='': f'\\shpbx{across}' + (f'\\shpbxignore' if ignore else '') + f'\\shpby{down}' + ('\\shpbyignore' if ignore else '')
    yield 'rtf-words-page', words('page', 'page'), {}, 0
    yield 'rtf-words-margin', words('margin', 'margin'), {}, 0
    yield 'rtf-words-none', '', {}, 0
    yield 'rtf-ignored-page', words('page', 'page', 1), {}, 0
    yield 'rtf-ignored-margins', words('column', 'para', 1), {'posrelh': 0, 'posrelv': 0}, 0
    yield 'rtf-ignored-pages', words('column', 'para', 1), {'posrelh': 1, 'posrelv': 1}, 0
    yield 'rtf-words-against', words('column', 'para'), {'posrelh': 1, 'posrelv': 1}, 0
    yield 'rtf-against-page', words('page', 'page', 1), {'posrelh': 2, 'posrelv': 2}, 0
    yield 'rtf-centre-margins', words('column', 'para', 1), {'posrelh': 0, 'posrelv': 0, 'posh': 2, 'posv': 2}, 0
    yield 'rtf-words-centre', words('margin', 'margin'), {'posh': 2, 'posv': 2}, 0
    yield 'rtf-half-across', '\\shpbxpage\\shpbypage\\shpbxignore', {}, 0                                # only one of the two is ignored
    yield 'rtf-half-down', '\\shpbxpage\\shpbypage\\shpbyignore', {}, 0
    yield 'rtf-below-words-only', words('page', 'page'), {}, 1
    yield 'rtf-below-word', words('page', 'page', 1), {}, 1
    yield 'rtf-below-property', words('page', 'page', 1), {'fBehindDocument': 1}, 0
    yield 'rtf-below-against', words('page', 'page', 1), {'fBehindDocument': 0}, 1

folder = sys.argv[1]; os.makedirs(folder, exist_ok=True)
MODE = sys.argv[sys.argv.index('--mode') + 1] if '--mode' in sys.argv else ''
for name, place, properties, below in [] if MODE else rtf_cases():
    line = lambda text, end='\\par': '\\pard\\plain\\sl-300\\slmult0\\fs20 ' + text + end + '\n'
    told = ''.join(f'{{\\sp{{\\sn {key}}}{{\\sv {value}}}}}' for key, value in {'shapeType': 1, 'fillColor': 255, 'fFilled': 1, 'fLine': 0, **properties}.items())
    shape = f'{{\\shp{{\\*\\shpinst\\shpleft600\\shptop400\\shpright2200\\shpbottom1600\\shpfhdr0{place}\\shpwr3\\shpwrk0\\shpfblwtxt{below}\\shpz0\\shplid1026{told}}}}}'
    with open(os.path.join(folder, name + '.rtf'), 'w', newline='') as file:
        file.write('{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}}\\paperw8000\\paperh8000\\margl1000\\margr1000\\margt1000\\margb1000\\headery0\\footery0\n'
                   + ''.join(line(f'line {i}') for i in range(5)) + line(shape + 'ANCHOR') + line('the last', '') + '}')
# \shpwr2 with posrelh 3 (from the character), FastDocView.Tests/WrapSidesAndContourFidelityTest.cs' own sample, with and without \shpbxignore, and with text before it in its line
for name, ignore, before in () if MODE else (('bare', '', ''), ('ignored', '\\shpbxignore', ''), ('bare-text', '', 'some text before '), ('ignored-text', '\\shpbxignore', 'some text before ')):
    with open(os.path.join(folder, f'rtf-character-{name}.rtf'), 'w', newline='') as file:
        file.write('{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}}\\paperw12240\\paperh15840\\margl1800\\margr1800\\margt1440\\margb1440\n\\pard first\\par\n\\pard ' + before
                   + f'{{\\shp{{\\*\\shpinst\\shpleft{2000 if before else 6000}\\shptop0\\shpright{3440 if before else 7440}\\shpbottom1440{ignore}\\shpwr2\\shpwrk0{{\\sp{{\\sn shapeType}}{{\\sv 1}}}}{{\\sp{{\\sn posrelh}}{{\\sv 3}}}}{{\\sp{{\\sn fillColor}}{{\\sv 255}}}}}}}}ANCHOR\\par}}')
for name, (width, height), body in cases():
    with zipfile.ZipFile(os.path.join(folder, name + (f'-mode{MODE}' if MODE else '') + '.docx'), 'w', zipfile.ZIP_DEFLATED) as file:
        file.writestr('[Content_Types].xml', f'{HEAD}<Types xmlns="{PACKAGE}/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                      + (f'<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' if NOTE in body else '')
                      + ('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' if MODE else '') + '</Types>')
        file.writestr('_rels/.rels', f'{HEAD}<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>')
        file.writestr('word/_rels/document.xml.rels', f'{HEAD}<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/image" Target="media/image1.png"/>' + (f'<Relationship Id="rId2" Type="{OFFICE}/settings" Target="settings.xml"/>' if MODE else '') + (f'<Relationship Id="rId3" Type="{OFFICE}/footnotes" Target="footnotes.xml"/>' if NOTE in body else '') + '</Relationships>')
        if NOTE in body: file.writestr('word/footnotes.xml', f'{HEAD}<w:footnotes {W}><w:footnote w:type="separator" w:id="0"><w:p>{EXACT}<w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="1"><w:p>{EXACT}<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
                                             f'<w:footnote w:id="2">{"".join(paragraph(f"note {i} words of the note at the foot of the page to its end and on") for i in range(4))}</w:footnote></w:footnotes>')
        if MODE: file.writestr('word/settings.xml', f'{HEAD}<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{MODE}"/></w:compat></w:settings>')
        file.writestr('word/media/image1.png', RED)
        file.writestr('word/document.xml', f'{HEAD}<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="{width}" w:h="{height}"/><w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000" w:header="0" w:footer="0" w:gutter="0"/>{COLUMNED if body.endswith(COLUMNS) else ""}</w:sectPr></w:body></w:document>')
