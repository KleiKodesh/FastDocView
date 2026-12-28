#!/usr/bin/env python3
# words-beside-objects-v1.docx: what a word does in a gap beside a floating object that is narrower than the word. One page a case; its paragraph starts with the name's bookmark.
# A column of 300 pt, Courier New 10 pt (6 pt a letter, Hebrew too), lines of 20 pt; a picture 60 pt high at the paragraph's top (three lines), square wrap on both sides, no distance.
# Case <text>_<side>_<gap>: side l / r / m / a - the object at the column's left, its right, in the middle (the gap on both sides), or with the gap on its left and 150 pt on its right; n - no object.
import struct, zipfile, zlib, os
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
latin, hebrew = 'abcdefghijklmnopqrstuvwxyz', 'בגדזחטכלמנ'
def words(letters, length, count): return ' '.join(''.join(letters[(i + j) % len(letters)] for j in range(length)) for i in range(count))
def long(letters): return ''.join(letters[j % len(letters)] for j in range(70))
texts = {
    'ten': (words(latin, 10, 10), False), 'three': (words(latin, 3, 24), False), 'long': (long(latin) + ' ' + words(latin, 5, 4), False),
    'shortlong': ('ab ' + long(latin) + ' ' + words(latin, 5, 4), False), 'shortten': ('ab ' + words(latin, 10, 8), False),
    'one': (words(latin, 1, 60), False), 'hone': (words(hebrew, 1, 60), True),
    'hten': (words(hebrew, 10, 10), True), 'hthree': (words(hebrew, 3, 24), True), 'hlong': (long(hebrew) + ' ' + words(hebrew, 5, 4), True),
}
gaps = {'ten': [7, 17, 19, 31, 59, 61, 71, 73, 120], 'three': [7, 17, 19, 31, 59, 61, 71, 73, 120], 'long': [19, 61, 73, 120], 'shortlong': [19, 73, 120], 'shortten': [19, 73],
        'hten': [17, 31, 61, 71, 73], 'hthree': [17, 31, 61, 71, 73], 'hlong': [19, 73],
        'one': [7, 11, 13, 17, 19, 31], 'hone': [7, 17, 19]}
cases = [(text, side, gap) for text in texts for side in 'lrma' for gap in gaps[text]] + [('shortlong', 'n', 0), ('shortten', 'n', 0), ('hlong', 'n', 0)]
EMU = 12700
def anchor(i, side, gap):
    left, width = {'l': (0, 300 - gap), 'r': (gap, 300 - gap), 'm': (gap, 300 - 2 * gap), 'a': (gap, 150 - gap)}[side]
    return (f'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{i}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="column"><wp:posOffset>{left * EMU}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{width * EMU}" cy="{60 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="{i}" name="object {i}"/><wp:cNvGraphicFramePr/>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{i}" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{width * EMU}" cy="{60 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')
fonts = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="20"/><w:szCs w:val="20"/>'
body = []
for i, (text, side, gap) in enumerate(cases, 1):
    said, rtl = texts[text]
    body.append(f'<w:p><w:pPr>{"<w:pageBreakBefore/>" if i > 1 else ""}{"<w:bidi/>" if rtl else ""}</w:pPr><w:bookmarkStart w:id="{i}" w:name="{text}_{side}_{gap}"/>{anchor(i, side, gap) if side != 'n' else ''}<w:r><w:rPr>{"<w:rtl/>" if rtl else ""}</w:rPr><w:t>{said}</w:t></w:r><w:bookmarkEnd w:id="{i}"/></w:p>')
def chunk(kind, data): return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
png = b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 1, 1, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(b'\x00\xc0\xc0\xc0')) + chunk(b'IEND', b'')
head, T, R = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', 'application/vnd.openxmlformats-officedocument.wordprocessingml.', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
parts = {
    '[Content_Types].xml': f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
        + ''.join(f'<Override PartName="/word/{p}.xml" ContentType="{T}{k}+xml"/>' for p, k in (('document', 'document.main'), ('styles', 'styles'), ('settings', 'settings'))) + '</Types>',
    '_rels/.rels': f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}officeDocument" Target="word/document.xml"/></Relationships>',
    'word/_rels/document.xml.rels': f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}styles" Target="styles.xml"/><Relationship Id="rId2" Type="{R}settings" Target="settings.xml"/><Relationship Id="rId3" Type="{R}image" Target="media/p.png"/></Relationships>',
    'word/styles.xml': f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr>{fonts}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>',
    'word/settings.xml': f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
    'word/document.xml': f'<w:document {W}><w:body>{"".join(body)}<w:sectPr><w:pgSz w:w="8880" w:h="8000"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>',
}
with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'words-beside-objects-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as z:
    for name, text in parts.items(): z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), head + text, zipfile.ZIP_DEFLATED)
    z.writestr(zipfile.ZipInfo('word/media/p.png', (2026, 1, 1, 0, 0, 0)), png)
print(len(cases), 'cases')
