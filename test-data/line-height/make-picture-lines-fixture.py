# picture-lines-v1.docx: a picture of 100 pt alone in its line under paragraph marks of several sizes, with text beside it, and with a break between them; each paragraph stands behind one of 11 pt.
# pictureLinesCheck.mjs has the heights. python make-picture-lines-fixture.py [out.docx]
import struct, sys, zipfile, zlib
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'

def png():
    chunk = lambda kind, data: struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    rows = b''.join(b'\0' + b'\0\0\0' * 96 for _ in range(96))
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 96, 96, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(rows)) + chunk(b'IEND', b'')

look = lambda size: f'<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="{size * 2}"/></w:rPr>'
run = lambda content, size: f'<w:r>{look(size)}{content}</w:r>'
text = lambda letters, size: run(f'<w:t>{letters}</w:t>', size)
paragraph = lambda content, mark: f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>{look(mark)}</w:pPr>{content}</w:p>'
picture = ('<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1270000" cy="1270000"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>'
           '<pic:nvPicPr><pic:cNvPr id="0" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>'
           '<a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>')
cases = [(run(picture, 11), 11), (run(picture, 24), 24), (run(picture, 48), 48), (run(picture, 24) + text('abg', 24), 11), (run(picture, 11) + run('<w:br/>', 11) + text('abg', 11), 11), (text('abg', 24), 24)]
body = ''.join(paragraph(text('before', 11), 11) + paragraph(content, mark) for content, mark in cases) + paragraph(text('end', 11), 11)
with zipfile.ZipFile(sys.argv[1] if len(sys.argv) > 1 else 'picture-lines-v1.docx', 'w', zipfile.ZIP_DEFLATED) as out:
    part = lambda name, data: out.writestr(zipfile.ZipInfo(name, (2027, 1, 1, 0, 0, 0)), data)
    part('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    part('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    part('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>')
    part('word/media/p.png', png())
    part('word/document.xml', f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="31000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>')
