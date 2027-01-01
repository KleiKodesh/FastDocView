# space-add-boxes-v1.docx, .odt: a document that adds two paragraph spaces up, two paragraphs (6 pt before, 10 pt after) in each text box, of several in one paragraph too: "...A" has its own 6 over it, "...B" 16.
# .docx: two shapes in a paragraph, a group of two, two in a paragraph of a cell. .odt: a text box in a paragraph and in a cell, a note, a cell.   python3 make-space-add-boxes-fixtures.py
import os, zipfile
here = os.path.dirname(os.path.abspath(__file__))
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
N = ' '.join(f'xmlns:{prefix}="{uri}"' for prefix, uri in {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
     'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', 'wpg': 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'}.items())
p = lambda text: f'<w:p><w:pPr><w:spacing w:before="120" w:after="200"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>'
pair = lambda name: p(name + 'A') + p(name + 'B')
ids = iter(range(1, 100))
def shape(name, x=0): return (f'<wps:wsp><wps:cNvPr id="{next(ids)}" name="{name}"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
                             f'<wps:txbx><w:txbxContent>{pair(name)}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>')
def drawing(uri, content, width=1270000): return (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{width}" cy="1270000"/><wp:docPr id="{next(ids)}" name="d"/><wp:cNvGraphicFramePr/>'
                             f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/{uri}">{content}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
one = lambda name: drawing('wordprocessingShape', shape(name))
group = drawing('wordprocessingGroup', '<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/></a:xfrm></wpg:grpSpPr>' + shape('groupone') + shape('grouptwo', 1270000) + '</wpg:wgp>', 2540000)
cell = f'<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>{p("cellA")}<w:p>{one("cellone")}{one("celltwo")}</w:p>{pair("cellafter")}</w:tc></w:tr></w:tbl>'
relations = lambda items: HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>' for i, (kind, target) in enumerate(items)) + '</Relationships>'
docx = {'[Content_Types].xml': HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
        '_rels/.rels': relations([('officeDocument', 'word/document.xml')]), 'word/_rels/document.xml.rels': relations([('settings', 'settings.xml')]),
        'word/document.xml': HEAD + f'<w:document {N}><w:body><w:p>{one("shapeone")}{one("shapetwo")}</w:p><w:p>{group}</w:p>{cell}<w:p/></w:body></w:document>',
        'word/settings.xml': HEAD + f'<w:settings {N}><w:compat><w:doNotUseHTMLParagraphAutoSpacing/><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'}
O = ' '.join(f'xmlns:{prefix}="urn:oasis:names:tc:opendocument:xmlns:{uri}:1.0"' for prefix, uri in {'office': 'office', 'text': 'text', 'table': 'table', 'style': 'style', 'draw': 'drawing', 'fo': 'xsl-fo-compatible', 'svg': 'svg-compatible', 'config': 'config', 'manifest': 'manifest'}.items())
t = lambda text: f'<text:p text:style-name="P">{text}</text:p>'
both = lambda name: t(name + 'A') + t(name + 'B')
box = lambda name: f'<draw:frame text:anchor-type="as-char" svg:width="5cm" svg:height="4cm"><draw:text-box>{both(name)}</draw:text-box></draw:frame>'
note = '<text:note text:id="n1" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body>' + both('note') + '</text:note-body></text:note>'
odt = {'mimetype': 'application/vnd.oasis.opendocument.text',
       'META-INF/manifest.xml': HEAD + f'<manifest:manifest {O}><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/></manifest:manifest>',
       'content.xml': HEAD + f'<office:document-content {O} office:version="1.2"><office:automatic-styles><style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:margin-top="6pt" fo:margin-bottom="10pt"/></style:style></office:automatic-styles>'
       f'<office:body><office:text><text:p>{box("boxone")}{box("boxtwo")}</text:p><text:p>text{note}</text:p><table:table><table:table-column/><table:table-row><table:table-cell>{t("cellA")}<text:p>{box("cellbox")}</text:p>{both("cellafter")}</table:table-cell></table:table-row></table:table><text:p/></office:text></office:body></office:document-content>',
       'settings.xml': HEAD + f'<office:document-settings {O} office:version="1.2"><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="AddParaTableSpacing" config:type="boolean">true</config:config-item></config:config-item-set></office:settings></office:document-settings>'}
for name, parts in (('space-add-boxes-v1.docx', docx), ('space-add-boxes-v1.odt', odt)):
    with zipfile.ZipFile(os.path.join(here, name), 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in parts.items(): package.writestr(zipfile.ZipInfo(part, (2027, 1, 1, 0, 0, 0)), text, zipfile.ZIP_STORED if part == 'mimetype' else zipfile.ZIP_DEFLATED)
