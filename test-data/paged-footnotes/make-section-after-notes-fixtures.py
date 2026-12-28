"""Documents whose first page has a footnote and is followed by a section that begins a page with other margins, and, further on, by a continuous one: the pages of all of it stand
(paged-view/playwright/notePagesCheck.mjs). python make-section-after-notes-fixtures.py, then soffice --convert-to pdf for LibreOffice's number of pages."""
import os, zipfile
HERE = os.path.dirname(os.path.abspath(__file__))
O = 'http://schemas.openxmlformats.org/'; RT = O + 'officeDocument/2006/relationships'; TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
NS = f'xmlns:w="{O}wordprocessingml/2006/main" xmlns:r="{RT}"'
count = 0
def words(n):
    global count; count += n
    return '<w:r><w:t xml:space="preserve">' + ''.join(f'w{i}q ' for i in range(count - n, count)) + '</w:t></w:r>'
def paragraph(inner, section=''): return f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/>{section}</w:pPr>{inner}</w:p>'
def section(start, left=1440, size=(11906, 16838), columns=1):
    turned = ' w:orient="landscape"' if size[0] > size[1] else ''
    return (f'<w:sectPr><w:type w:val="{start}"/><w:pgSz w:w="{size[0]}" w:h="{size[1]}"{turned}/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="{left}" w:header="700" w:footer="700" w:gutter="0"/>'
            f'<w:cols w:num="{columns}" w:space="400"/></w:sectPr>')
NOTE = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'
def save(name, body, note):
    global count
    part = lambda p, t: f'<Override PartName="/word/{p}.xml" ContentType="{TYPE}{t}+xml"/>'
    rel = lambda i, t, target: f'<Relationship Id="rId{i}" Type="{RT}/{t}" Target="{target}"/>'
    rels = lambda inner: f'<Relationships xmlns="{O}package/2006/relationships">{inner}</Relationships>'
    foot = lambda i, t, inner: f'<w:footnote {t}w:id="{i}"><w:p><w:r>{inner}</w:r></w:p></w:footnote>'
    files = {
        '[Content_Types].xml': f'<Types xmlns="{O}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
                               + part('document', 'document.main') + part('styles', 'styles') + part('footnotes', 'footnotes') + '</Types>',
        '_rels/.rels': rels(rel(1, 'officeDocument', 'word/document.xml')),
        'word/_rels/document.xml.rels': rels(rel(1, 'styles', 'styles.xml') + rel(2, 'footnotes', 'footnotes.xml')),
        'word/styles.xml': f'<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>',
        'word/footnotes.xml': f'<w:footnotes {NS}>' + foot(-1, 'w:type="separator" ', '<w:separator/>') + foot(0, 'w:type="continuationSeparator" ', '<w:continuationSeparator/>') + foot(1, '', f'<w:footnoteRef/><w:t xml:space="preserve"> {note}</w:t>') + '</w:footnotes>',
        'word/document.xml': f'<w:document {NS}><w:body>{body}</w:body></w:document>'}
    with zipfile.ZipFile(os.path.join(HERE, f'section-after-notes-{name}-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as archive:
        for path, data in files.items():
            info = zipfile.ZipInfo(path, (2026, 1, 1, 0, 0, 0)); info.compress_type = zipfile.ZIP_DEFLATED
            archive.writestr(info, data)
    count = 0
def document(name, second, paragraphs, note='note', first=1, third=None):
    text = lambda n: ''.join(paragraph(words(20)) for _ in range(n))
    save(name, text(first - 1) + paragraph(words(5) + NOTE, section('nextPage')) + text(paragraphs) + paragraph(words(3), second) + paragraph(words(12)) + (third or section('continuous')), note)
WIDE, LONG = section('nextPage', left=2880), ' '.join(f'n{i}q' for i in range(1400))
document('short', WIDE, 3)
document('long', WIDE, 60)
document('landscape', section('nextPage', size=(16838, 11906)), 30, third=section('continuous', size=(16838, 11906)))
document('columns', section('nextPage', left=2880, columns=2), 60)
document('carried', WIDE, 30, note=LONG)                                    # the note goes on over the pages of the second section
document('far', section('nextPage'), 400)                                    # the same margins: one flow, the continuous section further than a pass reads
document('noted-pages', WIDE, 60, first=60)                                  # the note at the end of a third page
