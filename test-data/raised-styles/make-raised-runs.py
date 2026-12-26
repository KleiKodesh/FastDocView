"""Runs raised or lowered by themselves (w:vertAlign) in paragraphs whose runs differ in size or face from the paragraph mark, so that each run has its own line (RaisedStylesTest.cs).
   python3 make-raised-runs.py   then   soffice --headless --convert-to doc|rtf raised-runs-v1.docx
Each paragraph begins with the name of its case; bump the version when a case changes."""
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
words = ' '.join(f'word{i}' for i in range(40))
def run(text, props=''): return f'<w:r>{f"<w:rPr>{props}</w:rPr>" if props else ""}<w:t xml:space="preserve">{text}</w:t></w:r>'
def paragraph(*runs): return f'<w:p>{"".join(runs)}</w:p>'
SUPER, SUB, SANS = '<w:vertAlign w:val="superscript"/>', '<w:vertAlign w:val="subscript"/>', '<w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/>'
def size(points): return f'<w:sz w:val="{points * 2}"/>'
body = ''.join([
    paragraph(run('Same '), run(words, SUPER)),                                                                        # the paragraph's own size and face: its strut is the line
    paragraph(run('Larger ', size(16)), run('up ' + words, size(16) + SUPER), run(' on', size(16))),                   # lines of raised text alone
    paragraph(run('Smaller ' + words, size(8)), run('up', size(8) + SUPER), run(' ' + words, size(8))),                # raised in the middle of ordinary lines: they keep their height
    paragraph(run('Face ', SANS), run('down ' + words, SANS + SUB), run(' on', SANS)),
    paragraph(run('All ' + words, size(8) + SUPER)),
    paragraph(run('Space', size(16)), run(' ', size(8) + SUPER), run('on', size(16)))])
MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
        + f'<Override PartName="/word/document.xml" ContentType="{MAIN}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="{MAIN}styles+xml"/></Types>',
    '_rels/.rels': f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}officeDocument" Target="word/document.xml"/></Relationships>',
    'word/_rels/document.xml.rels': f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}styles" Target="styles.xml"/></Relationships>',
    'word/document.xml': f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>',
    'word/styles.xml': f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif" w:cs="Liberation Serif"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>'}
with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'raised-runs-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
    for name, text in parts.items(): package.writestr(zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0)), '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + text, zipfile.ZIP_DEFLATED)
