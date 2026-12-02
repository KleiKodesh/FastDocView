# PAGEREF to a bookmark at the start of a paragraph that runs from page 1 onto page 2 (expected: 1, as Word / LibreOffice)
import docx
from docx.oxml import parse_xml
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
d = docx.Document()
for i in range(40): d.add_paragraph(f"Intro line {i+1}")
p = d.add_paragraph()
p._p.append(parse_xml(f'<w:bookmarkStart {W} w:id="1" w:name="Target"/>'))
p.add_run("TargetStart " + "long text " * 400)
p._p.append(parse_xml(f'<w:bookmarkEnd {W} w:id="1"/>'))
q = d.add_paragraph("Reference: page ")
for xml in ['<w:r %s><w:fldChar w:fldCharType="begin"/></w:r>', '<w:r %s><w:instrText xml:space="preserve"> PAGEREF Target \\h </w:instrText></w:r>',
            '<w:r %s><w:fldChar w:fldCharType="separate"/></w:r>', '<w:r %s><w:t>9</w:t></w:r>', '<w:r %s><w:fldChar w:fldCharType="end"/></w:r>']:
    q._p.append(parse_xml(xml % W))
q.add_run(" end.")
d.save('pageref-split-paragraph-v1.docx')

# PAGEREF to a bookmark in the later part of a paragraph that runs onto the next page (expected: the bookmark's page)
d = docx.Document()
for i in range(40): d.add_paragraph(f"Intro line {i+1}")
p = d.add_paragraph()
p.add_run("SplitStart " + "long text " * 300)
p._p.append(parse_xml(f'<w:bookmarkStart {W} w:id="2" w:name="Later"/>'))
p.add_run("LaterMark " + "more text " * 50)
p._p.append(parse_xml(f'<w:bookmarkEnd {W} w:id="2"/>'))
q = d.add_paragraph("Reference: page ")
for xml in ['<w:r %s><w:fldChar w:fldCharType="begin"/></w:r>', '<w:r %s><w:instrText xml:space="preserve"> PAGEREF Later \\h </w:instrText></w:r>',
            '<w:r %s><w:fldChar w:fldCharType="separate"/></w:r>', '<w:r %s><w:t>9</w:t></w:r>', '<w:r %s><w:fldChar w:fldCharType="end"/></w:r>']:
    q._p.append(parse_xml(xml % W))
q.add_run(" end.")
d.save('pageref-bookmark-inside-v1.docx')
