# w:vAlign both (justified) on a page of four short paragraphs, and a second page with one two-line paragraph: Word's PDF
# (word-pdf.yml) shows how it spreads them between the margins.
import docx
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
def align(section, value):
    for old in section._sectPr.findall(qn('w:vAlign')): section._sectPr.remove(old)
    v = OxmlElement('w:vAlign'); v.set(qn('w:val'), value); section._sectPr.append(v)
d = docx.Document()
for text in ("First paragraph", "Second paragraph", "Third paragraph", "Fourth paragraph"): d.add_paragraph(text)
align(d.sections[0], 'both')
s2 = d.add_section(WD_SECTION.NEW_PAGE)
d.add_paragraph("Only paragraph line one " * 8)
align(s2, 'both')
d.save('vertical-justified-v1.docx')
