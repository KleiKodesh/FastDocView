# Section vertical alignment (w:vAlign, ECMA-376 17.6.23): page 1 centred (a title page), page 2 (a new section) at the
# bottom, page 3 (a new section) at the top. Letter paper, 1 in margins.
import docx
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
def align(section, value):
    v = OxmlElement('w:vAlign'); v.set(qn('w:val'), value)
    section._sectPr.append(v)
d = docx.Document()
d.add_paragraph("Centred title")
d.add_paragraph("Second line")
align(d.sections[0], 'center')
s2 = d.add_section(WD_SECTION.NEW_PAGE)
d.add_paragraph("Bottom text")
align(s2, 'bottom')
s3 = d.add_section(WD_SECTION.NEW_PAGE)
d.add_paragraph("Top text")
d.save('vertical-alignment-v1.docx')
