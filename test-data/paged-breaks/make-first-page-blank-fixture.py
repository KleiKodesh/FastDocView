# A document that opens with a page break and has "different first page": Word / LibreOffice show the first-page header
# on the empty page 1 and the running header from page 2 on.
import docx
from docx.enum.text import WD_BREAK
d = docx.Document()
s = d.sections[0]
s.different_first_page_header_footer = True
s.first_page_header.paragraphs[0].text = "First header"
s.header.paragraphs[0].text = "Running header"
p = d.add_paragraph(); p.add_run().add_break(WD_BREAK.PAGE)
d.add_paragraph("Page two")
p = d.add_paragraph(); p.add_run().add_break(WD_BREAK.PAGE)
d.add_paragraph("Page three")
d.save('first-page-blank-v1.docx')
