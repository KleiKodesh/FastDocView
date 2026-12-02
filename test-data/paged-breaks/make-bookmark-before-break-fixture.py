# A bookmark right before a page break in its paragraph (Word: "Page two" on page 2). Chromium drops a forced break that
# follows an empty inline element, as the bookmark's marker is.
import docx
from docx.enum.text import WD_BREAK
from docx.oxml import parse_xml
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
d = docx.Document()
d.add_paragraph("Page one")
p = d.add_paragraph()
p._p.append(parse_xml(f'<w:bookmarkStart {W} w:id="1" w:name="Here"/>'))
p._p.append(parse_xml(f'<w:bookmarkEnd {W} w:id="1"/>'))
p.add_run().add_break(WD_BREAK.PAGE)
d.add_paragraph("Page two")
d.save('bookmark-before-break-v1.docx')
