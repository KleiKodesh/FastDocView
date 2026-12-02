# Section vertical alignment (v2: page 3 really at the top) (w:vAlign, ECMA-376 17.6.23): page 1 centred (a title page), page 2 (a new section) at the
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
for old in s3._sectPr.findall(qn('w:vAlign')): s3._sectPr.remove(old)   # add_section copies the section before
d.add_paragraph("Top text")
d.save('vertical-alignment-v2.docx')

# the same as .doc, saved by LibreOffice (it writes sprmSVjc)
import subprocess
subprocess.run(['soffice', '--headless', '--convert-to', 'doc:MS Word 97', 'vertical-alignment-v2.docx'], check=True, capture_output=True)

# RTF: LibreOffice's save, with \vertalc / \vertalb / \vertalt added after each \sectd (LibreOffice neither writes nor
# reads them: rtftokenizer.cxx:1816-1820 only names them), so Word's PDF of it is the reference
subprocess.run(['soffice', '--headless', '--convert-to', 'rtf', 'vertical-alignment-v2.docx'], check=True, capture_output=True)
rtf = open('vertical-alignment-v2.rtf', encoding='latin-1').read().split('\\\\sectd')
rtf = rtf[0] + '\\\\sectd\\\\vertalc' + rtf[1] + '\\\\sectd\\\\vertalb' + rtf[2] + '\\\\sectd\\\\vertalt' + rtf[3]
open('vertical-alignment-v2.rtf', 'w', encoding='latin-1').write(rtf)
