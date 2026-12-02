# Mirrored margins (settings w:mirrorMargins): left 1 in, right 2.5 in on odd pages; swapped on even pages.
import docx
from docx.shared import Inches
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
d = docx.Document()
s = d.sections[0]
s.left_margin, s.right_margin = Inches(1), Inches(2.5)
d.settings.element.append(OxmlElement('w:mirrorMargins'))
for page in range(1, 4):
    d.add_paragraph(f"Page {page} text")
    if page < 3: d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
d.save('mirror-margins-v1.docx')

# the same as .doc, saved by LibreOffice (it writes Dop fMirrorMargins: wrtw8sty.cxx:1381-1395)
import subprocess
subprocess.run(['soffice', '--headless', '--convert-to', 'doc:MS Word 97', 'mirror-margins-v1.docx'], check=True, capture_output=True)

# a .doc without the setting (Dop fMirrorMargins off): the same pages, margins not mirrored
s.left_margin, s.right_margin = Inches(1), Inches(2.5)
mirror = d.settings.element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}mirrorMargins')
d.settings.element.remove(mirror)
d.save('plain-margins-v1.docx')
subprocess.run(['soffice', '--headless', '--convert-to', 'doc:MS Word 97', 'plain-margins-v1.docx'], check=True, capture_output=True)
subprocess.run(['soffice', '--headless', '--convert-to', 'rtf', 'plain-margins-v1.docx'], check=True, capture_output=True)
import os; os.remove('plain-margins-v1.docx')

# the same as RTF, saved by LibreOffice (it writes \margmirror)
subprocess.run(['soffice', '--headless', '--convert-to', 'rtf', 'mirror-margins-v1.docx'], check=True, capture_output=True)
