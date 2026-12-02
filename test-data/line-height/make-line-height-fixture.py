# Word's single line height per font: paragraphs of four lines each at line spacing single (w:line 240 auto), one font per
# paragraph, and a paragraph whose mark is Calibri while its Hebrew text is David (as hon-yosef.doc). Word's PDF gives each
# paragraph's line pitch; compared with the fonts' hhea / OS/2 metrics (word-pdf.yml fontMetrics).
import docx
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
d = docx.Document()
def para(text, size, latin=None, cs=None, rtl=False, mark=None):
    p = d.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    sp = OxmlElement('w:spacing'); sp.set(qn('w:before'), '0'); sp.set(qn('w:after'), '0'); sp.set(qn('w:line'), '240'); sp.set(qn('w:lineRule'), 'auto'); pPr.append(sp)
    if rtl: pPr.append(OxmlElement('w:bidi'))
    if mark:   # the paragraph mark's font
        rPr = OxmlElement('w:rPr'); f = OxmlElement('w:rFonts'); f.set(qn('w:ascii'), mark); f.set(qn('w:hAnsi'), mark); f.set(qn('w:cs'), mark); rPr.append(f)
        s = OxmlElement('w:sz'); s.set(qn('w:val'), str(size * 2)); rPr.append(s); pPr.append(rPr)
    r = p.add_run(text)
    rPr = r._r.get_or_add_rPr()
    f = OxmlElement('w:rFonts')
    if latin: f.set(qn('w:ascii'), latin); f.set(qn('w:hAnsi'), latin)
    if cs: f.set(qn('w:cs'), cs)
    rPr.append(f)
    for tag in ('w:sz', 'w:szCs'):
        s = OxmlElement(tag); s.set(qn('w:val'), str(size * 2)); rPr.append(s)
    if rtl: rPr.append(OxmlElement('w:rtl'))
    d.add_paragraph()
latin = "Times line height check " * 30
hebrew = "בדיקת גובה שורה בגופן דוד " * 30
para(latin.replace("Times", "TNR"), 12, latin="Times New Roman", mark="Times New Roman")
para(latin.replace("Times", "Arial"), 12, latin="Arial", mark="Arial")
para(latin.replace("Times", "Calibri"), 11, latin="Calibri", mark="Calibri")
para(hebrew, 13, cs="David", rtl=True, mark="David")
para(hebrew, 13, cs="David", rtl=True, mark="Calibri")
d.save('line-height-fonts-v1.docx')

# the same as RTF, saved by LibreOffice
import subprocess
subprocess.run(['soffice', '--headless', '--convert-to', 'rtf', 'line-height-fonts-v1.docx'], check=True, capture_output=True)
