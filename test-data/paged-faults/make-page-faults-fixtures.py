# Documents whose pages showed text twice or without end (NOTES.md "Text shown on two pages"). 32 lines of 20 pt to a page; every line has its own label.
import docx
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.shared import Pt

def new():
    d = docx.Document(); s = d.sections[0]
    s.page_width, s.page_height = Pt(612), Pt(792); s.top_margin = s.bottom_margin = Pt(72)
    f = d.styles['Normal'].paragraph_format; f.space_after = Pt(0); f.line_spacing_rule = WD_LINE_SPACING.EXACTLY; f.line_spacing = Pt(20)
    return d

# two headings that keep with a paragraph which does not fit under them: all three start the next page
d = new()
for i in range(29): d.add_paragraph(f'before {i + 1}')
for name in ('heading', 'subheading'): d.add_paragraph(name).paragraph_format.keep_with_next = True
d.add_paragraph('text').add_run('\nline 2\nline 3\nline 4')
for i in range(5): d.add_paragraph(f'after {i + 1}')
d.save('keep-chain-v1.docx')

# page 2 starts at a whole row under the repeated header row, and a row is cut at its foot
d = new()
for i in range(10): d.add_paragraph(f'before {i + 1}')
rows = [('header', 1, False), ('first', 20, True), ('second', 10, True), ('long', 40, False), ('last', 3, False)]
t = d.add_table(rows=len(rows), cols=1); t.style = 'Table Grid'
for row, (name, lines, is_whole) in zip(t.rows, rows):
    c = row.cells[0]; c.text = f'{name} 1'
    for k in range(2, lines + 1): c.add_paragraph(f'{name} {k}')
    if is_whole: row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
    if name == 'header': row._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
for i in range(3): d.add_paragraph(f'after {i + 1}')
d.save('header-cut-row-v1.docx')

# two cells side by side whose text breaks at different places: Word goes on in each cell where it stopped
def cells(path, nested):
    d = new(); d.add_paragraph('before')
    t = d.add_table(rows=1, cols=2); t.style = 'Table Grid'
    left, right = t.rows[0].cells
    if nested:
        l = left.add_table(rows=2, cols=1); r = right.add_table(rows=40, cols=1)
        for i, row in enumerate(l.rows):
            c = row.cells[0]; c.text = f'left{i} 1'
            for k in range(2, 21): c.add_paragraph(f'left{i} {k}')
            row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        for i, row in enumerate(r.rows): row.cells[0].text = f'right {i + 1}'
        left.add_paragraph('left end'); right.add_paragraph('right end')
    else:
        left.text = 'left0 1'
        for k in range(2, 21): left.add_paragraph(f'left0 {k}')
        p = left.add_paragraph('left1 1'); p.paragraph_format.keep_together = True
        for k in range(2, 21): p.add_run(f'\nleft1 {k}')
        right.text = 'right 1'
        for k in range(2, 41): right.add_paragraph(f'right {k}')
    d.add_paragraph('after'); d.save(path)
cells('cells-cut-apart-nested-v1.docx', True); cells('cells-cut-apart-v1.docx', False)
