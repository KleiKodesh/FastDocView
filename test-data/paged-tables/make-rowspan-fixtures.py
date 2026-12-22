import docx, sys
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
def make(path, header, tall=False, cant=False):
    d = docx.Document()
    for i in range(38): d.add_paragraph(f"Intro line {i+1}")
    t = d.add_table(rows=8, cols=2); t.style = 'Table Grid'
    if header:
        trPr = t.rows[0]._tr.get_or_add_trPr(); h = OxmlElement('w:tblHeader'); trPr.append(h)
        t.cell(0,0).text = 'HeadA'; t.cell(0,1).text = 'HeadB'
    else:
        t.cell(0,0).text = 'R0A'; t.cell(0,1).text = 'R0B'
    for r in range(1,8):
        c = t.cell(r,1); c.text = f"Row{r}"
        if tall:
            for i in range(2, 8): c.add_paragraph(f"Row{r} line {i}")
    m = t.cell(2,0).merge(t.cell(6 if not tall else 7,0))
    m.text = "M1"
    for i in range(2, 41): m.add_paragraph(f"M{i}")
    t.cell(1,0).text = 'R1A'; (None if tall else setattr(t.cell(7,0), 'text', 'R7A'))
    if cant:
        for row in t.rows: row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
    d.add_paragraph("After table")
    d.save(path)
make('rowspan-break-header-v1.docx', True)
make('rowspan-break-v1.docx', False)
make('rowspan-whole-row-header-v1.docx', True, True)
make('rowspan-cant-split-header-v1.docx', True, True, True)

# one row with a header row above, long enough to cross three pages: the header repeats over each cut
def make_long_row(path):
    d = docx.Document()
    t = d.add_table(rows=2, cols=2); t.style = 'Table Grid'
    trPr = t.rows[0]._tr.get_or_add_trPr(); trPr.append(OxmlElement('w:tblHeader'))
    t.cell(0,0).text = 'HeadA'; t.cell(0,1).text = 'HeadB'
    c = t.cell(1,0); c.text = 'L1'
    for i in range(2, 121): c.add_paragraph(f"L{i}")
    t.cell(1,1).text = 'Side'
    d.add_paragraph("After table")
    d.save(path)
make_long_row('long-row-header-v1.docx')

# a "can't split" row taller than a page: LibreOffice splits it anyway (tabfrm.cxx:1229-1230)
def make_tall_cant_split(path):
    d = docx.Document()
    d.add_paragraph("Before table")
    t = d.add_table(rows=2, cols=1); t.style = 'Table Grid'
    t.cell(0,0).text = 'Short row'
    c = t.cell(1,0); c.text = 'T1'
    for i in range(2, 101): c.add_paragraph(f"T{i}")
    for row in t.rows: row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
    d.add_paragraph("After table")
    d.save(path)
make_tall_cant_split('tall-cant-split-v1.docx')

# a header row and many short rows over several pages: the header repeats over whole rows on every page
def make_many_rows(path):
    d = docx.Document()
    t = d.add_table(rows=151, cols=2); t.style = 'Table Grid'
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    t.cell(0,0).text = 'HeadA'; t.cell(0,1).text = 'HeadB'
    for r in range(1, 151): t.cell(r,0).text = f"R{r}"; t.cell(r,1).text = 'x'
    d.add_paragraph("After table")
    d.save(path)
make_many_rows('many-rows-header-v1.docx')

# header rows as tall as a page or taller, or leaving no room for the next row: are they repeated? (32 lines of 20 pt to a page)
def make_tall_headers(path, with_cant_split=True):
    from docx.shared import Pt
    from docx.enum.text import WD_LINE_SPACING
    d = docx.Document(); s = d.sections[0]
    s.page_width, s.page_height = Pt(612), Pt(792); s.top_margin = s.bottom_margin = Pt(72)
    f = d.styles['Normal'].paragraph_format; f.space_after = Pt(0); f.line_spacing_rule = WD_LINE_SPACING.EXACTLY; f.line_spacing = Pt(20)
    def table(name, headers, rows, cant=False):
        p = d.add_paragraph(name); p.paragraph_format.page_break_before = True
        t = d.add_table(rows=len(headers) + len(rows), cols=1); t.style = 'Table Grid'
        for i, n in enumerate(headers + rows):
            c = t.cell(i, 0); c.text = f"{name} {'H' if i < len(headers) else 'R'}{i} L1"
            for k in range(2, n + 1): c.add_paragraph(f"{name} {'H' if i < len(headers) else 'R'}{i} L{k}")
            trPr = t.rows[i]._tr.get_or_add_trPr()
            if cant: trPr.append(OxmlElement('w:cantSplit'))
            if i < len(headers): trPr.append(OxmlElement('w:tblHeader'))
    table('A', [40], [1] * 40); table('B', [20, 20], [1] * 40)
    if with_cant_split: table('C', [28], [8] * 3, True)
    table('D', [28], [8] * 3); table('E', [30], [1] * 5)
    d.save(path)
make_tall_headers('tall-headers-v1.docx')
# without table C: a can't-split row that does not fit under its header rows gives pages without end still (NOTES.md)
make_tall_headers('tall-headers-split-v1.docx', False)
