# Where Word puts a footnote that does not fit below its reference's line (hon-yosef.doc page 4: refs 12 and 13 on one line,
# note 12 on that page, all of note 13 on the next). Body: 32 one-line paragraphs of exact 20 pt (Letter, 1 inch margins:
# 648 pt), notes exact 12 pt. Version suffix v1.
#   two-refs-one-line: refs 1 and 2 on line 20; note 1 four lines, note 2 twenty lines.
#   one-ref:           ref 1 on line 20; note 1 twenty lines.
#   two-refs-two-lines: ref 1 on line 19, ref 2 on line 20; notes as two-refs-one-line.
import random, sys, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
DOC_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>'
FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
BODY_P = '<w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>'
NOTE_P = '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>'
def ref(n): return f'<w:r><w:rPr>{FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{n}"/></w:r>'
def text(t, size=24): return f'<w:r><w:rPr>{FONT}<w:sz w:val="{size}"/></w:rPr><w:t xml:space="preserve">{t}</w:t></w:r>'
def note(n, lines):
    paras = ''.join(f'<w:p>{NOTE_P}' + (f'<w:r><w:rPr>{FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' if i == 0 else '')
                    + text(f' Note {n} line {i + 1}', 20) + '</w:p>' for i in range(lines))
    return f'<w:footnote w:id="{n}">{paras}</w:footnote>'
SEP = ('<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
       '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>')
def build(name, refs_at, notes):
    body = ''.join(f'<w:p>{BODY_P}' + text(f'Body line {i}') + ''.join(ref(n) for n in refs_at.get(i, [])) + '</w:p>' for i in range(1, 33))
    sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}{sect}</w:body></w:document>'
    foot = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {W}>{SEP}' + ''.join(note(n, l) for n, l in notes) + '</w:footnotes>'
    with zipfile.ZipFile(name, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT); z.writestr('_rels/.rels', RELS); z.writestr('word/_rels/document.xml.rels', DOC_RELS)
        z.writestr('word/document.xml', doc); z.writestr('word/footnotes.xml', foot)
build('two-refs-one-line-v1.docx', {20: [1, 2]}, [(1, 4), (2, 20)])
build('one-ref-v1.docx', {20: [1]}, [(1, 20)])
# Where the body ends when a later note on the reference line does not fit (word-pdf.yml): one-line paragraphs.
#   fill-on-a: ref 1 on line 5 (note 4 lines), refs 2 and 3 on line 20 (note 2 ten lines, note 3 three lines).
#   fill-on-b: as fill-on-a, note 2 fifteen lines.
#   fill-on-c: as fill-on-a, refs 2 and 3 on line 24.
build('fill-on-a-v1.docx', {5: [1], 20: [2, 3]}, [(1, 4), (2, 10), (3, 3)])
build('fill-on-b-v1.docx', {5: [1], 20: [2, 3]}, [(1, 4), (2, 15), (3, 3)])
build('fill-on-c-v1.docx', {5: [1], 24: [2, 3]}, [(1, 4), (2, 10), (3, 3)])
build('two-refs-two-lines-v1.docx', {19: [1], 20: [2]}, [(1, 4), (2, 20)])
# Where a note's paragraph is cut (LibreOffice widorp.cxx: two lines on each side with widow control, any line without it, no line with keep
# lines). Body lines of 12 pt, the reference on line 53 - r, so that r = 1 to 7 lines of the note fit; a case a page:
#   A: one paragraph of 6 lines; B: the same without widow control; C: with keep lines; D: a paragraph of one line, one of 5.
def cut_case(name, r, n, control, paragraphs):
    exact = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'
    lines = [f'<w:p><w:pPr>{"<w:pageBreakBefore/>" if i == 1 else ""}{exact}</w:pPr>' + text(f'{name}{r} line {i} ', 20) + (ref(n) if i == 53 - r else '') + '</w:p>' for i in range(1, 55)]
    notes, at = '', 0
    for p, count in enumerate(paragraphs):
        runs = '<w:r><w:br/></w:r>'.join(text(f'{name}{r} note {at + i + 1}', 20) for i in range(count)); at += count
        notes += f'<w:p><w:pPr>{control}{exact}</w:pPr>' + (f'<w:r><w:rPr>{FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' if p == 0 else '') + runs + '</w:p>'
    return ''.join(lines), f'<w:footnote w:id="{n}">{notes}</w:footnote>'
cases = [cut_case(name, r, 7 * k + r, control, paragraphs) for k, (name, control, paragraphs) in enumerate(
    [('A', '<w:widowControl/>', [6]), ('B', '<w:widowControl w:val="0"/>', [6]), ('C', '<w:keepLines/>', [6]), ('D', '<w:widowControl/>', [1, 5])]) for r in range(1, 8)]
with zipfile.ZipFile('note-cut-control-v1.docx', 'w', zipfile.ZIP_DEFLATED) as z:
    sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1320" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    z.writestr('[Content_Types].xml', CT); z.writestr('_rels/.rels', RELS); z.writestr('word/_rels/document.xml.rels', DOC_RELS)
    z.writestr('word/document.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{"".join(body for body, _ in cases)}{sect}</w:body></w:document>')
    z.writestr('word/footnotes.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {W}>{SEP}{"".join(foot for _, foot in cases)}</w:footnotes>')
# note-every-line-v1.docx: a note of two lines (even lines: of one) on each of 60 body lines; -long: of five lines on each. soffice: libreoffice-pages.txt.
def every_line(name, case, length):
    lines = range(1, 61)
    body = ''.join(f'<w:p>{BODY_P}' + text(f'{case} line {i} ') + ref(i) + '</w:p>' for i in lines)
    sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1320" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    with zipfile.ZipFile(name, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT); z.writestr('_rels/.rels', RELS); z.writestr('word/_rels/document.xml.rels', DOC_RELS)
        z.writestr('word/document.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}{sect}</w:body></w:document>')
        z.writestr('word/footnotes.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {W}>{SEP}{"".join(note(i, length(i)) for i in lines)}</w:footnotes>')
every_line('note-every-line-v1.docx', 'Each', lambda i: 1 if i % 2 == 0 else 2)
every_line('note-every-line-long-v1.docx', 'Long', lambda i: 5)
# A note with no room for its first piece (txtftn.cxx SwTextFormatter::NewFootnotePortion): the reference's line stays, the note goes on whole.
# Body lines of 12 pt, a case a page. note-no-room-v1.docx: a note of one line on line 5 (E, F: early), the reference r lines above line 53 (52 with
# it): E a note of 6 lines, F with keep lines, G with keep lines and no early note, H a paragraph of one line and one of 5.
# note-in-table-v1.docx: the reference in a one-cell table (r 1 to 5), a note of 6 kept lines.
# note-in-row-v1.docx: the reference on the first of a row's four lines; U: a row that may not split, V: one that may.
# note-random-v1.docx: 60 cases of 58 lines or more, paragraphs of 1, 2, 4 or 5 lines (not 3: NOTES.md), some in tables, notes of every kind.
EXACT = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'
BR = '<w:r><w:br/></w:r>'
def save_notes(name, body, notes):
    sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1320" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    with zipfile.ZipFile(name, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT); z.writestr('_rels/.rels', RELS); z.writestr('word/_rels/document.xml.rels', DOC_RELS)
        z.writestr('word/document.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}{sect}</w:body></w:document>')
        z.writestr('word/footnotes.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {W}>{SEP}{notes}</w:footnotes>')
def note_of(n, name, control, paragraphs):
    out, at = '', 0
    for p, count in enumerate(paragraphs):
        out += f'<w:p><w:pPr>{control}{EXACT}</w:pPr>' + ('<w:r><w:footnoteRef/></w:r>' if p == 0 else '') + BR.join(text(f' {name} note {at + i + 1}', 20) for i in range(count)) + '</w:p>'
        at += count
    return f'<w:footnote w:id="{n}">{out}</w:footnote>'
def in_table(paragraph, row=''):
    borders = ''.join(f'<w:{side} w:val="nil"/>' for side in ('top', 'left', 'bottom', 'right'))
    return (f'<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr>{row}<w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>{paragraph}</w:tc></w:tr></w:tbl>')
def body_paragraph(runs, is_first): return f'<w:p><w:pPr>{"<w:pageBreakBefore/>" if is_first else ""}<w:widowControl/>{EXACT}</w:pPr>{runs}</w:p>'
def one_line_cases(name, cases, is_in_table):
    body, notes, n = '', '', 0
    for case, control, paragraphs, early, at in cases:
        ids = {}
        if early: n += 1; ids[5] = n; notes += note_of(n, case, '', [1])
        n += 1; ids[at] = n; notes += note_of(n, case, control, paragraphs)
        for i in range(1, 57):
            paragraph = body_paragraph(text(f'{case} line {i} ', 20) + (ref(ids[i]) if i in ids else ''), i == 1)
            body += in_table(paragraph) if is_in_table and i == at else paragraph
    save_notes(name, body, notes)
one_line_cases('note-no-room-v1.docx', [(f'{name}{r}', control, paragraphs, early, 53 - r - early) for name, control, paragraphs, early in
    [('E', '<w:widowControl/>', [6], 1), ('F', '<w:keepLines/>', [6], 1), ('G', '<w:keepLines/>', [6], 0), ('H', '<w:widowControl/>', [1, 5], 0)] for r in range(6)], False)
one_line_cases('note-in-table-v1.docx', [(f'T{r}', '<w:keepLines/>', [6], 0, 53 - r) for r in range(1, 6)], True)
def row_cases(name):
    body, notes, n = '', '', 0
    for case, row in (('U', '<w:trPr><w:cantSplit/></w:trPr>'), ('V', '')):
        for r in range(8):
            n += 1; notes += note_of(n, f'{case}{r}', '<w:widowControl/>', [6]); first = 50 - r
            cell = ''.join(body_paragraph(text(f'{case}{r} line {i} ', 20) + (ref(n) if i == first else ''), False) for i in range(first, first + 4))
            body += ''.join(body_paragraph(text(f'{case}{r} line {i} ', 20), i == 1) for i in range(1, first)) + in_table(cell, row) + ''.join(body_paragraph(text(f'{case}{r} line {i} ', 20), False) for i in range(first + 4, 57))
    save_notes(name, body, notes)
row_cases('note-in-row-v1.docx')
def random_cases(name, seed, count):
    rnd, body, notes, n = random.Random(seed), '', '', 0
    for c in range(1, count + 1):
        at, dense, has_tables, has_long = 1, rnd.choice([.03, .06, .12, .3]), rnd.random() < .4, rnd.random() < .5
        while at <= 58:
            lines = []
            for i in range(rnd.choice([1, 1, 2, 4, 5]) if has_long else 1):
                line = text(f'R{c} line {at + i} ', 20)
                while rnd.random() < (dense if at + i > 20 else dense / 6):
                    n += 1; line += ref(n)
                    paragraphs = rnd.choice([[1], [1], [2], [3], [6], [1, 5], [9], [2, 2, 2]])
                    notes += note_of(n, f'R{c}', rnd.choice(['<w:widowControl/>', '<w:widowControl/>', '<w:widowControl w:val="0"/>', '<w:keepLines/>']), paragraphs)
                    if rnd.random() < .6: break
                lines.append(line)
            paragraph = body_paragraph(BR.join(lines), at == 1)
            body += in_table(paragraph) + body_paragraph('', False) if has_tables and at > 1 and rnd.random() < .3 else paragraph
            at += len(lines)
    save_notes(name, body, notes)
random_cases('note-random-v1.docx', int(sys.argv[1]) if len(sys.argv) > 1 else 1, 60)
