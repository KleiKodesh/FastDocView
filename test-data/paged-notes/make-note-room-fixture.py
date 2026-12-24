# Where Word puts a footnote that does not fit below its reference's line (hon-yosef.doc page 4: refs 12 and 13 on one line,
# note 12 on that page, all of note 13 on the next). Body: 32 one-line paragraphs of exact 20 pt (Letter, 1 inch margins:
# 648 pt), notes exact 12 pt. Version suffix v1.
#   two-refs-one-line: refs 1 and 2 on line 20; note 1 four lines, note 2 twenty lines.
#   one-ref:           ref 1 on line 20; note 1 twenty lines.
#   two-refs-two-lines: ref 1 on line 19, ref 2 on line 20; notes as two-refs-one-line.
import zipfile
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
