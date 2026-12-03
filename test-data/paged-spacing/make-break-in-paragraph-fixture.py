# A paragraph that starts with a page break and goes on with text (hon-yosef.doc's headings): where Word puts the text on the
# next page, with and without space before, and with the heading's bottom border. Version suffix v1.
import zipfile
CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
RUN = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="36"/></w:rPr>'
def p(text, ppr='', page_break=False):
    brk = f'<w:r>{RUN}<w:br w:type="page"/></w:r>' if page_break else ''
    return f'<w:p><w:pPr>{ppr}</w:pPr>{brk}<w:r>{RUN}<w:t>{text}</w:t></w:r></w:p>'
spacing = '<w:spacing w:before="336" w:after="300" w:line="240" w:lineRule="auto"/>'
border = '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="4" w:color="4F81BD"/></w:pBdr>'
body = (p('Alpha', '<w:spacing w:before="0" w:after="0"/>') + p('Plain after break', '<w:spacing w:before="0" w:after="0"/>', True)
        + p('Spaced after break', spacing, True) + p('Bordered after break', border + spacing, True) + p('End', '<w:spacing w:before="0" w:after="0"/>'))
doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>'
# a page break at the end of its paragraph ("Ends with a break" + break + mark), then "Next": does the mark take a line on the new page?
def p_end_break(text):
    return f'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r>{RUN}<w:t>{text}</w:t></w:r><w:r>{RUN}<w:br w:type="page"/></w:r></w:p>'
doc2 = doc.replace(p('End', '<w:spacing w:before="0" w:after="0"/>'), p_end_break('Ends with a break') + p('Next after it', '<w:spacing w:before="0" w:after="0"/>'))
with zipfile.ZipFile('break-at-paragraph-end-v1.docx', 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', CT); z.writestr('_rels/.rels', RELS); z.writestr('word/document.xml', doc2)
with zipfile.ZipFile('break-in-paragraph-v1.docx', 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', CT); z.writestr('_rels/.rels', RELS); z.writestr('word/document.xml', doc)
