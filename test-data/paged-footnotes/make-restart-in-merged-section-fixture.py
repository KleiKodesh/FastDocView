# Section 1 numbers footnotes on (no restart); a continuous section break on page 2 starts section 2, which restarts
# them on each page. Page 3 lies in section 2 only: its notes number 1, 2 (checked against LibreOffice's PDF).
import zipfile
source = 'each-page-restart-v1.docx'
with zipfile.ZipFile(source) as z: parts = {n: z.read(n) for n in z.namelist()}
xml = parts['word/document.xml'].decode()
page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
first = f'<w:pPr><w:sectPr>{page}</w:sectPr></w:pPr>'
anchor = '<w:p><w:r><w:t xml:space="preserve">Page 2 text 1</w:t>'
assert anchor in xml
# the paragraph "Page 2 text 1" ends section 1
xml = xml.replace(anchor, '<w:p>' + first + anchor[len('<w:p>'):], 1)
xml = xml.replace('<w:sectPr><w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr>',
                  '<w:sectPr><w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr><w:type w:val="continuous"/>', 1)
# the final sectPr is section 2; section 1's own (inside the paragraph) has no restart
parts['word/document.xml'] = xml.encode()
with zipfile.ZipFile('restart-in-merged-section-v1.docx', 'w', zipfile.ZIP_DEFLATED) as z:
    for n, d in parts.items(): z.writestr(n, d)
