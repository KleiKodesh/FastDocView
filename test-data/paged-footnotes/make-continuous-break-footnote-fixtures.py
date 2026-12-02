# Word started a new page at the continuous section break of restart-in-merged-section-v1.docx (section 2 restarts its
# footnotes each page). Controls: the same break with the same footnote settings in both sections, and with only the number
# format changed - Word's page counts (word-pdf.yml) show which setting makes the break a new page.
import zipfile
with zipfile.ZipFile('restart-in-merged-section-v1.docx') as z: parts = {n: z.read(n) for n in z.namelist()}
xml = parts['word/document.xml'].decode()
restart = '<w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr>'
assert restart in xml
def save(name, replacement):
    out = dict(parts); out['word/document.xml'] = xml.replace(restart, replacement).encode()
    with zipfile.ZipFile(name, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in out.items(): z.writestr(n, d)
save('continuous-same-footnotes-v1.docx', '')
save('continuous-format-change-v1.docx', '<w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr>')

# and with no footnote references at all (is it the notes or the break itself?)
import re
out = dict(parts)
out['word/document.xml'] = re.sub(r'<w:footnoteReference w:id="\d+"/>', '', xml.replace(restart, '')).encode()
with zipfile.ZipFile('continuous-no-notes-v1.docx', 'w', zipfile.ZIP_DEFLATED) as z:
    for n, d in out.items(): z.writestr(n, d)

# footnote references only before the break (in "Page 2 text 1", section 1) or only after it ("Page 2 text 2", section 2):
# which side's notes make Word start a new page
def keep_only(name, kept):
    text = re.sub(r'<w:footnoteReference w:id="(\d+)"/>', lambda m: m.group(0) if m.group(1) == kept else '', xml.replace(restart, ''))
    out = dict(parts); out['word/document.xml'] = text.encode()
    with zipfile.ZipFile(name, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in out.items(): z.writestr(n, d)
keep_only('continuous-note-before-v1.docx', '3')   # "Page 2 text 1", the paragraph that ends section 1
keep_only('continuous-note-after-v1.docx', '4')    # "Page 2 text 2", section 2's first paragraph
