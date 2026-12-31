# Makes the document of scripts/word-emptied-runs-probe.ps1: a word of its own size at each place of a paragraph.   python3 scripts/make-emptied-runs.py emptied-runs.docx
import zipfile,sys
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
def r(t,sz=22,extra=''): return f'<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>{extra}'+(f'<w:t xml:space="preserve">{t}</w:t>' if t is not None else '')+'</w:r>'
def p(x,mark=22): return f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="{mark}"/><w:szCs w:val="{mark}"/></w:rPr></w:pPr>{x}</w:p>'
# before the word 12 pt, the word 20, after it 14, the mark 11 (or 30): the size of a letter typed tells where its look comes from
B=r('BIG',40)
cases=[B+r('cd',28),r('ab',24)+B+r('cd',28),r('ab',24)+B,B]
body=''.join(p(c)+p(r('next')) for c in cases)
body+=p(B,60)+p(r('next'))                                            # 9: alone, the mark 30
body+=p(r('ab',24)+B)+p(r('TOP',32)+r('cd',28))+p(r('next'))          # 11, 12: a delete over two paragraphs empties the end of one and the start of the next
body+=p(B)+p(r('TOP',32),60)+p(r('next'))                             # 14, 15: and all of both
body+=p(r('ab',24)+'<w:bookmarkStart w:id="1" w:name="b1"/>'+B+'<w:bookmarkEnd w:id="1"/>'+r('cd',28))+p(r('next'))      # 17
z=zipfile.ZipFile(sys.argv[1],'w',zipfile.ZIP_DEFLATED)
z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>')
z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
z.writestr('word/_rels/document.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>')
z.writestr('word/settings.xml',f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>')
z.writestr('word/document.xml',f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>')
