# Makes the document of scripts/word-empty-runs-probe.ps1: runs of 20 pt without text between text of 11 pt.   python3 scripts/make-empty-runs.py empty-runs.docx
import zipfile,sys
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
def r(t,sz=22,extra=''): return f'<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>{extra}'+(f'<w:t xml:space="preserve">{t}</w:t>' if t is not None else '')+'</w:r>'
E=r(None,40)
def p(x,mark=22): return f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="{mark}"/><w:szCs w:val="{mark}"/></w:rPr></w:pPr>{x}</w:p>'
cases=[r('abcd'),r('abcd',40),E+r('abcd'),r('ab')+E+r('cd'),r('abcd')+E,E,
 r('ab')+r('',40)+r('cd'),r('ab')+r(None,40,'<w:lastRenderedPageBreak/>')+r('cd'),
 r('ab')+r(None,40,'<w:fldChar w:fldCharType="begin"/>')+r(None,40,'<w:instrText xml:space="preserve"> QUOTE x </w:instrText>')+r(None,40,'<w:fldChar w:fldCharType="separate"/>')+r('cd')+r(None,40,'<w:fldChar w:fldCharType="end"/>'),
 r('ab')+'<w:bookmarkStart w:id="1" w:name="b1"/>'+E+'<w:bookmarkEnd w:id="1"/>'+r('cd'), r('ab')+r(' ',40)+r('cd')]
body=''.join(p(r('before'))+p(c) for c in cases)+p(r('end'))
# deletions through the API: three paragraphs with a big word, at the start, in the middle, at the end; one of it alone
for c in [r('BIG',40)+r('cd'),r('ab')+r('BIG',40)+r('cd'),r('ab')+r('BIG',40),r('BIG',40)]: body+=p(c)+p(r('next'))
z=zipfile.ZipFile(sys.argv[1],'w',zipfile.ZIP_DEFLATED)
z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>')
z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
z.writestr('word/_rels/document.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>')
z.writestr('word/settings.xml',f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>')
z.writestr('word/document.xml',f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>')
