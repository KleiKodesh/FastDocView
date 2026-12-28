# One .docx of text effects (WordArt), a page each: paged-view/playwright/fontworkCheck.mjs holds them against Word's own print of the same file.
#   python scripts/make-fontwork-cases.py <file.docx> [compatibility mode: 12, 14, 15]
import sys, zipfile
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
T136='<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/></v:formulas><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
T144='<v:shapetype id="_x0000_t144" coordsize="21600,21600" o:spt="144" adj="11796480" path="al10800,10800,10800,10800@2@14e"><v:formulas><v:f eqn="val #1"/><v:f eqn="val #0"/><v:f eqn="sum 0 0 #0"/><v:f eqn="sumangle #0 0 180"/><v:f eqn="sumangle #0 0 90"/><v:f eqn="prod @4 2 1"/><v:f eqn="sumangle #0 90 0"/><v:f eqn="prod @6 2 1"/><v:f eqn="abs #0"/><v:f eqn="sumangle @8 0 90"/><v:f eqn="if @9 @7 @5"/><v:f eqn="sumangle @10 0 360"/><v:f eqn="if @10 @11 @10"/><v:f eqn="sumangle @12 0 360"/><v:f eqn="if @12 @13 @12"/></v:formulas><v:path textpathok="t"/><v:textpath on="t" style="v-text-kern:t" fitpath="t"/></v:shapetype>'
cases=[]
for text,t in (('EXAMPLE gONLY','one'),('nose','low'),('AB','short'),('דוגמה בלבד','hebrew'),('FIRST LINE&#xA;SECOND','two'),('FIRST LINE&#xA;SECOND&#xA;THIRD','three')):
    for a,n in (('',''),('trim="t"','-trim'),('fitshape="f"','-path')):
        if n=='-path' and t in('low','short','hebrew'): continue
        cases.append((t+n,136,text,a,'stroked="f"'))
cases+=[('line',136,'EXAMPLE gONLY','trim="t"','strokecolor="blue" strokeweight="2pt"'),('arch',144,'EXAMPLE gONLY EXAMPLE','','stroked="f"'),('arch-trim',144,'EXAMPLE gONLY EXAMPLE','trim="t"','stroked="f"'),('arch-two',144,'EXAMPLE gONLY EXAMPLE&#xA;SECOND','','stroked="f"')]
body=''
for i,(n,t,s,a,l) in enumerate(cases):
    h=100
    body+=f'<w:p><w:pPr>{"<w:pageBreakBefore/>" if i else ""}</w:pPr><w:r><w:pict>{T136 if i==0 else T144 if n=="arch" else ""}<v:shape id="s{i}" type="#_x0000_t{t}" style="width:300pt;height:{h}pt" fillcolor="red" {l}><v:textpath style="font-family:&quot;Arial&quot;;v-text-kern:t" fitpath="t" {a} string="{s}"/></v:shape></w:pict></w:r></w:p><w:p><w:r><w:t>{n}</w:t></w:r></w:p>'
doc=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2880" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>'
with zipfile.ZipFile(sys.argv[1],'w',zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>')
    z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    z.writestr('word/document.xml',doc)
    z.writestr('word/_rels/document.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>')
    mode=f'<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{sys.argv[2]}"/></w:compat>' if len(sys.argv)>2 else ''
    z.writestr('word/settings.xml',f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {W}>{mode}</w:settings>')
print(' '.join(c[0] for c in cases))
