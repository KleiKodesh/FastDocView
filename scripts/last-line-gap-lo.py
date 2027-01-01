"""Whether a page's last line needs the gap of its line spacing in LibreOffice: a filler of an exact height, then a line at spacing 1, 1.15 and 1.5, without and with a footnote; the highest filler with which the line stays.
24.2.7.2 (2027-01-01): the same at every spacing, 276 twips left without a note and 684 with one: the gap is not needed (pagedLayout.ts withLastLineGap).   python3 last-line-gap-lo.py, in an empty folder; soffice, pdftotext"""
import os, subprocess, zipfile
NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
def make(path,x,line,note):
    rpr='<w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/><w:sz w:val="24"/></w:rPr>'
    def p(t,sp,extra=''): return f'<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" {sp}/></w:pPr><w:r>{rpr}<w:t>{t}</w:t></w:r>{extra}</w:p>'
    ref=f'<w:r>{rpr}<w:footnoteReference w:id="2"/></w:r>' if note else ''
    body=p('filler',f'w:line="{x}" w:lineRule="exact"')+p('TARGET',f'w:line="{line}" w:lineRule="auto"',ref)+''.join(p(f'after{i}',f'w:line="{line}" w:lineRule="auto"') for i in range(3))
    doc=f'{H}<w:document {NS}><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>'
    fn=f'{H}<w:footnotes {NS}><w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r>{rpr}<w:footnoteRef/></w:r><w:r>{rpr}<w:t>NOTE</w:t></w:r></w:p></w:footnote></w:footnotes>'
    with zipfile.ZipFile(path,'w') as z:
        z.writestr('[Content_Types].xml',f'{H}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
        z.writestr('_rels/.rels',f'{H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/document.xml',doc); z.writestr('word/footnotes.xml',fn)
        z.writestr('word/_rels/document.xml.rels',f'{H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r2" Type="{R}/footnotes" Target="footnotes.xml"/></Relationships>')
def first(xs,line,note,tag):
    d=f'{tag}'; os.makedirs(d,exist_ok=True)
    fs=[]
    for x in xs: f=f'{d}/{x}.docx'; make(f,x,line,note); fs.append(f)
    subprocess.run(['soffice','--headless','--convert-to','pdf','--outdir',d]+fs,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
    res={}
    for x in xs:
        t=subprocess.run(['pdftotext','-layout',f'{d}/{x}.pdf','-'],capture_output=True,text=True).stdout.split('\f')
        res[x]=next((i+1 for i,pg in enumerate(t) if 'TARGET' in pg),None)
    return res
for note in (False,True):
    for line in (240,276,360):
        lo,hi=12000,13958
        while hi-lo>1:
            st=max(1,(hi-lo)//12); xs=list(range(lo+st,hi,st)); r=first(xs,line,note,f'g{int(note)}_{line}_{lo}')
            on=[x for x in xs if r[x]==1]; off=[x for x in xs if r[x]!=1]
            lo=max(on+[lo]); hi=min([x for x in off if x>lo]+[hi])
        print('note' if note else 'plain','line',line,'the line stays up to a filler of',lo,'twips, room left',13958-lo,flush=True)
