# header-rows-lo.py: header rows higher than a column, in a section of two columns and without, laid out by LibreOffice (soffice, pdftotext); run in an empty folder
import zipfile
def par(t,extra=''): return f'<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>{t}</w:t></w:r></w:p>'
def cell(ts,w): return f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>'+''.join(map(par,ts))+'</w:tc>'
def doc(name,cols,heads,rows=16,rowlines=5,first=None):
    n=[0]
    def words(k,c): 
        r=[f'{c}{n[0]+i:03d}' for i in range(k)]; n[0]+=k; return r
    w=2076 if cols==2 else 4513
    t='<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders>%s</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="%d"/><w:gridCol w:w="%d"/></w:tblGrid>'%(2*w,''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>' for s in('top','left','bottom','right','insideH','insideV')),w,w)
    for i,h in enumerate(heads): t+='<w:tr><w:trPr><w:tblHeader/></w:trPr>'+cell([f'HEAD{i}x{k:02d}' for k in range(h)],w)+cell([f'side{i}'],w)+'</w:tr>'
    for i in range(rows): t+='<w:tr>'+cell(words(rowlines,'a'),w)+cell([f'row{i:02d}'],w)+'</w:tr>'
    t+='</w:tbl>'
    c='<w:cols w:num="2" w:space="720"/>' if cols==2 else ''
    body=par('before')+t+par('after')+f'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>{c}</w:sectPr>'
    x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    ns='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    with zipfile.ZipFile(name+'.docx','w',zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml',x+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        z.writestr('_rels/.rels',x+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/document.xml',x+f'<w:document {ns}><w:body>{body}</w:body></w:document>')
doc('cols-high',2,[30,33]); doc('cols-one-high',2,[70]); doc('cols-fit',2,[20,10]); doc('page-high',1,[30,33])
import subprocess,re,glob,os
for f in glob.glob('*.docx'): subprocess.run(['soffice','-env:UserInstallation=file://'+os.path.abspath('prof'),'--headless','--invisible','--norestore','--nologo','--convert-to','pdf',f],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=100)
for f in sorted(glob.glob('*.pdf')):
    x=subprocess.run(['pdftotext','-bbox',f,'-'],capture_output=True,text=True).stdout
    print(f,x.count('<page '),'pages; of the 80 words of the rows after the header rows',len(set(re.findall(r'>(a\d{3})<',x))),'are shown; the first header row stands',x.count('>HEAD0x00<'),'times')
