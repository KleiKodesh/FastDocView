# Which lines with a footnote's mark stay on a page and which go on with their note, asked of LibreOffice 24.2.7 (soffice --convert-to pdf); the answers are in
# paged-view/playwright/notePagesCheck.mjs. Body: one-line paragraphs of exact 20 pt, 698 pt a page; notes: paragraphs of one line, exact 12 pt (one of 80 pt in lines-3 to -6). Version suffix v1.
#   lines-1: ten lines of note 1, five of note 3          lines-2: note 1, then a note of 20 lines, cut       lines-7: a note cut in the middle of a paragraph of six lines
#   lines-3: a note with no room, other notes on the page and room for one more line: the mark's line stays   lines-4: no other note on the page: it goes on
#   lines-5: as 3, with a mark in the last line that fits: that one goes on                                   lines-6: in a table, no other note: it stays
import re, zipfile
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
def doc(path,before,line,notelines):
    # exact 20 pt lines; one paragraph whose 6 lines are cut by line breaks, its note's mark in line `line`
    pp='<w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>'
    body=''.join(f'<w:p>{pp}<w:r><w:t>L{i:03d}</w:t></w:r></w:p>' for i in range(1,before+1))
    runs=''
    for k in range(1,7):
        runs+=f'<w:r><w:t>P{k:03d}</w:t></w:r>'+('<w:r><w:footnoteReference w:id="2"/></w:r>' if k==line else '')+('<w:r><w:br/></w:r>' if k<6 else '')
    body+=f'<w:p>{pp}{runs}</w:p>'+''.join(f'<w:p>{pp}<w:r><w:t>Z{i:03d}</w:t></w:r></w:p>' for i in range(1,9))
    np='<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>'
    note='<w:p>'+np+'<w:r><w:footnoteRef/></w:r>'+''.join(f'<w:r><w:t>N{i:03d}</w:t></w:r>'+('<w:r><w:br/></w:r>' if i<notelines else '') for i in range(1,notelines+1))+'</w:p>'
    z=zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED); h='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    z.writestr('[Content_Types].xml',h+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
    z.writestr('_rels/.rels',h+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    z.writestr('word/_rels/document.xml.rels',h+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>')
    z.writestr('word/footnotes.xml',h+f'<w:footnotes {W}><w:footnote w:type="separator" w:id="0"><w:p>{np}<w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="1"><w:p>{np}<w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="2">{note}</w:footnote></w:footnotes>')
    z.writestr('word/document.xml',h+f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1438" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>'); z.close()
def many(path, before, paras, tail):
    """paras: list of (marks, noteLines) one-line paragraphs, exact 20 pt; notes exact 12 pt lines, each its own paragraph"""
    doc(path,1,3,2)
    z=zipfile.ZipFile(path); parts={n:z.read(n) for n in z.namelist()}; z.close()
    pp='<w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>'; np='<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>'
    body=''.join(f'<w:p>{pp}<w:r><w:t>L{i:03d}</w:t></w:r></w:p>' for i in range(1,before+1)); notes=''
    for k,n in enumerate(paras,1):
        ref=f'<w:r><w:footnoteReference w:id="{k+1}"/></w:r>' if n else ''
        body+=f'<w:p>{pp}<w:r><w:t>P{k:03d}</w:t></w:r>{ref}</w:p>'
        if n: notes+=f'<w:footnote w:id="{k+1}">'+''.join(f'<w:p>{np}'+('<w:r><w:footnoteRef/></w:r>' if i==0 else '')+f'<w:r><w:t>N{k:02d}{chr(97+i)}</w:t></w:r></w:p>' for i in range(n))+'</w:footnote>'
    body+=''.join(f'<w:p>{pp}<w:r><w:t>Z{i:03d}</w:t></w:r></w:p>' for i in range(1,tail+1))
    f=parts['word/footnotes.xml'].decode(); f=re.sub(r'<w:footnote w:id="2">.*</w:footnote>',notes,f)
    d=parts['word/document.xml'].decode(); d=re.sub(r'<w:body>.*?<w:sectPr>',lambda m:'<w:body>'+body+'<w:sectPr>',d)
    parts['word/footnotes.xml']=f.encode(); parts['word/document.xml']=d.encode()
    z=zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED)
    for n,v in parts.items(): z.writestr(n,v)
    z.close()
def edit(path,fd=None,fn=None):
    z=zipfile.ZipFile(path); p={n:z.read(n).decode() for n in z.namelist()}; z.close()
    if fd: p['word/document.xml']=fd(p['word/document.xml'])
    if fn: p['word/footnotes.xml']=fn(p['word/footnotes.xml'])
    z=zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED)
    for n,v in p.items(): z.writestr(n,v)
    z.close()
def totable(d):
    ps=re.findall(r'<w:p>(?:(?!</w:p>).)*?<w:t>P\d{3}</w:t>.*?</w:p>',d)
    t='<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>'+''.join(f'<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>{x}</w:tc></w:tr>' for x in ps)+'</w:tbl>'
    i=d.index(ps[0]); j=d.index(ps[-1])+len(ps[-1]); return d[:i]+t+d[j:]
edit('t1.docx',totable)
big = lambda k: (lambda f: re.sub(r'(<w:footnote w:id="%d">.*?w:line=")240' % (k + 1), r'\g<1>1600', f))
import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))
many('lines-1-v1.docx',20,[10,0,5,0,0,0,0,0,0,0,0],3)
many('lines-2-v1.docx',20,[10,0,20,0,3,0,0,0,0,0],3)
many('lines-3-v1.docx',28,[1,0,1,0,0,0,0,0],3); edit('lines-3-v1.docx',None,big(3))
many('lines-4-v1.docx',30,[1,0,0,0,0,0,0,0],3); edit('lines-4-v1.docx',None,big(1))
many('lines-5-v1.docx',28,[1,0,1,0,1,0,0,0],3); edit('lines-5-v1.docx',None,big(3))
many('lines-6-v1.docx',28,[0,0,1,0,0,0,0,0],3); edit('lines-6-v1.docx',totable,big(3))
doc('lines-7-v1.docx',29,4,6)
