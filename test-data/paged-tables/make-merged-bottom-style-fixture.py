# merged-bottom-style-v1.docx: which line stands under a cell merged down over rows, where the table's style gives some rows one (A: a last row; B, C: bands; D to F: a first and a last row, the table's own lines), the first of the
# merged cells names one (G, K) or "nil" (J), or the last one does (H, I)? Word 16 (asked 2027-01-01): the last cell's, its own or its style's there. Check: --borders-cells.   python3 make-merged-bottom-style-fixture.py
import os, zipfile
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'; H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
p=lambda t='':f'<w:p>'+(f'<w:r><w:t>{t}</w:t></w:r>' if t else '')+'</w:p>'
b=lambda side,sz,c:f'<w:{side} w:val="single" w:sz="{sz}" w:space="0" w:color="{c}"/>'
style=lambda id,conds,base='':f'<w:style w:type="table" w:customStyle="1" w:styleId="{id}"><w:name w:val="{id}"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/>{base}</w:tblPr>'+''.join(f'<w:tblStylePr w:type="{t}"><w:tcPr><w:tcBorders>{x}</w:tcBorders></w:tcPr></w:tblStylePr>' for t,x in conds)+'</w:style>'
styles=H+f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'+style('LastRow',[('lastRow',b('top',24,'0000FF')+b('bottom',36,'FF0000'))])+style('Bands',[('band1Horz',b('bottom',24,'00AA00')),('band2Horz',b('bottom',24,'FF00FF'))])+style('FirstLast',[('firstRow',b('top',36,'FF0000')+b('bottom',24,'0000FF')),('lastRow',b('bottom',36,'00AA00'))],'<w:tblBorders>'+b('top',8,'000000')+b('bottom',8,'000000')+b('insideH',4,'888888')+'</w:tblBorders>')+'</w:styles>'
def table(st,first,last,merge,rows=4,own='',ownLast=''):
    r=''
    for i in range(rows):
        m='<w:vMerge w:val="restart"/>' if i==merge[0] else '<w:vMerge/>' if merge[0]<i<=merge[1] else ''
        r+=f'<w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/>{m}{own if i==merge[0] else ownLast if i==merge[1] else ''}</w:tcPr>{p(f"m{i}" if "restart" in m or not m else "")}</w:tc><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>{p(f"r{i}")}</w:tc></w:tr>'
    return f'<w:tbl><w:tblPr><w:tblStyle w:val="{st}"/><w:tblW w:w="4800" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="{0x400+0x20*first+0x40*last+(0 if st=="Bands" else 0x200):04X}" w:firstRow="{first}" w:lastRow="{last}" w:firstColumn="0" w:lastColumn="0" w:noHBand="{0 if st=="Bands" else 1}" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>{r}</w:tbl>'
cb=lambda x:f'<w:tcBorders>{x}</w:tcBorders>'
nil='<w:bottom w:val="nil"/>'
extra=[('G',table('FirstLast',1,1,(0,3),own=cb(b('bottom',24,'FF8800')))),('H',table('FirstLast',1,1,(0,3),ownLast=cb(b('bottom',24,'FF8800')))),('I',table('FirstLast',1,1,(0,3),ownLast=cb(nil))),('J',table('FirstLast',1,1,(0,3),own=cb(nil))),('K',table('LastRow',0,1,(0,3),own=cb(b('bottom',24,'FF8800'))))]
body=p('A')+table('LastRow',0,1,(0,3))+p('B')+table('Bands',0,0,(0,1))+p('C')+table('Bands',0,0,(1,3))+p('D')+table('FirstLast',1,1,(0,3))+p('E')+table('FirstLast',1,1,(0,1))+p('F')+table('FirstLast',1,1,(1,2))+''.join(p(n)+t for n,t in extra)+p('end')
T='application/vnd.openxmlformats-officedocument.wordprocessingml.'; R='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
put = lambda z, name, text: z.writestr(zipfile.ZipInfo(name, (2027, 1, 1, 0, 0, 0)), text)
with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'merged-bottom-style-v1.docx'),'w',zipfile.ZIP_DEFLATED) as z:
    put(z, '[Content_Types].xml',H+f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{T}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="{T}styles+xml"/></Types>')
    put(z, '_rels/.rels',H+f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}officeDocument" Target="word/document.xml"/></Relationships>')
    put(z, 'word/_rels/document.xml.rels',H+f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}styles" Target="styles.xml"/></Relationships>')
    put(z, 'word/styles.xml',styles); put(z, 'word/document.xml',H+f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>')
