"""A style separator (w:specVanish on a paragraph mark) and the paragraph after it, one property a case, in Word's compatibility modes 14 and 15. Asked of Word by scripts/word-style-separator-probe.ps1."""
import zipfile
import os
HERE=os.path.dirname(os.path.abspath(__file__))
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'; H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
def p(t='',ppr='',mark='',rpr=''): return f'<w:p><w:pPr>{ppr}<w:rPr>{mark}</w:rPr></w:pPr>'+(f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{t}</w:t></w:r>' if t else '')+'</w:p>'
SEP='<w:vanish/><w:specVanish/>'
num=lambda n:f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{n}"/></w:numPr>'
sp=lambda b=0,a=0,l=None:f'<w:spacing w:before="{b*20}" w:after="{a*20}"'+(f' w:line="{l*20}" w:lineRule="exact"' if l else ' w:line="240" w:lineRule="auto"')+'/>'
bd=lambda c:f'<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="{c}"/></w:pBdr>'
sh=lambda c:f'<w:shd w:val="clear" w:color="auto" w:fill="{c}"/>'
long=' '.join(f'w{i}' for i in range(40))
cases=[('jc','<w:jc w:val="center"/>','<w:jc w:val="right"/>'),('ind','<w:ind w:left="720"/>','<w:ind w:left="1440"/>'),('first','<w:ind w:firstLine="720"/>','<w:ind w:firstLine="1440"/>'),('before',sp(10,0),sp(25,0)),('after',sp(0,10),sp(0,25)),
 ('line',sp(0,0,30),sp(0,0,18)),('shd',sh('FFFF00'),sh('00FFFF')),('bdr',bd('FF0000'),bd('00AA00')),('numa',num(1),''),('numb','',num(2)),('numab',num(1),num(2)),('onlyb','',sp(20,20)+'<w:ind w:left="1440"/>'),('onlya',sp(20,20)+'<w:ind w:left="1440"/>','')]
body=''
for n,a,b in cases: body+=p(f'{n}S')+p(f'{n}A ',a,SEP,'<w:b/>')+p(f'{n}B {long if n in ("ind","first","jc") else ""}',b)
lo=lambda k:' '.join(f'{k}{i}' for i in range(30))
body+=p('mlS')+p('mlA '+lo('a')+' ',sp(0,0,30)+'<w:jc w:val="center"/>',SEP)+p('mlB '+lo('b'),sp(0,0,18)+'<w:jc w:val="right"/>')+p('mrS')
body+=p('cntS')+p('cntA ',num(1),SEP)+p('cntB',num(2))+p('cntC',num(2))
body+=p('hidS')+p('hidX','<w:jc w:val="center"/>',SEP,'<w:vanish/>')+p('hidA ','<w:jc w:val="right"/>',SEP)+p('hidB')
body+=p('emS')+p('','<w:jc w:val="center"/>',SEP)+p('emB')
body+=p('brkS')+p('brkA ','<w:jc w:val="center"/>',SEP)+p('brkB','<w:pageBreakBefore/>')
body+=p('vanS')+p('vanA ','<w:jc w:val="center"/>','<w:vanish/>','<w:b/>')+p('vanB','<w:jc w:val="right"/>')
body+=p('threeS')+p('threeA ','<w:jc w:val="center"/>',SEP)+p('threeB ','',SEP)+p('threeC')
body+=p('styS')+p('styA ','<w:pStyle w:val="Heading1"/>',SEP)+p('styB')
body+=p('endS')+p('endA ','',SEP)+'<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>'+p('cellA ','<w:jc w:val="center"/>',SEP)+p('cellB')+'</w:tc></w:tr></w:tbl>'+p('tail')
toc='<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>toc</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
styles=H+f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style></w:styles>'
numbering=H+f'<w:numbering {W}>'+''.join(f'<w:abstractNum w:abstractNumId="{k}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{f}"/><w:lvlText w:val="{t}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{i}" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' for k,f,t,i in ((1,'decimal','N%1)',720),(2,'upperLetter','L%1)',1440)))+''.join(f'<w:num w:numId="{k}"><w:abstractNumId w:val="{k}"/></w:num>' for k in (1,2))+'</w:numbering>'
for mode in (14,15):
    settings=H+f'<w:settings {W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>'
    T='application/vnd.openxmlformats-officedocument.wordprocessingml.'; R='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
    with zipfile.ZipFile(os.path.join(HERE,f'style-separator-mode{mode}-v1.docx'),'w',zipfile.ZIP_DEFLATED) as z:
        parts=('styles','numbering','settings')
        z.writestr('[Content_Types].xml',H+f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{T}document.main+xml"/>'+''.join(f'<Override PartName="/word/{x}.xml" ContentType="{T}{x}+xml"/>' for x in parts)+'</Types>')
        z.writestr('_rels/.rels',H+f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/_rels/document.xml.rels',H+f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(f'<Relationship Id="rId{k+1}" Type="{R}{x}" Target="{x}.xml"/>' for k,x in enumerate(parts))+'</Relationships>')
        for n,t in (('styles',styles),('numbering',numbering),('settings',settings),('document',H+f'<w:document {W}><w:body>{body}{toc}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>')): z.writestr(f'word/{n}.xml',t)
