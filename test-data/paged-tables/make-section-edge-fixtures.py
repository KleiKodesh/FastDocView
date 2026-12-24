# section-edge-keep-v1.fodt: keeping with the next text at the edge of a text:section (flowfrm.cxx SwFlowFrame::IsKeep), a case a page: 52 lines, then
#   A, B, D, E, F: a table of two rows that keeps with the next (B, F: a section opens after it, F of another layout; D: its section closes after it;
#   E: both in one section); G to M: the same with a table whose last row keeps (TableRowKeep, a keeping paragraph) instead; N, O, Q: paragraphs.
# page-columns-line-v1.fodt: a page style of two columns with a line between them, two lines of text.
# row-cut-in-vain-v1.fodt: a row of at least 60 pt (h) with one line of text at a page's end, room for the line and not for the row: a cut would leave nothing
#   below it (tabfrm.cxx lcl_RecalcSplitLine). Before it nothing, a title (t: keeps with the next), a row (r), a row that keeps (k), and their sums.
# soffice 24.2's pages: libreoffice-pages.txt.
NS=' '.join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{u}:1.0"' for p,u in [('office','office'),('style','style'),('text','text'),('table','table')])+' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"'
def P(t,s='P'): return f'<text:p text:style-name="{s}">{t}</text:p>'
def table(c): return f'<table:table table:style-name="T" table:name="{c}"><table:table-column table:number-columns-repeated="1"/>'+''.join(f'<table:table-row><table:table-cell table:style-name="C" office:value-type="string">{P(f"{c} row {i}")}</table:table-cell></table:table-row>' for i in range(2))+'</table:table>'
b=''
R=lambda c:table(c).replace('style-name="T"','style-name="TN"').replace(f'"P">{c} row 1','"K">'+f'{c} row 1')
S=lambda x,n,s='S': f'<text:section text:style-name="{s}" text:name="{n}">{x}</text:section>'
cases={'A':lambda c:table(c)+P(f'{c} after 0'),'B':lambda c:table(c)+S(P(f'{c} after 0'),c+'s'),'D':lambda c:S(P(f'{c} in 0')+table(c),c+'s')+P(f'{c} after 0'),'E':lambda c:S(table(c)+P(f'{c} after 0'),c+'s'),'G':lambda c:R(c)+P(f'{c} after 0'),'H':lambda c:R(c)+S(P(f'{c} after 0'),c+'s'),'I':lambda c:S(P(f'{c} in 0')+R(c),c+'s')+P(f'{c} after 0'),'J':lambda c:S(R(c)+P(f'{c} after 0'),c+'s'),'M':lambda c:S(P(f'{c} in 0')+R(c),c+'s')+S(P(f'{c} after 0'),c+'t'),'N':lambda c:P(f'{c} row 0')+P(f'{c} row 1','K')+P(f'{c} after 0'),'O':lambda c:P(f'{c} row 0')+P(f'{c} row 1','K')+S(P(f'{c} after 0'),c+'s'),'Q':lambda c:S(P(f'{c} in 0')+P(f'{c} row 0')+P(f'{c} row 1','K'),c+'s')+P(f'{c} after 0'),'F':lambda c:table(c)+S('<text:p text:style-name="P"/>'.replace('/>','>')+f'{c} after 0</text:p>',c+'s','S2')}
for c,f in cases.items():
    n=51 if c in 'DIMQ' else 52
    b+=P(f'{c} line 0','B')+''.join(P(f'{c} line {i}') for i in range(1,n))+f(c)
def document(body, columns=''): return f'''<?xml version="1.0" encoding="UTF-8"?>
<office:document {NS} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
<office:settings><config:config-item-set xmlns:ooo="http://openoffice.org/2004/office" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" config:name="ooo:configuration-settings"><config:config-item config:name="TableRowKeep" config:type="boolean">true</config:config-item></config:config-item-set></office:settings>
<office:automatic-styles>
<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:margin-top="0pt" fo:margin-bottom="0pt" fo:line-height="12pt"/><style:text-properties style:font-name="Liberation Serif" fo:font-family="Liberation Serif" fo:font-size="10pt"/></style:style>
<style:style style:name="B" style:family="paragraph" style:parent-style-name="P"><style:paragraph-properties fo:break-before="page" fo:margin-top="0pt" fo:margin-bottom="0pt" fo:line-height="12pt"/><style:text-properties fo:font-family="Liberation Serif" fo:font-size="10pt"/></style:style>
<style:style style:name="K" style:family="paragraph" style:parent-style-name="P"><style:paragraph-properties fo:keep-with-next="always" fo:margin-top="0pt" fo:margin-bottom="0pt" fo:line-height="12pt"/><style:text-properties fo:font-family="Liberation Serif" fo:font-size="10pt"/></style:style>
<style:style style:name="TN" style:family="table"><style:table-properties style:width="8cm" table:align="left"/></style:style>
<style:style style:name="T" style:family="table"><style:table-properties style:width="8cm" table:align="left" fo:keep-with-next="always"/></style:style>
<style:style style:name="C" style:family="table-cell"><style:table-cell-properties fo:padding="0pt" fo:border="none"/></style:style>
<style:style style:name="H" style:family="table-row"><style:table-row-properties style:min-row-height="60pt" fo:keep-together="auto"/></style:style>
<style:style style:name="S" style:family="section"><style:section-properties fo:background-color="transparent"><style:columns fo:column-count="1" fo:column-gap="0cm"/></style:section-properties></style:style>
<style:style style:name="S2" style:family="section"><style:section-properties fo:margin-left="1cm"><style:columns fo:column-count="1" fo:column-gap="0cm"/></style:section-properties></style:style>
<style:page-layout style:name="pm"><style:page-layout-properties fo:page-width="612pt" fo:page-height="792pt" fo:margin-top="72pt" fo:margin-bottom="72pt" fo:margin-left="72pt" fo:margin-right="72pt">{columns}</style:page-layout-properties></style:page-layout>
</office:automatic-styles>
<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm"/></office:master-styles>
<office:body><office:text>{body}</office:text></office:body></office:document>'''
open('section-edge-keep-v1.fodt', 'w').write(document(b))
open('page-columns-line-v1.fodt', 'w').write(document(P('one') + P('two'), '<style:columns fo:column-count="2" fo:column-gap="36pt"><style:column-sep style:width="0.5pt" style:color="#000000" style:height="100%"/><style:column style:rel-width="1*" fo:start-indent="0pt" fo:end-indent="18pt"/><style:column style:rel-width="1*" fo:start-indent="18pt" fo:end-indent="0pt"/></style:columns>'))
def rows(c, kinds): return f'<table:table table:style-name="TN" table:name="{c}"><table:table-column table:number-columns-repeated="1"/>'+''.join(f'<table:table-row{chr(32)+"table:style-name="+chr(34)+"H"+chr(34) if k == "h" else ""}><table:table-cell table:style-name="C" office:value-type="string">{P(f"{c} row {i}", "K" if k == "k" else "P")}</table:table-cell></table:table-row>' for i,k in enumerate(kinds))+'</table:table>'
v=''
for c,(title,kinds) in {'A':('','h'),'B':('t','h'),'C':('','rh'),'D':('','kh'),'E':('t','kh'),'F':('','rkh'),'G':('','rkkh'),'H':('t','rh'),'I':('tt','kkh')}.items():
    n=52-len(title)-len(kinds)+1
    v+=P(f'{c} line 0','B')+''.join(P(f'{c} line {i}') for i in range(1,n))+''.join(P(f'{c} title {i}','K') for i in range(len(title)))+rows(c,kinds)+P(f'{c} after 0')
open('row-cut-in-vain-v1.fodt','w').write(document(v))
