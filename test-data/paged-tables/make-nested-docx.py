# Builds nested-7002-v1.docx: the random check's document nested 7002 (nested-7002.json) as a Word document, for Word's own page count (word-pdf.yml).
# python make-nested-docx.py <blocks with each td's laid-out width as w="px" (json list of html)> <out.docx>
import json, sys
from html.parser import HTMLParser
from xml.sax.saxutils import escape
import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

class Tree(HTMLParser):
    def __init__(self, html):
        super().__init__(); self.root = self.at = {'tag': 'root', 'kids': [], 'attrs': {}, 'up': None}; self.feed(html)
    def handle_starttag(self, tag, attrs):
        node = {'tag': tag, 'attrs': dict(attrs), 'kids': [], 'up': self.at}; self.at['kids'].append(node)
        if tag != 'br': self.at = node
    def handle_endtag(self, tag): self.at = self.at['up']
    def handle_data(self, data): self.at['kids'].append(data)

def runs(node):
    out = ''
    for kid in node['kids']:
        if isinstance(kid, str): out += f'<w:r><w:t xml:space="preserve">{escape(kid)}</w:t></w:r>'
        elif kid['tag'] == 'br': out += '<w:r><w:br/></w:r>'
        elif 'page-break' in kid['attrs'].get('class', ''): out += '<w:r><w:br w:type="page"/></w:r>'
        else: out += runs(kid)
    return out

def paragraph(node):
    a = node['attrs']
    return ('<w:p><w:pPr>' + ('<w:keepNext/>' if 'data-keep-next' in a else '') + ('<w:keepLines/>' if 'data-keep-lines' in a else '')
            + ('<w:pageBreakBefore/>' if 'data-page-break-before' in a else '') + ('<w:widowControl w:val="0"/>' if a.get('data-widow-control') == '0' else '<w:widowControl/>')
            + f'<w:spacing w:before="0" w:after="0" w:line="{390 if "tall" in a.get("class", "") else 300}" w:lineRule="exact"/></w:pPr>{runs(node)}</w:p>')

def table(node):
    rows = [r for body in node['kids'] if isinstance(body, dict) for r in body['kids'] if isinstance(r, dict)]
    widths = next(([c['attrs']['w'] for c in r['kids']] for r in rows if all('colspan' not in c['attrs'] and 'rowspan' not in c['attrs'] for c in r['kids']) ), None) or [c['attrs']['w'] for c in rows[0]['kids']]
    twips = [round(float(w) * 15) for w in widths]
    out = (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(twips)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>'
           + ''.join(f'<w:gridCol w:w="{t}"/>' for t in twips) + '</w:tblGrid>')
    for row in rows:
        a = row['attrs']; style = a.get('style', '')
        exact = 'max-height' in json.dumps([c['kids'][0]['attrs'] for c in row['kids'] if c['kids'] and isinstance(c['kids'][0], dict)])
        height = f'<w:trHeight w:val="{round(float(style.split("height:")[1].split("pt")[0]) * 20)}" w:hRule="{"exact" if exact else "atLeast"}"/>' if 'height:' in style else ''
        out += '<w:tr><w:trPr>' + ('<w:cantSplit/>' if 'data-cant-split' in a else '') + height + ('<w:tblHeader/>' if 'data-header-row' in a else '') + '</w:trPr>'
        for cell in row['kids']:
            c = cell['attrs']
            if 'rowspan' in c: raise SystemExit('merged cells: not written')
            out += f'<w:tc><w:tcPr><w:tcW w:w="{round(float(c["w"]) * 15)}" w:type="dxa"/>' + (f'<w:gridSpan w:val="{c["colspan"]}"/>' if 'colspan' in c else '') + '</w:tcPr>' + content(cell, True) + '</w:tc>'
        out += '</w:tr>'
    return out + '</w:tbl>'

def content(node, isCell=False):
    out, last = '', ''
    for kid in node['kids']:
        if isinstance(kid, str): continue
        if kid['tag'] == 'table':
            # (two tables one after the other would be one in Word)
            if last == 'table': out += SMALL
            out += table(kid)
        elif kid['tag'] == 'div': out += content(kid)
        else: out += paragraph(kid)
        last = kid['tag']
    return out + (SMALL if isCell and last in ('table', '') else '')

SMALL = '<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>'
document = docx.Document()
style = document.styles['Normal']; style.font.name = 'Arial'; style.font.size = docx.shared.Pt(12)
section = document.sections[0]
section.page_width, section.page_height = docx.shared.Inches(8.5), docx.shared.Inches(11)
section.left_margin = section.right_margin = section.top_margin = section.bottom_margin = docx.shared.Inches(1)
body = document.element.body
for old in list(body): 
    if old.tag != qn('w:sectPr'): body.remove(old)
wrapped = parse_xml(f'<w:body {nsdecls("w")}>' + ''.join(content(Tree(html).root) for html in json.load(open(sys.argv[1], encoding='utf-8'))) + '</w:body>')
for element in list(wrapped): body.insert(len(body) - 1, element)
settings = document.settings.element
for old in settings.findall(qn('w:compat')): settings.remove(old)
settings.append(parse_xml(f'<w:compat {nsdecls("w")}><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat>'))
document.save(sys.argv[2])
