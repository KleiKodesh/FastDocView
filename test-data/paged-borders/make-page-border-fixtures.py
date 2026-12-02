# Page borders (w:pgBorders, ECMA-376 17.6.10): a single 1.5 pt red border 24 pt from the page edge (offsetFrom page), and a
# double 3 pt blue border 4 pt from the text (offsetFrom text, the default). Word's PDF (word-pdf.yml) shows where it draws them.
import docx
from docx.enum.section import WD_SECTION
from docx.oxml import parse_xml
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
def borders(section, xml):
    sectPr = section._sectPr
    pgMar = sectPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pgMar')
    pgMar.addnext(parse_xml(xml))
d = docx.Document()
d.add_paragraph("Page edge border")
borders(d.sections[0], f'<w:pgBorders {W} w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="FF0000"/>'
                       '<w:left w:val="single" w:sz="12" w:space="24" w:color="FF0000"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="FF0000"/>'
                       '<w:right w:val="single" w:sz="12" w:space="24" w:color="FF0000"/></w:pgBorders>')
s2 = d.add_section(WD_SECTION.NEW_PAGE)
d.add_paragraph("Text border")
for old in s2._sectPr.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pgBorders'): s2._sectPr.remove(old)
borders(s2, f'<w:pgBorders {W}><w:top w:val="double" w:sz="24" w:space="4" w:color="0000FF"/><w:left w:val="double" w:sz="24" w:space="4" w:color="0000FF"/>'
            '<w:bottom w:val="double" w:sz="24" w:space="4" w:color="0000FF"/><w:right w:val="double" w:sz="24" w:space="4" w:color="0000FF"/></w:pgBorders>')
d.save('page-borders-v1.docx')
