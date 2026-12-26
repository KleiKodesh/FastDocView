"""Paragraph styles that raise or lower their text: superscript, subscript, w:position (RaisedStylesTest.cs).
   python3 make-raised-styles.py   then   soffice --headless --convert-to doc|odt raised-styles-v2.docx
Each paragraph begins with the name of its case; bump the version when a case changes."""
import os, zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
words = ' '.join(f'word{i}' for i in range(40))
def run(text, props=''): return f'<w:r>{f"<w:rPr>{props}</w:rPr>" if props else ""}<w:t xml:space="preserve">{text}</w:t></w:r>'
def paragraph(runs, style='', number=0, spacing='', mark=''):
    props = (f'<w:pStyle w:val="{style}"/>' if style else '') + (f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{number}"/></w:numPr>' if number else '') + spacing + (f'<w:rPr>{mark}</w:rPr>' if mark else '')
    return f'<w:p>{f"<w:pPr>{props}</w:pPr>" if props else ""}{runs}</w:p>'
SUPER, BASE = '<w:vertAlign w:val="superscript"/>', '<w:vertAlign w:val="baseline"/>'
SANS, EXACT = '<w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/>', '<w:spacing w:line="240" w:lineRule="exact"/>'
body = ''.join([
    paragraph(run('Ordinary ' + words)), paragraph(run('Super ' + words), 'Super'), paragraph(run('Sub ' + words), 'Sub'),
    paragraph(run('Raised ' + words), 'Raised'), paragraph(run('Lowered ' + words), 'Lowered'),
    paragraph(run('Number ' + words), 'Super', 1), paragraph('', 'Super'),
    paragraph(run('Off here', BASE) + run(' Again ' + words), 'Super'), paragraph(run('Direct ') + run('up ' + words, SUPER)),
    # beside a run of another face; a mark of another size; a level that sets its number on the baseline; exact lines; a ruby
    paragraph(run('Face ', SANS + BASE) + run(words), 'Super'), paragraph(run('Mark ' + words), 'Super', mark='<w:sz w:val="48"/>'),
    paragraph(run('Level ' + words), 'Super', 2), paragraph(run('Exact ' + words), 'Raised', spacing=EXACT), paragraph(run('Exactly ' + words), 'Lowered', spacing=EXACT),
    paragraph(run('Ruby ') + '<w:r><w:ruby><w:rubyPr><w:hps w:val="12"/></w:rubyPr><w:rt>' + run('gd') + '</w:rt><w:rubyBase>' + run('base') + '</w:rubyBase></w:ruby></w:r>', 'Super'),
    paragraph('<w:fldSimple w:instr=" PAGE "/>', 'Super'), paragraph(run('End'))])
def style(name, props): return f'<w:style w:type="paragraph" w:styleId="{name}"><w:name w:val="{name}"/><w:basedOn w:val="Normal"/><w:rPr>{props}</w:rPr></w:style>'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
parts = {
    '[Content_Types].xml': f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
        + ''.join(f'<Override PartName="/word/{part}.xml" ContentType="{MAIN}{kind}+xml"/>' for part, kind in [('document', 'document.main'), ('styles', 'styles'), ('numbering', 'numbering')]) + '</Types>',
    '_rels/.rels': f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}officeDocument" Target="word/document.xml"/></Relationships>',
    'word/_rels/document.xml.rels': f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}styles" Target="styles.xml"/><Relationship Id="rId2" Type="{REL}numbering" Target="numbering.xml"/></Relationships>',
    'word/document.xml': f'<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>',
    # (w:position in the document's defaults: Word ignores it)
    'word/styles.xml': f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif" w:cs="Liberation Serif"/><w:position w:val="18"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        + style('Super', SUPER) + style('Sub', '<w:vertAlign w:val="subscript"/>') + style('Raised', '<w:position w:val="12"/>') + style('Lowered', '<w:position w:val="-6"/>') + '</w:styles>',
    'word/numbering.xml': f'<w:numbering {W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:vertAlign w:val="baseline"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'}
with zipfile.ZipFile(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'raised-styles-v2.docx'), 'w', zipfile.ZIP_DEFLATED) as package:
    for name, text in parts.items(): package.writestr(zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0)), HEAD + text, zipfile.ZIP_DEFLATED)
