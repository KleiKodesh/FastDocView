"""The documents the edit fidelity cases run on (cases.json; docx-package-save.yml, job edit-fidelity).

mixed-v1.docx     : hand-made, everything an edit must leave alone beside plain text (tracked changes, comments, bookmarks, fields,
                    content controls, an equation, a text box in mc:AlternateContent, custom XML, extension attributes, sections, lists,
                    a table with merged cells, a header).
minimal-v1.docx   : the least a document needs: no settings, numbering, notes or theme (as an app's own notebook template).
marks-v1.docx     : what a paragraph's mark and its properties do at Enter, a join, a style: marks whose look is not their text's, paragraphs of
                    different properties one after another, a style with a next one.
edges-v1.docx     : tracked marks and properties, content the edit offsets do not count at a paragraph's edges, an empty heading, an empty last paragraph.
bold-v1.docx      : a bold style, on and off text that is bold or not.
ends-v1.docx      : what a selection only comes to the start of: a bold centred line, an empty centred cell, a cell of two paragraphs.
based-v1.docx     : styles bold, italic and in capitals, one through the style it is based on; defaults-v1.docx: the same with bold as the document's default.
tables-v1.docx    : paragraphs of several looks a table is put in, a table of uneven columns, one as a share of the page; tables14-v1.docx: the same in Word 2010's layout.
cells-v1.docx     : a cell of two paragraphs, a table style with a size, text ending above an empty last line.
looks-v1.docx     : a paragraph per direct look a style, a clearing or a size step meets (how much of the text it covers, links, notes, fields).
objects-v1.docx   : what counts no text in a selection that is deleted: pictures in the line and anchored, symbols, content controls (locked ones too), a formula,
                    a smart tag, marks inside, across and beside the range (scripts/word-delete-content-probe.ps1 deletes over them in Word).
The -word files beside them are the same saved by Word 16 (the workflow's first step makes them again and uses its own).
"""
import base64, os, re, zipfile, sys

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
      'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" mc:Ignorable="w14 w15"')
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_para = [0x10000000]


def t(text): return f'<w:t xml:space="preserve">{text}</w:t>'
def r(text, props=''): return f'<w:r>{"<w:rPr>" + props + "</w:rPr>" if props else ""}{t(text)}</w:r>'
def p(content, props=''):
    _para[0] += 1
    return f'<w:p w14:paraId="{_para[0]:08X}" w14:textId="77777777" w:rsidR="00A10001" w:rsidRDefault="00A10001">{"<w:pPr>" + props + "</w:pPr>" if props else ""}{content}</w:p>'


BIG = '<w:b/><w:bCs/><w:color w:val="1F4E79"/><w:sz w:val="40"/><w:szCs w:val="40"/>'
HEB = '<w:rtl/>'
TEXTBOX = ('<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
           '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>3200400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>38100</wp:posOffset></wp:positionV>'
           '<wp:extent cx="1828800" cy="457200"/><wp:effectExtent l="0" t="0" r="19050" b="19050"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="7" name="Text Box 7"/><wp:cNvGraphicFramePr/>'
           '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
           '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>boxed words</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
           '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>'
           '<mc:Fallback><w:pict><v:shape id="box7" type="#_x0000_t202" style="position:absolute;margin-left:252pt;margin-top:3pt;width:144pt;height:36pt;z-index:251659264" fillcolor="white" strokeweight=".5pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>boxed words</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>')


def cell(text, width, props='', pprops=''): return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{props}</w:tcPr>{p(r(text) if text else "", pprops)}</w:tc>'


TABLE = ('<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>'
         '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
         f'<w:tr>{cell("cell one wide", 6000, chr(60) + "w:gridSpan w:val=" + chr(34) + "2" + chr(34) + "/>")}{cell("cell two", 3000)}</w:tr>'
         f'<w:tr>{cell("cell three", 3000, "<w:vMerge w:val=" + chr(34) + "restart" + chr(34) + "/>")}{cell("cell four", 3000)}{cell("cell five", 3000)}</w:tr>'
         f'<w:tr>{cell("", 3000, "<w:vMerge/>")}{cell("cell six", 3000)}{cell("cell seven", 3000)}</w:tr></w:tbl>')
SIMPLE_TABLE = ('<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>'
         '<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>'
         f'<w:tr>{cell("grid one", 4500)}{cell("grid two", 4500)}</w:tr><w:tr>{cell("grid three", 4500)}{cell("grid four", 4500)}</w:tr></w:tbl>')
FIELD = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
         '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/>'


def mixed_body():
    return ''.join([
        p(r('First heading words'), '<w:pStyle w:val="Heading1"/>'),
        p(r('plain alpha ') + r('bravo', '<w:b/><w:bCs/>') + r(' charlie delta'), ''),
        p(r('keeps look ') + r('styled strong', '<w:rStyle w:val="Strong"/>') + r(' glow', '<w:sz w:val="28"/><w14:glow w14:rad="63500"><w14:srgbClr w14:val="FF0000"/></w14:glow>') + r(' tail', '<w:lang w:val="fr-FR"/>'),
          '<w:keepNext/><w:tabs><w:tab w:val="left" w:pos="2880"/></w:tabs><w:spacing w:before="120" w:after="240"/><w:ind w:left="360"/><w:jc w:val="both"/>'),
        p(r('שלום לכל ', HEB) + r('תלמיד', '<w:b/><w:bCs/><w:sz w:val="24"/><w:szCs w:val="32"/>' + HEB) + r(' חדש היום', HEB), '<w:bidi/><w:rPr><w:rtl/></w:rPr>'),
        p(r('tracked before ') + f'<w:ins w:id="101" w:author="Reader" w:date="2026-01-02T03:04:00Z">{r("inserted words")}</w:ins>' + r(' tracked after')),
        p('<w:commentRangeStart w:id="0"/>' + r('commented words') + '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' + r(' beside comment')),
        p('<w:bookmarkStart w:id="1" w:name="Spanning"/>' + r('bookmark opens here')),
        p(r('bookmark closes') + '<w:bookmarkEnd w:id="1"/>' + r(' then goes on')),
        p(r('control before ') + f'<w:sdt><w:sdtPr><w:alias w:val="Name"/><w:tag w:val="name"/><w:id w:val="445566"/><w:text/></w:sdtPr><w:sdtContent>{r("held value")}</w:sdtContent></w:sdt>' + r(' control after')),
        p(r('math before ') + '<m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>' + r(' math after')),
        p(TEXTBOX + r('anchor paragraph words')),
        p(r('noted words') + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>' + r(' after note')),
        p(r('list first'), '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
        p(r('list second'), '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
        p(r('big mark words', BIG), f'<w:rPr>{BIG}</w:rPr>'),
        p('', f'<w:rPr>{BIG}</w:rPr>'),
        p(r('after the empty one')),
        p('', ''),
        p(r('page field ') + FIELD + r(' field after')),
        p(r('tab') + '<w:r><w:tab/></w:r>' + r('stops and') + '<w:r><w:br/></w:r>' + r('line break')),
        TABLE,
        p(r('between tables')),
        SIMPLE_TABLE,
        p(r('section ends here'), f'<w:sectPr><w:headerReference w:type="default" r:id="rId20"/>{PAGE}</w:sectPr>'),
        p(r('second section words')),
        p(r('zulu line')), p(r('mike line')), p(r('echo line')),
        p(r('very last words')),
        f'<w:sectPr>{PAGE}</w:sectPr>',
    ])


STYLES = (f'<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="he-IL"/></w:rPr></w:rPrDefault>'
          '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="0"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:color w:val="2E74B5"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
          '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
          '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
          '<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
          '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:uiPriority w:val="22"/><w:qFormat/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>'
          '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>'
          '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>'
          '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
          '<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/></w:style>'
          '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>'
          '</w:styles>')


def marks_body():
    red = '<w:color w:val="C00000"/>'
    return ''.join([
        p(r('unlike its mark'), f'<w:rPr>{BIG}</w:rPr>'),
        p(r('plain line one')),
        p(r('centered first words'), '<w:spacing w:before="200"/><w:jc w:val="center"/>'),
        p(r('indented second words'), '<w:ind w:left="720"/>'),
        p('', '<w:jc w:val="right"/>'),
        p('', '<w:ind w:left="360"/>'),
        p(r('after two empties')),
        p(r('titled words here'), '<w:pStyle w:val="TitleA"/><w:spacing w:before="600"/>'),
        p(r('body styled words'), '<w:pStyle w:val="BodyA"/>'),
        p(r('red start', red) + r(' then plain')),
        p(r('plain then ') + r('red end', red)),
        p(r('mostly bold words ', '<w:b/><w:bCs/>') + r('few'), '<w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/><w:jc w:val="center"/>'),
        p(r('גדול מאוד', '<w:sz w:val="28"/>' + HEB), '<w:bidi/><w:ind w:left="500"/><w:jc w:val="center"/>'),
        p(r('list alone'), '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:ind w:left="2000"/>'),
        p(r('last of marks')),
        f'<w:sectPr>{PAGE}</w:sectPr>',
    ])


B, RED, BLUE = '<w:b/><w:bCs/>', '<w:color w:val="C00000"/>', '<w:color w:val="0070C0"/>'


def filler(tag, length): return (tag + ' ' + 'abcd ' * length)[:length - 1] + 'z'      # so many characters, unique from its tag


# paragraphs a style is put on: name -> (content, properties). Looks over a known share of the text, on what Word may count or keep.
LOOKS = {
    'share49': (r(filler('share49', 49), B) + r('n' * 51), ''),
    'share50': (r(filler('share50', 50), B) + r('n' * 50), ''),
    'share51': (r(filler('share51', 51), B) + r('n' * 49), ''),
    'manyruns': (r('manyruns ') + ''.join(r('bold ', B) + r('pl', '<w:i/><w:iCs/>') for _ in range(6)) + r('n' * 40), ''),
    'fewruns': (r(filler('fewruns', 60), B) + ''.join(r('nn', look) for look in ('', '<w:i/>', '', '<w:u w:val="single"/>', '')), ''),
    'twocolors': (r(filler('twocolors', 40), RED) + r('m' * 40, BLUE) + r('n' * 20), ''),
    'crossing': (r(filler('crossing', 20), B) + r('m' * 40, B + '<w:i/><w:iCs/>') + r('n' * 20, '<w:i/><w:iCs/>') + r('o' * 20), ''),
    'partred': (r(filler('partred', 30), B + RED) + r('m' * 40, B) + r('n' * 30), ''),
    'sizeonly': (r(filler('sizeonly', 60), '<w:sz w:val="28"/>') + r('n' * 40), ''),
    'spaced': (r('spaced') + r(' ' * 30, B) + r('n' * 10), ''),
    'strongall': (r(filler('strongall', 60), '<w:rStyle w:val="Strong"/>'), ''),
    'strongpart': (r(filler('strongpart', 60), '<w:rStyle w:val="Strong"/>') + r('n' * 40), ''),
    'strongred': (r(filler('strongred', 60), '<w:rStyle w:val="Strong"/>' + RED), ''),
    'emphasized': (r(filler('emphasized', 60), B + '<w:i/><w:iCs/>' + RED + '<w:u w:val="single"/><w:highlight w:val="yellow"/>'), ''),
    'effects': (r(filler('effects', 60), '<w:strike/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:vertAlign w:val="superscript"/><w14:glow w14:rad="63500"><w14:srgbClr w14:val="FF0000"/></w14:glow>'), ''),
    'boldoff': (r(filler('boldoff', 60), '<w:b w:val="0"/><w:bCs w:val="0"/>'), ''),
    'french': (r(filler('french', 60), '<w:lang w:val="fr-FR"/>'), ''),
    'fonts': (r(filler('fonts', 60), '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:spacing w:val="20"/>'), ''),
    'hebrewbold': (r('עבריתא מודגש כאן', B + '<w:szCs w:val="32"/>' + HEB), '<w:bidi/>'),
    'linked': ('<w:hyperlink w:anchor="here">' + r(filler('linked', 60), '<w:rStyle w:val="Hyperlink"/>') + '</w:hyperlink>', ''),
    'bluelink': ('<w:hyperlink w:anchor="here">' + r(filler('bluelink', 60), '<w:color w:val="0000FF"/><w:u w:val="single"/>') + '</w:hyperlink>', ''),
    'linkpart': (r('linkpart ', B) + '<w:hyperlink w:anchor="here">' + r('m' * 30) + '</w:hyperlink>' + r('n' * 20, B), ''),
    'notedbold': (r(filler('notedbold', 40), B) + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>', ''),
    'notedraw': (r(filler('notedraw', 40), B) + '<w:r><w:rPr><w:b/><w:bCs/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="3"/></w:r>', ''),
    'insertedpart': (r('insertedpart ', B) + f'<w:ins w:id="101" w:author="Reader" w:date="2026-01-02T03:04:00Z">{r("m" * 30)}</w:ins>' + r('n' * 9, B), ''),
    'fieldbold': (r('fieldbold ', B) + FIELD.replace('<w:r>', f'<w:r><w:rPr>{B}</w:rPr>') + r(' tail', B), ''),
    'markonly': (r('markonly words'), f'<w:rPr>{BIG}</w:rPr>'),
    'markpart': (r('markpart', B) + r(' words and more'), f'<w:rPr>{BIG}</w:rPr>'),
    'layout': (r('layout words'), '<w:keepNext/><w:keepLines/><w:pageBreakBefore/><w:widowControl w:val="0"/><w:suppressLineNumbers/><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>'
               '<w:tabs><w:tab w:val="left" w:pos="2880"/></w:tabs><w:suppressAutoHyphens/><w:spacing w:before="100" w:line="360" w:lineRule="auto"/><w:ind w:left="700" w:right="300"/><w:contextualSpacing/><w:jc w:val="center"/><w:outlineLvl w:val="4"/>'),
    'framed': (r('framed words'), '<w:framePr w:w="2000" w:hSpace="180" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:y="1"/><w:jc w:val="center"/>'),
    'hebrewset': (r('סדורבית בעברית', HEB), '<w:bidi/><w:ind w:left="500"/><w:jc w:val="center"/><w:rPr><w:rtl/></w:rPr>'),
    'leftjust': (r('שמאליתא בעברית', HEB), '<w:bidi/><w:jc w:val="right"/>'),
    'indentedpl': (r('indentedpl words'), '<w:ind w:left="700"/>'),
}
def shares(tag, *parts): return ''.join(r(filler(tag, n) if i == 0 else 'mnopq'[i - 1] * n, look) for i, (n, look) in enumerate(parts))


def size(half): return f'<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>'


STRONG = '<w:rStyle w:val="Strong"/>'
# what counts for "most of the paragraph": several values of one property, runs with a character style, the mark, text not counted as the paragraph's own
LOOKS.update({
    'quarrela': (shares('quarrela', (30, RED), (30, BLUE), (40, '')), ''),
    'quarrelb': (shares('quarrelb', (40, ''), (30, RED), (30, BLUE)), ''),
    'quarrelc': (shares('quarrelc', (40, BLUE), (40, RED), (20, '')), ''),
    'quarreld': (shares('quarreld', (20, ''), (40, RED), (40, BLUE)), ''),
    'quarrele': (shares('quarrele', (30, RED), (40, BLUE), (30, '')), ''),
    'quarrelf': (shares('quarrelf', (25, RED), (25, BLUE), (25, RED), (25, '')), ''),
    'quarrelg': (shares('quarrelg', (45, RED), (55, BLUE)), ''),
    'quarrelh': (shares('quarrelh', (55, RED), (45, BLUE)), ''),
    'quarreli': (shares('quarreli', (20, RED), (20, BLUE), (60, '')), ''),
    'quarrelj': (shares('quarrelj', (52, RED), (48, BLUE)), ''),
    'threesizes': (shares('threesizes', (35, size(28)), (33, size(32)), (32, size(36))), ''),
    'sizesplain': (shares('sizesplain', (20, size(28)), (20, size(32)), (20, size(36)), (40, '')), ''),
    'boldonoff': (shares('boldonoff', (40, B), (30, '<w:b w:val="0"/><w:bCs w:val="0"/>'), (30, '')), ''),
    'strongrest': (shares('strongrest', (40, STRONG + RED), (60, RED)), ''),
    'strongmost': (shares('strongmost', (60, STRONG + RED), (40, RED)), ''),
    'markhalf': (shares('markhalf', (50, B), (50, '')), f'<w:rPr>{B}</w:rPr>'),
    'markmost': (shares('markmost', (60, B), (40, '')), f'<w:rPr>{BIG}</w:rPr>'),
    'linkbold': (r(filler('linkbold', 40)) + '<w:hyperlink w:anchor="here">' + r('m' * 60, B) + '</w:hyperlink>', ''),
    'linkadds': (r(filler('linkadds', 30), B) + '<w:hyperlink w:anchor="here">' + r('m' * 30, B) + '</w:hyperlink>' + r('n' * 40), ''),
    'insbold': (r(filler('insbold', 40)) + f'<w:ins w:id="102" w:author="Reader" w:date="2026-01-02T03:04:00Z">{r("m" * 60, B)}</w:ins>', ''),
    'delbold': (r(filler('delbold', 40)) + f'<w:del w:id="103" w:author="Reader" w:date="2026-01-02T03:04:00Z"><w:r><w:rPr>{B}</w:rPr><w:delText>{"m" * 60}</w:delText></w:r></w:del>', ''),
    'sdtbold': (r(filler('sdtbold', 40)) + f'<w:sdt><w:sdtPr><w:id w:val="445588"/></w:sdtPr><w:sdtContent>{r("m" * 60, B)}</w:sdtContent></w:sdt>', ''),
    'codebold': (r(filler('codebold', 10), B) + FIELD.replace('<w:r>', f'<w:r><w:rPr>{B}</w:rPr>') + r(' plaintail'), ''),
    'capsall': (shares('capsall', (60, '<w:caps/>'), (40, '')), ''),
    'smallcaps': (shares('smallcaps', (60, '<w:smallCaps/><w:kern w:val="28"/><w:w w:val="150"/><w:position w:val="6"/>'), (40, '')), ''),
    'outlined': (shares('outlined', (60, '<w:dstrike/><w:outline/><w:shadow/>'), (40, '')), ''),
    'embossed': (shares('embossed', (60, '<w:emboss/><w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:em w:val="dot"/>'), (40, '')), ''),
    'latinfont': (shares('latinfont', (60, '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>'), (40, '')), ''),
    'szcsonly': (r('שיןקטנה' + ' בעברית' * 6, '<w:szCs w:val="32"/><w:bCs/>' + HEB) + r(' מעט', HEB), '<w:bidi/>'),
    'tabbed': ('<w:r><w:rPr>' + B + '</w:rPr><w:t>tabbed</w:t>' + '<w:tab/>' * 6 + '</w:r>' + r('n' * 8), ''),
    'twolines': (r('twolines ', B) + r('mmm') + r('nnnnnnn', B), '<w:jc w:val="center"/>'),
    'othertwo': (r('othertwo plain words') + r(' bold', B), '<w:ind w:left="700"/>'),
    'onewhole': (shares('onewhole', (60, B), (40, '')), '<w:bidi/><w:jc w:val="center"/>'),
    'onepart': (shares('onepart', (60, B), (40, '')), '<w:jc w:val="center"/>'),
    'tiebold': (shares('tiebold', (51, B), (50, '')), ''),
    'tieplain': (shares('tieplain', (50, ''), (51, B)), ''),
})
NOTE3 = f'<w:footnote w:id="3"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>{r(" plain note", "<w:sz w:val=" + chr(34) + "20" + chr(34) + "/>")}</w:p></w:footnote></w:footnotes>'


def looks_body(): return ''.join(p(*look) for look in LOOKS.values()) + p(r('last of looks')) + f'<w:sectPr>{PAGE}</w:sectPr>'


BY = 'w:author="Reader" w:date="2026-01-02T03:04:00Z"'


def link(text): return f'<w:hyperlink w:anchor="here">{r(text)}</w:hyperlink>'


def edges_body():
    h, center = '<w:pStyle w:val="Heading1"/>', '<w:jc w:val="center"/>'
    def changed(old): return f'<w:pPrChange w:id="201" {BY}><w:pPr>{old}</w:pPr></w:pPrChange>'
    note = '<w:r><w:rPr>%s</w:rPr><w:footnoteReference w:id="%d"/></w:r>'
    cells = [p(r('cellplain')), p(r('celllink ') + link('cell target')), p(r('cellgrow'))]
    table = SIMPLE_TABLE[:SIMPLE_TABLE.index('<w:tr>')].replace('<w:gridCol w:w="4500"/>' * 2, '<w:gridCol w:w="3000"/>' * 3)
    return ''.join([
        p(r('inserted heading'), f'{h}<w:rPr><w:ins w:id="202" {BY}/></w:rPr>'),
        p(r('deleted heading'), f'{h}<w:rPr><w:del w:id="203" {BY}/></w:rPr>'),
        p(r('changed heading'), h + center + changed('<w:pStyle w:val="Normal"/>')),
        p(r('recolored heading', RED), f'{h}<w:rPr>{RED}<w:rPrChange w:id="204" {BY}><w:rPr/></w:rPrChange></w:rPr>'),
        p(r('changed plain words'), center + changed('')),
        p(r('inserted plain words'), f'<w:rPr><w:ins w:id="205" {BY}/></w:rPr>'),
        p(r('see linktail ') + link('target words')),
        p(link('first target') + r(' linkhead rest')),
        p(r('linkmid ') + link('middle target') + r(' linkmidend')),
        p(r('see instail ') + f'<w:ins w:id="206" {BY}>{r("added")}</w:ins>'),
        p(r('see sdttail ') + f'<w:sdt><w:sdtPr><w:id w:val="445577"/><w:text/></w:sdtPr><w:sdtContent>{r("held")}</w:sdtContent></w:sdt>'),
        p(r('notetail') + note % ('<w:rStyle w:val="FootnoteReference"/>', 2)),
        p(r('before lone marks')),
        p(note % ('<w:vertAlign w:val="superscript"/>', 3)),
        p(r('after lone marks')),
        p(r('before empty heading')),
        p('', h),
        f'{table}<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{c}</w:tc>' for c in cells) + '</w:tr></w:tbl>',
        p(r('last words of edges')),
        p('', '<w:jc w:val="right"/>'),
        f'<w:sectPr>{PAGE}</w:sectPr>',
    ])


def links_body():
    """Links in text that is styled, formatted, cleared and aligned; a note holding one."""
    def styled(text, look=''): return '<w:hyperlink w:anchor="here">' + r(text, '<w:rStyle w:val="Hyperlink"/>' + look) + '</w:hyperlink>'
    return ''.join([
        p(r('midlink before ') + styled('the held target') + r(' and after')),
        p(r('taillink before ') + styled('the last target')),
        p(styled('the leading target') + r(' headlink after')),
        p(styled('the only target')),
        p(r('heavylink ', B) + styled('strong target', B) + r(' strong rest', B), '<w:jc w:val="center"/>'),
        p(r('splitlink before ') + '<w:hyperlink w:anchor="here">' + r('first half', '<w:rStyle w:val="Hyperlink"/>') + r(' second half', '<w:rStyle w:val="Hyperlink"/><w:i/><w:iCs/>') + '</w:hyperlink>' + r(' done')),
        p(r('noted link words') + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r>'),
        p(r('last of links')),
        f'<w:sectPr>{PAGE}</w:sectPr>',
    ])


def bold_body():
    """A style that is itself bold: on and off it, with text bold directly, in part and whole, Latin alone (w:b) and with w:bCs."""
    heavy, off = '<w:pStyle w:val="HeavyA"/>', '<w:b w:val="0"/><w:bCs w:val="0"/>'
    b = '<w:b/>'
    return ''.join([
        p(r('heavyplain words here'), heavy), p(r('heavybold words here', B), heavy), p(r('heavylatin words here', b), heavy),
        p(r('heavypart ') + r('some bold words', B), heavy), p(r('heavyoff words here', off), heavy), p(r('heavyoffpart words here ') + r('few', off), heavy),
        p(r('heavymark words here', B), heavy + f'<w:rPr>{B}</w:rPr>'),
        p(r('normalfew words here and more ') + r('bold', B)), p(r('normalbold words here', B)), p(r('normallatin words here', b)), p(r('normalcs words here', '<w:bCs/>')),
        p(r('normalmost bold words ', B) + r('few')), p(r('normaloff words here', off)), p(r('normalmark words here', B), f'<w:rPr>{B}</w:rPr>'),
        p(r('עברית מודגשת כאן', B + HEB), heavy + '<w:rPr><w:rtl/></w:rPr>'), p(r('מודגשת בגוף הטקסט', B + HEB), '<w:rPr><w:rtl/></w:rPr>'),
        p(r('twofirst words', B)), p(r('twosecond ', B) + r('words')), p(r('last of bold')),
        f'<w:sectPr>{PAGE}</w:sectPr>',
    ])


def based_body():      # a paragraph per look a style gives through another one, or the document's defaults
    rows = []
    for tag, style in (('deep', 'DeepA'), ('slant', 'SlantA'), ('none', None)):
        for name, look in (('plain', ''), ('bold', '<w:b/><w:bCs/>'), ('off', '<w:b w:val="0"/><w:bCs w:val="0"/>'), ('italic', '<w:i/><w:iCs/>'),
                           ('upright', '<w:i w:val="0"/><w:iCs w:val="0"/>'), ('caps', '<w:caps/>'), ('nocaps', '<w:caps w:val="0"/>'), ('sized', size(30)), ('small', size(20))):
            rows.append(p(r(tag + name + ' ') + r('all of it but a word', look) if look else r(tag + name + ' words'), f'<w:pStyle w:val="{style}"/>' if style else ''))
    return ''.join(rows) + p(r('last of based')) + f'<w:sectPr>{PAGE}</w:sectPr>'


def tables_body():
    q = chr(34)
    uneven = SIMPLE_TABLE[:SIMPLE_TABLE.index('<w:tblGrid>')]
    share = lambda text: f'<w:tc><w:tcPr><w:tcW w:w="1667" w:type="pct"/></w:tcPr>{p(r(text))}</w:tc>'
    return ''.join([
        p(r('headed words here'), f'<w:pStyle w:val={q}Heading1{q}/>'), p(r('centred words here'), '<w:jc w:val="center"/>'),
        p(r('indented words here'), '<w:spacing w:before="120" w:after="200"/><w:ind w:left="720" w:firstLine="200"/>'),
        p(r('turned words here'), '<w:bidi/>'), p(r('heavy words here', '<w:b/><w:bCs/>'), '<w:rPr><w:b/><w:bCs/></w:rPr>'),
        uneven + '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid>'
        f'<w:tr>{cell("uneven one", 2000)}{cell("uneven two", 3000)}{cell("uneven three", 4000)}</w:tr>'
        f'<w:tr>{cell("spanned cell", 5000, "<w:gridSpan w:val=" + q + "2" + q + "/>")}{cell("uneven last", 4000)}</w:tr></w:tbl>',
        p(r('between the tables')),
        uneven.replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="5000" w:type="pct"/>') + '<w:tblGrid><w:gridCol w:w="3116"/><w:gridCol w:w="3117"/><w:gridCol w:w="3117"/></w:tblGrid>'
        f'<w:tr>{share("share one")}{share("share two")}{share("share three")}</w:tr></w:tbl>',
        p(r('last of tables')), f'<w:sectPr>{PAGE}</w:sectPr>'])

def places_body():
    """places a table or a text is put at: right indent, a list item, a page break before; letters of both directions"""
    q = chr(34)
    return ''.join([
        p(r('opening of places')),
        p(r('narrowed words here'), f'<w:ind w:left={q}400{q} w:right={q}900{q}/>'),
        p(r('listed words here'), f'<w:pStyle w:val={q}ListParagraph{q}/><w:numPr><w:ilvl w:val={q}0{q}/><w:numId w:val={q}1{q}/></w:numPr>'),
        p(r('latin words here')), p(r('שלום לכל הלומדים', HEB), '<w:bidi/><w:rPr><w:rtl/></w:rPr>'),
        p(r('paged words here'), '<w:pageBreakBefore/>'),
        p(r('last of places')), f'<w:sectPr>{PAGE}</w:sectPr>'])

def cells_body():
    def held(*paragraphs, width=4500): return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{"".join(paragraphs)}</w:tc>'
    table = SIMPLE_TABLE[:SIMPLE_TABLE.index('<w:tr>')]
    return ''.join([
        p(r('before cells')),
        f'{table}<w:tr>{held(p(r("celltwo first")), p(r("celltwo second")))}{held(p(r("other cell words")))}</w:tr>'
        f'<w:tr>{held(p(r("lower cell words")))}{held(p(r("headed cell words"), "<w:pStyle w:val=" + chr(34) + "Heading1" + chr(34) + "/>"))}</w:tr></w:tbl>',
        p(r('between cells')),
        table.replace('TableGrid', 'SizedTable') + f'<w:tr>{held(p(r("sized cell words")))}{held(p(r("small sized words", "<w:sz w:val=" + chr(34) + "18" + chr(34) + "/>")))}</w:tr></w:tbl>',
        p(r('drag start words')),
        p(r('final words here')),
        p('', f'<w:jc w:val="right"/><w:rPr>{RED}</w:rPr>'),
        f'<w:sectPr>{PAGE}</w:sectPr>',
    ])


def ends_body():
    def held(*paragraphs): return f'<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>{"".join(paragraphs)}</w:tc>'
    table = SIMPLE_TABLE[:SIMPLE_TABLE.index('<w:tr>')]
    center, look = '<w:jc w:val="center"/>', B + '<w:sz w:val="40"/><w:szCs w:val="40"/>'
    return ''.join([
        p(r('before the empty line')), p(''), p(r('strong centred words', look), center), p(r('between the two')),
        f'{table}<w:tr>{held(p(r("cellone aa")))}{held(p("", center))}</w:tr><w:tr>{held(p(r("cellthree bb")))}{held(p("", center))}</w:tr></w:tbl>',
        p(r('after the first table')),
        f'{table}<w:tr>{held(p(""), p(r("cellstrong words", look), center))}{held(p(r("cellplain words")))}</w:tr></w:tbl>',
        p(r('last of ends')),
        f'<w:sectPr>{PAGE}</w:sectPr>',
    ])


PNG = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGP4z8AARAwQCgAf7gP9i18U1AAAAABJRU5ErkJggg==')


def picture(number, anchored=False):
    graphic = (f'<wp:docPr id="{number}" name="Picture {number}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
               f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="{number}" name="Picture {number}"/><pic:cNvPicPr/></pic:nvPicPr>'
               '<pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="180000"/></a:xfrm>'
               '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>')
    if not anchored:
        return f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="360000" cy="180000"/>{graphic}</wp:inline></w:drawing></w:r>'
    return ('<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="%d" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
            '<wp:positionH relativeFrom="column"><wp:posOffset>4000000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
            '<wp:extent cx="360000" cy="180000"/><wp:wrapNone/>%s</wp:anchor></w:drawing></w:r>') % (251660000 + number, graphic)


def objects_body():
    """Each paragraph's words begin with its own tag; a fence stands between."""
    def held(number, text, more=''): return f'<w:sdt><w:sdtPr><w:id w:val="{number}"/>{more}</w:sdtPr><w:sdtContent>{r(text)}</w:sdtContent></w:sdt>'
    def mark(number, name, content): return f'<w:bookmarkStart w:id="{number}" w:name="{name}"/>{content}<w:bookmarkEnd w:id="{number}"/>'
    lines = [
        p(r('pica one') + picture(11) + r(' pica two')),
        p(r('flob one') + picture(12, True) + r(' flob two')),
        p(picture(13, True) + r('lead one lead two')),
        p(r('trail one trail two') + picture(14, True)),
        p(picture(15)),
        p(picture(16, True)),
        p(r('symb one') + '<w:r><w:sym w:font="Wingdings" w:char="F04A"/></w:r>' + r(' symb two') + '<w:r><w:noBreakHyphen/></w:r>' + r(' symb three') + '<w:r><w:softHyphen/></w:r>' + r(' symb four')
          + '<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>' + r(' symb five')),
        p(r('ctla one ') + held(5001, 'ctla held') + r(' ctla two')),
        p(r('ctlb one ') + held(5002, 'ctlb held', '<w:lock w:val="sdtLocked"/>') + r(' ctlb two')),
        p(r('ctlc one ') + held(5003, 'ctlc held', '<w:lock w:val="sdtContentLocked"/>') + r(' ctlc two')),
        p(r('mrka one ') + mark(21, 'Exact', r('mrka held')) + r(' mrka two')),
        p(r('mrkb o') + mark(22, 'Point', '') + r('ne mrkb two')),
        p(r('mrkc one ') + mark(23, '_Ref445566', r('mrkc held')) + r(' mrkc two')),
        p(mark(24, '_Toc445577', r('mrkd one mrkd two'))),
        p(r('span one ') + '<w:bookmarkStart w:id="25" w:name="Cross"/>' + r('span held')),
        p(r('spam held') + '<w:bookmarkEnd w:id="25"/>' + r(' spam two')),
        p(r('math one ') + '<m:oMath><m:r><m:t>x+2</m:t></m:r></m:oMath>' + r(' math two')),
        p(r('smart one ') + f'<w:smartTag w:uri="urn:sample" w:element="place">{r("smart held")}</w:smartTag>' + r(' smart two')),
        p(r('bidi one ') + f'<w:bdo w:val="rtl">{r("bidi held")}</w:bdo>' + r(' bidi two')),
        p(r('perm one ') + '<w:permStart w:id="31" w:edGrp="everyone"/>' + r('perm held') + '<w:permEnd w:id="31"/>' + r(' perm two')),
        p(TEXTBOX + r('boxa one boxa two')),
        f'<w:sdt><w:sdtPr><w:id w:val="5004"/></w:sdtPr><w:sdtContent>{p(r("blka one"))}{p(r("blka two"))}</w:sdtContent></w:sdt>',
    ]
    return ''.join(p(r(f'fence{i:02d} here')) + line for i, line in enumerate(lines)) + p(r('fence99 here')) + p(r('last of objects')) + f'<w:sectPr>{PAGE}</w:sectPr>'


def levels():
    out = ''
    for level in range(9):
        fmt = ('decimal', 'lowerLetter', 'lowerRoman')[level % 3]
        out += (f'<w:lvl w:ilvl="{level}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="%{level + 1}."/><w:lvlJc w:val="left"/>'
                f'<w:pPr><w:ind w:left="{720 * (level + 1)}" w:hanging="360"/></w:pPr></w:lvl>')
    return out


NUMBERING = (f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0"><w:nsid w:val="1A2B3C4D"/><w:multiLevelType w:val="hybridMultilevel"/><w:tmpl w:val="5E6F7A8B"/>{levels()}</w:abstractNum>'
             '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')
FOOTNOTES = (f'<w:footnotes {NS}><w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
             f'<w:footnote w:id="2"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>{r(" the held ")}{r("note", "<w:i/><w:iCs/>")}{r(" text")}</w:p></w:footnote></w:footnotes>')
COMMENTS = f'<w:comments {NS}><w:comment w:id="0" w:author="Reader" w:date="2026-01-02T03:04:00Z" w:initials="R"><w:p>{r("a remark")}</w:p></w:comment></w:comments>'
HEADER = f'<w:hdr {NS}><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>{r("header words")}</w:p></w:hdr>'
SETTINGS = (f'<w:settings {NS}><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>'
            '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/><w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
            '<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/><w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
            '<w:compatSetting w:name="differentiateMultirowTableHeaders" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat><w:themeFontLang w:val="en-US" w:bidi="he-IL"/><w:decimalSymbol w:val="."/><w:listSeparator w:val=","/></w:settings>')

REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'


def package(name, document, parts):
    """parts: name -> (xml, content type or None, relationship type or None, relationship id)"""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), name)
    overrides = ''.join(f'<Override PartName="/{part}" ContentType="{kind}"/>' for part, (_, kind, _, _) in parts.items() if kind)
    relationships = ''.join(f'<Relationship Id="{rid}" Type="{REL}{kind}" Target="{part[5:] if part.startswith("word/") else "../" + part}"/>' for part, (_, _, kind, rid) in parts.items() if kind)
    entries = [('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
                f'<Override PartName="/word/document.xml" ContentType="{CT}document.main+xml"/>{overrides}</Types>'),
               ('_rels/.rels', f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}officeDocument" Target="word/document.xml"/></Relationships>'),
               ('word/document.xml', document),
               ('word/_rels/document.xml.rels', f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>')]
    entries += [(part, xml) for part, (xml, _, _, _) in parts.items()]
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for entry, xml in entries:
            z.writestr(zipfile.ZipInfo(entry, (1980, 1, 1, 0, 0, 0)), xml if isinstance(xml, bytes) else (HEAD + xml).encode('utf-8'), zipfile.ZIP_DEFLATED)


package('mixed-v1.docx', f'<w:document {NS}><w:body>{mixed_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES, CT + 'styles+xml', 'styles', 'rId1'),
    'word/numbering.xml': (NUMBERING, CT + 'numbering+xml', 'numbering', 'rId2'),
    'word/footnotes.xml': (FOOTNOTES, CT + 'footnotes+xml', 'footnotes', 'rId3'),
    'word/comments.xml': (COMMENTS, CT + 'comments+xml', 'comments', 'rId4'),
    'word/settings.xml': (SETTINGS, CT + 'settings+xml', 'settings', 'rId5'),
    'word/header1.xml': (HEADER, CT + 'header+xml', 'header', 'rId20'),
    'customXml/item1.xml': ('<data xmlns="urn:sample:data"><name>held</name></data>', None, 'customXml', 'rId6'),
})
_para[0] = 0x50000000
package('edges-v1.docx', f'<w:document {NS}><w:body>{edges_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES, CT + 'styles+xml', 'styles', 'rId1'),
    'word/footnotes.xml': (FOOTNOTES.replace('</w:footnotes>', NOTE3), CT + 'footnotes+xml', 'footnotes', 'rId3'),
    'word/settings.xml': (SETTINGS, CT + 'settings+xml', 'settings', 'rId5'),
})
_para[0] = 0x60000000
package('cells-v1.docx', f'<w:document {NS}><w:body>{cells_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES.replace('</w:styles>', '<w:style w:type="table" w:customStyle="1" w:styleId="SizedTable"><w:name w:val="Sized Table"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="99"/><w:rPr><w:sz w:val="28"/><w:szCs w:val="32"/></w:rPr></w:style></w:styles>'), CT + 'styles+xml', 'styles', 'rId1'),
    'word/settings.xml': (SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', ''), CT + 'settings+xml', 'settings', 'rId5'),
})
_para[0] = 0x71000000
package('ends-v1.docx', f'<w:document {NS}><w:body>{ends_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES, CT + 'styles+xml', 'styles', 'rId1'),
    'word/settings.xml': (SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', ''), CT + 'settings+xml', 'settings', 'rId5'),
})
_para[0] = 0x72000000
package('links-v1.docx', f'<w:document {NS}><w:body>{links_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES.replace('</w:styles>', '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style></w:styles>'), CT + 'styles+xml', 'styles', 'rId1'),
    'word/footnotes.xml': (FOOTNOTES.replace(r(" text"), r(" beside ") + '<w:hyperlink w:anchor="here">' + r('its target', '<w:rStyle w:val="Hyperlink"/>') + '</w:hyperlink>' + r(' closing')), CT + 'footnotes+xml', 'footnotes', 'rId3'),
    'word/settings.xml': (SETTINGS, CT + 'settings+xml', 'settings', 'rId5'),
})
_para[0] = 0x70000000
package('bold-v1.docx', f'<w:document {NS}><w:body>{bold_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES.replace('</w:styles>', '<w:style w:type="paragraph" w:customStyle="1" w:styleId="HeavyA"><w:name w:val="Heavy A"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:b/><w:bCs/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style></w:styles>'), CT + 'styles+xml', 'styles', 'rId1'),
    'word/settings.xml': (SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', ''), CT + 'settings+xml', 'settings', 'rId5'),
})
BASED = ('<w:style w:type="paragraph" w:customStyle="1" w:styleId="HeavyA"><w:name w:val="Heavy A"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:b/><w:bCs/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style>'
         '<w:style w:type="paragraph" w:customStyle="1" w:styleId="DeepA"><w:name w:val="Deep A"/><w:basedOn w:val="HeavyA"/><w:qFormat/><w:rPr><w:color w:val="7030A0"/></w:rPr></w:style>'
         '<w:style w:type="paragraph" w:customStyle="1" w:styleId="SlantA"><w:name w:val="Slant A"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:i/><w:iCs/><w:caps/></w:rPr></w:style></w:styles>')
for number, name in enumerate(('based-v1.docx', 'defaults-v1.docx')):
    _para[0] = 0x73000000 + number * 0x1000000
    styles = STYLES.replace('</w:styles>', BASED)
    if number: styles = re.sub(r'(<w:rPrDefault><w:rPr>(?:<w:rFonts[^>]*/>)?)', r'\1<w:b/><w:bCs/>', styles, count=1)
    package(name, f'<w:document {NS}><w:body>{based_body()}</w:body></w:document>', {
        'word/styles.xml': (styles, CT + 'styles+xml', 'styles', 'rId1'),
        'word/settings.xml': (SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', ''), CT + 'settings+xml', 'settings', 'rId5'),
    })
for number, name in enumerate(('tables-v1.docx', 'tables14-v1.docx')):
    _para[0] = 0x75000000 + number * 0x1000000
    settings = SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', '')
    if number: settings = re.sub(r'(w:name="compatibilityMode"[^>]*w:val=")15', r'\g<1>14', settings)
    package(name, f'<w:document {NS}><w:body>{tables_body()}</w:body></w:document>', {
        'word/styles.xml': (STYLES, CT + 'styles+xml', 'styles', 'rId1'),
        'word/settings.xml': (settings, CT + 'settings+xml', 'settings', 'rId5'),
    })
_para[0] = 0x77000000
package('places-v1.docx', f'<w:document {NS}><w:body>{places_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES, CT + 'styles+xml', 'styles', 'rId1'),
    'word/numbering.xml': (NUMBERING, CT + 'numbering+xml', 'numbering', 'rId2'),
    'word/settings.xml': (SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', ''), CT + 'settings+xml', 'settings', 'rId5'),
})
_para[0] = 0x40000000
package('looks-v1.docx', f'<w:document {NS}><w:body>{looks_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES.replace('</w:styles>', '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style></w:styles>'), CT + 'styles+xml', 'styles', 'rId1'),
    'word/footnotes.xml': (FOOTNOTES.replace('</w:footnotes>', NOTE3), CT + 'footnotes+xml', 'footnotes', 'rId3'),
    'word/settings.xml': (SETTINGS, CT + 'settings+xml', 'settings', 'rId5'),
})
_para[0] = 0x30000000
package('marks-v1.docx', f'<w:document {NS}><w:body>{marks_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES.replace('</w:styles>', '<w:style w:type="paragraph" w:customStyle="1" w:styleId="TitleA"><w:name w:val="Title A"/><w:basedOn w:val="Normal"/><w:next w:val="BodyA"/><w:qFormat/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr></w:style>'
                                       '<w:style w:type="paragraph" w:customStyle="1" w:styleId="BodyA"><w:name w:val="Body A"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:firstLine="400"/></w:pPr></w:style></w:styles>'), CT + 'styles+xml', 'styles', 'rId1'),
    'word/numbering.xml': (NUMBERING, CT + 'numbering+xml', 'numbering', 'rId2'),
    'word/settings.xml': (SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', ''), CT + 'settings+xml', 'settings', 'rId5'),
})
_para[0] = 0x73000000
package('objects-v1.docx', f'<w:document {NS}><w:body>{objects_body()}</w:body></w:document>', {
    'word/styles.xml': (STYLES, CT + 'styles+xml', 'styles', 'rId1'),
    'word/settings.xml': (SETTINGS.replace('<w:footnotePr><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>', ''), CT + 'settings+xml', 'settings', 'rId5'),
    'word/media/image1.png': (PNG, 'image/png', 'image', 'rId9'),
})
MINIMAL_STYLES = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>'
_para[0] = 0x20000000
package('minimal-v1.docx', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
        + ''.join(f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>' if text else '<w:p/>' for text in ['opening words here', 'middle words here', '', 'closing words here']) + '<w:sectPr/></w:body></w:document>',
        {'word/styles.xml': (MINIMAL_STYLES, CT + 'styles+xml', 'styles', 'rId1')})
