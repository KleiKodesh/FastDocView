# Spaces before and after a paragraph around and past Word's limits: in the body (space-limits.*, space-bounds.rtf), in table cells
# (space-cells.*) and in a header and footnotes (space-stories.docx). Word's own numbers: word-pdf.yml with paragraphInfo, footnoteInfo.
import zipfile
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
def p(text, before=0, after=0, run=''):
    return f'<w:p><w:pPr><w:spacing w:before="{before}" w:after="{after}"/></w:pPr>{run}<w:r><w:t>{text}</w:t></w:r></w:p>'
def save(name, body, parts=(), section=''):
    parts = [('document.xml', 'document.main+xml', f'<w:document {W}><w:body>{body}<w:sectPr>{section}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>'), *parts]
    with zipfile.ZipFile(name, 'w') as z:
        def add(path, text): z.writestr(zipfile.ZipInfo(path, (2026, 1, 1, 0, 0, 0)), HEAD + text, zipfile.ZIP_DEFLATED)
        add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + ''.join(f'<Override PartName="/word/{n}" ContentType="{TYPE}{t}"/>' for n, t, _ in parts) + '</Types>')
        add('_rels/.rels', f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}officeDocument" Target="word/document.xml"/></Relationships>')
        add('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i}" Type="{REL}{n[:-4]}" Target="{n}"/>' for i, (n, _, _) in enumerate(parts) if i) + '</Relationships>')
        for n, _, text in parts: add('word/' + n, text)
def rtf(name, lines):
    with open(name, 'w', newline='') as f: f.write('{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}}\\fs24\n' + '\n'.join(lines) + '\n}')

VALUES = [0, 200, 31680, 31681, 32000, 32767, 32768, 40000, 65535, 65536, 65736, 2147483647, -1, -200, -31680, -32768, -40000]
save('space-limits.docx', ''.join(p(f'space {k} {v}', **{k: v}) for k in ('after', 'before') for v in VALUES) + '<w:p><w:r><w:t>end</w:t></w:r></w:p>')
rtf('space-limits.rtf', [f'\\pard\\plain\\f0\\fs24\\{w}{v} space {k} {v}\\par' for w, k in (('sa', 'after'), ('sb', 'before')) for v in VALUES] + ['\\pard end\\par'])

# where Word's .rtf limit is, and whether a value past it is left out or sets none (after \sa200)
BOUNDS = [31682, 31683, 31690, 31700, 31750, 31800, 31850, 31900, 31950, 31999]
rtf('space-bounds.rtf', [f'\\pard\\plain\\f0\\fs24\\sa{v} after {v}\\par' for v in BOUNDS + [-v for v in [31681] + BOUNDS]]
    + [f'\\pard\\plain\\f0\\fs24{w} {w[1:].replace(chr(92), " ")}\\par' for w in ('\\sa200\\sa40000', '\\sa200\\sa-40000', '\\sa200\\sa2147483647', '\\sb200\\sb40000', '\\sb200\\sb-40000')] + ['\\pard end\\par'])

CELLS = [0, 200, -200, 40000, 65535, -31680]
def table(k): return '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' + ''.join(f'<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{p("over")}{p(f"cell {k} {v}", **{k: v})}{p("under")}</w:tc></w:tr>' for v in CELLS) + '</w:tbl>'
save('space-cells.docx', p('start') + table('after') + p('between') + table('before') + p('end'))
rtf('space-cells.rtf', ['\\pard start\\par'] + [f'\\trowd\\cellx4000\\pard\\intbl\\plain\\f0\\fs24 over\\par\\pard\\intbl\\{w}{v} cell {k} {v}\\par\\pard\\intbl under\\cell\\row' for w, k in (('sa', 'after'), ('sb', 'before')) for v in CELLS] + ['\\pard end\\par'])

def note(i): return f'<w:r><w:footnoteReference w:id="{i}"/></w:r>'
notes = f'<w:footnotes {W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' + ''.join(f'<w:footnote w:id="{i}">{p(f"note after {v}", after=v, run="<w:r><w:footnoteRef/></w:r>")}</w:footnote>' for i, v in enumerate((200, -200, 0), 1)) + '</w:footnotes>'
save('space-stories.docx', p('body one', run=note(1)) + p('body two', run=note(2)) + p('body three', run=note(3)),
     [('header.xml', 'header+xml', f'<w:hdr {W}>{p("header after -200", after=-200)}{p("header two")}</w:hdr>'), ('footnotes.xml', 'footnotes+xml', notes)], '<w:headerReference w:type="default" r:id="rId1"/>')

# contextual spacing over a space past the limits, the space inside a box of two bordered paragraphs, and in the middle of a note
STYLES = f'<w:styles {W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Same"><w:name w:val="Same"/><w:basedOn w:val="Normal"/></w:style></w:styles>'
def q(text, extra='', before=0, after=0, run=''): return p(text, before, after, run).replace('<w:pPr>', '<w:pPr>' + extra.split('|')[0]).replace('</w:pPr>', (extra.split('|') + [''])[1] + '</w:pPr>')
BOX = '<w:pBdr>' + ''.join(f'<w:{side} w:val="single" w:sz="8" w:space="4" w:color="auto"/>' for side in ('top', 'left', 'bottom', 'right')) + '</w:pBdr>'
SAME, NEW = '<w:pStyle w:val="Same"/>|<w:contextualSpacing/>', '<w:pageBreakBefore/>'
middle = f'<w:footnotes {W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">{p("note one", after=40000, run="<w:r><w:footnoteRef/></w:r>")}{p("note two")}</w:footnote></w:footnotes>'
save('space-contextual.docx', q('same one', SAME, after=40000) + q('same two', SAME, after=40000) + q('same three', SAME, before=40000, after=40000) + p('below')
     + q('box one', NEW + BOX, after=40000) + q('box two', BOX) + p('below the box')
     + '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + q('cell one', SAME, after=40000) + q('cell two', SAME, after=40000) + p('cell three') + '</w:tc></w:tr></w:tbl>'
     + q('with a note', NEW, run=note(1)) + p('end'),
     [('styles.xml', 'styles+xml', STYLES), ('footnotes.xml', 'footnotes+xml', middle)])
