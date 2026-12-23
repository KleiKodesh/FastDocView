# Writes the sources of the "settings per section" checks (scripts/word-note-sections.ps1 has real Word print and edit them):
#   note-labels-v1.docx        one section per (format, first number), numbering continuous; the last one has 420 notes in hebrew1
#   note-deleted-v1.docx       notes in a tracked deletion and in a tracked insertion
#   note-rules-v1.docx         sections that mix start, restart and bare w:sectPr, settings.xml silent
#   note-settings-only-v1.docx three bare sections, everything in settings.xml
#   note-place-*-v1.docx       endnotes at the section's end said in settings.xml only, in the w:sectPr only, in both
#   note-end-*-v1.docx         endnotes at the section's end: breaks on the same page, two columns, a section without endnotes, more than a page holds
#   note-sections-v1.docx      four sections, two notes of each kind in each: the source of the edits
# Run: python make-note-sections-docx.py
import os, re, zipfile

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
FOLDER = os.path.dirname(os.path.abspath(__file__))


def props(kind, position=None, fmt=None, start=None, restart=None, special=''):
    inner = ''.join(f'<w:{name} w:val="{value}"/>' for name, value in (('pos', position), ('numFmt', fmt), ('numStart', start), ('numRestart', restart)) if value is not None)
    return f'<w:{kind}Pr>{inner}{special}</w:{kind}Pr>' if inner or special else ''


class Document:
    def __init__(self):
        self.body, self.notes = [], {'footnote': [], 'endnote': []}

    def note(self, kind):
        number = len(self.notes[kind]) + 1
        self.notes[kind].append(f'<w:{kind} w:id="{number}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}Ref/></w:r>'
                                f'<w:r><w:t xml:space="preserve"> {kind} {number}</w:t></w:r></w:p></w:{kind}>')
        return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}Reference w:id="{number}"/></w:r>'

    def paragraph(self, text, footnotes=0, endnotes=0, page=False, section=None):
        marks = ''.join(self.note('footnote') for _ in range(footnotes)) + ''.join(self.note('endnote') for _ in range(endnotes))
        properties = f'<w:pPr>{section}</w:pPr>' if section else ''
        page_break = '<w:r><w:br w:type="page"/></w:r>' if page else ''
        self.body.append(f'<w:p>{properties}{page_break}<w:r><w:t>{text}</w:t></w:r>{marks}</w:p>')

    @staticmethod
    def section(inner='', kind='nextPage', columns=1):
        return (f'<w:sectPr>{inner}<w:type w:val="{kind}"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"'
                ' w:header="720" w:footer="720" w:gutter="0"/>' + (f'<w:cols w:num="{columns}" w:space="720"/>' if columns > 1 else '') + '</w:sectPr>')

    def write(self, name, last, settings=None):
        def special(kind):
            return f'<w:{kind} w:id="-1"/><w:{kind} w:id="0"/>'

        def separators(kind):
            return (f'<w:{kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>'
                    f'<w:{kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>')
        foot, end = settings or ({}, {})
        parts = {
            '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                f'<Override PartName="/word/document.xml" ContentType="{CT}document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{CT}settings+xml"/>'
                f'<Override PartName="/word/footnotes.xml" ContentType="{CT}footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="{CT}endnotes+xml"/></Types>',
            '_rels/.rels': f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}officeDocument" Target="word/document.xml"/></Relationships>',
            'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="{REL}settings" Target="settings.xml"/><Relationship Id="rId2" Type="{REL}footnotes" Target="footnotes.xml"/>'
                f'<Relationship Id="rId3" Type="{REL}endnotes" Target="endnotes.xml"/></Relationships>',
            'word/settings.xml': f'<w:settings {W}>{props("footnote", special=special("footnote"), **foot)}{props("endnote", special=special("endnote"), **end)}'
                '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
            'word/document.xml': f'<w:document {W}><w:body>{"".join(self.body)}{last}</w:body></w:document>',
            'word/footnotes.xml': f'<w:footnotes {W}>{separators("footnote")}{"".join(self.notes["footnote"])}</w:footnotes>',
            'word/endnotes.xml': f'<w:endnotes {W}>{separators("endnote")}{"".join(self.notes["endnote"])}</w:endnotes>',
        }
        with zipfile.ZipFile(os.path.join(FOLDER, name), 'w', zipfile.ZIP_DEFLATED) as package:
            for part, text in parts.items():
                package.writestr(zipfile.ZipInfo(part, (2026, 1, 1, 0, 0, 0)), HEAD + text, zipfile.ZIP_DEFLATED)


# labels: (format, first number wanted). Word prints start 1 for a restarting section (scripts/word-note-sections.ps1), so the sections
# are continuous: w:numStart = the number wanted less the notes before
LABELS = [('chicago', 1), ('ordinalText', 3), ('decimalZero', 9), ('numberInDash', 9), ('hebrew1', 14), ('hebrew2', 21), ('lowerLetter', 25), ('arabicAbjad', 28), ('upperRoman', 3999)] \
    + [('hebrew1', s) for s in (29, 99, 199, 269, 297, 303, 343, 390, 399, 499, 783, 1000, 5784, 16381)] + [('hebrew2', s) for s in (66, 89, 390, 399, 500, 783)]
d = Document()
for index, (fmt, first) in enumerate(LABELS):
    start = max(0, first - 3 * index)
    d.paragraph(f'{fmt} {start + 3 * index}', 3, 3, section=Document.section(props('footnote', fmt=fmt, start=start) + props('endnote', fmt=fmt, start=start)))
for block in range(42):
    d.paragraph(f'hebrew1 {block}', 10)
d.write('note-labels-v1.docx', Document.section(props('footnote', fmt='hebrew1', restart='eachSect')))

# rules: every pair of neighbours a restart can stand beside
d = Document()
d.paragraph('bare', 2, 2, section=Document.section())
d.paragraph('each section from 5', 2, 2, section=Document.section(props('footnote', fmt='hebrew1', start=5, restart='eachSect') + props('endnote', fmt='hebrew1', start=5, restart='eachSect')))
d.paragraph('continuous from 3', 2, 2, section=Document.section(props('footnote', start=3) + props('endnote', start=3)))
d.paragraph('each page from 4', 2)
d.paragraph('its second page', 2, page=True, section=Document.section(props('footnote', fmt='hebrew2', start=4, restart='eachPage')))
d.paragraph('bare after each page', 2, 2, section=Document.section())
d.paragraph('continuous break, each page', 2, section=Document.section())
d.paragraph('same page, each page', 2, 1, section=Document.section(props('footnote', restart='eachPage'), 'continuous'))
d.paragraph('same page, each section', 2, 1)
d.write('note-rules-v1.docx', Document.section(props('footnote', fmt='upperRoman', restart='eachSect') + props('endnote', restart='eachSect'), 'continuous'))

d = Document()
for i in range(3):
    d.paragraph(f'bare {i + 1}', 2, 2, section=Document.section() if i < 2 else None)
d.write('note-settings-only-v1.docx', Document.section(), ({'position': 'beneathText', 'fmt': 'hebrew1', 'start': 3, 'restart': 'eachSect'}, {'position': 'sectEnd', 'fmt': 'hebrew1', 'start': 5, 'restart': 'eachSect'}))

for name, in_settings, in_section in (('settings', True, False), ('section', False, True), ('both', True, True)):
    d = Document()
    place = props('endnote', position='sectEnd') if in_section else ''
    for i in range(3):
        d.paragraph(f'section {i + 1}', 1, 2, section=Document.section(place) if i < 2 else None)
    d.write(f'note-place-{name}-v1.docx', Document.section(place), ({}, {'position': 'sectEnd'} if in_settings else {}))

for name, breaks in (('nextpage', 'nextPage'), ('continuous', 'continuous')):
    d = Document()
    d.paragraph('one, first', 1, 2)
    d.paragraph('one, last', 0, 1, section=Document.section())
    d.paragraph('two, no endnotes', 1, section=Document.section(kind=breaks))
    for i in range(6):
        d.paragraph(f'three, in columns {i + 1}', 0, 1)
    d.paragraph('three, last', 1, section=Document.section(kind=breaks, columns=2))
    d.paragraph('four, sixty endnotes', 1, 60)
    d.paragraph('four, last', section=Document.section(kind=breaks))
    d.paragraph('five', 1, 1)
    d.write(f'note-end-{name}-v1.docx', Document.section(kind=breaks), ({}, {'position': 'sectEnd'}))

d = Document()
for i in range(4):
    d.paragraph(f'section {i + 1}', 2, 2)
    if i < 3:
        d.paragraph(f'end {i + 1}', section=Document.section())
d.write('note-sections-v1.docx', Document.section())

# tracked changes: five notes of each kind, the second deleted, the third inserted, the fourth in a deleted table row
d = Document()
revision = 'w:author="Reviewer" w:date="2026-01-01T00:00:00Z"'
for i in range(5):
    d.paragraph(f'paragraph {i + 1}', 1, 1)
for i, name in ((1, 'del'), (2, 'ins')):
    d.body[i] = re.sub(r'(<w:r><w:rPr>.*</w:r>)(?=</w:p>)', rf'<w:{name} w:id="{100 + i}" {revision}>\1</w:{name}>', d.body[i])
d.body[3] = ('<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>'
             '<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>row</w:t></w:r></w:p></w:tc></w:tr>'
             f'<w:tr><w:trPr><w:del w:id="110" {revision}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>{d.body[3]}</w:tc></w:tr></w:tbl>')
d.write('note-deleted-v1.docx', Document.section())
