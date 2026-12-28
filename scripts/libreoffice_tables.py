"""Tables in the short notation of test-data/cell-selection, and a LibreOffice of our own to ask by UNO: shared by the libreoffice-*-cells.py scripts (needs soffice and python3-uno)."""
import contextlib, re, subprocess, time, zipfile
import uno
from com.sun.star.beans import PropertyValue

NAMESPACE = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
CENTRED, BOLD, SHADED = '<w:jc w:val="center"/>', '<w:b/>', '<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>'


def split(text, mark):
    parts, depth, at = [], 0, 0
    for i, letter in enumerate(text):
        depth += (letter == '{') - (letter == '}')
        if letter == mark and depth == 0:
            parts.append(text[at:i])
            at = i + 1
    return parts + [text[at:]]


def paragraph(text):
    if text.startswith('{'):
        return table(text[1:-1])
    centred, bold = '_' in text, '*' in text
    text = text.strip('_*')
    look = f'<w:rPr>{BOLD}</w:rPr>' if bold else ''
    return f'<w:p><w:pPr>{CENTRED if centred else ""}</w:pPr>' + (f'<w:r>{look}<w:t>{text}</w:t></w:r>' if text else '') + '</w:p>'


def table(text):
    rows = [split(row, '|') for row in split(text, '/')]
    columns = max(sum(2 if '[2]' in cell.split('{')[0] else 1 for cell in row) for row in rows)
    xml = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' + '<w:gridCol w:w="2000"/>' * columns + '</w:tblGrid>'
    for row in rows:
        xml += '<w:tr>'
        for cell in row:
            marks = re.match(r'(\[.\])*', cell).group(0)
            xml += (f'<w:tc><w:tcPr><w:tcW w:w="{4000 if "[2]" in marks else 2000}" w:type="dxa"/>' + ('<w:gridSpan w:val="2"/>' if '[2]' in marks else '')
                    + ('<w:vMerge w:val="restart"/>' if '[v]' in marks else '<w:vMerge/>' if '[^]' in marks else '') + (SHADED if '[x]' in marks else '') + '</w:tcPr>'
                    + ''.join(paragraph(one) for one in split(cell[len(marks):], ',')) + '</w:tc>')
        xml += '</w:tr>'
    return xml + '</w:tbl>'


def package(folder, name, body):
    path = f'{folder}/{name}.docx'
    with zipfile.ZipFile(path, 'w') as file:
        file.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        file.writestr('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        file.writestr('word/document.xml', f'<w:document {NAMESPACE}><w:body>{body}<w:sectPr/></w:body></w:document>')
    return path


def value(name, given):
    one = PropertyValue()
    one.Name, one.Value = name, given
    return one


class Office:
    def __init__(self, folder, context):
        self.folder = folder
        self.desktop = context.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', context)
        self.dispatcher = context.ServiceManager.createInstanceWithContext('com.sun.star.frame.DispatchHelper', context)

    def do(self, document, command):
        self.dispatcher.executeDispatch(document.CurrentController.Frame, '.uno:' + command, '', 0, ())

    def opened(self, path):
        return self.desktop.loadComponentFromURL('file://' + path, '_blank', 0, ())

    def saved(self, document):
        document.storeToURL(f'file://{self.folder}/saved.docx', (value('FilterName', 'MS Word 2007 XML'),))
        return zipfile.ZipFile(f'{self.folder}/saved.docx').read('word/document.xml').decode()


@contextlib.contextmanager
def office(folder):
    """A LibreOffice with a profile of its own in `folder`, closed at the end."""
    program = subprocess.Popen(['soffice', '--headless', '--norestore', f'-env:UserInstallation=file://{folder}/profile', '--accept=pipe,name=askcells;urp;'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    ours = None
    try:
        resolver = uno.getComponentContext().ServiceManager.createInstance('com.sun.star.bridge.UnoUrlResolver')
        for tries in range(120):
            try:
                context = resolver.resolve('uno:pipe,name=askcells;urp;StarOffice.ComponentContext')
                break
            except Exception:
                if tries == 119:
                    raise
                time.sleep(.5)
        ours = Office(folder, context)
        yield ours
    finally:
        if ours is not None:
            try:
                ours.desktop.terminate()
            except Exception:
                pass
        else:
            program.terminate()
        program.wait(30)
