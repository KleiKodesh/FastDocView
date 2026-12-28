#!/usr/bin/env python3
"""Asks LibreOffice what pasted cells do to a table: runs the cases of test-data/cell-selection/libreoffice-pasted-cells.txt through its own Copy and Paste (UNO) and writes its answers there.

  python3 scripts/libreoffice-paste-cells.py <an empty folder for its files>      (needs soffice and python3-uno)
"""
import os, re, subprocess, sys, time, zipfile
import uno
from com.sun.star.beans import PropertyValue

FOLDER = os.path.abspath(sys.argv[1])
CASES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'test-data', 'cell-selection', 'libreoffice-pasted-cells.txt')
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


def package(name, body):
    path = f'{FOLDER}/{name}.docx'
    with zipfile.ZipFile(path, 'w') as file:
        file.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
        file.writestr('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        file.writestr('word/document.xml', f'<w:document {NAMESPACE}><w:body>{body}<w:sectPr/></w:body></w:document>')
    return path


def value(name, given):
    one = PropertyValue()
    one.Name, one.Value = name, given
    return one


def written(xml):
    """The first table of a saved body in the notation above."""
    import xml.etree.ElementTree as tree
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    def of(table):
        return '/'.join('|'.join(cell(one) for one in row.findall(w + 'tc')) for row in table.findall(w + 'tr'))

    def cell(one):
        given = one.find(w + 'tcPr')
        span, merge, shade = given.find(w + 'gridSpan'), given.find(w + 'vMerge'), given.find(w + 'shd')
        return ((f'[{span.get(w + "val")}]' if span is not None else '') + ('' if merge is None else '[v]' if merge.get(w + 'val') == 'restart' else '[^]')
                + ('[x]' if shade is not None and shade.get(w + 'fill') == 'FF0000' else '')
                + ','.join('{' + of(part) + '}' if part.tag == w + 'tbl' else text(part) for part in one if part.tag in (w + 'p', w + 'tbl')))

    def text(part):
        centred = part.find(f'{w}pPr/{w}jc')
        words = ''.join(one.text or '' for one in part.iter(w + 't'))
        bold = words and part.find(f'{w}r/{w}rPr/{w}b') is not None
        return ('_' if centred is not None and centred.get(w + 'val') == 'center' else '') + ('*' if bold else '') + words

    return of(tree.fromstring(xml).find(w + 'body').find(w + 'tbl'))


office = subprocess.Popen(['soffice', '--headless', '--norestore', f'-env:UserInstallation=file://{FOLDER}/profile', '--accept=pipe,name=pastecells;urp;'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
desktop = None
try:
    resolver = uno.getComponentContext().ServiceManager.createInstance('com.sun.star.bridge.UnoUrlResolver')
    for _ in range(120):
        try:
            context = resolver.resolve('uno:pipe,name=pastecells;urp;StarOffice.ComponentContext')
            break
        except Exception:
            time.sleep(.5)
    desktop = context.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', context)
    dispatcher = context.ServiceManager.createInstanceWithContext('com.sun.star.frame.DispatchHelper', context)

    def do(document, command):
        dispatcher.executeDispatch(document.CurrentController.Frame, '.uno:' + command, '', 0, ())

    def opened(path):
        return desktop.loadComponentFromURL('file://' + path, '_blank', 0, ())

    def saved(document):
        document.storeToURL(f'file://{FOLDER}/saved.docx', (value('FilterName', 'MS Word 2007 XML'),))
        return zipfile.ZipFile(f'{FOLDER}/saved.docx').read('word/document.xml').decode()

    def select(document, place):
        outer = [one for one in (document.TextTables.getByIndex(i) for i in range(document.TextTables.Count)) if one.Anchor.TextTable is None][0]
        cursor = document.CurrentController.ViewCursor
        if place == 'inner':
            inner = [one for one in (document.TextTables.getByIndex(i) for i in range(document.TextTables.Count)) if one.Anchor.TextTable is not None][0]
            cursor.gotoRange(inner.getCellByName('A1').getStart(), False)
            return
        if place == 'after':
            cursor.gotoRange(outer.getCellByName('A1').getStart(), False)      # (a cell's start and end are in the table it begins with)
            for _ in range(20):
                if cursor.TextTable.Name == outer.Name:
                    return
                cursor.goRight(1, False)
            raise RuntimeError('no text after the inner table')
        if ':' in place:
            start, end = place.split(':')
            if start == end:
                cursor.gotoRange(outer.getCellByName(start).getStart(), False)
                do(document, 'EntireCell')
            else:
                cells = outer.createCursorByCellName(start)
                cells.gotoCellByName(end, True)
                document.CurrentController.select(cells)
            return
        how, _, name = place.rpartition(' ')
        cell = outer.getCellByName(name)
        cursor.gotoRange(cell.getEnd() if how in ('end', 'second') else cell.getStart(), False)
        if how == 'text':
            cursor.gotoRange(cell.getEnd(), True)

    lines = open(CASES, encoding='utf-8').read().split('\n')
    for i, line in enumerate(lines):
        if line.startswith('#') or not line:
            continue
        name, source, copied, target, place = [part.strip() for part in line.split(';')][:5]
        first, second = opened(package('source', paragraph('s') + table(source) + paragraph('e'))), opened(package('target', paragraph('before') + table(target) + paragraph('after')))
        select(first, copied)
        do(first, 'Copy')
        select(second, place)
        do(second, 'Paste')
        lines[i] = ' ; '.join((name, source, copied, target, place, written(saved(second))))
        print(lines[i], flush=True)
        first.close(True)
        second.close(True)
    open(CASES, 'w', encoding='utf-8', newline='\n').write('\n'.join(lines))
finally:
    if desktop is not None:
        try:
            desktop.terminate()
        except Exception:
            pass
    office.wait(30)
