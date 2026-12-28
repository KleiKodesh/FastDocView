#!/usr/bin/env python3
"""Asks LibreOffice what pasted cells do to a table: runs the cases of test-data/cell-selection/libreoffice-pasted-cells.txt through its own Copy and Paste (UNO) and writes its answers there.

  python3 scripts/libreoffice-paste-cells.py <an empty folder for its files>      (needs soffice and python3-uno)
"""
import os, sys
from libreoffice_tables import office, package, paragraph, table

FOLDER = os.path.abspath(sys.argv[1])
CASES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'test-data', 'cell-selection', 'libreoffice-pasted-cells.txt')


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


def select(ask, document, place):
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
            ask.do(document, 'EntireCell')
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


with office(FOLDER) as ask:
    lines = open(CASES, encoding='utf-8').read().split('\n')
    for i, line in enumerate(lines):
        if line.startswith('#') or not line:
            continue
        name, source, copied, target, place = [part.strip() for part in line.split(';')][:5]
        first, second = ask.opened(package(FOLDER, 'source', paragraph('s') + table(source) + paragraph('e'))), ask.opened(package(FOLDER, 'target', paragraph('before') + table(target) + paragraph('after')))
        select(ask, first, copied)
        ask.do(first, 'Copy')
        select(ask, second, place)
        ask.do(second, 'Paste')
        lines[i] = ' ; '.join((name, source, copied, target, place, written(ask.saved(second))))
        print(lines[i], flush=True)
        first.close(True)
        second.close(True)
    open(CASES, 'w', encoding='utf-8', newline='\n').write('\n'.join(lines))
