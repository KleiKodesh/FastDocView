#!/usr/bin/env python3
"""Asks LibreOffice which cells the selecting keys take: runs the cases of test-data/cell-selection/libreoffice-cell-keys.txt (UNO: the keys' own commands) and writes its answers there.

  python3 scripts/libreoffice-cell-keys.py <an empty folder for its files>      (needs soffice and python3-uno)
"""
import os, sys
import xml.etree.ElementTree as tree
from libreoffice_tables import office, package, paragraph, table

FOLDER = os.path.abspath(sys.argv[1])
CASES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'test-data', 'cell-selection', 'libreoffice-cell-keys.txt')
KEYS = {'right': 'CharRightSel', 'left': 'CharLeftSel', 'down': 'LineDownSel', 'up': 'LineUpSel', 'home': 'StartOfLineSel', 'end': 'EndOfLineSel', 'word-right': 'WordRightSel',
        'word-left': 'WordLeftSel', 'all': 'SelectAll'}
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def bold(xml):
    """What the Bold put on the selection took: a paragraph's or a cell's name, with its text when only a part of it is bold."""
    taken = []

    def paragraphs(name, parts):
        runs = [(''.join(one.text or '' for one in run.iter(W + 't')), run.find(f'{W}rPr/{W}b') is not None) for part in parts for run in part.iter(W + 'r')]
        text = ''.join(words for words, is_bold in runs if is_bold)
        if text:
            taken.append(name if all(is_bold for _, is_bold in runs) else f'{name}({text})')

    def rows(name, one):
        for r, row in enumerate(one.findall(W + 'tr')):
            for c, cell in enumerate(row.findall(W + 'tc')):
                own = f'{name}r{r}c{c}'
                paragraphs(own, cell.findall(W + 'p'))
                for inner in cell.findall(W + 'tbl'):
                    rows(own + '>', inner)

    names = iter(('before', 'after'))
    for part in tree.fromstring(xml).find(W + 'body'):
        if part.tag == W + 'p':
            paragraphs(next(names), [part])
        elif part.tag == W + 'tbl':
            rows('', part)
    return ' '.join(taken)


def put(document, place):
    """The caret: a paragraph or a cell (its column by letter; of the inner table with a > before it), + letters from its start."""
    name, _, letters = place.partition('+')
    cursor = document.CurrentController.ViewCursor
    tables = [document.TextTables.getByIndex(i) for i in range(document.TextTables.Count)]
    if name == 'before':
        cursor.gotoStart(False)
    elif name == 'after':
        cursor.gotoEnd(False)
        cursor.gotoStartOfLine(False)
    else:
        cursor.gotoRange(next(one for one in tables if (one.Anchor.TextTable is not None) == name.startswith('>')).getCellByName(name.lstrip('>')).getStart(), False)
    if letters:
        cursor.goRight(int(letters), False)


with office(FOLDER) as ask:
    lines = open(CASES, encoding='utf-8').read().split('\n')
    for i, line in enumerate(lines):
        if line.startswith('#') or not line:
            continue
        name, given, place, keys = [part.strip() for part in line.split(';')][:4]
        document = ask.opened(package(FOLDER, 'keys', paragraph('before') + table(given) + paragraph('after')))
        put(document, place)
        for key in keys.split():
            ask.do(document, KEYS[key])
        ask.do(document, 'Bold')
        lines[i] = ' ; '.join((name, given, place, keys, bold(ask.saved(document))))
        print(lines[i], flush=True)
        document.close(True)
    open(CASES, 'w', encoding='utf-8', newline='\n').write('\n'.join(lines))
