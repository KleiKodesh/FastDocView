#!/usr/bin/env python3
"""Tables whose header row repeats over rows without a letter, and over rows that may not be split and are too high to stand under it, and header rows (almost) as high as a page: writes
header-rows-*-v1.docx here and, with soffice and pdftotext on the path, what soffice puts on each page (libreoffice-header-rows.txt, read by
paged-view/playwright/headerRowPagesCheck.mjs): H where the header row is on it, and the numbered rows that begin on it.
The pages of BY_SOURCE are not that program's (24.2.7 still puts the row under the header rows, its foot cut off) but what LibreOffice's source says since then.
Every line is 18 pt exactly and every row without text has an exact height, so no font decides (cantSplit on all of those: LibreOffice splits no row of an exact height either). A page is 657 pt high.
    python3 make-header-row-fixtures.py [<work folder>]"""
import re, struct, subprocess, sys, zipfile, zlib
from pathlib import Path

HERE = Path(__file__).parent
W = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
     'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

# name: the lines of the header row, and the rows after it: (lines of text (0: none), height in pt (None: its text's), may be split, picture)
CASES = {
    'empty': (1, [(1 if i % 4 == 0 else 0, 30 + i * 11 % 50, False, False) for i in range(1, 200)]),
    'empty-cant-split': (2, [(1 if i % 5 == 0 else 0, 40 + i * 7 % 90, False, False) for i in range(1, 120)]),
    'pictures': (1, [(1 if i % 5 == 0 else 0, 50 + i * 13 % 60, False, i % 5 != 0) for i in range(1, 150)]),
    'too-high': (5, [(34 if i % 20 == 7 else 1, None, i % 20 != 7, False) for i in range(1, 80)]),
    'too-high-twice': (5, [(34 if i % 20 in (7, 8) else 1, None, i % 20 not in (7, 8), False) for i in range(1, 60)]),
    'too-high-first': (5, [(34 if i == 1 else 1, None, i != 1, False) for i in range(1, 80)]),
    'head-too-high': (60, [(1 + i % 7, None, True, False) for i in range(1, 60)]),
    'head-over-page-top': (34, [(1 + i % 7, None, True, False) for i in range(1, 60)]),
    # rows that keep with the next (from the first or the second row on, the last one free), more of them than a page holds: over the header row, without one, and in a table in a cell
    # (one line each: of a row of more, LibreOffice cuts none that keeps, here the browser does. NOTES.md, "Which pages repeat the header rows")
    'kept': (2, [(1, None, True, False, i < 120) for i in range(1, 121)]),
    'kept-without-head': (0, [(1 + i % 3, None, True, False, 1 < i < 70) for i in range(1, 71)]),
    'kept-nested': (2, [(1, None, True, False), [(1 + i % 3, None, True, False, 2 < i < 60) for i in range(2, 61)], (1, None, True, False)]),
    'fits-just': (5, [(31 if i % 20 == 7 else 1, None, i % 20 != 7, False) for i in range(1, 80)]),
}

# tabfrm.cxx at 9360d142. SwTabFrame::Split: a row that may not be split and does not fit under the header rows (RowFitsUnderHeadline) goes to a page without them, and what fits below it too;
# the pages after have them again. The first row such a one: the table goes to a page of its own (no row but the header rows would stay), there the header rows stay alone (bOmitHeadline).
def span(first, last): return ' '.join(map(str, range(first, last + 1)))
BY_SOURCE = {
    'too-high': ['H ' + span(1, 6), span(7, 9), 'H ' + span(10, 26), span(27, 29), 'H ' + span(30, 46), span(47, 49), 'H ' + span(50, 66), span(67, 69), 'H ' + span(70, 79)],
    'too-high-twice': ['H ' + span(1, 6), '7', span(8, 10), 'H ' + span(11, 26), '27', span(28, 30), 'H ' + span(31, 46), '47', span(48, 50), 'H ' + span(51, 59)],
    'too-high-first': ['-', 'H', span(1, 3), 'H ' + span(4, 34), 'H ' + span(35, 65), 'H ' + span(66, 79)],
}


def line(text, keeps=False): return f'<w:p><w:pPr>{"<w:keepNext/>" if keeps else ""}<w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/></w:pPr><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'
EMPTY = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/></w:pPr></w:p>'
def picture(number, points):
    size = f'cx="{12700 * 60}" cy="{12700 * points}"'
    return (f'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent {size}/><wp:docPr id="{number}" name="p{number}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{number}" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
def cell(content): return f'<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{content}</w:tc>'
def row(properties, *cells): return f'<w:tr><w:trPr>{properties}</w:trPr>{"".join(map(cell, cells))}</w:tr>'


def png():
    chunk = lambda kind, data: struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 1, 1, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(b'\0\x80\x80\xff')) + chunk(b'IEND', b'')


def write(name, header, rows):
    table = '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
    body = ''.join(line(f'before {i}') for i in range(5)) + table
    if header:
        body += row('<w:tblHeader/>' if name == 'head-too-high' else '<w:cantSplit/><w:tblHeader/>', ''.join(line('HEAD' if i == 0 else 'more') for i in range(header)), EMPTY)
    def rows_of(rows, number):
        text = ''
        for one in rows:
            if isinstance(one, list):
                text += row('', table + rows_of(one, number) + '</w:tbl>' + EMPTY, EMPTY)
                number += len(one)
                continue
            (lines, height, splits, has_picture), keeps = one[:4], len(one) > 4 and one[4]
            properties = ('' if splits else '<w:cantSplit/>') + (f'<w:trHeight w:val="{height * 20}" w:hRule="exact"/>' if height else '')
            text += row(properties, ''.join(line(f'row{number}' if i == 0 else 'more', keeps) for i in range(lines)) or EMPTY, picture(number, height - 20) if has_picture else EMPTY)
            number += 1
        return text
    body += rows_of(rows, 1)
    body += '</w:tbl>' + ''.join(line(f'after {i}') for i in range(5))
    body += '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1260" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    parts = {
        '[Content_Types].xml': f'{XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
                               '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
        '_rels/.rels': f'{XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
        'word/_rels/document.xml.rels': f'{XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>',
        'word/document.xml': f'{XML}<w:document {W}><w:body>{body}</w:body></w:document>',
        'word/media/p.png': png(),
    }
    path = HERE / f'header-rows-{name}-v1.docx'
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as package:
        for part, content in parts.items():
            package.writestr(zipfile.ZipInfo(part, (2026, 1, 1, 0, 0, 0)), content)
    return path


def main():
    work = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    files = {name: write(name, *case) for name, case in CASES.items()}
    if work is None:
        return
    version = subprocess.run(['soffice', '--version'], capture_output=True, text=True).stdout.strip()
    subprocess.run(['soffice', '--headless', f'-env:UserInstallation=file://{work}/profile', '--convert-to', 'pdf', '--outdir', str(work), *map(str, files.values())], check=True, capture_output=True)
    told = [f'# {version}; {", ".join(BY_SOURCE)}: by its source (make-header-row-fixtures.py BY_SOURCE). file, then each page: H = the header row is on it, the rows with text that begin on it']
    for name, path in files.items():
        text = subprocess.run(['pdftotext', '-layout', str(work / f'{path.stem}.pdf'), '-'], check=True, capture_output=True, text=True).stdout
        pages = text.split('\f')[:-1]
        told.append(path.name + '\t' + ' | '.join(BY_SOURCE.get(name) or (' '.join((['H'] if 'HEAD' in page else []) + re.findall(r'\brow(\d+)\b', page)) or '-' for page in pages)))
    (HERE / 'libreoffice-header-rows.txt').write_text('\n'.join(told) + '\n', encoding='utf-8', newline='\n')


main()
