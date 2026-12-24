#!/usr/bin/env python3
"""Headers and footers of different heights on odd, even and first pages: writes header-heights-*-v1.docx here and, with soffice and
pdftotext on the path, their pages as soffice lays them out (libreoffice-pages.txt, read by paged-view/playwright/wordPagesCheck.mjs).
Every line, in the text and in the headers, is 18 pt exactly, so no font decides; a full page is 36.5 lines, so no rounding does.
    python3 make-header-height-fixtures.py [<work folder>]"""
import re, subprocess, sys, zipfile
from pathlib import Path

HERE = Path(__file__).parent
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'

# name: (odd and even headers differ, sections). A section: its lines, the lines of each header (h) / footer (f) of its pages d(efault) e(ven) f(irst),
# "title" (its first page is another), "start" (its first page's number), "breaks" (lines a page break stands before)
CASES = {
    'even-tall': (True, [dict(lines=300, hd=1, he=10)]),
    'odd-tall': (True, [dict(lines=300, hd=10, he=1)]),
    'even-none': (True, [dict(lines=300, hd=10)]),
    'footer-even-tall': (True, [dict(lines=300, hd=1, he=1, fd=1, fe=8)]),
    'header-odd-footer-even': (True, [dict(lines=300, hd=10, he=1, fd=1, fe=6)]),
    'first-tall': (True, [dict(lines=300, hd=1, he=6, hf=14, title=True)]),
    'off': (False, [dict(lines=200, hd=1, he=10)]),
    'break-put-in': (True, [dict(lines=300, hd=1, he=10, breaks=[5])]),
    'two-breaks': (True, [dict(lines=300, hd=1, he=10, breaks=[5, 8])]),
    'two-sections': (True, [dict(lines=100, hd=1, he=10), dict(lines=200, hd=8, he=2)]),
    'section-follows': (True, [dict(lines=100, hd=1, he=10), dict(lines=200)]),
    'section-starts-even': (True, [dict(lines=60, hd=1, he=10), dict(lines=200, start=2)]),
}


def paragraph(text, before=''):
    return f'<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/></w:pPr>{before}<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def write(name, differ, sections):
    parts, relationships, types, body, line = {}, '', '', '', 0
    for number, section in enumerate(sections):
        for i in range(section['lines']):
            body += paragraph(f'{name} line {line}', '<w:r><w:br w:type="page"/></w:r>' if i in section.get('breaks', []) else '')
            line += 1
        references = ''
        for kind, element in (('h', 'header'), ('f', 'footer')):
            for page, page_type in (('d', 'default'), ('e', 'even'), ('f', 'first')):
                if (height := section.get(kind + page)) is None:
                    continue
                part = f'{element}{len(parts) + 1}.xml'
                root = 'hdr' if kind == 'h' else 'ftr'
                parts['word/' + part] = f'{XML}<w:{root} {W}>' + ''.join(paragraph(f'{page_type} {element} {k}') for k in range(height)) + f'</w:{root}>'
                relationships += f'<Relationship Id="rId{len(parts) + 10}" Type="{REL}{element}" Target="{part}"/>'
                types += f'<Override PartName="/word/{part}" ContentType="{TYPE}{element}+xml"/>'
                references += f'<w:{element}Reference w:type="{page_type}" r:id="rId{len(parts) + 10}"/>'
        start = f'<w:pgNumType w:start="{section["start"]}"/>' if 'start' in section else ''
        properties = (f'<w:sectPr>{references}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1260" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
                      f'{start}{"<w:titlePg/>" if section.get("title") else ""}</w:sectPr>')
        if number + 1 < len(sections):      # in the section's last line
            at = body.rindex('</w:pPr>')
            body = body[:at] + properties + body[at:]
        else:
            body += properties
    parts['word/document.xml'] = f'{XML}<w:document {W}><w:body>{body}</w:body></w:document>'
    parts['word/settings.xml'] = f'{XML}<w:settings {W}>{"<w:evenAndOddHeaders/>" if differ else ""}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
    parts['word/_rels/document.xml.rels'] = f'{XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}settings" Target="settings.xml"/>{relationships}</Relationships>'
    parts['_rels/.rels'] = f'{XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}officeDocument" Target="word/document.xml"/></Relationships>'
    content = (f'{XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
               f'<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{TYPE}document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{TYPE}settings+xml"/>{types}</Types>')
    file = HERE / f'header-heights-{name}-v1.docx'
    with zipfile.ZipFile(file, 'w', zipfile.ZIP_DEFLATED) as package:
        for part, text in {'[Content_Types].xml': content, **parts}.items():
            package.writestr(zipfile.ZipInfo(part, (2026, 1, 1, 0, 0, 0)), text, zipfile.ZIP_DEFLATED)
    return file


files = {name: write(name, *case) for name, case in CASES.items()}
if len(sys.argv) > 1:
    work = Path(sys.argv[1])
    work.mkdir(parents=True, exist_ok=True)
    subprocess.run(['soffice', f'-env:UserInstallation=file://{work}/profile', '--headless', '--convert-to', 'pdf', '--outdir', str(work), *map(str, files.values())], check=True, stdout=subprocess.DEVNULL)
    version = subprocess.run(['soffice', '--version'], capture_output=True, text=True).stdout.split(' ')[1]
    out = [f"# soffice {version}'s pages (make-header-height-fixtures.py): the first and last line of each. Read by playwright/wordPagesCheck.mjs (format there)."]
    for name, file in files.items():
        text = subprocess.run(['pdftotext', '-layout', str(work / (file.stem + '.pdf')), '-'], capture_output=True, text=True).stdout
        pages = [[int(n) for n in re.findall(rf'{name} line (\d+)\b', page)] for page in text.split('\f')]
        out.append(f'{file.name}\t{name}\t' + ' '.join(f'line{n}:{i}' for i, page in enumerate(page for page in pages if page) for n in dict.fromkeys((page[0], page[-1]))))
    (HERE / 'libreoffice-pages.txt').write_text('\n'.join(out) + '\n')
