#!/usr/bin/env python3
"""Parts of a long .docx as documents of their own, for counting pages in Word, LibreOffice and the Pages view (NOTES.md "Why more pages than Word").
   make-page-count-slices.py <docx> <folder> [first:count ...]         (0:300 and 44500:300 when none is given)
Each part twice: <n>-own.docx with the document's fonts, <n>-one.docx with Liberation Serif in place of every font, embedded in the file, so that all three programs
draw with the same letters. Kept: the paragraphs as they are, styles, defaults, settings, their sections, and the headers, footers and notes these use (those that a
section takes from one before the part too). A letter of the Names is changed in every text."""
import copy, os, re, sys, uuid, zipfile
import xml.etree.ElementTree as E
W, R = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}', '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
RELS, TYPES = '{http://schemas.openxmlformats.org/package/2006/relationships}', '{http://schemas.openxmlformats.org/package/2006/content-types}'
FONT, FILES = 'Liberation Serif', '/usr/share/fonts/truetype/liberation/LiberationSerif-%s.ttf'
MARK = '[\u0591-\u05c7]*'
NAMES = [(re.compile(f'(י{MARK})ה({MARK}ו{MARK})ה'), r'\1ק\2ק'), (re.compile(f'(א{MARK}ד{MARK}נ{MARK})י'), r'\1ו'), (re.compile(f'(א{MARK}ל{MARK}ו?{MARK})ה'), r'\1ק'),
         (re.compile(f'(ש{MARK})ד({MARK}י)'), r'\1ק\2'), (re.compile(f'(צ{MARK}ב{MARK})א({MARK}ו{MARK}ת)'), r'\1ק\2'), (re.compile(f'(י{MARK})י({MARK}י)'), r'\1\2')]

def mask(root):
    for t in root.iter(W + 't'):
        for name, to in NAMES: t.text = name.sub(to, t.text or '')

def one_font(root):
    for fonts in root.iter(W + 'rFonts'):
        for key in list(fonts.attrib): del fonts.attrib[key]
        for key in ('ascii', 'hAnsi', 'cs', 'eastAsia'): fonts.set(W + key, FONT)

def saved(tree, original=b''):
    """The part as text; with the prefixes the original's root has (its mc:Ignorable names them, and both programs refuse one that is not declared)."""
    space = tree.tag[1:tree.tag.index('}')]
    if space in (RELS[1:-1], TYPES[1:-1]): E.register_namespace('', space)
    text = E.tostring(tree, encoding='unicode')
    for prefix, uri in re.findall(r'xmlns:(\w+)="([^"]+)"', original.decode('utf-8', 'replace')[:20000]):
        if f'xmlns:{prefix}="' not in text[:text.index('>')]: text = re.sub(r'^<([\w:]+)', lambda m: f'<{m[1]} xmlns:{prefix}="{uri}"', text, count=1)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + text).encode()

def write(source, target, first, count, own):
    raw = source.read('word/document.xml')
    for name in source.namelist():
        if name.endswith('.xml') and name.startswith('word/') and name.count('/') == 1:
            for prefix, uri in re.findall(rb'xmlns:(\w+)="([^"]+)"', source.read(name)[:20000]):
                if not re.match(rb'ns\d+$', prefix): E.register_namespace(prefix.decode(), uri.decode())
        if name.startswith('word/header2'): break
    root = E.fromstring(raw)
    body = root.find(W + 'body')
    blocks = list(body)
    refs, sections = {}, []                       # what a section without a header of its own takes from those before it
    for index, block in enumerate(blocks):
        for section in block.iter(W + 'sectPr'):
            for ref in section:
                if ref.tag in (W + 'headerReference', W + 'footerReference'): refs[ref.tag, ref.get(W + 'type')] = ref
            sections.append((index, section, dict(refs)))
    kept = blocks[first:first + count]
    if kept[-1].tag == W + 'sectPr': kept.pop()
    _, last, last_refs = next(s for s in sections if s[0] >= first + count - 1 and s[1] not in kept)
    inside = [s for s in sections if first <= s[0] < first + count - 1]
    for block in blocks: body.remove(block)
    body.extend(kept)
    last = copy.deepcopy(last)
    body.append(last)
    opening, opening_refs = (inside[0][1], inside[0][2]) if inside else (last, last_refs)
    for ref in [r for r in opening if r.tag in (W + 'headerReference', W + 'footerReference')]: opening.remove(ref)
    for place, ref in enumerate(sorted(opening_refs.values(), key=lambda r: r.tag, reverse=True)): opening.insert(place, copy.deepcopy(ref))
    mask(root)
    used = {v for e in root.iter() for k, v in e.attrib.items() if k.startswith(R)}
    parts = {}
    rels = E.fromstring(source.read('word/_rels/document.xml.rels'))
    for rel in list(rels):
        wanted = rel.get('Type').rsplit('/', 1)[1] in ('styles', 'settings', 'fontTable', 'theme', 'numbering', 'footnotes', 'endnotes', 'webSettings') or rel.get('Id') in used
        if not wanted: rels.remove(rel)
        elif rel.get('TargetMode') != 'External': parts['word/' + rel.get('Target').lstrip('/')] = None
    notes = {kind: {n.get(W + 'id') for n in root.iter(W + kind + 'Reference')} for kind in ('footnote', 'endnote')}
    for name in list(parts):
        data = source.read(name)
        if name.endswith('.xml'):
            tree = E.fromstring(data)
            for kind, ids in notes.items():
                if name == f'word/{kind}s.xml':
                    for note in list(tree):
                        if note.get(W + 'type') is None and note.get(W + 'id') not in ids: tree.remove(note)
            mask(tree)
            if not own and name != 'word/fontTable.xml':
                one_font(tree)
                for theme in tree.iter('{http://schemas.openxmlformats.org/drawingml/2006/main}latin'): theme.set('typeface', FONT)
            if not own and name == 'word/settings.xml': tree.insert(0, E.Element(W + 'embedTrueTypeFonts'))
            data = saved(tree, data)
        parts[name] = data
        if (inner := f'word/_rels/{name[5:]}.rels') in source.namelist():
            inner_rels = E.fromstring(source.read(inner)); parts_of = [r.get('Target') for r in inner_rels if r.get('TargetMode') != 'External']
            parts[inner] = source.read(inner)
            for target_part in parts_of: parts['word/' + target_part] = source.read('word/' + target_part)
    types = E.fromstring(source.read('[Content_Types].xml'))
    if not own:
        one_font(root)
        font = E.Element(W + 'font', {W + 'name': FONT})
        font_rels = E.Element(RELS + 'Relationships')
        for number, (tag, style) in enumerate((('embedRegular', 'Regular'), ('embedBold', 'Bold')), 1):
            key = uuid.uuid5(uuid.NAMESPACE_URL, style)
            data = bytearray(open(FILES % style, 'rb').read())
            for i in range(32): data[i] ^= key.bytes[15 - i % 16]
            parts[f'word/fonts/font{number}.odttf'] = bytes(data)
            E.SubElement(font_rels, RELS + 'Relationship', Id=f'rId{number}', Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/font', Target=f'fonts/font{number}.odttf')
            E.SubElement(font, W + tag, {R + 'id': f'rId{number}', W + 'fontKey': '{%s}' % str(key).upper()})
        table = E.Element(W + 'fonts'); table.append(font)
        parts['word/fontTable.xml'] = saved(table)
        parts['word/_rels/fontTable.xml.rels'] = saved(font_rels)
        E.SubElement(types, TYPES + 'Default', Extension='odttf', ContentType='application/vnd.openxmlformats-officedocument.obfuscatedFont')
    parts['word/document.xml'] = saved(root, raw)
    for part in [t for t in types if t.tag == TYPES + 'Override' and t.get('PartName').lstrip('/') not in parts]: types.remove(part)
    parts['word/_rels/document.xml.rels'] = saved(rels)
    parts['[Content_Types].xml'] = saved(types)
    package = E.Element(RELS + 'Relationships')
    E.SubElement(package, RELS + 'Relationship', Id='rId1', Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', Target='word/document.xml')
    parts['_rels/.rels'] = saved(package)
    with zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as out:
        for name in sorted(parts): out.writestr(name, parts[name])

if __name__ == '__main__':
    os.makedirs(sys.argv[2], exist_ok=True)
    with zipfile.ZipFile(sys.argv[1]) as source:
        for part in sys.argv[3:] or ['0:300', '44500:300']:
            first, count = map(int, part.split(':'))
            for own in (True, False): write(source, os.path.join(sys.argv[2], f"{first}-{'own' if own else 'one'}.docx"), first, count, own)
