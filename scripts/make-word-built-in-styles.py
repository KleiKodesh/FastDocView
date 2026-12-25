#!/usr/bin/env python3
"""FastDocView/Docx/wordBuiltInStyles.xml from what Word itself saved (scripts/word-styles-probe.ps1, artifact word-probe-output).

make-word-built-in-styles.py keep <probe-out of a whole run> <probe-out of -Ui defaults>
    puts the styles Word wrote into test-data/word-styles/*.xml (no table styles but Table Grid and Normal Table)
make-word-built-in-styles.py
    makes the definitions from those files

Word leaves out of a style what the document's defaults say already, so a definition is what the two documents with other defaults have together
(minimal: 12 pt, 8 pt after, theme fonts; notebook: 14 pt, 6 pt after, its own font). An indent that is as many text sizes in both is marked sized="1", a space after
that is the document's default in both is marked normal="1".
A style is taken as a command makes it (alone, w:semiHidden kept) where there is one, else as it is when put on text (w:semiHidden gone).
"""
import copy, glob, os, sys, zipfile
import xml.etree.ElementTree as E

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
w = '{%s}' % W
E.register_namespace('w', W)
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
kept = os.path.join(root, 'test-data', 'word-styles')
TABLES = ('Table Grid', 'Normal Table')
val = lambda style, name: (style.find(w + name).get(w + 'val') if style.find(w + name) is not None else None)
key = lambda style: (style.get(w + 'type'), val(style, 'name'))


def styles_of(path):
    z = zipfile.ZipFile(path)
    tree = E.fromstring(z.read('word/styles.xml'))
    lists = [a for a in E.fromstring(z.read('word/numbering.xml')).findall(w + 'abstractNum')] if 'word/numbering.xml' in z.namelist() else []
    return tree, lists


def clean(element):
    for parent in list(element.iter()):
        for child in list(parent):
            if child.tag == w + 'rsid' or not child.tag.startswith(w): parent.remove(child)
        for name in list(parent.attrib):
            if not name.startswith(w): del parent.attrib[name]
    return element


def write(name, styles, comment):
    out = E.Element(w + 'styles')
    for style in styles: out.append(style); style.tail = '\n'
    out.text = '\n'
    text = E.tostring(out, encoding='unicode').replace(' />', '/>')
    with open(name, 'w', encoding='utf-8', newline='\n') as f: f.write('<?xml version="1.0" encoding="utf-8"?>\n<!-- %s -->\n%s\n' % (comment, text))


def keep(whole, defaults):
    os.makedirs(kept, exist_ok=True)
    wanted = lambda style: style.get(w + 'type') != 'table' or val(style, 'name') in TABLES
    for name, path in (('minimal-all', whole + '/english-minimal-all.docx'), ('notebook-all', defaults + '/english-notebook-all.docx'), ('hebrew-all', whole + '/hebrew-minimal-all.docx')):
        tree, lists = styles_of(path)
        found = [clean(s) for s in [tree.find(w + 'docDefaults')] + tree.findall(w + 'style') if s.tag != w + 'style' or wanted(s)]
        write(os.path.join(kept, name + '.xml'), found + ([clean(a) for a in lists] if name == 'minimal-all' else []), 'Word 16.0.17932, every built-in style used once: scripts/word-styles-probe.ps1')
    for kind, folder in (('minimal', whole), ('notebook', whole)):      # each alone, by its command or put on text: only what that brought
        nothing = {key(s) for s in styles_of(folder + '/english-%s-alone-nothing.docx' % kind)[0].findall(w + 'style')}
        found = {}
        for path in sorted(glob.glob(folder + '/english-%s-alone-*.docx' % kind)):
            for style in styles_of(path)[0].findall(w + 'style'):
                style = clean(style)
                if key(style) in nothing or not wanted(style): continue
                if key(style) not in found or style.find(w + 'semiHidden') is not None and found[key(style)].find(w + 'semiHidden') is None: found[key(style)] = style
        write(os.path.join(kept, kind + '-alone.xml'), list(found.values()), 'Word 16.0.17932, each command and usual style alone in a new document: scripts/word-styles-probe.ps1')


def merge(a, b, path=''):
    """What both say together; an indent in proportion to the text (12 / 14 pt) once, marked."""
    for name, value in b.attrib.items():
        if name not in a.attrib: a.set(name, value)
        elif a.get(name) != value:
            if path.endswith('/ind') and int(a.get(name)) * 14 == int(value) * 12: a.set('sized', '1')
            else: raise SystemExit('%s %s: %s / %s' % (path, name, a.get(name), value))
    for child in b:
        same = a.find(child.tag)
        if same is None: a.append(copy.deepcopy(child))
        elif child.tag == w + 'tabs':
            if E.tostring(same) != E.tostring(child): raise SystemExit(path + ': other tabs')
        else: merge(same, child, path + '/' + child.tag[len(w):])


ORDER = {'pPr': 'keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents jc textDirection textAlignment outlineLvl'.split(),
         'rPr': 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang'.split()}


def make():
    sets = {}
    for name in ('minimal-all', 'notebook-all', 'minimal-alone', 'notebook-alone', 'hebrew-all'):
        tree = E.parse(os.path.join(kept, name + '.xml')).getroot()
        sets[name] = {key(s): s for s in tree.findall(w + 'style')}
        if name == 'minimal-all': lists = tree.findall(w + 'abstractNum')
    made = []
    outline = {'Heading%d' % n for n in range(1, 10)}
    listed = {}
    for a in lists:
        named = a.find('%slvl/%spStyle' % (w, w))
        if named is not None and named.get(w + 'val') not in outline: listed[named.get(w + 'val')] = a
    for which, one in sets['minimal-all'].items():
        if one.get(w + 'type') == 'numbering': continue
        parts = [sets[name][which] for name in ('minimal-alone', 'notebook-alone', 'minimal-all', 'notebook-all') if which in sets[name]]
        style = copy.deepcopy(parts[0])
        ident = style.get(w + 'styleId')
        for other in parts:
            other = copy.deepcopy(other)
            numbering = other.find('%spPr/%snumPr' % (w, w))      # the list it got there: its own is found by w:pStyle; a heading's is another style's
            if numbering is not None and numbering.find(w + 'numId') is not None: other.find(w + 'pPr').remove(numbering)
            mine = style.find('%spPr/%snumPr' % (w, w))
            if mine is not None and mine.find(w + 'numId') is not None: style.find(w + 'pPr').remove(mine)
            merge(style, other, ident)
        after = [sets[name][which].find('%spPr/%sspacing' % (w, w)) for name in ('minimal-all', 'notebook-all')]
        if after[0] is not None and after[0].get(w + 'after') == '160' and (after[1] is None or after[1].get(w + 'after') is None):
            style.find('%spPr/%sspacing' % (w, w)).set('normal', '1')      # the default's space after, over its base's
        if which[1] in ('header', 'footer'):      # the page's middle and end: A4's, as Hebrew Word has them (English: Letter's)
            tabs = style.find('%spPr/%stabs' % (w, w)); tabs[:] = sets['hebrew-all'][which].find('%spPr/%stabs' % (w, w))
        for group in ('pPr', 'rPr'):
            held = style.find(w + group)
            if held is None: continue
            if len(held) == 0: style.remove(held); continue
            held[:] = sorted(held, key=lambda child: ORDER[group].index(child.tag[len(w):]))
        made.append(style)
    lists = [listed[s.get(w + 'styleId')] for s in made if s.get(w + 'styleId') in listed]
    for a in lists: del a.attrib[w + 'abstractNumId']
    write(os.path.join(root, 'FastDocView', 'Docx', 'wordBuiltInStyles.xml'), made + lists, 'Word\'s built-in styles, as Word 16 writes them: made by scripts/make-word-built-in-styles.py, not by hand')
    print(len(made), 'styles,', len(lists), 'lists')


if len(sys.argv) > 1 and sys.argv[1] == 'keep': keep(sys.argv[2], sys.argv[3])
make()
