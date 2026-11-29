r"""Writes the synthetic Torat Emet interleave fixtures (test-data/torat-emet-interleave/, cp1255, CRLF).
Hebrew only through \u escapes. Bump the -v suffix when this generator changes."""
import os
OUT = os.path.join(os.path.dirname(__file__), '..', 'test-data', 'torat-emet-interleave')
ALEF, BET, GIMEL = 'א', 'ב', 'ג'
CH = 'פרק'          # chapter word
BOOK = 'ספר'        # book word
VIEW = 'תצוגה משולבת'   # combined view

def write(name, lines):
    with open(os.path.join(OUT, name), 'wb') as f:
        f.write('\r\n'.join(lines).encode('cp1255') + b'\r\n')

write('base-v1.txt', [
    '&UniqueId=1&LastLevelIndex=2&PutNewLinesAsIs=1&CosmeticsType=#nik=1',
    '$ ' + BOOK,
    '^ parasha',
    '~ ' + BOOK + ' ' + CH + '-' + ALEF,
    '! {' + ALEF + '}',
    'base one ((b1))',
    '! {' + BET + '}',
    'base two',
    '~ ' + BOOK + ' ' + CH + '-' + GIMEL,
    '! {' + ALEF + '}',
    'base three',
])
write('comm-v1.txt', [
    '&UniqueId=2&LastLevelIndex=2&CosmeticsType=#rep={{=(^^}}=)',
    '$ ' + BOOK + ' - comm',
    '~ ' + BOOK + ' ' + CH + '-' + ALEF,
    'intro not shown',
    '! {' + BET + '}',
    'comm two {{kept}} ((once))',
    'comm two more',
    '~ ' + BOOK + ' ' + CH + '-' + BET,
    '! {' + ALEF + '}',
    'orphan chapter',
    '~ ' + BOOK + ' ' + CH + '-' + GIMEL,
    '! {' + ALEF + '}',
    'comm three',
])
write('targum-v1.txt', [
    '&UniqueId=3&LastLevelIndex=2',
    '$ ' + BOOK + ' - targum',
    '~ ' + BOOK + ' ' + CH + '-' + ALEF,
    '! {' + ALEF + '}',
    'targum one',
    '! {' + BET + '}',
    'targum two',
    '~ ' + BOOK + ' ' + CH + '-' + GIMEL,
    '! {' + ALEF + '}',
    'targum three',
])
write('combined-v1.txt', [
    '&MixedDisplay=2&ForcedBookName=' + VIEW + '&LastLevelIndex=2&GroupId=t1&CosmeticsType=#nik=1',
    '$ ' + BOOK,
    '',
    '[General]',
    'FilesNumber=4\t\t// files',
    'CommonPrefix="<BR>"',
    'CommonSuffix="<br>"',
    'CommonMiddle=""',
    '',
    '[File1]',
    'Title="base"',
    'FileName="base-v1.txt"\t\t// in current folder',
    'Prefix=""',
    'Suffix=""',
    'Zoom=0',
    'SmallFactor=0',
    '',
    '[File2]',
    'Title="targum"',
    'FileName="targum-v1.txt"',
    "Prefix=\"<span style=''color=#3377cc; font-size:1%; font-family:FONT4'' onclick=''alert(1)''><script>alert(2)</script>\"",
    "Suffix=\"<small> (T) </small><a href=''javascript:alert(3)''>x</a><BR></span>\"",
    'SmallFactor=0',
    'Protected=0',
    '',
    '[File3]',
    "Title=\"comm\"",
    'FileName="comm-v1.txt"',
    "Prefix=\"<span style=''color:rgb(0,145,130); font-size:80%; font-family:FONT3;''>\"",
    'Suffix="<small>(C)</small></span>"',
    'Protected=0',
    'Reshape=1',
    '',
    '[File4]',
    'Title="gone"',
    'FileName="missing-v1.txt"',
    'Prefix=""',
    'Suffix=""',
])
print('written', OUT)
