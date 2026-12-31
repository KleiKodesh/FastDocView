# row-lines-v1.rtf: tables whose rows share their lines: 3 rows in the header, 3 rows with lines of 3 pt, 2 rows whose lines differ (0.5 and 3 pt), 60 rows over two pages, 3 rows in a footnote.
# python3 make-row-lines-fixture.py
import os
def row(name, top=10, bottom=10, end=4000):
    line = lambda side, width: rf'\clbrdr{side}\brdrs\brdrw{width} '
    cell = line('t', top) + line('l', 10) + line('b', bottom) + line('r', 10)
    return rf'\trowd\trleft0{cell}\cellx{end // 2}{cell}\cellx{end}\pard\plain\fs24\intbl {name}\cell x\cell\row' + '\n'
body = (r'{\header ' + ''.join(row(f'head{i}') for i in range(1, 4)) + r'\pard\plain\fs24\par}'
        + ''.join(row(f'wide{i}', 60, 60) for i in range(1, 4)) + r'\pard\plain\fs24 between\par' + '\n'
        + row('unlike1', 10, 10) + row('unlike2', 60, 10) + r'\pard\plain\fs24 noted{\super\chftn}{\footnote\pard\plain\fs24{\super\chftn} note\par ' + ''.join(row(f'foot{i}') for i in range(1, 4)) + r'\pard\plain\fs24 under\par}\par' + '\n'
        + ''.join(row(f'long{i}') for i in range(1, 61)) + r'\pard\plain\fs24 end\par')
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'row-lines-v1.rtf'), 'w', newline='\n') as out:
    out.write(r'{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1800\margb1440\headery720\footery720' + '\n' + body + '}')
