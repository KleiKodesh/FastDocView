# rtl-rows-v1.rtf: narrow rows, \rtlrow and not, with \trql, \trqc, \trqr or none, with and without \trleft 720, first in a left-to-right section, then in a right-to-left one. python3 make-rtl-rows-fixture.py
import os
line = ''.join(rf'\clbrdr{side}\brdrs\brdrw10 ' for side in 'tlbr')
def rows(section):
    text = ''
    for kind, direction in (('ltr', r'\ltrrow'), ('rtl', r'\rtlrow')):
        for place, word in (('none', ''), ('left', r'\trql'), ('center', r'\trqc'), ('right', r'\trqr')):
            for indent in (0, 720):
                name = f'{section}{kind}{place}{indent}'
                text += rf'\pard\plain\fs20 {name}\par\trowd{word}\trgaph108\trleft{indent}{direction}{line}\cellx{indent + 2400}{line}\cellx{indent + 4200}\pard\plain\fs20\intbl a{name}\cell b\cell\row' + '\n'
    return text
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'rtl-rows-v1.rtf'), 'w', newline='\n') as out:
    out.write(r'{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440' + '\n' + r'\sectd\ltrsect ' + rows('L') + r'\pard\plain end\sect\sectd\rtlsect ' + '\n' + rows('R') + r'\pard\plain end\par}')
