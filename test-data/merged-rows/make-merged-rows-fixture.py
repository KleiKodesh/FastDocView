# merged-rows-v1.rtf: tables whose rows a cell merged down ties: the plain case, rows with other edges, a cell that goes on in none, one narrower than the cell above, another cell in the way, two merges
# that overlap, a merged cell higher than its rows, exact and header rows, a right-to-left table, with a note, a bookmark and an index entry in a row that goes on.
# scripts/word-merged-rows-probe.ps1 has Word save it as merged-rows-word-v1.doc and print it.   python3 make-merged-rows-fixture.py
import os
line = ''.join(rf'\clbrdr{side}\brdrs\brdrw10 ' for side in 'tlbr')
FIRST, ON = r'\clvmgf', r'\clvmrg'
def row(cells, left=0, more=''):
    "cells: (right edge, text, merge)"
    return (rf'\trowd{more}\trgaph108\trleft{left}' + ''.join(f'{merge}{line}\\cellx{edge}' for edge, _, merge in cells) + r'\pard\plain\fs20\intbl '
            + ''.join(text + r'\cell ' for _, text, _ in cells) + '\\row\n')
def case(name, *rows): return rf'\pard\plain\fs20 {name}\par' + '\n' + ''.join(rows)
tall = r'\par '.join(f'tall{i}' for i in range(1, 9))
note = r'{\super\chftn{\footnote\pard\plain\fs20{\super\chftn} the note}}'
body = ''.join([
    case('case-plain', row([(2000, 'pa1', FIRST), (4000, 'pb1', '')]), row([(2000, '', ON), (4000, 'pb2', '')]), row([(2000, '', ON), (4000, 'pb3', '')]), row([(2000, 'pa4', ''), (4000, 'pb4', '')])),
    case('case-edges', row([(2000, 'ea1', FIRST), (4000, 'eb1', ''), (6000, 'ec1', '')]), row([(2000, '', ON), (3000, 'eb2', ''), (6000, 'ec2', '')]), row([(2000, '', ON), (7000, 'eb3', '')])),
    case('case-orphan', row([(2000, 'oa1', ''), (4000, 'ob1', '')]), row([(2000, 'oa2', ON), (4000, 'ob2', '')]), row([(2000, 'oa3', ON), (4000, 'ob3', '')])),
    case('case-narrow', row([(4000, 'na1', FIRST), (6000, 'nb1', '')]), row([(2000, 'na2', ON), (4000, 'nx2', ON), (6000, 'nb2', '')])),
    case('case-blocked', row([(4000, 'ba1', FIRST), (6000, 'bb1', '')]), row([(2000, 'ba2', ON), (4000, 'bx2', ''), (6000, 'bb2', '')])),
    case('case-two', row([(2000, 'ta1', FIRST), (4000, 'tb1', ''), (6000, 'tc1', '')]), row([(2000, '', ON), (4000, 'tb2', FIRST), (6000, 'tc2', '')]), row([(2000, 'ta3', ''), (4000, '', ON), (6000, 'tc3', '')])),
    case('case-again', row([(2000, 'ga1', FIRST), (4000, 'gb1', '')]), row([(2000, '', ON), (4000, 'gb2', '')]), row([(2000, 'ga3', FIRST), (4000, 'gb3', '')]), row([(2000, '', ON), (4000, 'gb4', '')])),
    case('case-tall', row([(2000, tall, FIRST), (4000, 'lb1', '')]), row([(2000, '', ON), (4000, 'lb2', '')]), row([(2000, '', ON), (4000, 'lb3', '')])),
    case('case-exact', row([(2000, tall.replace('tall', 'cut'), FIRST), (4000, 'xb1', '')], more=r'\trrh-400'), row([(2000, '', ON), (4000, 'xb2', '')], more=r'\trrh-400')),
    case('case-in', row([(2000, 'ia1', FIRST), (4000, 'ib1', '')]), row([(2000, '', ON), (4000, 'ib2', '')], left=1000)),
    case('case-rtl', row([(2000, 'ra1', FIRST), (4000, 'rb1', '')], more=r'\rtlrow'), row([(2000, '', ON), (4000, 'rb2', '')], more=r'\rtlrow')),
    case('case-found', row([(2000, 'fa1', FIRST), (4000, 'fb1', '')]), row([(2000, '', ON), (4000, r'{\*\bkmkstart here}fb2' + note + r'{\*\bkmkend here}{\xe{\v entry}}', '')]), row([(2000, 'fa3', ''), (4000, 'fb3', '')])),
])
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'merged-rows-v1.rtf'), 'w', newline='\n') as out:
    out.write(r'{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440' + '\n' + body + r'\pard\plain\fs20 end\par}')
