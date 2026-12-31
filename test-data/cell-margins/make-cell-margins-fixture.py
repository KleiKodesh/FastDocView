# cell-margins-v1.rtf: one row a case, what an .rtf row can say of its cells' margins. python3 make-cell-margins-fixture.py
import os
rows = [('says nothing', '', ''),
        ('gap half 108', r'\trgaph108', ''),
        ('gap half 300', r'\trgaph300', ''),
        ('row left 400 right 200', r'\trgaph108\trpaddl400\trpaddr200\trpaddfl3\trpaddfr3', ''),
        ('row top 200 bottom 100', r'\trgaph108\trpaddt200\trpaddb100\trpaddft3\trpaddfb3', ''),
        ('cell clpadl 400', r'\trgaph108', r'\clpadl400\clpadfl3'),
        ('cell clpadt 400', r'\trgaph108', r'\clpadt400\clpadft3'),
        ('cell clpadr 400 clpadb 300', r'\trgaph108', r'\clpadr400\clpadfr3\clpadb300\clpadfb3'),
        ('row left 400, cell clpadt 100', r'\trpaddl400\trpaddfl3', r'\clpadt100\clpadft3')]
line = r'\brdrs\brdrw10 '
borders = ''.join(rf'\clbrdr{side}{line}' for side in 'tlbr')
body = ''.join(rf'\trowd\trleft0{row}{borders}{cell}\cellx4000{borders}\cellx8000\pard\intbl\ql {name}\cell second\cell\row\pard after\par' + '\n' for name, row, cell in rows)
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'cell-margins-v1.rtf'), 'w', newline='\n') as out:
    out.write(r'{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440\fs24' + '\n' + body + '}')
