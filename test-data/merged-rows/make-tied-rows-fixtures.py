# tied-rows-*.rtf: rows tied by a merged cell that may not be split over two pages (\trkeep, or an exact height), more of them than a page holds the rest of: the page ends between two of them.
# keep-after: 40 paragraphs, then 30 rows; keep-long: 90 rows; exact: a line, then 90 rows of exactly 20 pt; groups: 14 groups of 8 rows; tall-rows: 41 paragraphs, then 12 rows of 4 lines;
# first-low: 54 paragraphs, then 6 rows of 4 lines, the first of which does not fit, beside 20 lines; higher-than-page: rows of 60 lines; long-text: 4 rows of 3 lines beside 70;
# beside-text: 30 paragraphs, then 6 rows of 7 lines beside 40; notes: the same with a footnote in the second row and one at the cell's 19th line, that goes on to the next page.   python3 make-tied-rows-fixtures.py
import os
line = ''.join(rf'\clbrdr{side}\brdrs\brdrw10 ' for side in 'tlbr')
def group(count, name, more=r'\trkeep', lines=1, over=1):
    text = lambda i: r'\par '.join(f'{name}r{i}' + (f'l{k}' if lines > 1 else '') for k in range(lines))
    return ''.join(rf'\trowd{more}\trgaph108\{"clvmgf" if i == 0 else "clvmrg"}{line}\cellx2000{line}\cellx6000\pard\plain\fs20\intbl {over_text(name, over) if i == 0 else ""}\cell {text(i)}\cell\row' + '\n' for i in range(count))
over_text = lambda name, over: r'\par '.join(f'{name}M{k}' for k in range(over))
paragraphs = lambda count: ''.join(rf'\pard\plain\fs20 p{i}\par' + '\n' for i in range(count))
def save(name, body):
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), f'tied-rows-{name}-v1.rtf'), 'w', newline='\n') as out:
        out.write(r'{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440' + '\n' + body + r'\pard\plain\fs20 end\par}')
save('keep-after', paragraphs(40) + group(30, 'a'))
save('keep-long', group(90, 'b'))
save('exact', paragraphs(1) + group(90, 'c', r'\trrh-400'))
save('groups', ''.join(group(8, f'd{i}x') for i in range(14)))
save('tall-rows', paragraphs(41) + group(12, 'e', lines=4))
save('first-low', paragraphs(54) + group(6, 'f', lines=4, over=20))
save('higher-than-page', paragraphs(20) + group(3, 'g', lines=60, over=5))
save('long-text', paragraphs(30) + group(4, 'h', lines=3, over=70))
save('beside-text', paragraphs(30) + group(6, 'a', lines=7, over=40))
note = lambda text: r'{\super\chftn}{\footnote\pard\plain\fs20{\super\chftn} ' + text + '}'
save('notes', paragraphs(30) + group(6, 'b', lines=7, over=40).replace('br1l2', 'br1l2' + note('first')).replace('bM18', 'bM18' + note('second')))
