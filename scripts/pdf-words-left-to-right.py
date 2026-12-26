# The words a PDF's first page draws, from left to right, by where its letters stand on the paper: what a reader sees, whatever the program that wrote it says of its carets.
# A word is the letters with no space and no gap between them; a Hebrew one, whose letters stand from right to left, is printed as it is read. A stop between two words belongs to
# the letters it touches. Line by line. Usage: python pdf-words-left-to-right.py <pdf>     (needs PyMuPDF)
# With --letters after it: the letters alone, one by one as they stand, whatever pieces the PDF has them in.
import sys
import pymupdf

sys.stdout.reconfigure(encoding='utf-8')
HEBREW = range(0x590, 0x600)
lines = {}
for block in pymupdf.open(sys.argv[1])[0].get_text('rawdict')['blocks']:
    for line in block.get('lines', []):
        for span in line['spans']:
            for char in span['chars']:
                lines.setdefault(round(span['origin'][1]), []).append((char['bbox'][0], char['bbox'][2], char['c'], span['size']))
if not lines:
    sys.exit('no letters in the PDF')
for _, chars in sorted(lines.items()):
    if '--letters' in sys.argv:
        print(''.join(letter for _, _, letter, _ in sorted(chars) if not letter.isspace()))
        continue
    words, end = [], None
    for left, right, letter, size in sorted(chars):
        if letter.isspace():
            end = None
            continue
        if end is None or left - end > size / 8:
            words.append('')
        words[-1] += letter
        end = right
    print(' | '.join(word[::-1] if any(ord(letter) in HEBREW for letter in word) else word for word in words))
