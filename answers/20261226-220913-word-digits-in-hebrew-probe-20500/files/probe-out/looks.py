import sys, pymupdf
sys.stdout.reconfigure(encoding='utf-8')
parts = []
for block in pymupdf.open(sys.argv[1])[0].get_text('rawdict')['blocks']:
    for line in block.get('lines', []):
        for span in line['spans']:
            for char in span['chars']:
                if not char['c'].isspace(): parts.append((round(char['origin'][1]), char['origin'][0], char['c'], f"{span['font']} {span['size']:.0f}"))
made = []
for _, _, letter, look in sorted(parts):
    if made and made[-1][1] == look: made[-1][0] += letter
    else: made.append([letter, look])
print(' | '.join(f"[{text}] {look}" for text, look in made))
