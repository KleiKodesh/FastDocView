#!/usr/bin/env python3
"""The places in the PDFs Word printed of scripts/make-frame-cases.py (scripts/word-frame-probe.ps1), as the table paged-view/playwright/framesCheck.mjs compares with.
   word-frame-places.py <folder of PDFs> > paged-view/playwright/frames-word.json
{case: [[word, left, top, right], ...]}: the first page's framed words (FRAMEn; right: theirs alone), the first line beside them (text) and of the body (BODY), in points; top as in the PDF, 2.7 below its line's."""
import glob, json, os, re, subprocess, sys
out = {}
for path in sorted(glob.glob(os.path.join(sys.argv[1], '**', '*.pdf'), recursive=True)):
    page = subprocess.run(['pdftotext', '-bbox', path, '-'], capture_output=True, text=True, check=True).stdout.split('<page ')[1]
    words = [(t, float(x), float(y), float(r)) for x, y, r, t in re.findall(r'<word xMin="([^"]*)" yMin="([^"]*)" xMax="([^"]*)"[^>]*>([^<]*)<', page)]
    places = [[t, round(x, 1), round(y, 1), round(r, 1)] for t, x, y, r in words if re.match(r'FRAME\d$', t)]
    for kind in ('text', 'BODY'):
        found = sorted((y, x) for t, x, y, r in words if t == kind)
        if found: places.append([kind, round(min(x for y, x in found if y - found[0][0] < 2), 1), round(found[0][0], 1)])
    if any(p[0].startswith('FRAME') for p in places) or 'none' in path: out[os.path.basename(path)[:-4]] = places
print('{\n' + ',\n'.join(f'{json.dumps(k)}: {json.dumps(v)}' for k, v in out.items()) + '\n}')
