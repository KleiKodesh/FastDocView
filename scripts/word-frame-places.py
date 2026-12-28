#!/usr/bin/env python3
"""The places in the PDFs Word printed of scripts/make-frame-cases.py (scripts/word-frame-probe.ps1), as the table paged-view/playwright/framesCheck.mjs compares with.
   word-frame-places.py <folder of PDFs> > paged-view/playwright/frames-word.json
{case: [[word, left, top, right], ...]}: the first page's (case#2: the second's, of the e- cases) framed words (FRAMEn; right: theirs alone), the first line beside them (text; alone where Word breaks a turned word without a height) and of the body (BODY), in points; top as in the PDF, 2.7 below its line's."""
import glob, json, os, re, subprocess, sys
out = {}
for path in sorted(glob.glob(os.path.join(sys.argv[1], '**', '*.pdf'), recursive=True)):
  pages, name = subprocess.run(['pdftotext', '-bbox', path, '-'], capture_output=True, text=True, check=True).stdout.split('<page ')[1:], os.path.basename(path)[:-4]
  for page, name in zip(pages, (name, name + '#2') if name.startswith('e') else (name,)):
    words = [(t, float(x), float(y), float(r)) for x, y, r, t in re.findall(r'<word xMin="([^"]*)" yMin="([^"]*)" xMax="([^"]*)"[^>]*>([^<]*)<', page)]
    places = [[t, round(x, 1), round(y, 1), round(r, 1)] for t, x, y, r in words if re.match(r'FRAME\d$', t)]
    for kind in ('text', 'BODY'):
        found = sorted((y, x) for t, x, y, r in words if t == kind)
        if found: places.append([kind, round(min(x for y, x in found if y - found[0][0] < 2), 1), round(found[0][0], 1)])
    if any(p[0].startswith('FRAME') for p in places) or 'none' in name or 'empty' in name or name.startswith('v-'): out[name] = places
print('{\n' + ',\n'.join(f'{json.dumps(k)}: {json.dumps(v)}' for k, v in out.items()) + '\n}')
