# rev2.sh <tree> <browser> [args]: the reviewer's cases (KINDS.. from the environment)
. /home/user/work/env.sh; B=C$2; cd $1/paged-view/playwright; cp /home/user/work/rev2/tail.txt /home/user/work/rev2/build.mjs .; [ -f endless.mjs ] || cp /home/user/work/moved-up/paged-view/playwright/endless.mjs .
node build.mjs; if [ -n "$CASE" ]; then python3 - "$CASE" "$1" <<P
import sys
s=open("besideRandom.mjs").read(); t=open("/home/user/work/rev2/trace.js").read().replace("TREE",sys.argv[2].lstrip("/"))
i=s.index("  const env = process.env, say")
s=s[:i]+"page.on(\"console\", m => { const x = m.text(); if (/^PA/.test(x)) console.log(x) })\n"+t+"await page.evaluate(async name => { window.HEIGHTS = [30,90,420,700,880,925,930,931,940,1000,1900]; const c = CASES[name] ?? make(Number(name.split(String.fromCharCode(58))[0]), name.split(String.fromCharCode(58))[1]), O = { source: { stylesheet: '.word-document p { min-height: 1lh; } .word-document td { vertical-align: top; }' } }, doc = await openText(c.blocks, c.sections, O); await settled(doc.view); await tellPages(doc); for (const s of c.steps ?? []) { console.log('PASS ------ edit'); await doc.edit(s.first, s.last, s.added); await settled(doc.view); await tellPages(doc); console.log('PASS ------ fresh'); const f = await openText(doc.blocks, doc.sections, O); await settled(f.view); await tellPages(f) } }, \""+sys.argv[1]+"\"); process.exit(0)\n"+s[i:]
open("besideRandom.mjs","w").write(s)
P
fi; mv besideRandom.mjs _rev$2.mjs; rm -f tail.txt build.mjs
cd ..; FASTDOCVIEW_DEV_URL=http://127.0.0.1:57$2 PAGED_VIEW_DEMO_PORT=62$2 PAGED_VIEW_BROWSER=${!B} timeout ${T:-560} node playwright/_rev$2.mjs ${@:3} 2>&1 | cut -c1-${W:-420}; rm playwright/_rev$2.mjs
