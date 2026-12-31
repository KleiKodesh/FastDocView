# fz.sh <tree> <browser> <what> <seed> [args]: the measured passes and drawn pages at the end of a random edit run
. /home/user/work/env.sh; B=C$2; cd $1/paged-view; python3 - "$1" $2 <<'P'
import sys
s=open("playwright/keptPagesCheck.mjs",encoding="utf8").read(); t=open("/home/user/work/rev2/traceS.js").read().replace("TREE",sys.argv[1].lstrip("/"))
a="  for (const what of ['beside objects', 'beside high objects'"; assert s.count(a)==1
s=s.replace(a,'page.on("console", m => { const x = m.text(); if (/^PA/.test(x)) console.log(x) })\n'+t+a)
b="        const cut = { halves: 0 }, lost"; assert s.count(b)==1
s=s.replace(b,"""        console.log('PASS ------ end ' + log.join(' ')); console.log('PASTATE ' + JSON.stringify(view.layout.regions.map(r => r.kind === 'gap' ? 'gap' : Array.from({ length: r.run.pages.length }, (_, i) => r.run.pages.startAt(i).block + ':' + r.run.pages.startAt(i).offset + ':' + r.run.pages.startAt(i).y0.toFixed(1) + (r.run.pages.startAt(i).beginsAnew ? 'A' : '') + (r.run.pages.endsAtNextAt(i) ? 'E' : '')).join(' ')))); await window.tellPages(doc); console.log('PA ' + JSON.stringify(doc.sections.map(s => [s.firstBlockIndex, s.start, s.columnCount])) + doc.blocks.map((b, i) => '~B' + i + ' ' + b.html.replace(/w[0-9a-z]+ ?/g, m => /^w[0-9a-z]+ $/.test(m) ? '.' : m)).join(''))
        console.log('PASS ------ again'); { const f = await openText(doc.blocks.slice(), doc.sections.map(x => ({ ...x })), options); await settled(f.view); console.log('PASTATE fresh ' + JSON.stringify(f.view.layout.regions.map(r => r.kind === 'gap' ? 'gap' : Array.from({ length: r.run.pages.length }, (_, i) => r.run.pages.startAt(i).block + ':' + r.run.pages.startAt(i).offset + ':' + r.run.pages.startAt(i).y0.toFixed(1)).join(' ')))); f.dispose() }
"""+b)
open("playwright/_fz%s.mjs"%sys.argv[2],"w",encoding="utf8").write(s)
P
FASTDOCVIEW_DEV_URL=http://127.0.0.1:58$2 PAGED_VIEW_DEMO_PORT=63$2 PAGED_VIEW_BROWSER=${!B} timeout 500 node playwright/_fz$2.mjs --only "^$3\$" --seed $4 --rounds 0.5 ${@:5} 2>&1; rm playwright/_fz$2.mjs
