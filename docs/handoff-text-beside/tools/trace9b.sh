# trace9.sh <tree> <147|131> <case or seed:kind> : the measured flow and the drawn pages of a hard document (check file of the main tree)
. /home/user/work/env.sh; B=C$2; cd $1/paged-view; python3 - "$3" "$1" $2 <<'P'
import sys
s=open("/home/user/fastdocview/paged-view/playwright/keptPagesCheck.mjs",encoding="utf8").read(); t=open("/home/user/work/rev2/traceS.js").read().replace("TREE",sys.argv[2].lstrip("/"))
s=s.replace("const OPT = { decorate", "const OPT = window.OPT = { decorate"); a="    const wrong = {}\n    for (const name of await page.evaluate(() => Object.keys(CASES)))"; assert s.count(a)==1
import os
t=(("await page.evaluate(() => { window.DUMP = [%s] })\n" % os.environ["DUMP"]) if os.environ.get("DUMP") else "")+'page.on("console", m => { const x = m.text(); if (/^PA/.test(x)) console.log(x) })\n'+t+"await page.evaluate(async name => { const [n, kind] = name.split(':'), c = CASES[name] ?? make(Number(n), kind); const doc = await openText(c.blocks, c.sections, { PPPX ...window.OPT }); console.log('PA ' + JSON.stringify(c.sections.map(s => [s.firstBlockIndex, s.start, s.columnCount])) + c.blocks.map((b, i) => '~B' + i + ' ' + b.html.replace(/w[0-9a-z]+q ?/g, '.')).join('')); await settled(doc.view); await window.tellPages(doc) }, "+repr(sys.argv[1])+")\nprocess.exit(0)\n"
open("playwright/_tr%s.mjs"%sys.argv[3],"w",encoding="utf8").write(s.replace(a,t+a))
P
[ -n "$PPP" ] && sed -i "s/PPPX/pagesPerPass: $PPP,/" playwright/_tr$2.mjs || sed -i "s/PPPX//" playwright/_tr$2.mjs
FASTDOCVIEW_DEV_URL=http://127.0.0.1:56$2 PAGED_VIEW_DEMO_PORT=61$2 PAGED_VIEW_BROWSER=${!B} timeout 300 node playwright/_tr$2.mjs --only 'hard documents' ${@:4} 2>&1; rm playwright/_tr$2.mjs
