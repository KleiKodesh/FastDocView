# timeit.sh <tree> <b>: ms to lay out hard documents (median of 3), check file of the main tree
. /home/user/work/env.sh; B=C$2; cd $1/paged-view; python3 - $2 <<'P'
import sys
s=open("/home/user/fastdocview/paged-view/playwright/keptPagesCheck.mjs",encoding="utf8").read()
a="    const wrong = {}\n    for (const name of await page.evaluate(() => Object.keys(CASES)))"; assert s.count(a)==1
t='''console.log('TIME ' + await page.evaluate(async () => { const out = []; for (const [n, k] of [[2000,'plain'],[2001,'plain'],[2000,'columns'],[2001,'columns'],[2000,'plain-low'],[2001,'plain-low'],[2003,'plain-low'],[2004,'columns-low'],[2005,'columns3-low-note']]) { const { blocks, sections } = make(n, k), ms = []; let pages = 0; for (let i = 0; i < 3; i++) { const b = performance.now(), doc = await openText(blocks, sections, OPT); await settled(doc.view); ms.push(performance.now() - b); pages = (await starts(doc.view)).length; doc.dispose() } out.push(n + ' ' + k + ' ' + Math.round(ms.sort((a, b) => a - b)[1]) + 'ms/' + pages) } return out.join(' | ') })); process.exit(0)\n'''
open("playwright/_ti%s.mjs"%sys.argv[1],"w",encoding="utf8").write(s.replace("const OPT = {}","const OPT = window.OPT = {}").replace(a,t+a))
P
FASTDOCVIEW_DEV_URL=http://127.0.0.1:56$2 PAGED_VIEW_DEMO_PORT=61$2 PAGED_VIEW_BROWSER=${!B} timeout 280 node playwright/_ti$2.mjs --only 'hard documents' 2>&1 | tail -25 | cut -c1-900; rm playwright/_ti$2.mjs
