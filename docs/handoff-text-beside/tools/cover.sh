# cover.sh <tree> <147|131> <from> <count>: words on objects in the hard documents
. /home/user/work/env.sh; B=C$2; cd $1/paged-view; python3 - $2 $3 $4 <<'P'
import sys
s=open("/home/user/fastdocview/paged-view/playwright/keptPagesCheck.mjs",encoding="utf8").read()
a="    const wrong = {}\n    for (const name of await page.evaluate(() => Object.keys(CASES)))"; assert s.count(a)==1
t="""for (const kind of ['plain','margins','columns','columns3','columns-note','rtl-margins']) { let c=0,l=0,t=0,d=[]; for (let seed=%s; seed<%s+%s; seed++) { const g = await page.evaluate(async ([seed,kind]) => { const m = make(seed,kind); let doc; try { doc = await openText(m.blocks, m.sections, { source: { stylesheet: '.word-document p { min-height: 1lh; } .word-document td { vertical-align: top; }' } }); const l = await lettersOf(doc); doc.dispose(); return [l.covered.length+(l.own.length/1000),l.lost.length,l.twice.length] } catch (e) { try{doc?.dispose()}catch{}; return [0,0,0,String(e.message).slice(0,80)] } }, [seed,kind]); c+=g[0]; l+=g[1]; t+=g[2]; d.push(seed+':'+g.join('/')) } console.log(kind, 'covered', c, 'lost', l, 'twice', t, '|', d.join(' ')) }
process.exit(0)
"""%(sys.argv[2],sys.argv[2],sys.argv[3])
open("playwright/_cov%s.mjs"%sys.argv[1],"w",encoding="utf8").write(s.replace(a,t+a))
P
[ -f playwright/endless.mjs ] || cp /home/user/work/moved-up/paged-view/playwright/endless.mjs playwright/
FASTDOCVIEW_DEV_URL=http://127.0.0.1:${P1:-55}$2 PAGED_VIEW_DEMO_PORT=${P2:-60}$2 PAGED_VIEW_BROWSER=${!B} timeout 580 node playwright/_cov$2.mjs --only 'hard documents' 2>&1 | cut -c1-500; rm playwright/_cov$2.mjs
