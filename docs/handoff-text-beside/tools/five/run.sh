# run.sh <tree> <browser>
. /home/user/work/env.sh; cd $1/paged-view; python3 - $1 <<'P'
import sys,json
t=sys.argv[1]; s=open('/home/user/work/dev/paged-view/playwright/keptPagesCheck.mjs',encoding='utf8').read(); d=open('/home/user/work/five/five.json').read()
a="  // what random edits and the corpus found beside them, made small\n"; assert s.count(a)==1
s=s.replace(a,"""  { const told = await page.evaluate(`(async () => { const five = ${JSON.stringify(JSON.parse((await import('node:fs')).readFileSync('/home/user/work/five/five.json', 'utf8')))}, out = []
    const options = { source: { stylesheet: '.word-document p { min-height: 1lh; } .word-document td { vertical-align: top; }' } }, sections = five.sections
    const doc = await openText(five.blocks, sections, { ...options, verifyKept: true }); await settled(doc.view)
    const undos = [], starts = d => { const o = []; for (const { run } of d.view.layout.regions) for (let i = 0; i < run.pages.length; i++) { const c = run.pages.at ? run.pages.at(i) : null; o.push(c ? c.block + ':' + c.offset.toFixed(1) : '?') } return o }
    const read = async d => ({ pages: d.view.strip.length, starts: Array.from({ length: d.view.strip.length }, (_, e) => d.view.strip.isPage(e) ? d.view.pageContent(e).page.start : null).map(c => c && c.block + ':' + Math.round(c.offset)), astray: await wordsAstray(d, true) })
    for (const step of five.steps) { if (step.undo) { await undos.at(-1)(); undos.length = 0 } else undos.push(await doc.edit(step.first, step.last, step.added)); await settled(doc.view); out.push(doc.view.pageInfo().total) }
    const kept = await read(doc), fresh = await openText(doc.blocks, doc.sections, options); await settled(fresh.view)
    const other = await read(fresh); return { totals: out, same: JSON.stringify(kept.starts) === JSON.stringify(other.starts), kept, other } })()`); console.log('FIVE ' + JSON.stringify(told)) }
"""+a)
open(t+'/paged-view/playwright/_five.mjs','w',encoding='utf8').write(s)
P
[ -f playwright/endless.mjs ] || { cp /home/user/work/dev/paged-view/playwright/endless.mjs playwright/; own=1; }
FASTDOCVIEW_DEV_URL=http://127.0.0.1:5948 PAGED_VIEW_DEMO_PORT=6048 PAGED_VIEW_BROWSER=$2 timeout 200 node playwright/_five.mjs --only nothing 2>&1 | grep -v "^PASS" | cut -c1-1800
rm playwright/_five.mjs; [ -n "$own" ] && rm playwright/endless.mjs; true
