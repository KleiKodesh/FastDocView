# enter.sh <tree> <browser>
. /home/user/work/env.sh; cd $1/paged-view; python3 - $1 <<'P'
import sys
t=sys.argv[1]; s=open('/home/user/work/dev/paged-view/playwright/keptPagesCheck.mjs',encoding='utf8').read()
a="  // what random edits and the corpus found beside them, made small\n"; assert s.count(a)==1
i=s.index("newPage("); j=s.index("\n",i)
s=s[:j]+"""
  await page.route('**/src/pagedFloats.ts*', async route => { const r = await route.fetch(); let b = await r.text()
    b = b.replace(/export function forgetLayout\\(container\\) \\{/, m => m + ' (window.__n ??= {}).forget = (window.__n.forget ?? 0) + 1;').replace(/export function fitPage\\([^)]*\\) \\{/, m => m + ' (window.__n ??= {}).fitPage = (window.__n.fitPage ?? 0) + 1;').replace(/export function fitFloats\\([^)]*\\) \\{/, m => m + ' (window.__n ??= {}).fitFloats = (window.__n.fitFloats ?? 0) + 1;')
    await route.fulfill({ response: r, body: b }) })"""+s[j:]
s=s.replace(a,"""  for (const perPage of [0, 1, 10, 50]) for (const every of [false, true]) { const told = await page.evaluate(`(async () => { let n = 0
    const perPage = ${perPage}, every = ${every}, one = k => '<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%279%27 height=%279%27/%3E" style="float:' + (k % 2 ? 'right' : 'left') + ';width:20px;height:24px;margin:0 4px">'
    const blocks = Array.from({ length: 1000 }, (_, i) => { const at = i % 32, page = Math.floor(i / 32), count = perPage && (every || page === 0) ? Math.floor((at + 1) * perPage / 32) - Math.floor(at * perPage / 32) : 0
      return { html: '<p style="margin:0 0 8px;font:16px/20px Arial">' + Array.from({ length: count }, (_, k) => one(k)).join('') + 'lorem ipsum dolor sit amet</p>' } })
    const doc = await openText(blocks, [plainSection], { pagesPerPass: 6 }); await settled(doc.view); await doc.viewport.showRow(0, 0); await new Promise(r => setTimeout(r, 200))
    const layout = doc.view.layout, m = layout.measurer, measure = m.measure, plan = layout.planBlocksChanged, build = doc.view.buildPage; let c = null, inPlan = false
    m.measure = function (...a) { const before = window.__n?.forget ?? 0, r = measure.apply(this, a); if (c) c.passes.push((inPlan ? '' : 'after:') + a[3].filter(i => !i.kept).length + ' blocks/' + this.box.querySelectorAll('img').length + ' objects/' + ((window.__n?.forget ?? 0) - before) + ' laid out anew') ; return r }
    layout.planBlocksChanged = async function (...a) { inPlan = true; try { return await plan.apply(this, a) } finally { inPlan = false; if (c) c.planned = 1 } }
    const out = []
    for (const at of [3, 4, 5]) { await settled(doc.view); window.__n = {}; c = { passes: [] }; const p = doc.edit(at, at, [{ words: 0 }, blocks[at]]); await p; const n = { ...window.__n }; out.push({ passes: c.passes, ...n }); c = null }
    doc.dispose(); return out })()`); console.log('ENTER ' + perPage + (every ? ' every page ' : ' page 1 only ') + JSON.stringify(told.slice(1))) }
"""+a)
open(t+'/paged-view/playwright/_enter.mjs','w',encoding='utf8').write(s)
P
[ -f playwright/endless.mjs ] || { cp /home/user/work/dev/paged-view/playwright/endless.mjs playwright/; own=1; }
FASTDOCVIEW_DEV_URL=http://127.0.0.1:5948 PAGED_VIEW_DEMO_PORT=6048 PAGED_VIEW_BROWSER=$2 timeout 300 node playwright/_enter.mjs --only nothing 2>&1 | grep -v "^PASS" | cut -c1-900
rm playwright/_enter.mjs; [ -n "$own" ] && rm playwright/endless.mjs; true
