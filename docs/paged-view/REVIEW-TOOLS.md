# Two checks of the reviewer, to become standing ones (2027-01-01)

As they were sent, not run from this file yet.

```
TOOL 1, "a page filled again stands as a fresh one" (random tables with edits). Put it into keptPagesCheck.mjs inside the `try`, after `const page = await openPage(...)`; it uses window.openText, settled, random and plainSection of that file. Run: node playwright/keptPagesCheck.mjs --only 'rows after edits' --seed 1 --rounds 60 (--scale 1.25). A round is about 4 s. Known red on master: seed 33 at 1; 202, 207, 210, 212, 230, 238 at 1.25.

if (only.test('rows after edits')) { const bad = []
 for (let seed = firstSeed; seed < firstSeed + rounds; seed++) { const r = await page.evaluate(async seed => {
  const next = random(seed * 7919), int = (a, b) => a + Math.floor(next() * (b - a + 1)), of = (...all) => all[int(0, all.length - 1)]; let c = 0
  const w = n => Array.from({ length: n }, () => 'w' + (c++).toString(36) + 'q').join(' '), P = (x, k = 0) => `<p style="margin:0 0 ${k}pt;font:12pt/1.15 Arial">${x}</p>`
  const R = int(20, 60), header = next() < 0.3, cols = [0, 1, 2].map(() => { const o = []; for (let r = 0; r < R;) { const sp = Math.min(R - r, of(1, 2, 3, 5, 8, 14, 25)); o.push([sp, 0]); for (let i = 1; i < sp; i++) o.push([0, 0]); r += sp } return o })
  const td = (x, sp) => `<td${sp > 1 ? ` rowspan="${sp}"` : ''} style="border:1px solid;padding:0 7px;vertical-align:top">${x}</td>`
  const tab = (m = {}) => { c = 1000; let html = header ? `<tr data-header-row="">${[0, 1, 2, 3].map(i => td(P('head' + i + (m.head ?? '')), 1)).join('')}</tr>` : ''
   const rn = random(seed * 31 + 7), ri = (a, b) => a + Math.floor(rn() * (b - a + 1)), more = (r, k) => m.cell === r && m.k === k ? P('added here now') : ''
   for (let r = 0; r < R; r++) { let x = ''; for (let k = 0; k < 3; k++) { const [sp] = cols[k][r]; if (!sp) continue; const ps = ri(1, sp > 1 ? sp * 2 + 1 : 2); x += td(Array.from({ length: ps }, () => P(w(ri(1, 9)))).join('') + more(r, k), sp) } x += td(Array.from({ length: ri(1, 3) }, () => P(w(ri(1, 5)))).join('') + more(r, 3), 1); html += `<tr${seed % 2 ? ' style="break-inside:avoid"' : ''}>${x}</tr>` }
   return { table: 1, html: `<table style="border-collapse:collapse;width:${m.width ?? '100%'};"><tbody>${html}</tbody></table>` } }
  const ref = '<sup class="note-reference" data-note-kind="footnote">1</sup>', before = Array.from({ length: int(0, 12) }, () => ({ html: P(w(int(3, 30)), 8) })), noted = k => ({ html: P('noted words' + ref, 8), note: k }), tail = () => Array.from({ length: 12 }, (_, i) => ({ html: P('tail' + i + ' ' + Array.from({ length: int(3, 40) }, (_, j) => `t${i}x${j}q`).join(' '), 8) }))
  const blocks = [...before, noted(Math.max(1, of(0, 3, 30, 60))), tab(), ...tail()], at = before.length + 1
  const words = doc => { const out = {}; for (const pg of doc.viewport.box.querySelectorAll('.paged-page:not(.paged-page-loading)')) { const b = pg.querySelector('.paged-page-body'), B = b.getBoundingClientRect(), range = document.createRange(), ws = [], it = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); for (let n = it.nextNode(); n; n = it.nextNode()) for (const m of n.data.matchAll(/\S+/g)) { range.setStart(n, m.index); range.setEnd(n, m.index + m[0].length); const r = [...range.getClientRects()].find(r => r.width > 0); if (!r) continue; const y = (r.top + r.bottom) / 2; if (r.left < B.right && r.right > B.left && y > B.top && y < B.bottom) ws.push(m[0] + '@' + Math.round(r.left - B.left) + ',' + Math.round((r.top - B.top) * 2) / 2) } out[pg.dataset.number] = ws.join(' ') + ' H' + Math.round(B.height * 4) / 4 } return out }
  const calm = async doc => { await settled(doc.view); await new Promise(r => setTimeout(r, 120)); await settled(doc.view) }
  const doc = await openText(blocks, [plainSection]); await calm(doc); const inside = (await settled(doc.view)).map((s, i) => [s, i]).filter(([s]) => s.startsWith(at + ':') && !s.endsWith(':0')).map(([, i]) => i); if (!inside.length) { doc.dispose(); return null }
  const row = of(...inside); await doc.viewport.showRow(row, 0); await calm(doc)
  const acts = [['tail letter', () => doc.edit(at + 1, at + 1, [{ html: doc.blocks[at + 1].html.replace('tail0', 'tail0more') }])], ['note longer', () => doc.edit(at - 1, at - 1, [noted(int(1, 75))])], ['note other', () => doc.edit(at - 1, at - 1, [noted(int(1, 75))])], ['cell', () => doc.edit(at, at, [tab({ cell: int(0, R - 1), k: int(0, 3) })])], ['cell back', () => doc.edit(at, at, [tab()])], ['header', () => doc.edit(at, at, [tab({ head: ' much longer words here' })])], ['narrow', () => doc.edit(at, at, [tab({ width: '70%' })])], ['tail out', () => doc.edit(at + 2, at + 4, [])]]
  const did = []; let bad = null
  for (let i = 0; i < 7 && !bad; i++) { const [name, run] = of(...acts); await run(); did.push(name); if (next() < 0.3) { await doc.viewport.showRow(Math.max(0, row + int(-1, 1)), 0); did.push('scroll') } await calm(doc)
   const a = words(doc), fresh = await openText(doc.blocks.slice(), [plainSection]); await calm(fresh); const keys = Object.keys(a), first = Math.min(...keys.map(k => parseInt(k))) - 1; await fresh.viewport.showRow(first, 0); await calm(fresh); let b = words(fresh); if (!keys.every(k => b[k] !== undefined)) { await fresh.viewport.showRow(first + 1, 0); await calm(fresh); b = { ...b, ...words(fresh) } } fresh.dispose()
   for (const k of keys) if (b[k] !== undefined && a[k] !== b[k]) { const x = a[k].split(' '), y = b[k].split(' '); let j = 0; while (x[j] === y[j] && j < x.length) j++; bad = `seed ${seed}: ${did.join(' > ')}: page ${k}, word ${j}: ${x.slice(j, j + 3)}, fresh ${y.slice(j, j + 3)}`; break } }
  doc.dispose(); return bad }, seed); if (r) bad.push(r) }
 tell('rows after edits stand as in a fresh layout', bad.length === 0 ? null : bad.slice(0, 6)) }

TOOL 2, what lies over a word. In the page, for each drawn `pg` (.paged-page, filled); gives the words that are covered; [] is right:
pg => { const b = pg.querySelector('.paged-page-body'), B = b.getBoundingClientRect(), all = [...pg.querySelectorAll('.paged-cut-lines > *')].map(e => [e.getBoundingClientRect(), getComputedStyle(e)]), boxes = all.filter(([, s]) => s.backgroundColor !== 'rgba(0, 0, 0, 0)').map(([r]) => r), lines = all.map(([r, s]) => [r, parseFloat(s.borderTopWidth) || 0]), range = document.createRange(), it = document.createTreeWalker(b, NodeFilter.SHOW_TEXT), out = []
 for (let n = it.nextNode(); n; n = it.nextNode()) for (const m of n.data.matchAll(/\S+/g)) { range.setStart(n, m.index); range.setEnd(n, m.index + m[0].length); const r = [...range.getClientRects()].find(r => r.width > 0 && r.left < B.right && r.right > B.left); if (!r) continue; const y = (r.top + r.bottom) / 2, x = (r.left + r.right) / 2; if (y < B.top - 2 || y > B.bottom + 2) continue
  if (boxes.some(q => x > q.left && x < q.right && y > q.top && y < q.bottom) || lines.some(([q, w]) => w > 0 && x > q.left && x < q.right && q.top < r.bottom - 5 && q.top + w > r.top + 5)) out.push(m[0]) } return out }
It knows the closing layer alone, nothing else that might cover. My 17 files with hits are kind "nest" of the maker I sent to the tables session.
```
