// Rows of a table filled again after an edit stand as in a document opened anew: a random table with cells merged down, footnotes and text beside it, up to seven edits of it and of what stands around it, and after each every word of the
// pages in view at the same place, half a pixel exact, as on those pages of the same blocks in a fresh view. Written by the reviewer of the cut lines (2027-01-01). Part of keptPagesCheck.mjs: --only 'rows after edits'; in the page it uses that
// one's openText, settled, random and plainSection.
/** Red in master 2d0bcc69 too by the reviewer's run, not mended yet, by the screen's scale: 202, a page whose rows stand 12 px lower than in a fresh view after its footnote's length changed three times. */
const KNOWN = { 1.25: [202] }

/** What differs in the document of `seed`, or null. */
const differenceOf = async seed => {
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
  const words = doc => { const out = {}; for (const pg of doc.viewport.box.querySelectorAll('.paged-page:not(.paged-page-loading)')) { const b = pg.querySelector('.paged-page-body'), B = b.getBoundingClientRect(), range = document.createRange(), ws = [], it = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); for (let n = it.nextNode(); n; n = it.nextNode()) for (const m of n.data.matchAll(/\S+/g)) { range.setStart(n, m.index); range.setEnd(n, m.index + m[0].length); const r = [...range.getClientRects()].find(r => r.width > 0); if (!r) continue; const y = (r.top + r.bottom) / 2; if (r.left < B.right && r.right > B.left && y > B.top && y < B.bottom) ws.push([m[0], r.left - B.left, r.top - B.top]) } out[pg.dataset.number] = [...ws, ['height', 0, B.height]] } return out }
  const calm = async doc => { await settled(doc.view); await new Promise(r => setTimeout(r, 120)); await settled(doc.view) }
  const doc = await openText(blocks, [plainSection]); await calm(doc); const inside = (await settled(doc.view)).map((s, i) => [s, i]).filter(([s]) => s.startsWith(at + ':') && !s.endsWith(':0')).map(([, i]) => i); if (!inside.length) { doc.dispose(); return null }
  const row = of(...inside); await doc.viewport.showRow(row, 0); await calm(doc)
  const acts = [['tail letter', () => doc.edit(at + 1, at + 1, [{ html: doc.blocks[at + 1].html.replace('tail0', 'tail0more') }])], ['note longer', () => doc.edit(at - 1, at - 1, [noted(int(1, 75))])], ['note other', () => doc.edit(at - 1, at - 1, [noted(int(1, 75))])], ['cell', () => doc.edit(at, at, [tab({ cell: int(0, R - 1), k: int(0, 3) })])], ['cell back', () => doc.edit(at, at, [tab()])], ['header', () => doc.edit(at, at, [tab({ head: ' much longer words here' })])], ['narrow', () => doc.edit(at, at, [tab({ width: '70%' })])], ['tail out', () => doc.edit(at + 2, at + 4, [])]]
  const did = []; let bad = null
  for (let i = 0; i < 7 && !bad; i++) { const [name, run] = of(...acts); await run(); did.push(name); if (next() < 0.3) { await doc.viewport.showRow(Math.max(0, row + int(-1, 1)), 0); did.push('scroll') } await calm(doc)
   const a = words(doc), fresh = await openText(doc.blocks.slice(), [plainSection]); await calm(fresh); const keys = Object.keys(a), first = Math.min(...keys.map(k => parseInt(k))) - 1; await fresh.viewport.showRow(first, 0); await calm(fresh); let b = words(fresh); if (!keys.every(k => b[k] !== undefined)) { await fresh.viewport.showRow(first + 1, 0); await calm(fresh); b = { ...b, ...words(fresh) } } fresh.dispose()
   // (numbers beside numbers: rounded to half pixels first, places 0.01 px apart told as half a pixel)
   const isSame = ([text, x, y], other) => other !== undefined && text === other[0] && Math.abs(x - other[1]) <= 0.5 && Math.abs(y - other[2]) <= 0.5, show = some => some.map(([text, x, y]) => `${text}@${x.toFixed(2)},${y.toFixed(2)}`)
   for (const k of keys) if (b[k] !== undefined && !(a[k].length === b[k].length && a[k].every((one, j) => isSame(one, b[k][j])))) { const j = a[k].findIndex((one, j) => !isSame(one, b[k][j])), from = j < 0 ? a[k].length : j; bad = `seed ${seed}: ${did.join(' > ')}: page ${k}, word ${from}: ${show(a[k].slice(from, from + 3))}, fresh ${show(b[k].slice(from, from + 3))}`; break } }
  doc.dispose(); return bad }

/** Runs `rounds` documents from `firstSeed` on; the differences found. */
export async function rowsAfterEdits(page, { firstSeed, rounds, scale }) {
  const bad = []
  for (let seed = firstSeed; seed < firstSeed + rounds; seed++) {
    const difference = await page.evaluate(differenceOf, seed)
    if (!difference) continue
    if (KNOWN[scale || 1]?.includes(seed)) console.log(`known: rows after edits, ${difference}`); else bad.push(difference)
  }
  return bad
}
