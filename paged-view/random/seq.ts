import { PagedView, DEFAULT_SECTION } from '../SRC/src'
import { createDemoViewport } from '../SRC/demo/demoViewport'
const css = 'p{margin:0;line-height:20px;font:16px/20px Arial} td{padding:0;border:0;vertical-align:top} table{border-collapse:collapse;border-spacing:0}'
const w = (b: string) => Math.max(1, b.replace(/<[^>]*>/g, '').length)
const tick = (ms: number) => new Promise(r => setTimeout(r, ms))
const frame = () => new Promise(r => requestAnimationFrame(() => r(0)))
let seed = 1
const rnd = (n: number) => { seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff; return (seed >> 8) % n }
// a kept row as the renderers write it: data-keep-next on its cells' paragraphs (DocxBlockHtmlRenderer); data-row-keep on the row is the Layout branch's
const kept = (html: string) => { if (!html.includes('data-row-keep')) return html; const t = document.createElement('template'); t.innerHTML = html; for (const p of t.content.querySelectorAll('tr[data-row-keep] > td > p')) p.setAttribute('data-keep-next', ''); return t.innerHTML }
let id = 0
const words = (n: number) => Array.from({ length: n }, () => 'w' + (id++) ).join(' ')
let shapes = 'all'
function para(): string {
  const k = rnd(100), a = [rnd(8) === 0 ? ' data-keep-next' : '', rnd(12) === 0 ? ' data-keep-lines' : '', rnd(20) === 0 ? ' data-widow-control="0"' : ''].join('')
  if (shapes === 'plain') return `<p>${words(1 + rnd(80))}</p>`
  if (shapes === 'mid' && k >= 90) { const n = 1 + rnd(12), h = rnd(3) === 0; return `<table>${Array.from({ length: n }, (_, i) => `<tr${h && i === 0 ? ' data-header-row' : ''}${rnd(6) === 0 && i < n - 1 ? ' data-row-keep' : ''}${rnd(8) === 0 ? ' data-cant-split' : ''}><td><p>${words(1 + rnd(20))}</p></td><td><p>${words(1 + rnd(20))}</p></td></tr>`).join('')}</table>` }
  if (shapes === 'mid' && k >= 75) return `<p${a}>${words(1 + rnd(60))}</p>`
  if (k < 60) return `<p${a}>${words(1 + rnd(rnd(6) === 0 ? 400 : 60))}</p>`
  if (k < 66) return `<p></p>`
  if (k < 69) return `<p data-page-break-before>${words(5)}</p>`
  if (k < 72) return `<p>${words(6)}<span class="page-break"></span></p>`
  if (k < 73) return `<p><span class="page-break"></span></p>`
  if (k < 75) return `<p>${words(6)}<span class="page-break"></span>${words(9)}</p>`
  return table(0)
}
function table(depth: number): string {
  const n = 1 + rnd(rnd(4) === 0 ? 50 : 10), hs = rnd(3) === 0 ? 1 + rnd(2) : 0, pat = rnd(4), at = rnd(n), rows: string[] = []
  const cell = (extra = '') => `<td${extra}>${depth === 0 && rnd(14) === 0 ? table(1) : Array.from({ length: rnd(12) === 0 ? 1 + rnd(50) : 1 + rnd(2) }, () => `<p>${words(1 + rnd(8))}</p>`).join('')}</td>`
  if (hs === 2 && rnd(2)) rows.push(`<tr data-header-row${rnd(3) === 0 ? ' data-row-keep' : ''}><td rowspan="2"><p>${words(2)}</p></td>${cell()}</tr>`, `<tr data-header-row>${cell()}</tr>`)
  else for (let h = 0; h < hs; h++) rows.push(`<tr data-header-row${rnd(3) === 0 ? ' data-row-keep' : ''}>${cell()}${cell()}</tr>`)
  let span = 0
  for (let i = 0; i < n; i++) {
    const keep = pat === 0 ? true : pat === 1 ? rnd(4) === 0 : pat === 2 ? i < at : i !== at
    const attrs = `${keep && rnd(2) ? ' data-row-keep' : ''}${rnd(8) === 0 ? ' data-cant-split' : ''}`
    if (span > 0) { rows.push(`<tr${attrs}>${cell()}</tr>`); span--; continue }
    if (rnd(10) === 0 && n - i > 3) { span = 1 + rnd(2); rows.push(`<tr${attrs}>${cell(` rowspan="${span + 1}"`)}${cell()}</tr>`); continue }
    rows.push(`<tr${attrs}>${cell()}${cell()}</tr>`)
  }
  return `<table>${rows.join('')}</table>`
}
type Doc = { blocks: string[]; sections: any[] }
function source(d: Doc, delay: () => number) {
  return { d, knownBlockCount: () => d.blocks.length, isIndexComplete: () => true, scan: async () => d.blocks.length, stylesheet: css, isRightToLeft: false,
    get sections() { return d.sections }, anchors: [], weightsFor: null as any, _w: null as any,
    get weights() { return this._w ??= Int32Array.from(d.blocks, w) }, touch() { this._w = null },
    renderBlocks: async (f: number, c: number) => { const ms = delay(); const at = d.blocks.slice(f, f + c).map(kept); if (ms > 0) await tick(ms); return at.map((html, i) => ({ index: f + i, html })) } } as any
}
const startsOf = (view: any) => view.layout.regions.flatMap((r: any) => r.run ? Array.from({ length: r.run.pages.length }, (_, i) => { const s = r.run.pages.startAt(i), b = Math.round(r.run.pages.bodyHeightAt(i)); return `${s.block}:${s.offset}@${Math.round(s.y0)}${s.repeatsHeader ? 'H' : ''}${s.endsPageBefore ? 'E' : ''}${s.breaksAnywhere ? 'A' : ''}${s.blanksBefore ? 'B' + s.blanksBefore : ''}|${b}|${r.run.pages.geometryAt(i).key}` }) : ['GAP'])
const settled = async (view: any, ms: number) => { const t = performance.now(); let ok = 0; while (performance.now() - t < ms) { const s = view.state(); if (s.isComplete && s.dirtyBlocks === 0 && !s.hasLayoutWork && view.pageInfo().isExact && view.editsPending === 0) { if (++ok > 4) return true } else ok = 0; if (startsOf(view).length > 1500) return false; await tick(15) } return false }
const PAPER = [ { textWidthTwips: 9360, columnLeftTwips: 1440 }, { textWidthTwips: 10800, columnLeftTwips: 720 }, { textWidthTwips: 6480, columnLeftTwips: 2880 }, { topMarginTwips: 720, bottomMarginTwips: 720 }, { topMarginTwips: 1440, bottomMarginTwips: 1440 }, { pageWidthTwips: 15840, pageHeightTwips: 12240, textWidthTwips: 12960, columnLeftTwips: 1440 }, { pageWidthTwips: 12240, pageHeightTwips: 15840, textWidthTwips: 9360, columnLeftTwips: 1440 }, { columnCount: 2 }, { columnCount: 1 } ]
;(window as any).seq = async (s: number, opts: any) => {
  seed = s; id = 0; shapes = opts.shapes ?? 'all'
  const host = document.getElementById('pages')!, log: string[] = []
  const n = 40 + rnd(opts.blocks ?? 160), mode = rnd(2) ? 15 : 11
  const d: Doc = { blocks: Array.from({ length: n }, para), sections: [{ ...DEFAULT_SECTION, wordCompatibilityMode: mode }] }
  if (rnd(2)) d.sections.push({ ...d.sections[0], firstBlockIndex: 10 + rnd(n - 20), ...PAPER[rnd(3)] })
  let slow = 0; const src = source(d, () => slow === 0 ? 0 : rnd(slow))
  let view: any = null; const errs: string[] = []; const oe = console.error; console.error = (...a) => { errs.push(a.map(x => x?.stack ?? (typeof x === 'object' ? JSON.stringify(x) : String(x))).join(' ').slice(0, 300)); oe(...a) }
  const viewport = createDemoViewport(host, () => view)
  view = new PagedView(host, src, { viewport, pagesPerPass: rnd(3) ? undefined : 1 + rnd(3) }); (window as any).view = view
  if (rnd(3)) { if (!await settled(view, 20000)) log.push('INITIAL not settled') } else await tick(rnd(100))
  for (const m of ['blocksChanged', 'blocksChangedInPlace', 'blocksRefetched', 'jumpToBlock', 'goToPage', 'verifyMountedPages', ...((opts.allowed ?? [4]).some((o: number) => o === 4 || o === 5) ? ['sectionsChanged'] : [])]) if (typeof view[m] !== 'function') throw new Error(`view.${m} is not a function`)
  const history: any[] = []
  const wait = async () => { const k = rnd(6); if (k === 0) return; if (k === 1) return tick(rnd(20)); if (k === 2) { for (let i = rnd(6); i >= 0; i--) await frame(); return } if (k === 3) return tick(100 + rnd(300)); if (k === 4) { await settled(view, 8000); return } await tick(rnd(120)) }
  const replace = (first: number, count: number, now: string[]) => { const old = d.blocks.splice(first, count, ...now), delta = now.length - count
    d.sections = d.sections.map((x, i) => i > 0 && x.firstBlockIndex > first + count - 1 ? { ...x, firstBlockIndex: x.firstBlockIndex + delta } : x); src.touch()
    void view.blocksChanged(first, first + count - 1, first + now.length - 1); return old }
  const ops = opts.ops ?? 3 + rnd(8), allowed = opts.allowed ?? [0, 1, 2, 3, 4, 5, 6, 7, 8, 9]
  for (let i = 0; i < ops; i++) {
    const op = allowed[rnd(allowed.length)], N = d.blocks.length, b = rnd(N); slow = rnd(3) === 0 ? 30 : 0
    if (op === 0 || op === 1) { log.push(`edit ${b}`); const old = replace(b, 1, [para()]); history.push(() => replace(b, 1, old)) }
    else if (op === 2) { const k = 1 + rnd(rnd(4) ? 4 : 60); log.push(`ins ${b}+${k}`); replace(b, 1, [d.blocks[b]!, ...Array.from({ length: k }, para)]) }
    else if (op === 3) { let k = 1 + rnd(rnd(4) ? 4 : 30); const lim = d.sections[1]?.firstBlockIndex; k = Math.min(k, N - b - 1, lim > b ? lim - b - 1 : 1e9); if (k > 0 && N > 25) { log.push(`del ${b}..${b + k}`); replace(b, k + 1, [d.blocks[b]!]) } }
    else if (op === 4 || op === 5) { const which = rnd(d.sections.length + 1), p = PAPER[rnd(PAPER.length)]!, all = which === d.sections.length
      const old = d.sections; d.sections = d.sections.map((x, j) => all || j === which ? { ...x, ...p } : x)
      const pairs = all ? [0, N - 1] : which === 0 ? [0, (d.sections[1]?.firstBlockIndex ?? N) - 1] : [d.sections[1].firstBlockIndex, N - 1]
      log.push(`paper ${pairs} ${JSON.stringify(p)}`); void view.sectionsChanged(pairs) ; void old }
    else if (op === 6) { log.push(`jump ${b}`); void view.jumpToBlock(b) }
    else if (op === 7) { const y = rnd(host.scrollHeight); log.push(`scroll ${y}`); host.scrollTop = y }
    else if (op === 8) { const pairs: number[] = []; for (let j = rnd(10); j < N; j += 1 + rnd(30)) { d.blocks[j] = para(); pairs.push(j, j) } if (pairs.length) { log.push(`inplace ${pairs.length / 2}`); src.touch(); void view.blocksChangedInPlace(pairs) } }
    else if (op === 9) { if (history.length) { /* only valid when count unchanged since */ } const e = Math.min(N - 1, b + rnd(30)); log.push(`refetch ${b}-${e}`); void view.blocksRefetched(b, e) }
    await wait()
  }
  slow = 0
  const ok = await settled(view, 25000)
  const st = view.state(), got = startsOf(view), err = st.lastError
  const info = ok ? '' : `NOT SETTLED complete=${st.isComplete} dirty=${st.dirtyBlocks} work=${st.nextTask} exact=${view.pageInfo().isExact} pending=${view.editsPending} cleaning=${view.cleaning} shownRuns=${view.shownRuns}`
  let ver: any[] = []; try { await tick(80); ver = view.verifyMountedPages() ?? [] } catch (e) { ver = [String(e)] }
  const stale = (when: string) => { for (const p of host.querySelectorAll<HTMLElement>('.paged-page')) { const id = `${p.dataset.block}:${p.dataset.offset}`; for (const b of p.querySelectorAll<HTMLElement>('.paged-page-body .paged-block[data-block]')) { const i = Number(b.dataset.block), t = document.createElement('div'); t.innerHTML = d.blocks[i] ?? ''; const x = (b.textContent ?? '').replace(/\u200b/g, ''), y = t.textContent ?? ''; if (!y.includes(x) && !b.querySelector('.paged-repeated-header') ) ver.push(`STALE ${when} page ${id} block ${i} shows ${x.slice(0, 30)} for ${y.slice(0, 30)}`) } } }
  stale('settled'); if (ver.length) { await tick(1500); ver.push('later: ' + JSON.stringify(view.verifyMountedPages())); stale('later') }
  // blank rows in view
  const bl = [...host.querySelectorAll('.paged-page-loading')].length
  let jumpsOk = await Promise.race([view.goToPage(1 + rnd(Math.max(1, got.length))).then(() => true), tick(3000).then(() => false)])
  await tick(80); try { ver.push(...(view.verifyMountedPages() ?? [])) } catch (e) { ver.push(String(e)) }
  view.dispose(); (viewport as any).dispose()
  const fresh = async (ppp?: number) => { let v: any = null; const vp = createDemoViewport(host, () => v); v = new PagedView(host, source(d, () => 0), { viewport: vp, pagesPerPass: ppp }); const o = await settled(v, 25000), r = startsOf(v); v.dispose(); (vp as any).dispose(); return o ? r : ['FRESH NOT SETTLED', ...r.slice(0, 5)] }
  const want = await fresh(), want2 = await fresh(1)
  console.error = oe
  const diff = (a: string[], b: string[]) => { const i = a.findIndex((x, k) => x !== b[k]); return i < 0 && a.length === b.length ? '' : `page ${(i < 0 ? a.length : i) + 1}/${b.length}: ${a.slice(Math.max(0, i - 1), i + 3).join('  ')}  <>  ${b.slice(Math.max(0, i - 1), i + 3).join('  ')}` }
  const parse = (x: string) => x.split('@')[0]!.split(':').map(Number)
  let order = ''; for (let i = 1; i < want.length; i++) { const [a, b] = parse(want[i - 1]!), [c, e] = parse(want[i]!); if (!(c! > a! || (c === a && e! > b!))) { order = `ORDER ${want[i - 1]} ${want[i]}`; break } }
  return { seed: s, mode, n: d.blocks.length, pages: want.length, info, diff: diff(got, want), passDiff: diff(want, want2), order, err: err ?? '', errs: errs.slice(0, 2), ver: ver.slice(0, 2), jumpsOk, bl, any: want.some(x => x.includes('A')), log }
}
