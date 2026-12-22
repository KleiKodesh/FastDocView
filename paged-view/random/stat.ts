import { PagedView, DEFAULT_SECTION } from '../SRC/src'
import { createDemoViewport } from '../SRC/demo/demoViewport'
const css = 'p{margin:0;line-height:20px;font:16px/20px Arial;min-height:20px} td{padding:0;border:0;vertical-align:top} table{border-collapse:collapse;border-spacing:0}'
const tick = (ms: number) => new Promise(r => setTimeout(r, ms))
const PH = { textWidthTwips: 9360, columnLeftTwips: 1440 }
// a kept row as the renderers write it: data-keep-next on its cells' paragraphs (DocxBlockHtmlRenderer); data-row-keep on the row is the Layout branch's
const kept = (html: string) => { if (!html.includes('data-row-keep')) return html; const t = document.createElement('template'); t.innerHTML = html; for (const p of t.content.querySelectorAll('tr[data-row-keep] > td > p')) p.setAttribute('data-keep-next', ''); return t.innerHTML }
export async function lay(blocks: string[], section: any, ppp: number | undefined, draw: boolean, ms = 6000) {
  blocks = blocks.map(kept); const host = document.getElementById('pages')!; let view: any = null; const viewport: any = createDemoViewport(host, () => view)
  const sections = (section.sections ?? [{ firstBlockIndex: 0 }]).map((x: any) => ({ ...DEFAULT_SECTION, ...section.all, ...x }))
  const source: any = { knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: (window as any).__css ?? css, isRightToLeft: false, sections, anchors: [],
    weights: Int32Array.from(blocks, b => Math.max(1, b.replace(/<[^>]*>/g, '').length)), renderBlocks: async (f: number, c: number) => blocks.slice(f, f + c).map((html, i) => ({ index: f + i, html })) }
  view = new PagedView(host, source, { viewport, pagesPerPass: ppp })
  const raw = () => view.layout.regions.flatMap((r: any) => r.run ? Array.from({ length: r.run.pages.length }, (_, i) => r.run.pages.startAt(i)) : [])
  const t = performance.now(); let k = 0
  while (!view.state().isComplete && performance.now() - t < ms && (++k % 20 || raw().length < 900)) await tick(4)
  const ok = view.state().isComplete, st = raw(), out: any = { ok, n: st.length, err: String(view.state().lastError ?? ''), starts: st.map((s: any) => `${s.block}:${s.offset}@${Math.round(s.y0)}${s.repeatsHeader ? 'H' : ''}${s.endsPageBefore ? 'E' : ''}${s.breaksAnywhere ? 'A' : ''}${s.blanksBefore ? 'B' + s.blanksBefore : ''}`), missing: [], twice: [], ver: [] }
  out.order = ''; for (let i = 1; i < st.length; i++) if (!(st[i].block > st[i - 1].block || (st[i].block === st[i - 1].block && st[i].offset > st[i - 1].offset))) { out.order = `${out.starts[i - 1]} ${out.starts[i]}`; break }
  const seenPages = new Set<string>()
  if (draw && ok) {
    const seen = new Map<string, number[]>()
    for (let i = 0; i < st.length; i++) {
      // find the strip's page by jumping to its place
      view.goToPage(i + 1)
      const find = () => host.querySelector(`.paged-page[data-block="${st[i].block}"][data-offset="${st[i].offset}"]:not(.paged-page-loading)`)
      for (let q = 0; q < 100 && !find(); q++) await tick(5)
      const pg = find(); if (!pg) { out.ver.push(`page ${i + 1} not drawn`); continue }
      const a = pg.querySelector('.paged-page-body')!.getBoundingClientRect(); if ((window as any).__rects) ((window as any).__rects)[st[i].block + ':' + st[i].offset] = [...pg.querySelectorAll<HTMLElement>('[data-l]')].map(q => { const f = [...q.getClientRects()].filter(r => r.height > 0)[0]; return f ? [q.dataset.l, Math.round(f.left - a.left), Math.round(f.top - a.top)] : [q.dataset.l, '-'] })
      for (const p of pg.querySelectorAll<HTMLElement>('[data-l]')) { const r = [...p.getClientRects()].filter(r => r.height > 0); const f = r[0]
        if (!f) continue; const rest = p.closest('.paged-cut-rest'); if (rest && f.top < rest.getClientRects()[0]!.top - 1) continue
        if (f.left < a.right && f.right > a.left && f.top > a.top - 1 && f.top < a.bottom - 1) { const id = p.dataset.l!; if (!p.closest('tr[data-header-row]')) seenPages.add(`${id}:${i + 1}`); if (p.closest('tr[data-header-row]') && seen.has(id)) continue; seen.set(id, [...(seen.get(id) ?? []), i + 1]) } }
      out.ver.push(...(view.verifyMountedPages() ?? []).map((x: any) => JSON.stringify(x)))
    }
    for (const b of blocks) for (const [, l] of b.matchAll(/data-l="(\d+)"/g)) { const s = seen.get(l!); if (!s) out.missing.push(l); else if (s.length > 1) out.twice.push(`${l}:${s}`) }
  }
  out.on = draw && ok ? [...seenPages].sort().join(' ') : ''; view.dispose(); viewport.dispose(); return out
}
;(window as any).lay = lay
