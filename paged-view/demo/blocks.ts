import { DEFAULT_SECTION, PagedView, type PagedDocumentSource } from '../src'
import { createDemoViewport } from './demoViewport'

// The Pages view over blocks a check writes itself (playwright/tableKeepCheck.mjs), without a document: 43 lines of 20 px a page.
// A paragraph with data-line="<n>" is one line the check follows.
const STYLES = 'p { margin: 0; font: 16px/20px Arial; } td { padding: 0; border: 0; vertical-align: top; } table { border-collapse: collapse; border-spacing: 0; }'

export interface BlocksResult { isComplete: boolean; error: string; starts: { block: number; offset: number; y0: number; repeatsHeader?: boolean; breaksAnywhere?: boolean }[]; missing: string[]; problems: string[]; /** Per drawn page, the widths of the first row it shows of its first block's table. */ columns: string[]; milliseconds: number; /** ...until the pages in view and near it are drawn too. */ drawnAfter: number }

/** The page starts of `blocks`; with `isDrawn` every page is shown too: the lines on none of them, and pages that do not end where the next begins. */
async function layOut(blocks: string[], wordCompatibilityMode: number | null, pagesPerPass?: number, isDrawn = false, milliseconds = 20_000): Promise<BlocksResult> {
  const host = document.getElementById('pages')!
  let view: PagedView | null = null
  const viewport = createDemoViewport(host, () => view)
  const source = {
    knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: STYLES, isRightToLeft: false,
    sections: [{ ...DEFAULT_SECTION, wordCompatibilityMode }], anchors: [], weights: Int32Array.from(blocks, html => Math.max(1, html.replace(/<[^>]*>/g, '').length)),
    renderBlocks: async (first: number, count: number) => blocks.slice(first, first + count).map((html, i) => ({ index: first + i, html })),
  } as unknown as PagedDocumentSource
  let changedAt = 0
  const drawing = new MutationObserver(() => { changedAt = performance.now() })
  drawing.observe(host, { childList: true, subtree: true })
  view = new PagedView(host, source, { viewport, pagesPerPass })
  const { layout } = view as unknown as { layout: { regions: { run?: { pages: { length: number; startAt(i: number): BlocksResult['starts'][number] } } }[] } }
  const startsNow = () => layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => run.pages.startAt(i)) : [])
  // (a layout without end: stopped at a page count no check has)
  const began = performance.now()
  for (; !view.state().isComplete && performance.now() - began < milliseconds && startsNow().length < 1200 && !view.state().lastError;) await new Promise(resolve => setTimeout(resolve, 5))
  const { isComplete, lastError } = view.state(), starts = startsNow()
  const result: BlocksResult = { isComplete, error: lastError ? String(lastError) : '', starts, missing: [], problems: [], columns: [], milliseconds: Math.round(performance.now() - began), drawnAfter: 0 }
  if (!isDrawn) for (const quietSince = performance.now(); performance.now() - Math.max(quietSince, changedAt) < 150;) await new Promise(resolve => setTimeout(resolve, 5))
  drawing.disconnect()
  result.drawnAfter = Math.max(result.milliseconds, Math.round(changedAt - began))
  if (isDrawn && isComplete) {
    const seen = new Set<string>()
    for (let i = 0; i < starts.length; i++) {
      await view.goToPage(i + 1)
      const find = () => host.querySelector(`.paged-page[data-block="${starts[i]!.block}"][data-offset="${starts[i]!.offset}"]:not(.paged-page-loading)`)
      for (let tries = 0; tries < 200 && !find(); tries++) await new Promise(resolve => setTimeout(resolve, 10))
      const area = find()?.querySelector('.paged-page-body')?.getBoundingClientRect()
      if (!area) { result.problems.push(`page ${i + 1} is not drawn`); continue }
      const row = [...find()!.querySelectorAll<HTMLTableRowElement>('.paged-page-body > .paged-block:first-child tr')].find(one => one.getBoundingClientRect().height > 0)
      if (row) result.columns.push([...row.cells].map(cell => Math.round(cell.getClientRects()[0]?.width ?? 0)).join('/'))
      for (const line of find()!.querySelectorAll<HTMLElement>('[data-line]')) {
        const rect = line.getBoundingClientRect()
        if (rect.height > 0 && rect.left < area.right && rect.right > area.left && rect.top > area.top - 1 && rect.bottom < area.bottom + 1) seen.add(line.dataset.line!)
      }
      result.problems.push(...(view.verifyMountedPages() ?? []).map(problem => JSON.stringify(problem)))
    }
    for (const html of blocks) for (const [, line] of html.matchAll(/data-line="(\d+)"/g)) if (!seen.has(line!)) result.missing.push(line!)
  }
  view.dispose(); viewport.dispose()
  return result
}

/** How long each of `count` jumps over the pages of the first block takes, the layout of `blocks` finished, from the call to the page drawn (ms); null: not laid out in time. */
async function jumps(blocks: string[], count: number, milliseconds: number): Promise<number[] | null> {
  const host = document.getElementById('pages')!
  let view: PagedView | null = null
  const viewport = createDemoViewport(host, () => view)
  const source = {
    knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: STYLES, isRightToLeft: false,
    sections: [{ ...DEFAULT_SECTION, wordCompatibilityMode: 15 }], anchors: [], weights: Int32Array.from(blocks, html => Math.max(1, html.replace(/<[^>]*>/g, '').length)),
    renderBlocks: async (first: number, count: number) => blocks.slice(first, first + count).map((html, i) => ({ index: first + i, html })),
  } as unknown as PagedDocumentSource
  view = new PagedView(host, source, { viewport })
  const pause = () => new Promise(resolve => setTimeout(resolve, 0)), began = performance.now(), { layout } = view as unknown as { layout: { regions: { run?: { pages: { length: number; startAt(i: number): { block: number; offset: number } } } }[] } }
  while (!view.state().isComplete && performance.now() - began < milliseconds) await new Promise(resolve => setTimeout(resolve, 20))
  const times: number[] = []
  if (view.state().isComplete) {
    const { pages } = layout.regions[0]!.run!
    await new Promise(resolve => setTimeout(resolve, 500))
    let tableEnd = 0
    while (tableEnd < pages.length && pages.startAt(tableEnd).block === 0) tableEnd++
    // (far from the pages in view and from one another)
    for (let i = 0; i < count; i++) {
      const page = 2 + Math.floor((tableEnd - 4) * ((i * 0.38 + 0.5) % 1)), { block, offset } = pages.startAt(page), from = performance.now()
      await view.goToPage(page + 1)
      while (!host.querySelector(`.paged-page[data-block="${block}"][data-offset="${offset}"]:not(.paged-page-loading)`) && performance.now() - from < 20_000) await pause()
      times.push(Math.round(performance.now() - from))
      await new Promise(resolve => setTimeout(resolve, 300))
    }
  }
  view.dispose(); viewport.dispose()
  return times.length > 0 ? times : null
}
;(window as unknown as { __pagedBlocksTest: unknown }).__pagedBlocksTest = { layOut, jumps }
