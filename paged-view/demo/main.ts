import { layoutFontwork, PagedView, placeTabs, withEndnotes, type PagedPageList, type PagedScrollMode, type PagedSpreadMode } from '../src'
import { devServerEndnotes, openDevServerSource } from './devServerSource'
import { createDemoViewport } from './demoViewport'

// The paged view on its own (no app): open a file through the dev server, scroll, zoom, jump.
// window.__pagedViewTest drives it from Playwright (playwright/pagedViewCheck.mjs).

const host = document.getElementById('pages') as HTMLElement
const status = document.getElementById('status') as HTMLElement
let view: PagedView | null = null
let close: (() => Promise<void>) | null = null
let documentId = ''
let viewport: ReturnType<typeof createDemoViewport> | null = null

async function open(path: string) {
  view?.dispose()
  viewport?.dispose()
  await close?.()
  const began = performance.now()
  const source = await openDevServerSource(path)
  close = () => source.close()
  documentId = source.id
  host.scrollTop = 0
  viewport = createDemoViewport(host, () => view)
  // ?verifyY0: every y0 found without the probe is checked against it (playwright/layoutGolden.mjs --verify-y0)
  // ?pagesPerPass=<n>: another pass size (playwright/layoutGolden.mjs --pages-per-pass): the page starts must not change
  const parameters = new URLSearchParams(location.search)
  const pagesPerPass = Number(parameters.get('pagesPerPass')) || undefined
  view = new PagedView(host, withEndnotes(source, devServerEndnotes(source.id)), { viewport, verifyY0: parameters.has('verifyY0'), pagesPerPass, decorate: (root) => { placeTabs(root); layoutFontwork(root) } })
  await view.ready
  const firstPageMilliseconds = performance.now() - began
  status.textContent = `${path}: first page ${firstPageMilliseconds.toFixed(0)} ms`
  return { firstPageMilliseconds }
}

// the reader stopped: pages whose blocks could not be read are tried again
host.addEventListener('scrollend', () => view?.viewportMoved())

const form = document.getElementById('open') as HTMLFormElement
form.addEventListener('submit', event => { event.preventDefault(); void open((form.elements.namedItem('path') as HTMLInputElement).value) })
document.getElementById('zoom-in')!.addEventListener('click', () => view?.setZoom(view.getZoom() * 1.25))
document.getElementById('zoom-out')!.addEventListener('click', () => view?.setZoom(view.getZoom() / 1.25))
setInterval(() => {
  if (!view) return
  const state = view.state()
  const pages = state.visiblePages.map(page => (page.isExact ? '' : '≈') + page.ordinal).join(', ')
  document.getElementById('info')!.textContent = `pages ${pages} of ${state.isComplete ? '' : '≈'}${state.estimatedTotalPages} · measured ${state.measuredPages} in ${state.measureMilliseconds} ms`
}, 250)

;(window as unknown as { __pagedViewTest: unknown }).__pagedViewTest = {
  open,
  state: () => view?.state(),
  view: () => view,
  jumpToBlock: (block: number) => view?.jumpToBlock(block),
  setZoom: (zoom: number) => view?.setZoom(zoom),
  setArrangement: (scrollMode: PagedScrollMode, spread: PagedSpreadMode) => view?.setArrangement(scrollMode, spread),
  verify: () => view?.verifyMountedPages(),
  goToPage: (page: number) => view?.goToPage(page),
  pageInfo: () => view?.pageInfo(),
  // every measured page's start (with its body height and notes when they differ from a plain page), for checks
  pageStarts: () => (view as unknown as { layout: { regions: { kind: string; run?: { pages: PagedPageList } }[] } } | null)?.layout.regions
    .flatMap(region => {
      const pages = region.run?.pages
      if (!pages) return []
      return Array.from({ length: pages.length }, (_, i) => {
        const notes = pages.notesAt(i)
        return { ...pages.startAt(i), bodyHeight: pages.bodyHeightAt(i), notes: notes.length > 0 ? notes : undefined }
      })
    }),
  /**
   * The document laid out again from block `from` on, from the heights the layout before kept: every page shifted, as after an edit above it. Each flow is
   * compared with the whole one (verifyKept): how many were, and how many differ.
   */
  layOutFrom: async (from: number) => {
    const layout = (view as unknown as { layout: { measurePass(start: object): Promise<{ next: object | null } | null>; verifyKept: boolean; keptChecks: number[]; keptCounts: Record<string, number>; blockCount: number } }).layout
    if (from >= layout.blockCount) return null
    layout.verifyKept = true
    for (let next: object | null = { block: from, offset: 0, y0: 0 }; next;) next = (await layout.measurePass(next))?.next ?? null
    return { compared: layout.keptChecks[0], different: layout.keptChecks[1], ...layout.keptCounts }
  },
  documentId: () => documentId,
  scrollBy: (pixels: number) => { host.scrollTop += pixels },
  scrollToFraction: (fraction: number) => { host.scrollTop = fraction * (host.scrollHeight - host.clientHeight) },
}
