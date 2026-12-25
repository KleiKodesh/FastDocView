import { PagedView, decodePagedLayout, encodePagedLayout, withEndnotes, type PagedPageList, type PagedScrollMode, type PagedSpreadMode } from '../src'
import { devServerEndnotes, openDevServerSource } from './devServerSource'
import { createDemoViewport } from './demoViewport'

// The paged view on its own (no app): open a file through the dev server, scroll, zoom, jump.
// window.__pagedViewTest drives it from Playwright (playwright/pagedViewCheck.mjs).

const host = document.getElementById('pages') as HTMLElement
const status = document.getElementById('status') as HTMLElement
let view: PagedView | null = null
let close: (() => Promise<void>) | null = null
let documentId = ''
let opened: Awaited<ReturnType<typeof openDevServerSource>> | null = null
let viewport: ReturnType<typeof createDemoViewport> | null = null

/** Blocks edited in place by the checks (block -> its HTML); empty again with the next document. */
let edited = new Map<number, string>()

async function open(path: string, edits: Record<number, string> = {}) {
  view?.dispose()
  viewport?.dispose()
  await close?.()
  const began = performance.now()
  edited = new Map(Object.entries(edits).map(([block, html]) => [Number(block), html]))
  const source = await openDevServerSource(path, edited)
  close = () => source.close()
  documentId = source.id
  opened = source
  host.scrollTop = 0
  viewport = createDemoViewport(host, () => view)
  // ?verifyY0: every y0 found without the probe is checked against it (playwright/layoutGolden.mjs --verify-y0)
  // ?pagesPerPass=<n>: another pass size (playwright/layoutGolden.mjs --pages-per-pass): the page starts must not change
  const parameters = new URLSearchParams(location.search)
  const pagesPerPass = Number(parameters.get('pagesPerPass')) || undefined
  view = new PagedView(host, withEndnotes(source, devServerEndnotes(source.id)), { viewport, verifyY0: parameters.has('verifyY0'), pagesPerPass })
  const shown = view
  source.onProvisionalStale = blocks => { for (const block of blocks) void shown.blocksRefetched(block, block) }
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
  // a block's HTML replaced (null: the file's own again) and the pages laid out again, as an edit in the app does
  editBlock: (block: number, html: string | null) => { if (html === null) edited.delete(block); else edited.set(block, html); return view?.blocksChanged(block, block, block, {}) },
  // every section's left and right margins, twips more or less, as Layout > Margins in the app does (PagedView.sectionsChanged)
  widenText: (twips: number) => {
    if (!view || !opened) return null
    Object.assign(opened, { sections: opened.sections.map(section => ({ ...section, textWidthTwips: section.textWidthTwips + 2 * twips, columnLeftTwips: section.columnLeftTwips - twips })) })
    return view.sectionsChanged([0, opened.knownBlockCount() - 1])
  },
  // every section's paper turned on its side and back, as Layout > Orientation in the app does; the side margins stay
  turnPaper: () => {
    if (!view || !opened) return null
    Object.assign(opened, { sections: opened.sections.map(section => {
      const width = section.pageWidthTwips ?? 12240, height = section.pageHeightTwips ?? 15840
      return { ...section, pageWidthTwips: height, pageHeightTwips: width, textWidthTwips: section.textWidthTwips + height - width }
    }) })
    return view.sectionsChanged([0, opened.knownBlockCount() - 1])
  },
  // the page starts as the saved page index gives them back
  savedPageStarts: () => view && decodePagedLayout(encodePagedLayout(view.snapshot().layout)).regions
    .flatMap(region => region.kind === 'run' ? Array.from({ length: region.run.pages.length }, (_, i) => region.run.pages.startAt(i)) : []),
  documentId: () => documentId,
  scrollBy: (pixels: number) => { host.scrollTop += pixels },
  scrollToFraction: (fraction: number) => { host.scrollTop = fraction * (host.scrollHeight - host.clientHeight) },
}
