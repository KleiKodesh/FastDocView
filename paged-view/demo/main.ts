import { PagedView, withEndnotes, type PagedPageList, type PagedScrollMode, type PagedSpreadMode } from '../src'
import { devServerEndnotes, openDevServerSource } from './devServerSource'
import { createDemoViewport } from './demoViewport'

// The paged view on its own (no app): open a file through the dev server, scroll, zoom, jump.
// window.__pagedViewTest drives it from Playwright (playwright/pagedViewCheck.mjs).

const host = document.getElementById('pages') as HTMLElement
const status = document.getElementById('status') as HTMLElement
let view: PagedView | null = null
let close: (() => Promise<void>) | null = null
let documentId = ''
let takeProvisional: (() => number[]) | null = null
let viewport: ReturnType<typeof createDemoViewport> | null = null

async function open(path: string) {
  view?.dispose()
  viewport?.dispose()
  await close?.()
  const began = performance.now()
  const source = await openDevServerSource(path)
  close = () => source.close()
  documentId = source.id
  takeProvisional = source.takeProvisional
  host.scrollTop = 0
  viewport = createDemoViewport(host, () => view)
  // ?verifyY0: every y0 found without the probe is checked against it (playwright/layoutGolden.mjs --verify-y0)
  // ?pagesPerPass=<n>: another pass size (playwright/layoutGolden.mjs --pages-per-pass): the page starts must not change
  const parameters = new URLSearchParams(location.search)
  const pagesPerPass = Number(parameters.get('pagesPerPass')) || undefined
  view = new PagedView(host, withEndnotes(source, devServerEndnotes(source.id)), { viewport, verifyY0: parameters.has('verifyY0'), pagesPerPass })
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
  // complete: every page laid out, the blocks drawn provisionally while the index grew read again too, as the app does
  state: () => {
    const state = view?.state()
    if (!view || !state?.isComplete) return state
    for (const block of takeProvisional?.() ?? []) void view.blocksRefetched(block, block)
    return { ...state, isComplete: view.pageInfo().isExact && (view as unknown as { editsPending: number }).editsPending === 0 }
  },
  jumpToBlock: (block: number) => view?.jumpToBlock(block),
  setZoom: (zoom: number) => view?.setZoom(zoom),
  setArrangement: (scrollMode: PagedScrollMode, spread: PagedSpreadMode) => view?.setArrangement(scrollMode, spread),
  verify: () => view?.verifyMountedPages(),
  goToPage: (page: number) => view?.goToPage(page),
  pageInfo: () => view?.pageInfo(),
  // block `block` measured again as after an edit that leaves its text as it was (layoutGolden.mjs --edit-check)
  remeasureBlock: async (block: number) => { await view?.blocksChanged(block, block, block) },
  // whether block `block`'s own element is a table (read through the layout's block cache)
  isTableBlock: async (block: number) => {
    const cache = (view as unknown as { layout: { cache: { get(first: number, count: number): Promise<{ html: string }[]> } } } | null)?.layout.cache
    return /^\s*<table[\s>]/i.test((await cache?.get(block, 1))?.[0]?.html ?? '')
  },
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
  documentId: () => documentId,
  scrollBy: (pixels: number) => { host.scrollTop += pixels },
  scrollToFraction: (fraction: number) => { host.scrollTop = fraction * (host.scrollHeight - host.clientHeight) },
}
