import type { PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { PagedBlockCache } from './pagedBlockCache'
import { PagedMeasurer, textNodes } from './pagedMeasurer'
import { FOOTNOTE_SEPARATOR_HEIGHT, PagedLayout, type PagedLayoutSnapshot, type PagedChange, type PagedGap, type PagedPageNote, type PagedRun } from './pagedLayout'
import { sectionIndexAt, startsNewPage, type PageGeometry } from './pagedGeometry'
import { formatPageNumber } from './pagedNumbers'
import type { PageKind } from './pagedHeaders'
import { buildFlow, compareStarts, LEAF_OFFSET_BASE, PAGED_FLOW_CSS, type PageStart } from './pagedFlow'

/** How the zoom follows the window: the page's width, the whole page, the text column (the margins fall outside), 100 %, or the page's width up to 100 %. */
export type PagedFit = 'width' | 'page' | 'text' | 'actual' | 'auto'

/**
 * How the pages are laid out: one column, as many pages per row as fit, one column that snaps to the page tops, or one
 * row scrolled sideways, its first page at the right (`horizontal-rtl`) or at the left (`horizontal-ltr`).
 */
export type PagedScrollMode = 'vertical' | 'wrapped' | 'page' | 'horizontal-rtl' | 'horizontal-ltr'
/**
 * One page at a time, or two side by side: `pair-first` starts with a pair (pages 1-2, 3-4, ...); `single-first` starts with
 * a single page, as a book opens (page 1 alone, then 2-3, 4-5, ...).
 */
export type PagedSpreadMode = 'none' | 'pair-first' | 'single-first'

export interface PagedViewOptions {
  /** Initial zoom (1 = 96 dpi). */
  zoom?: number
  /** A zoom that follows the window (see PagedFit); null = the zoom is the reader's own. */
  fit?: PagedFit | null
  /** The pages' arrangement (default: one column). */
  scrollMode?: PagedScrollMode
  spread?: PagedSpreadMode
  /** Called when the view itself changes the zoom (a fit): the host shows it and keeps it with the tab. */
  onZoomChange?: (zoom: number) => void
  /** Space between pages and around the strip (CSS px at zoom 1). */
  pageGap?: number
  /** Pages measured beyond the viewport, above and below. */
  lookaheadPages?: number
  /**
   * Lays out what the host draws itself inside the rendered HTML (the app's tab stops, equations, shapes, Fontwork): called
   * on every flow the measurer lays out and on every page, note area and header / footer shown, so both see the same.
   */
  decorate?: (root: HTMLElement) => void
  /** A snapshot of an earlier view of the same document (`PagedView.snapshot()`): the pages measured then are shown at once. */
  snapshot?: PagedViewSnapshot
  /**
   * Lays the whole document out first, page after page from the start, in the background (positions only: nothing is kept
   * but page starts). The pages are then the same wherever the reader goes, a jump or a restored position never lands on
   * pages that later change, and the page count is exact. Until a stretch is laid out the reader cannot scroll into it and a
   * jump to it waits. Without it only the pages near the viewport are measured (estimates elsewhere).
   */
  layoutWholeDocument?: boolean
  /**
   * The layout's progress: 0-100 of the document laid out, NaN while it cannot be told (the index is still growing), null
   * once the whole document is laid out. The host shows its progress bar.
   */
  onLayoutProgress?: (percent: number | null) => void
  /** Called after a page's text is drawn (the host puts what is not part of the text on it: the current search match). */
  onPageFilled?: (page: HTMLElement) => void
}

/** The paginator's version: bump it when the page cuts change, so a layout saved by an older version is never used. */
export const PAGED_LAYOUT_VERSION = 8   // 2: empty pages between page breaks; breaks inside table cells ignored; 3: merged cells crossing a page; 4: header rows over a cut row; 5: rows shown before are hidden, not removed (whole-block offsets); 6: objects placed on the page are out of the flow; 7: empty spans before a break removed (leaf indices); 8: auto line height from the text faces

/** A view's pages and its reading position, to open the same document again exactly where the reader was. */
export interface PagedViewSnapshot {
  layout: PagedLayoutSnapshot
  anchor: ReadingAnchor | null
}

/** A row of the page strip: a measured page, or a gap of estimated pages. */
interface StripEntry {
  /** Where the entry is in the strip (zoom 1): pages of one row share y; x is the page's left edge. */
  x: number
  /**
   * The entry's position along the scrolling axis and its extent there: the top and the page's height in a column, the
   * distance from the start and the page's width in a sideways row (all the windowing works on these two).
   */
  y: number
  height: number
  /** Where the entry is drawn when that is not (x, y): the sideways row's (left, top). */
  placeX?: number
  placeY?: number
  /** Pages above this entry (estimated where a gap is above). */
  ordinal: number
  isExact: boolean
  /** Where the entry starts in the document: a page's start, or a gap's first block. */
  start: PageStart
  /** The printed page number (a page or a blank page), or the first one of a gap: section restarts applied. */
  number: number
  section: number
  run?: PagedRun
  pageIndex?: number
  gap?: PagedGap
  /** A blank page: Word's before an odd- or even-page section start on the wrong side, or an empty page between page breaks. */
  isBlank?: boolean
  /** Which of the empty pages before a page this is (several breaks in a row); the parity blank has none. */
  blankIndex?: number
  /** A blank page's paper: the block whose page geometry it takes (the section before, for empty pages ahead of a section). */
  paperBlock?: number
}

/** A reading position: a page start plus a distance below it, or a block inside a gap. */
export interface ReadingAnchor { block: number; offset: number; delta: number }

/** Space kept at each side of the text column when the zoom fits the text (CSS px at zoom 1). */
const TEXT_FIT_PADDING = 12

const VIEW_CSS = `
.paged-view { position: relative; direction: ltr; }
.paged-view-layer { position: absolute; top: 0; left: 0; transform-origin: 0 0; }
.paged-page { scroll-snap-align: start; position: absolute; background: var(--paged-page-background, #fff); color: var(--paged-page-color, #000);
  box-shadow: 0 1px 3px rgba(0,0,0,.25); overflow: hidden; }
.paged-page-body { position: absolute; overflow-x: visible; overflow-y: clip; column-fill: auto; direction: ltr; }
.paged-page-notes { position: absolute; overflow: clip; }
.paged-notes-separator { height: ${FOOTNOTE_SEPARATOR_HEIGHT}px; position: relative; }
.paged-notes-separator::after { content: ''; position: absolute; top: 60%; inset-inline-start: 0; width: 144px; border-top: 1px solid currentColor; }
.paged-note { display: flow-root; }
.paged-page-number { position: absolute; left: 0; right: 0; text-align: center; font: 11px/1 sans-serif; opacity: .6; }
.paged-page-loading .paged-page-body { animation: paged-pending 1.4s ease-in-out infinite; }
.paged-gap { position: absolute; animation: paged-pending 1.4s ease-in-out infinite; }
@keyframes paged-pending { 0%, 100% { opacity: .35; } 50% { opacity: .7; } }
.paged-page-header, .paged-page-footer { position: absolute; display: flow-root; }
.paged-page .field-page-placeholder.paged-field { border: 0; padding: 0; color: inherit; font-size: inherit; }
.paged-notes-continued::after { width: 100%; }
`

/**
 * A paged view of a windowed document. Only pages near the viewport are measured and only those are in the DOM; blocks come
 * through a bounded cache a window at a time. Zoom is a transform: changing it lays out nothing.
 * docs/paged-view/PAGED-VIEW-DESIGN.md.
 */
export class PagedView {
  readonly layout: PagedLayout
  private readonly cache: PagedBlockCache
  private readonly measurer: PagedMeasurer
  private readonly root: HTMLElement
  private readonly sizer: HTMLElement
  private readonly layer: HTMLElement
  private zoom: number
  private readonly pageGap: number
  private readonly lookaheadPages: number
  private readonly decorate: (root: HTMLElement) => void
  private readonly document: Document
  private readonly window: Window
  private strip: StripEntry[] = []
  private stripVersion = -1
  private stripWidth = 0
  private stripHeight = 0
  private readonly mounted = new Map<string, HTMLElement>()
  private isPumping = false
  private isStalled = false
  private isDisposed = false
  private frameRequested = false
  /** A jump's target: the view keeps it at the top until the pages around it are measured, or the reader scrolls. */
  private jumpAnchor: ReadingAnchor | null = null
  private readonly onScroll = () => { this.clampToLaidOut(); this.schedule() }
  private readonly onInput = () => { this.jumpAnchor = null }
  /**
   * The sideways row: the wheel scrolls along it (a mouse wheel only turns vertically) - but only while the pages fit the
   * window's height. Zoomed in, the wheel scrolls up and down as ever (Shift + wheel or the scrollbar go sideways).
   */
  private readonly onWheel = (event: WheelEvent) => {
    if (!this.isSideways() || event.ctrlKey || event.shiftKey || event.deltaX !== 0 || event.deltaY === 0) return
    if (this.host.scrollHeight > this.host.clientHeight + 1) return
    event.preventDefault()
    const delta = event.deltaMode === 1 ? event.deltaY * 40 : event.deltaMode === 2 ? event.deltaY * this.host.clientWidth : event.deltaY
    this.host.scrollLeft += this.isRightToLeftHost() ? -delta : delta
  }
  private readonly resizeObserver: ResizeObserver
  private resolveReady: () => void = () => {}
  private readonly onLayoutProgress: (percent: number | null) => void
  private readonly wholeDocument: boolean
  private readonly onPageFilled: (page: HTMLElement) => void
  private fit: PagedFit | null
  private scrollMode: PagedScrollMode
  private spread: PagedSpreadMode
  /** What the strip was built for besides the layout: the arrangement and, wrapped, how many pages fit a row. */
  private stripSignature = ''
  /** The widest page of the last strip (wrapped rows are counted with it). */
  private maxPageWidth = 0
  private readonly onZoomChange: (zoom: number) => void
  /** The strip width the current fit was made for: a wider page found by the layout fits again. */
  private fittedStripWidth = -1
  private reportedProgress: number | null | undefined = undefined
  private readonly waiters: { isReady: () => boolean; resolve: () => void }[] = []
  private startAnchor: ReadingAnchor | null = null
  /** Resolves when the first pages are shown (the index may still be building behind them). */
  readonly ready: Promise<void>
  /** The last error a measuring task or a block fetch hit (the view goes on; the next scroll retries). */
  lastError: unknown = null

  constructor(private readonly host: HTMLElement, private readonly source: PagedDocumentSource, options: PagedViewOptions = {}) {
    this.zoom = options.zoom ?? 1
    this.pageGap = options.pageGap ?? 16
    this.lookaheadPages = options.lookaheadPages ?? 2
    // the window the view is drawn in (an app may draw several windows from one page): never the global window / document
    this.document = host.ownerDocument
    this.window = this.document.defaultView ?? window
    const document = this.document
    if (this.window.getComputedStyle(host).overflowY === 'visible') host.style.overflowY = 'auto'
    this.root = this.document.createElement('div')
    this.root.className = 'paged-view'
    const style = this.document.createElement('style')
    style.textContent = source.stylesheet + '\n' + PAGED_FLOW_CSS + VIEW_CSS
    this.sizer = this.document.createElement('div')
    this.layer = this.document.createElement('div')
    this.layer.className = 'paged-view-layer'
    this.root.append(style, this.sizer, this.layer)
    host.appendChild(this.root)
    this.cache = new PagedBlockCache(source)
    this.decorate = options.decorate ?? (() => {})
    this.measurer = new PagedMeasurer(this.root, this.decorate)
    this.layout = new PagedLayout(source, this.cache, this.measurer)
    this.onLayoutProgress = options.onLayoutProgress ?? (() => {})
    this.wholeDocument = options.layoutWholeDocument ?? false
    this.onPageFilled = options.onPageFilled ?? (() => {})
    this.fit = options.fit ?? null
    this.scrollMode = options.scrollMode ?? 'vertical'
    this.spread = options.spread ?? 'none'
    if (this.scrollMode === 'page') host.style.scrollSnapType = 'y proximity'
    this.applyHostDirection()
    this.onZoomChange = options.onZoomChange ?? (() => {})
    if (options.snapshot) { this.layout.restore(options.snapshot.layout); this.startAnchor = options.snapshot.anchor }
    host.addEventListener('scroll', this.onScroll, { passive: true })
    for (const type of ['wheel', 'pointerdown', 'keydown', 'touchstart']) host.addEventListener(type, this.onInput, { passive: true })
    host.addEventListener('wheel', this.onWheel, { passive: false })
    this.resizeObserver = new ((this.window as Window & typeof globalThis).ResizeObserver)(() => { this.relayoutWrapped(); this.applyFit(); this.schedule() })
    this.resizeObserver.observe(host)
    this.ready = new Promise(resolve => { this.resolveReady = resolve })
    void document.fonts.ready.then(() => this.pump())
  }

  dispose(): void {
    this.isDisposed = true
    this.releaseWaiters()
    this.host.removeEventListener('scroll', this.onScroll)
    for (const type of ['wheel', 'pointerdown', 'keydown', 'touchstart']) this.host.removeEventListener(type, this.onInput)
    this.host.removeEventListener('wheel', this.onWheel)
    this.host.style.direction = ''
    this.resizeObserver.disconnect()
    this.measurer.dispose()
    this.root.remove()
  }

  /** Zoom by transform: the pages are not laid out again; the reading position stays. */
  setZoom(zoom: number): void {
    const anchor = this.captureAnchor()
    this.zoom = Math.min(5, Math.max(0.1, zoom))
    this.applyZoom()
    this.restoreAnchor(anchor)
    if (!this.isSideways()) this.centreColumn()      // a sideways row's position along the row is the reading position
    this.render()
  }

  /** One row of pages, scrolled sideways (either direction). */
  private isSideways(): boolean { return this.scrollMode === 'horizontal-rtl' || this.scrollMode === 'horizontal-ltr' }

  /**
   * A sideways row starts at the scroll origin: the host reads right to left for `horizontal-rtl` (scrollLeft 0 is the right
   * end, the first page is there) and left to right for `horizontal-ltr`. The strip's own root is always left to right.
   */
  private applyHostDirection(): void {
    this.host.style.direction = this.scrollMode === 'horizontal-rtl' ? 'rtl' : this.scrollMode === 'horizontal-ltr' ? 'ltr' : ''
  }

  /** The window the strip is drawn in reads right to left: its scrollLeft runs from -max (the left end) to 0 (the right end, where it starts). */
  private isRightToLeftHost(): boolean { return this.window.getComputedStyle(this.host).direction === 'rtl' }

  /** The column in the middle of the window sideways. */
  private centreColumn(): void {
    const middle = Math.max(0, (this.host.scrollWidth - this.host.clientWidth) / 2)
    this.host.scrollLeft = this.isRightToLeftHost() ? -middle : middle
  }

  getZoom(): number { return this.zoom }

  /** Makes the zoom follow the window (see PagedFit), now and on every resize; null leaves the zoom as it is. */
  setFit(fit: PagedFit | null): void {
    this.fit = fit
    this.fittedStripWidth = -1
    this.applyFit()
  }

  /** The zoom that fits the strip's first page to the window; null while no page is laid out. */
  private fitZoom(): number | null {
    this.rebuildStrip()
    const first = this.strip.find(entry => entry.run && !entry.isBlank)
    if (!first || !this.fit || this.host.clientWidth <= 0 || this.host.clientHeight <= 0) return null
    const geometry = first.run!.pages[first.pageIndex!]!.geometry
    // wrapped rows follow the zoom, so the fit counts one page across; a spread counts its two
    const widthFit = this.host.clientWidth / (this.isSideways() ? this.maxPageWidth + 2 * this.pageGap : this.scrollMode === 'wrapped' ?(this.spread === 'none' ? 1 : 2) * this.maxPageWidth + (this.spread === 'none' ? 0 : this.pageGap) + 2 * this.pageGap : this.stripWidth)
    let zoom: number
    switch (this.fit) {
      case 'width': zoom = widthFit; break
      case 'auto': zoom = Math.min(widthFit, 1); break
      case 'actual': zoom = 1; break
      case 'page': zoom = Math.min(widthFit, this.host.clientHeight / (geometry.pageHeight + 2 * this.pageGap)); break
      case 'text': zoom = this.host.clientWidth / (geometry.bodyWidth + 2 * TEXT_FIT_PADDING); break
    }
    return Math.min(5, Math.max(0.1, zoom))
  }

  private applyFit(): void {
    if (!this.fit || this.isDisposed) return
    const zoom = this.fitZoom()
    // settled for this strip width even when nothing can be fitted yet (a hidden tab, no page laid out): rebuildStrip must not queue another fit for it
    this.fittedStripWidth = this.stripWidth
    if (zoom === null) return
    if (Math.abs(zoom - this.zoom) > 0.0005) { this.setZoom(zoom); this.onZoomChange(zoom) }
    if (this.fit === 'text') this.centreText()
  }

  /** The text column in the middle of the window (the page's margins differ on the two sides). */
  private centreText(): void {
    const first = this.strip.find(entry => entry.run && !entry.isBlank)
    if (!first || this.isSideways()) return
    const geometry = this.sideGeometry(first.run!.pages[first.pageIndex!]!.geometry, first)
    const layerLeft = Math.max(0, (this.host.clientWidth - this.stripWidth * this.zoom) / 2)
    const left = Math.max(0, layerLeft + (first.x + geometry.bodyLeft + geometry.bodyWidth / 2) * this.zoom - this.host.clientWidth / 2)
    // in a right-to-left host scrollLeft is measured from the right edge, negative
    this.host.scrollLeft = this.window.getComputedStyle(this.host).direction === 'rtl' ? left - Math.max(0, this.host.scrollWidth - this.host.clientWidth) : left
  }

  /** The pages measured so far and the reading position, to give to the next view of this document. */
  snapshot(): PagedViewSnapshot { return { layout: this.layout.snapshot(), anchor: this.captureAnchor() } }

  /** Puts the view where the snapshot's reader was (the exact pixel, on the exact pages). */
  async restorePosition(): Promise<void> {
    if (!this.startAnchor) return
    if (this.wholeDocument) { await this.whenLaidOut(this.startAnchor.block); if (this.isDisposed) return }
    this.jumpAnchor = this.startAnchor
    this.restoreAnchor(this.startAnchor)
    this.isStalled = false
    this.render()
    void this.pump()
  }

  /** The page at the top of the view and the page count (estimated until the whole document is laid out). */
  pageInfo(): { page: number; total: number; isExact: boolean } {
    this.rebuildStrip()
    const total = this.totalPages()
    if (this.strip.length === 0) return { page: 1, total: Math.max(1, total), isExact: false }
    const entry = this.strip[this.entryAt(this.viewRange()[0])]!
    let page = entry.ordinal + 1
    if (entry.gap) {
      const fraction = Math.min(1, Math.max(0, (this.viewRange()[0] - entry.y) / entry.height))
      page += Math.floor(fraction * this.layout.estimatedPages(entry.gap))
    }
    return { page: Math.min(page, Math.max(1, total)), total: Math.max(1, total), isExact: this.layout.isComplete }
  }

  /** Shows page `page` (1-based) at the top. With the whole-document layout it waits until that page is laid out. */
  async goToPage(page: number): Promise<void> {
    this.rebuildStrip()
    const wanted = Math.max(1, Math.floor(page)) - 1
    const isLaidOut = () => this.strip.some(entry => !entry.gap && entry.ordinal >= wanted) || this.layout.isComplete
    if (this.wholeDocument && !isLaidOut()) {
      // an estimate is not a page: wait until the page exists (the layout must reach it)
      await this.waitUntil(isLaidOut)
      if (this.isDisposed) return
      this.rebuildStrip()
    }
    const entries = this.strip.filter(entry => !entry.gap)
    const entry = entries.find(candidate => candidate.ordinal >= wanted) ?? entries[entries.length - 1]
    if (!entry) return
    this.jumpAnchor = { block: entry.start.block, offset: entry.start.offset, delta: 0 }
    this.restoreAnchor(this.jumpAnchor)
    if (entry.isBlank) {
      // an empty page shares its start with the page after it (it holds no text): the anchor finds that page, so the empty
      // one is shown by its own place in the strip, and not held there by the anchor while the layout goes on
      this.jumpAnchor = null
      this.scrollAlongAxis(Math.round(entry.y * this.zoom))
    }
    this.isStalled = false
    await this.pump()
  }

  /** Resolves once the layout reaches `block` (the page holding it and the one after are laid out) or the whole document is. */
  private whenLaidOut(block: number): Promise<void> {
    return this.waitUntil(() => this.isLaidOutTo(block))
  }

  /** Resolves when `isReady` holds (checked after every layout pass); at once if it does now; also when the view ends or stalls. */
  private waitUntil(isReady: () => boolean): Promise<void> {
    if (isReady() || this.isDisposed) return Promise.resolve()
    // a layout that stalled earlier tries again for this jump (the loop releases the waiter when it stalls again)
    this.isStalled = false
    void this.pump()
    return new Promise(resolve => { this.waiters.push({ isReady, resolve }) })
  }

  /** Lets every waiting jump go on (the view ended, or the layout stalled and will not advance on its own). */
  private releaseWaiters(): void {
    for (const waiter of this.waiters.splice(0)) waiter.resolve()
  }

  private isLaidOutTo(block: number): boolean {
    if (this.layout.isComplete) return true
    const first = this.layout.regions[0]
    return first?.kind === 'run' && (first.run.next === null || first.run.next.block > block + 1)
  }

  /** Where the laid-out part of the document (the first run) ends in strip y (zoom 1); null when it is all laid out. */
  private laidOutEnd(): number | null {
    if (!this.wholeDocument || this.layout.isComplete) return null
    this.rebuildStrip()
    const gap = this.strip.find(entry => entry.gap)
    return gap ? gap.y : null
  }

  /** Reports the layout's progress to the host and releases the jumps that wait for the layout. */
  private reportLayout(): void {
    if (!this.wholeDocument) return
    for (let i = this.waiters.length - 1; i >= 0; i--) {
      if (this.waiters[i]!.isReady()) this.waiters.splice(i, 1)[0]!.resolve()
    }
    let percent: number | null
    if (this.layout.isComplete) percent = null
    else {
      const first = this.layout.regions[0]
      const count = this.layout.blockCount
      const done = first?.kind === 'run' && first.run.next ? first.run.next.block : 0
      const total = this.layout.weight(0, count)
      percent = !this.source.isIndexComplete() && total > 0 && done >= count - 1 ? Number.NaN
        : total > 0 ? Math.min(99, Math.floor(this.layout.weight(0, done) / total * 100)) : 0
    }
    if (Object.is(percent, this.reportedProgress)) return
    this.reportedProgress = percent
    this.onLayoutProgress(percent)
  }

  /** The block of the snapshot's reading position (null when none). */
  get snapshotPositionBlock(): number | null { return this.startAnchor?.block ?? null }

  /** Drops the snapshot's reading position (the host opens elsewhere); the snapshot's pages stay. */
  clearSnapshotPosition(): void { this.startAnchor = null }

  /** True when a snapshot was given, so its position, not the host's block, is where to open. */
  get hasSnapshotPosition(): boolean { return this.startAnchor !== null }

  /** Shows block `block` at the top, measuring around it. */
  async jumpToBlock(block: number): Promise<void> {
    // whole-document layout: the pages up to the target are laid out first, else they would change after the jump
    if (this.wholeDocument) { await this.whenLaidOut(block); if (this.isDisposed) return }
    this.jumpAnchor = { block, offset: 0, delta: 0 }
    this.restoreAnchor(this.jumpAnchor)
    this.isStalled = false
    await this.pump()
  }

  /**
   * Turns to the next (`1`) or previous (`-1`) leaf: a page, or the pair of pages side by side, shown at the top as a book's
   * page is turned. Returns false at either end, or where the next pages are not laid out yet.
   */
  turnPage(step: 1 | -1): boolean {
    this.rebuildStrip()
    if (this.strip.length === 0) return false
    // a view at the very end is clamped up to a gap short of its page's top: count the gap above the row in
    const here = this.entryAt(this.viewRange()[0] + this.pageGap + 0.5)
    const hereY = this.strip[here]!.y
    let target = -1
    if (step > 0) {
      for (let i = here; i < this.strip.length; i++) if (this.strip[i]!.y > hereY + 0.5) { target = i; break }
    } else {
      for (let i = here; i >= 0; i--) if (this.strip[i]!.y < hereY - 0.5) { target = this.entryAt(this.strip[i]!.y); break }
    }
    const entry = target < 0 ? undefined : this.strip[target]
    if (!entry || entry.gap) return false
    // straight to the row's position (a blank page shares its page's start, so an anchor would land on the page after it)
    this.jumpAnchor = null
    this.scrollAlongAxis(entry.y <= this.pageGap && target === 0 ? 0 : Math.round(entry.y * this.zoom))
    this.isStalled = false
    this.render()
    void this.pump()
    return true
  }

  /** Scrolls to `distance` (CSS px at the current zoom) along the scrolling axis, from the start of the strip. */
  private scrollAlongAxis(distance: number): void {
    if (this.isSideways()) this.host.scrollLeft = this.isRightToLeftHost() ? -distance : distance
    else this.host.scrollTop = distance
  }

  /** The block's HTML as drawn: what the host marks for display (search matches) on top of the measured HTML. */
  private markedHtml(block: number): string {
    const html = this.cache.peek(block)?.html ?? ''
    return html && this.source.markForDisplay ? this.source.markForDisplay(block, html) : html
  }

  /**
   * The host moved the view itself after a jump (to a word inside the jumped-to block): the jump stops holding its block at
   * the top, as when the reader scrolls.
   */
  releaseJumpAnchor(): void { this.jumpAnchor = null }

  /** Draws the shown pages again (the host's marks changed: a new search). Nothing is measured again. */
  redraw(): void {
    for (const element of this.mounted.values()) element.remove()
    this.mounted.clear()
    this.render()
  }

  /** The pages in the DOM now (the host looks for what it marked in them). */
  shownPages(): HTMLElement[] { return [...this.mounted.values()] }

  /** The exact reading position: the page start at the top and the distance below it. The host saves it; `jumpToPosition` returns to it. */
  position(): ReadingAnchor | null { return this.captureAnchor() }

  /** Returns to a saved reading position exactly (waits until the pages up to it are laid out). */
  async jumpToPosition(anchor: ReadingAnchor): Promise<void> {
    if (this.wholeDocument) { await this.whenLaidOut(anchor.block); if (this.isDisposed) return }
    this.jumpAnchor = anchor
    this.restoreAnchor(anchor)
    this.isStalled = false
    await this.pump()
  }

  /** The block at the top of the view (the host saves it as the reading position, and switches views there). */
  topBlock(): number {
    return this.captureAnchor()?.block ?? 0
  }

  /** Test / host state: pages measured, regions, timings. */
  state() {
    this.rebuildStrip()
    const runs = this.layout.regions.filter(region => region.kind === 'run') as { kind: 'run'; run: PagedRun }[]
    return {
      zoom: this.zoom,
      regions: this.layout.regions.map(region => region.kind === 'run'
        ? { kind: 'run', pages: region.run.pages.length, first: region.run.pages[0]?.start, next: region.run.next }
        : { kind: 'gap', first: region.gap.first, end: region.gap.end, estimatedPages: this.layout.estimatedPages(region.gap) }),
      measuredPages: runs.reduce((sum, region) => sum + region.run.pages.length, 0),
      pagesWithNotes: runs.reduce((sum, region) => sum + region.run.pages.filter(page => page.notes.length > 0).length, 0),
      estimatedTotalPages: this.totalPages(),
      isComplete: this.layout.isComplete,
      isIndexComplete: this.source.isIndexComplete(),
      weightPerPage: Math.round(this.layout.weightPerPage),
      measureMilliseconds: Math.round(this.layout.measureMilliseconds * 10) / 10,
      passes: this.layout.passes,
      mountedPages: this.mounted.size,
      hasViewportWork: !this.isStalled && this.nextTask() !== null,
      nextTask: this.nextTask()?.label ?? null,
      isStalled: this.isStalled,
      lastError: this.lastError ? String(this.lastError) : null,
      visiblePages: this.visibleEntries().filter(entry => entry.run).map(entry => ({
        ordinal: entry.ordinal + 1, isExact: entry.isExact, start: entry.start, notes: entry.run!.pages[entry.pageIndex!]!.notes.length,
      })),
    }
  }

  /** Estimated total pages (exact once everything is measured). */
  totalPages(): number {
    this.rebuildStrip()
    const last = this.strip[this.strip.length - 1]
    if (!last) return 0
    return last.ordinal + (last.gap ? this.layout.estimatedPages(last.gap) : 1)
  }

  /**
   * Checks the pages in the DOM show what was measured: on each, the next page's first character is cut off (past the first
   * column, or below the body). Returns the pages that do not (empty = all consistent). For tests.
   */
  verifyMountedPages(): { block: number; offset: number; problem: string }[] {
    const problems: { block: number; offset: number; problem: string }[] = []
    const range = this.document.createRange()
    for (const entry of this.strip) {
      if (!entry.run || entry.isBlank) continue
      const page = entry.run.pages[entry.pageIndex!]!
      const element = this.mounted.get(this.pageKey(entry))
      if (!element || element.classList.contains('paged-page-loading')) continue
      const next = entry.run.pages[entry.pageIndex! + 1]?.start ?? entry.run.next
      if (!next || next.offset >= LEAF_OFFSET_BASE - 1000) continue
      const body = element.querySelector<HTMLElement>('.paged-page-body')!
      const bodyRect = body.getBoundingClientRect()
      const block = body.querySelector<HTMLElement>(`.paged-block[data-block="${next.block}"]`)
      if (!block) continue
      let first: DOMRect | null = null
      for (const run of textNodes(block)) {
        if (next.offset < run.start || next.offset >= run.end || first) continue
        for (let i = next.offset - run.start; i < run.node.data.length && i < next.offset - run.start + 16; i++) {
          if (/[\s\p{M}]/u.test(run.node.data[i]!)) continue
          range.setStart(run.node, i); range.setEnd(run.node, i + 1)
          const rect = range.getBoundingClientRect()
          if (rect.width > 0 || rect.height > 0) { first = rect; break }
        }
      }
      if (first && first.left + first.width / 2 < bodyRect.right && first.top < bodyRect.bottom - 1) {
        problems.push({ ...page.start, problem: `next page's first character (block ${next.block} offset ${next.offset}) is shown on this page` })
      }
    }
    return problems
  }

  // ── the work loop: measure what the viewport needs, one pass at a time ─────────────────────────────────────

  /** Whole-document layout: the reader cannot scroll past what is laid out (it is not final yet). */
  private clampToLaidOut(): void {
    const end = this.laidOutEnd()
    if (end === null) return
    if (this.isSideways()) {
      const sideLimit = Math.max(0, Math.round((end - this.pageGap) * this.zoom) - this.host.clientWidth)
      const distance = this.axisOffset()
      if (distance > sideLimit) this.host.scrollLeft = this.isRightToLeftHost() ? -sideLimit : sideLimit
      return
    }
    const limit = Math.max(0, Math.round((end - this.pageGap) * this.zoom) - this.host.clientHeight)
    if (this.host.scrollTop > limit) this.host.scrollTop = limit
  }

  private schedule(): void {
    if (this.frameRequested || this.isDisposed) return
    this.frameRequested = true
    this.window.requestAnimationFrame(() => {
      this.frameRequested = false
      this.isStalled = false
      this.render()
      void this.pump()
    })
  }

  private async pump(): Promise<void> {
    if (this.isPumping || this.isDisposed) return
    this.isPumping = true
    try {
      for (;;) {
        this.rebuildStrip()
        const task = this.isStalled ? null : this.nextTask()
        this.reportLayout()
        if (this.wholeDocument && this.layout.regions[0]?.kind === 'run') this.resolveReady()
        if (!task) {
          // a stalled layout will not advance on its own: the jumps waiting for it go on with what is laid out
          if (this.isStalled) this.releaseWaiters()
          this.jumpAnchor = null
          this.render()
          this.resolveReady()
          if (this.source.isIndexComplete()) break
          // an on-demand index still building: extend it (positions only - nothing is read for display), so the estimate
          // of pages below, the scrollbar and the restart points grow to the whole document
          try { await this.source.scan(20000) } catch (error) { this.lastError = error; this.releaseWaiters(); break }
          if (this.isDisposed) return
          this.apply(() => { this.layout.refreshBlockCount(); return true })
          continue
        }
        let change: PagedChange | null = null
        try { change = await task() } catch (error) { this.lastError = error }
        if (this.isDisposed) return
        // a task that changes nothing stalls the loop until the reader scrolls (never spin on the same task)
        if (!change || !this.apply(change)) this.isStalled = true
        await new Promise(resolve => this.window.requestAnimationFrame(resolve))
      }
    } finally {
      this.isPumping = false
    }
  }

  /** Applies a measured change in one synchronous step, keeping what the reader sees in place. */
  private apply(change: PagedChange): boolean {
    const anchor = this.jumpAnchor ?? this.captureAnchor()
    const changed = change()
    // whole-document layout: the pages already laid out never move (only pages below them are added), so the scroll position
    // is left alone - rewriting it on every pass made the view jump and jitter while the layout ran
    if (changed) { if (!this.wholeDocument || this.jumpAnchor) this.restoreAnchor(anchor); this.render() }
    return changed
  }

  /** What to measure next: a seam between runs, a gap in view, a run's end or start near the view - nearest first. */
  private nextTask(): ((() => Promise<PagedChange | null>) & { label?: string }) | null {
    const task = this.findTask()
    return task
  }

  /** Whole-document layout: always the next pass of the run that starts at block 0 (the canonical page cuts). */
  private findSequentialTask(): ((() => Promise<PagedChange | null>) & { label?: string }) | null {
    const first = this.layout.regions[0]
    if (!first) return null
    if (first.kind === 'gap') return first.gap.first === 0 ? Object.assign(() => this.layout.planIsland(0), { label: 'start' }) : null
    const run = first.run
    if (run.next === null) return null
    // the index is still growing and the layout caught up with it: wait for more blocks (the loop scans)
    if (run.next.block >= this.layout.blockCount && !this.source.isIndexComplete()) return null
    return Object.assign(() => this.layout.planExtend(run), { label: `layout ${run.next.block}` })
  }

  private findTask(): ((() => Promise<PagedChange | null>) & { label?: string }) | null {
    if (this.wholeDocument) return this.findSequentialTask()
    // two runs that touch with no gap between them must meet, else the text between the first's end and the second's start
    // would be missing: the first is measured on until a page start is the same in both
    const regions = this.layout.regions
    for (let i = 0; i + 1 < regions.length; i++) {
      const region = regions[i]!, following = regions[i + 1]!
      if (region.kind === 'run' && following.kind === 'run' && region.run.next) { const run = region.run; return Object.assign(() => this.layout.planExtend(run), { label: 'seam' }) }
    }
    const [top, bottom] = this.viewRange()
    const focusTop = this.jumpAnchor ? this.anchorY(this.jumpAnchor) : top
    const focusBottom = focusTop + (bottom - top)
    const reach = this.lookaheadPages * 1100
    for (let i = this.entryAt(focusTop - reach); i < this.strip.length && this.strip[i]!.y <= focusBottom + reach; i++) {
      const entry = this.strip[i]!
      if (!entry.gap || entry.y + entry.height < focusTop || entry.y > focusBottom) continue
      const previous = this.strip[i - 1]
      if (previous?.run && previous.run.next && entry.y >= focusTop - reach) { const run = previous.run; return Object.assign(() => this.layout.planExtend(run), { label: `gap-extend ${entry.gap.first}` }) }
      const next = this.strip[i + 1]
      if (next?.run && entry.y + entry.height <= focusBottom + reach) { const run = next.run; return Object.assign(() => this.layout.planBefore(run), { label: `gap-before ${entry.gap.first}-${entry.gap.end}` }) }
      const fraction = Math.min(1, Math.max(0, (Math.max(focusTop, entry.y) - entry.y) / entry.height))
      const target = this.layout.blockAtFraction(entry.gap, fraction)
      return Object.assign(() => this.layout.planIsland(target), { label: `island ${target}` })
    }
    for (let i = this.entryAt(focusTop - reach); i < this.strip.length && this.strip[i]!.y <= focusBottom + reach; i++) {
      const entry = this.strip[i]!
      if (!entry.run || entry.y + entry.height < focusTop - reach) continue
      if (entry.pageIndex === entry.run.pages.length - 1 && entry.run.next) { const run = entry.run; return Object.assign(() => this.layout.planExtend(run), { label: `extend ${JSON.stringify(run.next)}` }) }
      if (entry.pageIndex === 0 && this.strip[i - 1]?.gap) { const run = entry.run; return Object.assign(() => this.layout.planBefore(run), { label: `before ${entry.start.block}` }) }
    }
    return null
  }

  // ── the strip: entries with their y (zoom 1); rebuilt only when the layout changed ─────────────────────────

  /** Pages per row for the current arrangement (one column: 1). */
  private pagesPerRow(): number {
    const perSpread = this.spread === 'none' ? 1 : 2
    if (this.isSideways()) return 1          // one row: the spread is just the next page along it
    if (this.scrollMode !== 'wrapped') return perSpread
    const room = this.host.clientWidth / this.zoom - this.pageGap
    const fits = Math.max(1, Math.floor(room / (Math.max(1, this.maxPageWidth) + this.pageGap)))
    return perSpread === 2 ? Math.max(2, fits - (fits % 2)) : fits
  }

  /** The arrangement a strip was built for: changes when the mode, the spread or (wrapped) the pages per row change. */
  private arrangementSignature(): string {
    return `${this.scrollMode}|${this.spread}|${this.scrollMode === 'wrapped' ? this.pagesPerRow() : 0}`
  }

  /** The width of one strip entry (CSS px, zoom 1): its page's, or the estimated pages' of a gap. */
  private entryWidth(entry: StripEntry): number {
    if (entry.gap) return this.layout.geometryAt(entry.gap.first).pageWidth
    if (entry.isBlank) return this.layout.geometryAt(entry.paperBlock ?? entry.start.block).pageWidth
    return entry.run!.pages[entry.pageIndex!]!.geometry.pageWidth
  }

  /**
   * Gives every entry its x (and, where several pages share a row, its y): rows of `pagesPerRow()` pages, each row centred,
   * the first page at the right in a right-to-left document. A gap (pages not laid out yet) is a row of its own. One column
   * keeps the y the sequential build gave. Returns the strip's size.
   */
  private placeEntries(entries: StripEntry[], widest: number, columnHeight: number): { width: number; height: number } {
    const gap = this.pageGap
    const isRightToLeft = this.source.isRightToLeft
    if (this.isSideways()) return this.placeSideways(entries)
    const perRow = this.pagesPerRow()
    if (perRow === 1) {
      const width = widest + 2 * gap
      for (const entry of entries) entry.x = (width - this.entryWidth(entry)) / 2
      return { width, height: columnHeight }
    }
    // rows of pages (a gap flushes the row before it and stands alone)
    const rows: StripEntry[][] = []
    let row: StripEntry[] = []
    let rowSize = this.spread === 'single-first' ? 1 : perRow   // single-first: page 1 alone, then pairs
    for (const entry of entries) {
      if (entry.gap) { if (row.length) rows.push(row); rows.push([entry]); row = []; rowSize = perRow; continue }
      row.push(entry)
      if (row.length >= rowSize) { rows.push(row); row = []; rowSize = perRow }
    }
    if (row.length) rows.push(row)
    const rowWidth = (members: StripEntry[], loneSlot: boolean) =>
      members.reduce((sum, entry) => sum + this.entryWidth(entry), 0) + gap * (members.length - 1 + (loneSlot ? 1 : 0)) + (loneSlot ? this.entryWidth(members[0]!) : 0)
    // the lone first page of a single-first spread keeps its slot (the other slot stays empty, as a book opened at its first page)
    const isLone = (members: StripEntry[], index: number) => this.spread === 'single-first' && index === 0 && members.length === 1 && !members[0]!.gap
    let width = 0
    rows.forEach((members, index) => { width = Math.max(width, rowWidth(members, isLone(members, index))) })
    width += 2 * gap
    let y = gap
    rows.forEach((members, index) => {
      const lone = isLone(members, index)
      const full = rowWidth(members, lone)
      let x = (width - full) / 2
      const ordered = members
      if (lone) {
        const w = this.entryWidth(ordered[0]!)
        // a book opens on its first page at the free side of the spread: the right for a left-to-right text, the left for a right-to-left one
        ordered[0]!.x = isRightToLeft ? x : x + w + gap
      } else if (isRightToLeft) {
        // the first page at the right edge, the next to its left
        let right = x + full
        for (const entry of ordered) { const w = this.entryWidth(entry); entry.x = right - w; right -= w + gap }
      } else {
        for (const entry of ordered) { entry.x = x; x += this.entryWidth(entry) + gap }
      }
      const height = Math.max(...members.map(entry => entry.height))
      for (const entry of members) entry.y = y
      if (members[0]!.gap) members[0]!.x = (width - this.entryWidth(members[0]!)) / 2
      y += height + gap
    })
    return { width, height: y }
  }

  /**
   * One row, scrolled sideways: along the scrolling axis an entry's `y` is its distance from the start of the row and its
   * `height` its width (a gap: its estimated pages' widths), so everything that windows by y works unchanged; `placeX` /
   * `placeY` are where it is drawn. The row starts at the right in a right-to-left host (where scrollLeft 0 is the right end).
   * Returns the strip's size.
   */
  private placeSideways(entries: StripEntry[]): { width: number; height: number } {
    const gap = this.pageGap
    const pageHeights = entries.map(entry => entry.gap ? this.layout.geometryAt(entry.gap.first).pageHeight : entry.height)
    let distance = gap
    const spans = entries.map(entry => {
      if (!entry.gap) return this.entryWidth(entry)
      const pages = this.layout.estimatedPages(entry.gap)
      return pages * (this.entryWidth(entry) + gap) - gap
    })
    const total = spans.reduce((sum, span) => sum + span + gap, gap)
    const isRightToLeft = this.isRightToLeftHost()
    entries.forEach((entry, index) => {
      const span = spans[index]!
      entry.y = distance
      entry.height = span
      entry.placeX = isRightToLeft ? total - distance - span : distance
      entry.placeY = gap
      distance += span + gap
    })
    return { width: total, height: Math.max(0, ...pageHeights) + 2 * gap }
  }

  /** How far the view is scrolled along the row (CSS px at the current zoom, from the row's start). */
  private axisOffset(): number {
    return this.isSideways() ? (this.isRightToLeftHost() ? -this.host.scrollLeft : this.host.scrollLeft) : this.host.scrollTop
  }

  /** The window got narrower or wider: a wrapped arrangement may fit another number of pages per row. */
  private relayoutWrapped(): void {
    if (this.scrollMode !== 'wrapped' || this.isDisposed || this.strip.length === 0) return
    if (this.stripSignature === this.arrangementSignature()) return
    const anchor = this.captureAnchor(false)                    // from the strip the reader was looking at, not the one the new width needs
    this.restoreAnchor(anchor)
    this.render()
  }

  /** Changes how the pages are arranged (one column / wrapped / snapping; one page or two side by side); the reading position stays. */
  setArrangement(scrollMode: PagedScrollMode, spread: PagedSpreadMode): void {
    if (scrollMode === this.scrollMode && spread === this.spread) return
    const anchor = this.captureAnchor()
    this.scrollMode = scrollMode
    this.spread = spread
    this.host.style.scrollSnapType = scrollMode === 'page' ? 'y proximity' : ''
    this.applyHostDirection()
    this.host.scrollTop = 0
    this.host.scrollLeft = 0                                    // the old axis' offset means nothing along the new one
    this.restoreAnchor(anchor)                                  // rebuilds the strip for the new arrangement
    if (!scrollMode.startsWith('horizontal')) this.centreColumn()
    this.render()
    this.fittedStripWidth = -1
    this.applyFit()
  }

  private rebuildStrip(): void {
    this.layout.refreshBlockCount()
    const signature = this.arrangementSignature()
    if (this.stripVersion === this.layout.version && this.stripSignature === signature) return
    this.stripVersion = this.layout.version
    this.stripSignature = signature
    const sections = this.layout.sections
    const entries: StripEntry[] = []
    let y = this.pageGap, ordinal = 0, isExact = true, width = 0, number = 0
    for (const region of this.layout.regions) {
      if (region.kind === 'run') {
        region.run.pages.forEach((page, pageIndex) => {
          const section = sectionIndexAt(sections, page.start.block)
          let pageNumber = number + 1
          // empty pages before this one (page breaks in a row): blank paper, numbered like pages; before a section's first
          // page they belong to the section before (its paper, its numbering)
          const blankSection = this.layout.isSectionFirst(page.start) && section > 0 ? section - 1 : section
          const blankPaper = blankSection === section ? page.start.block : sections[section]!.firstBlockIndex - 1
          const blankGeometry = this.layout.geometryAt(blankPaper), blankHeight = blankGeometry.pageHeight
          if ((page.start.blanksBefore ?? 0) > 0) width = Math.max(width, blankGeometry.pageWidth)
          for (let blank = 0; blank < (page.start.blanksBefore ?? 0); blank++) {
            entries.push({ x: 0, y, height: blankHeight, ordinal, isExact, start: page.start, number: pageNumber, section: blankSection, isBlank: true, blankIndex: blank, paperBlock: blankPaper })
            y += blankHeight + this.pageGap
            ordinal++
            pageNumber++
          }
          if (this.layout.isSectionFirst(page.start)) {
            const setup = sections[section]!
            if (setup.pageNumberStart >= 0) pageNumber = setup.pageNumberStart
            // an odd / even page start that lands on the wrong side: Word prints a blank page first (ECMA-376 17.18.77)
            if ((setup.start === 'OddPage' && pageNumber % 2 === 0) || (setup.start === 'EvenPage' && pageNumber % 2 === 1)) {
              entries.push({ x: 0, y, height: page.geometry.pageHeight, ordinal, isExact, start: page.start, number: pageNumber, section, isBlank: true })
              y += page.geometry.pageHeight + this.pageGap
              ordinal++
              pageNumber++
            }
          }
          entries.push({ x: 0, y, height: page.geometry.pageHeight, ordinal, isExact, start: page.start, number: pageNumber, section, run: region.run, pageIndex })
          y += page.geometry.pageHeight + this.pageGap
          ordinal++
          number = pageNumber
          width = Math.max(width, page.geometry.pageWidth)
        })
      } else {
        const pages = this.layout.estimatedPages(region.gap)
        if (pages === 0) continue
        const geometry = this.layout.geometryAt(region.gap.first)
        const height = pages * (geometry.pageHeight + this.pageGap) - this.pageGap
        entries.push({ x: 0, y, height, ordinal, isExact, start: { block: region.gap.first, offset: 0, y0: 0 }, number: number + 1, section: sectionIndexAt(sections, region.gap.first), gap: region.gap })
        y += height + this.pageGap
        ordinal += pages
        // the last restart inside the gap sets where its numbering ends
        let restart = -1
        for (let i = sectionIndexAt(sections, region.gap.first); i < sections.length && sections[i]!.firstBlockIndex < region.gap.end; i++) {
          if (sections[i]!.firstBlockIndex > region.gap.first && sections[i]!.pageNumberStart >= 0 && startsNewPage(sections[i]!)) restart = i
        }
        number = restart < 0 ? number + pages
          : sections[restart]!.pageNumberStart - 1 + Math.max(1, Math.round(this.layout.weight(sections[restart]!.firstBlockIndex, region.gap.end) / this.layout.weightPerPage))
        isExact = false
        width = Math.max(width, geometry.pageWidth)
      }
    }
    this.strip = entries
    this.maxPageWidth = width
    const placed = this.placeEntries(entries, width, y)
    this.stripSignature = this.arrangementSignature()           // with the page width just found (wrapped rows are counted with it)
    this.stripWidth = placed.width
    this.stripHeight = placed.height
    this.applyZoom()
    // a wider page found by the layout, or the first page laid out: the fit is made again (after this rebuild, not inside it)
    if (this.fit && this.fittedStripWidth !== this.stripWidth && entries.length > 0) queueMicrotask(() => this.applyFit())
  }

  /** The printed page number of the page holding `block` (estimated inside a gap). */
  private numberAtBlock(block: number): { number: number; isExact: boolean; section: number } {
    this.rebuildStrip()
    let low = 0, high = this.strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      // the page where the block starts: a page that starts inside it (offset > 0, or a table page repeating its header rows,
      // whose offset can be 0) holds its continuation, not its start
      const start = this.strip[middle]!.start
      if (start.block < block || (start.block === block && start.offset === 0 && !start.repeatsHeader)) { found = middle; low = middle + 1 } else high = middle - 1
    }
    const entry = this.strip[found]!
    if (!entry) return { number: 1, isExact: false, section: 0 }
    if (entry.gap) {
      const fraction = this.layout.weight(entry.gap.first, block) / Math.max(1, this.layout.weight(entry.gap.first, entry.gap.end))
      return { number: entry.number + Math.floor(fraction * this.layout.estimatedPages(entry.gap)), isExact: false, section: entry.section }
    }
    return { number: entry.number, isExact: entry.isExact, section: entry.section }
  }

  /**
   * The printed page number of the page holding bookmark `name` in block `block`: the bookmark's place in the block's text
   * (its span.bookmark marker, as every reader writes it) when the block is at hand, so a bookmark in a paragraph's later
   * part on the next page gives that page (Word's PAGEREF: the page of the bookmark); else the page where the block starts.
   */
  private numberAtBookmark(block: number, name: string): { number: number; isExact: boolean; section: number } {
    const html = this.cache.peek(block)?.html
    if (!html) return this.numberAtBlock(block)
    const holder = this.document.createElement('div')
    holder.innerHTML = html
    // ids are "bookmark-" + the name percent-escaped by .NET (Uri.EscapeDataString), compared decoded
    const decoded = (id: string) => { try { return decodeURIComponent(id.slice('bookmark-'.length)) } catch { return null } }
    const marker = [...holder.querySelectorAll<HTMLElement>('span.bookmark[id^="bookmark-"]')].find(span => decoded(span.id) === name)
    if (!marker) return this.numberAtBlock(block)
    // the marker's offset: the text before it, counted as the measurer counts a page's start offset
    const before = textNodes(holder).filter(run => run.node.compareDocumentPosition(marker) & Node.DOCUMENT_POSITION_FOLLOWING)
    const offset = before.length === 0 ? 0 : before[before.length - 1]!.end
    if (offset === 0) return this.numberAtBlock(block)
    this.rebuildStrip()
    let low = 0, high = this.strip.length - 1, found = -1
    while (low <= high) {
      const middle = (low + high) >> 1
      const start = this.strip[middle]!.start
      const isBefore = start.block < block || (start.block === block && start.offset <= offset && start.offset < LEAF_OFFSET_BASE)
      if (isBefore) { found = middle; low = middle + 1 } else high = middle - 1
    }
    const entry = this.strip[found]
    // the bookmark is inside a gap (not measured) or before any page: the block's page, estimated as before
    if (!entry || entry.gap || entry.start.block !== block) return this.numberAtBlock(block)
    return { number: entry.number, isExact: entry.isExact, section: entry.section }
  }

  /** Pages of section `section` (estimated where it is not measured). */
  private sectionPages(section: number): number {
    let pages = 0
    for (const entry of this.strip) {
      if (entry.gap) {
        const sections = this.layout.sections
        const first = Math.max(entry.gap.first, sections[section]!.firstBlockIndex)
        const end = Math.min(entry.gap.end, sections[section + 1]?.firstBlockIndex ?? Number.MAX_SAFE_INTEGER)
        if (end > first) pages += Math.max(1, Math.round(this.layout.weight(first, end) / this.layout.weightPerPage))
      } else if (entry.section === section) pages++
    }
    return Math.max(1, pages)
  }

  private applyZoom(): void {
    this.sizer.style.height = `${Math.ceil(this.stripHeight * this.zoom)}px`
    this.sizer.style.width = `${Math.ceil(this.stripWidth * this.zoom)}px`
    // the root spans the zoomed strip: in a right-to-left host the scaled layer would otherwise overflow to the unscrollable side
    this.root.style.minWidth = this.sizer.style.width
    this.layer.style.transform = `scale(${this.zoom})`
  }

  private viewRange(): [number, number] {
    const top = this.axisOffset() / this.zoom
    return [top, top + (this.isSideways() ? this.host.clientWidth : this.host.clientHeight) / this.zoom]
  }

  /** The last entry starting at or above `y`. */
  private entryAt(y: number): number {
    let low = 0, high = this.strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      if (this.strip[middle]!.y <= y) { found = middle; low = middle + 1 } else high = middle - 1
    }
    while (found > 0 && this.strip[found - 1]!.y === this.strip[found]!.y) found--      // pages of one row share y: the row's first
    return found
  }

  private visibleEntries(): StripEntry[] {
    const [top, bottom] = this.viewRange()
    const result: StripEntry[] = []
    for (let i = this.entryAt(top); i < this.strip.length && this.strip[i]!.y <= bottom; i++) if (this.strip[i]!.y + this.strip[i]!.height >= top) result.push(this.strip[i]!)
    return result
  }

  /** The reading position at the top of the view; `rebuild: false` reads it from the strip as it is (a resize changed what the strip would be). */
  private captureAnchor(rebuild = true): ReadingAnchor | null {
    if (rebuild) this.rebuildStrip()
    if (this.strip.length === 0) return null
    const [top] = this.viewRange()
    const entry = this.strip[this.entryAt(top)]!
    if (entry.run || entry.isBlank) return { block: entry.start.block, offset: entry.start.offset, delta: entry.isBlank ? 0 : top - entry.y }
    const fraction = Math.min(1, Math.max(0, (top - entry.y) / entry.height))
    return { block: this.layout.blockAtFraction(entry.gap!, fraction), offset: 0, delta: 0 }
  }

  /** The strip y (zoom 1) of a reading anchor: binary search by document position. */
  private anchorY(anchor: ReadingAnchor): number {
    if (this.strip.length === 0) return 0
    const position: PageStart = { block: anchor.block, offset: anchor.offset, y0: 0 }
    let low = 0, high = this.strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      if (compareStarts(this.strip[middle]!.start, position) <= 0) { found = middle; low = middle + 1 } else high = middle - 1
    }
    const entry = this.strip[found]!
    if (entry.gap) {
      const block = Math.min(Math.max(anchor.block, entry.gap.first), entry.gap.end)
      const fraction = this.layout.weight(entry.gap.first, block) / Math.max(1, this.layout.weight(entry.gap.first, entry.gap.end))
      return entry.y + Math.min(1, fraction) * entry.height
    }
    const isSame = entry.start.block === anchor.block && entry.start.offset === anchor.offset
    return entry.y + (isSame ? Math.min(Math.max(0, anchor.delta), entry.height) : 0)
  }

  private restoreAnchor(anchor: ReadingAnchor | null): void {
    if (!anchor) return
    this.rebuildStrip()
    const y = this.anchorY(anchor)
    // the first page at the top of the document keeps the gap above it (the strip starts one gap down)
    const distance = y <= this.pageGap && anchor.block === 0 && anchor.offset === 0 && anchor.delta === 0 ? 0 : Math.round(y * this.zoom)
    this.scrollAlongAxis(distance)
  }

  // ── rendering: only the pages near the viewport are in the DOM ─────────────────────────────────────────────

  private pageKey(entry: StripEntry): string {
    const page = entry.run!.pages[entry.pageIndex!]!
    // mirrored margins: a page whose number changes parity (an estimate made exact) is built again on its other side
    const side = this.layout.sections[entry.section]?.hasMirrorMargins ? `:${entry.number % 2}` : ''
    return `page:${page.start.block}:${page.start.offset}:${page.bodyHeight}:${page.geometry.key}${side}`
  }

  /**
   * The page's geometry on its side: with mirrored margins an even page (a left page) has the left and right margins swapped
   * (LibreOffice PageStyleLayout_MIRRORED from w:mirrorMargins, writerfilter PropertyMap.cxx:1919-1921 and 1558-1571), so the
   * text area moves; its width, and so the layout, stay the same.
   */
  private sideGeometry(geometry: PageGeometry, entry: StripEntry): PageGeometry {
    if (!this.layout.sections[entry.section]?.hasMirrorMargins || entry.number % 2 !== 0) return geometry
    return { ...geometry, bodyLeft: geometry.pageWidth - geometry.bodyLeft - geometry.bodyWidth }
  }

  private render(): void {
    if (this.isDisposed) return
    this.rebuildStrip()
    this.layer.style.left = `${Math.max(0, (this.host.clientWidth - this.stripWidth * this.zoom) / 2)}px`
    const [top, bottom] = this.viewRange()
    const margin = (bottom - top) * 0.5
    const wanted = new Set<string>()
    // fields that read other pages (NUMPAGES, SECTIONPAGES, PAGEREF): filled again whenever the layout changed
    const fieldsVersion = `${this.layout.passes}:${this.totalPages()}:${this.layout.isComplete}`
    for (let i = this.entryAt(top - margin); i < this.strip.length && this.strip[i]!.y <= bottom + margin; i++) {
      const entry = this.strip[i]!
      if (entry.y + entry.height < top - margin) continue
      const key = entry.gap ? `gap:${this.isSideways() ? 'row:' : ''}${entry.gap.first}:${entry.gap.end}` : entry.isBlank ? `blank:${entry.start.block}:${entry.start.offset}:${entry.blankIndex ?? 'side'}` : this.pageKey(entry)
      wanted.add(key)
      let element = this.mounted.get(key)
      if (!element) {
        element = entry.gap ? this.mountGap(entry) : entry.isBlank ? this.mountBlank(entry) : this.mountPage(key, entry)
        this.mounted.set(key, element)
        this.layer.appendChild(element)
      }
      element.style.top = `${entry.placeY ?? entry.y}px`
      element.style.left = `${entry.placeX ?? entry.x}px`
      if (entry.gap) {
        if (this.isSideways()) element.style.width = `${entry.height}px`
        else element.style.height = `${entry.height}px`
      }
      else if ((!entry.isBlank || entry.blankIndex !== undefined) && element.dataset.number !== String(entry.number) + entry.isExact) {
        element.dataset.number = String(entry.number) + entry.isExact
        this.updateNumber(element, entry)
        if (!element.classList.contains('paged-page-loading')) this.fillFields(element, entry)
        element.dataset.fields = fieldsVersion
      }
      else if ((!entry.isBlank || entry.blankIndex !== undefined) && element.dataset.fields !== fieldsVersion && !element.classList.contains('paged-page-loading')) {
        element.dataset.fields = fieldsVersion
        this.fillFields(element, entry)
      }
    }
    for (const [key, element] of this.mounted) if (!wanted.has(key)) { element.remove(); this.mounted.delete(key) }
  }

  private mountGap(entry: StripEntry): HTMLElement {
    const geometry = this.layout.geometryAt(entry.gap!.first)
    const element = this.document.createElement('div')
    element.className = 'paged-gap'
    if (this.isSideways()) {
      // estimated pages side by side: the height is one page's, the width (the pages' together) is set by render
      Object.assign(element.style, {
        height: `${geometry.pageHeight}px`,
        backgroundImage: `linear-gradient(to right, var(--paged-page-background, #fff) ${geometry.pageWidth}px, transparent ${geometry.pageWidth}px)`,
        backgroundSize: `${geometry.pageWidth + this.pageGap}px 100%`, opacity: '0.5',
      })
      return element
    }
    Object.assign(element.style, {
      width: `${geometry.pageWidth}px`, left: `${(this.stripWidth - geometry.pageWidth) / 2}px`,
      backgroundImage: `linear-gradient(to bottom, var(--paged-page-background, #fff) ${geometry.pageHeight}px, transparent ${geometry.pageHeight}px)`,
      backgroundSize: `100% ${geometry.pageHeight + this.pageGap}px`, opacity: '0.5',
    })
    return element
  }

  private mountPage(key: string, entry: StripEntry): HTMLElement {
    let element: (HTMLElement & { filled?: Promise<void> }) | null = null
    // a page whose blocks are cached fills at once, before it is registered (element still null): wanted then too
    element = this.buildPage(entry, () => !this.isDisposed && (element === null || this.mounted.get(key) === element), () => {
      if (element && this.mounted.get(key) === element) { element.remove(); this.mounted.delete(key) }    // mounted again (retried) on the next render
    }, false)
    this.mounted.set(key, element)
    element.dataset.pageKey = key
    element.filled?.catch(() => {})                                                 // logged where it failed; the next render retries
    return element
  }

  /**
   * A page element drawn from its start (the same drawing as the strip's): its blocks from the bounded cache (fetched in a
   * window where missing), notes, header / footer, fields. `isWanted` is asked before filling (a page scrolled away in the
   * meantime is not filled); `onFailed` runs when its blocks could not be read. A thumbnail is drawn without the host's
   * page-filled hook (search marks) - `filled` resolves when its text is in.
   */
  private buildPage(entry: StripEntry, isWanted: () => boolean, onFailed: () => void, isThumbnail: boolean,
                    place?: (element: HTMLElement) => void): HTMLElement & { filled?: Promise<void> } {
    const run = entry.run!
    const page = run.pages[entry.pageIndex!]!
    const geometry = this.sideGeometry(page.geometry, entry)
    const section = this.layout.sections[entry.section]!
    const element = this.document.createElement('div')
    element.className = 'paged-page paged-page-loading'
    Object.assign(element.style, { left: `${(this.stripWidth - geometry.pageWidth) / 2}px`, width: `${geometry.pageWidth}px`, height: `${geometry.pageHeight}px` })
    const body = this.document.createElement('div')
    body.className = 'paged-page-body'
    Object.assign(body.style, {
      left: `${geometry.bodyLeft}px`, top: `${geometry.bodyTop}px`, width: `${geometry.bodyWidth}px`, height: `${page.bodyHeight}px`,
      // the next page's column sits far off the page (the page box hides it); vertically the body is cut where the page
      // ends, sideways content wider than the text (a wide table) runs into the margin as in Word
      columnWidth: `${geometry.bodyWidth}px`, columnGap: `${Math.ceil(geometry.pageWidth * 2)}px`,
    })
    element.append(body)
    element.dataset.block = String(page.start.block)
    element.dataset.offset = String(page.start.offset)

    // the blocks from the page's start to the next page's start, plus two (keep-with-next and widows look ahead)
    const next = run.pages[entry.pageIndex! + 1]?.start ?? run.next
    const count = this.layout.blockCount
    const lastNeeded = next === null ? count : next.offset > 0 ? next.block + 1 : next.block
    const first = page.start.block
    const end = Math.min(count, Math.max(lastNeeded, first + 1) + 2)
    const fill = () => {
      if (!isWanted()) return
      const items = []
      // a thumbnail is drawn once and kept: no search marks (they change with the query)
      for (let i = first; i < end; i++) items.push({ index: i, html: isThumbnail ? this.cache.peek(i)?.html ?? '' : this.markedHtml(i) })
      buildFlow(body, items, this.layout.sections, page.start)
      if (page.notes.length > 0) element.appendChild(this.notesArea(page.notes, geometry, page.bodyHeight))
      this.numberFootnotesByPage(element, body, entry)
      this.addHeaderFooter(element, entry)
      this.decorate(element)
      this.fillFields(element, entry)
      // after the host's decoration and the fields: they can change the text's height
      this.alignVertically(body, geometry, page.bodyHeight, section)
      this.placeOnPage(element, body, geometry)
      element.classList.remove('paged-page-loading')
      if (!isThumbnail) this.onPageFilled(element)
    }
    // placed in the document before it is filled: the host's decorate (tab stops, equations) measures what is on screen
    place?.(element)
    const noteBlocks = [...new Set(page.notes.map(note => note.block))]
    const ready = () => this.cache.has(first, end - first) && noteBlocks.every(block => this.cache.has(block, 1))
    const result = element as HTMLElement & { filled?: Promise<void> }
    if (ready()) { fill(); result.filled = Promise.resolve() }
    else {
      result.filled = Promise.all([this.cache.get(first, end - first), ...noteBlocks.map(block => this.cache.get(block, 1)), this.layout.headers.prepare(section)]).then(fill, error => {
        this.lastError = error
        console.error('PagedView: a page\'s blocks could not be read', { page: page.start, error })
        onFailed()
        throw error
      })
    }
    return result
  }

  // ── thumbnails: the pages drawn small, for a host's page list ──────────────────────────────────────────────

  /** Pages laid out so far, from the first page on (exact pages, blank pages included); the rest are estimates. */
  laidOutPageCount(): number {
    this.rebuildStrip()
    const gap = this.strip.findIndex(entry => entry.gap)
    return gap < 0 ? this.strip.length : this.strip[gap]!.ordinal
  }

  /** Width / height of page `page` (1-based) when it is laid out, else of the first page's paper. */
  pageAspect(page: number): number {
    const entry = this.pageEntry(page)
    const geometry = entry?.run ? entry.run.pages[entry.pageIndex!]!.geometry : this.layout.geometryAt(entry?.start.block ?? 0)
    return geometry.pageWidth / geometry.pageHeight
  }

  /** The printed number of page `page` (1-based, section restarts and formats applied) when it is laid out. */
  pageLabel(page: number): string | null {
    const entry = this.pageEntry(page)
    if (!entry) return null
    return formatPageNumber(entry.number, this.layout.sections[entry.section]?.pageNumberFormat ?? null)
  }

  /**
   * Draws page `page` (1-based) into `container`, `width` CSS px wide: the page's own drawing, scaled by a transform (nothing
   * is laid out again). Resolves true once its text is in; false when the page is not laid out yet. The container is
   * emptied first. The page's text comes from the bounded block cache (a window is fetched where missing).
   */
  async drawThumbnail(page: number, container: HTMLElement, width: number): Promise<boolean> {
    const entry = this.pageEntry(page)
    if (!entry || this.isDisposed) return false
    const geometry = entry.run ? entry.run.pages[entry.pageIndex!]!.geometry : this.layout.geometryAt(entry.paperBlock ?? entry.start.block)
    const scale = width / geometry.pageWidth
    const frame = this.document.createElement('div')
    frame.className = 'paged-thumbnail'
    frame.dir = this.source.isRightToLeft ? 'rtl' : 'ltr'                            // the document's direction, not the panel's
    Object.assign(frame.style, { position: 'relative', width: `${width}px`, height: `${geometry.pageHeight * scale}px`, overflow: 'hidden' })
    // in the container before the page is built: a page whose blocks are cached fills at once and asks whether it is wanted
    container.replaceChildren(frame)
    const place = (element: HTMLElement) => {
      Object.assign(element.style, { left: '0', top: '0', transform: `scale(${scale})`, transformOrigin: '0 0', boxShadow: 'none', pointerEvents: 'none' })
      frame.appendChild(element)
    }
    let element: HTMLElement & { filled?: Promise<void> }
    if (entry.isBlank) { element = this.mountBlank(entry); place(element) }
    else element = this.buildPage(entry, () => !this.isDisposed && frame.isConnected, () => {}, true, place)
    try { await element.filled } catch { return false }                             // logged where it failed
    return !element.classList.contains('paged-page-loading')
  }

  /** The strip entry of page `page` (1-based) when it is laid out (not inside a gap): binary search by ordinal. */
  private pageEntry(page: number): StripEntry | null {
    this.rebuildStrip()
    const ordinal = Math.floor(page) - 1
    let low = 0, high = this.strip.length - 1
    while (low <= high) {
      const middle = (low + high) >> 1
      const entry = this.strip[middle]!
      if (entry.ordinal === ordinal && !entry.gap) return entry
      if (entry.ordinal <= ordinal) low = middle + 1; else high = middle - 1
    }
    return null
  }

  /** A blank page (an odd / even section start): paper only. */
  private mountBlank(entry: StripEntry): HTMLElement {
    const geometry = this.layout.geometryAt(entry.paperBlock ?? entry.start.block)
    const element = this.document.createElement('div')
    element.className = 'paged-page paged-page-blank'
    Object.assign(element.style, { left: `${(this.stripWidth - geometry.pageWidth) / 2}px`, width: `${geometry.pageWidth}px`, height: `${geometry.pageHeight}px` })
    if (entry.blankIndex !== undefined) {
      // an empty page left by page breaks is an ordinary page in Word (it holds an empty paragraph): its section's header,
      // footer and page number. A blank page an odd / even section start adds stays bare paper (LibreOffice prints none).
      const section = this.layout.sections[entry.section]!
      void this.layout.headers.prepare(section).then(() => {
        if (this.isDisposed) return
        this.addHeaderFooter(element, entry)
        this.decorate(element)
        this.fillFields(element, entry)
        delete element.dataset.number          // the next render refreshes the number if it changed while the header loaded
      }, error => console.error('PagedView: an empty page\'s header / footer could not be read', { page: entry.start, error }))
    }
    return element
  }

  /**
   * Objects placed on the page that the text runs through (a cover page's panels: .doc FSPA bx / by page or margin, wr 3 -
   * LibreOffice ww8graf.cxx:2421-2436, 2733-2738): out of the flow (PAGED_FLOW_CSS), so the page's text is laid out as if they
   * were not there; drawn on this page when their anchor is in its column, at their place from the page's edge or margin.
   */
  private placeOnPage(element: HTMLElement, body: HTMLElement, geometry: PageGeometry, isRetry = false): void {
    const objects = [...body.querySelectorAll<HTMLElement>('[style*="--page-top:"]')]
    if (objects.length === 0) return
    if (!body.isConnected) {
      if (!isRetry) this.document.defaultView?.requestAnimationFrame(() => { if (!this.isDisposed) this.placeOnPage(element, body, geometry, true) })
      return
    }
    const bodyRect = body.getBoundingClientRect()
    const scale = bodyRect.width / geometry.bodyWidth
    if (!(scale > 0)) return
    const pointsToPixels = 4 / 3
    for (const object of objects) {
      // the anchor's place: the object's static position, in this page's column or a later page's
      const rect = object.getBoundingClientRect()
      if (rect.left >= bodyRect.left + geometry.bodyWidth * scale || rect.right <= bodyRect.left) continue
      // anchored in the part of a block the page before showed (shifted above this page's body): drawn there, not here
      if (rect.top < bodyRect.top - 0.5) continue
      const style = object.style
      const left = parseFloat(style.getPropertyValue('--page-left')), top = parseFloat(style.getPropertyValue('--page-top'))
      if (!Number.isFinite(left) || !Number.isFinite(top)) continue
      const x = (style.getPropertyValue('--page-left-origin').trim() === 'margin' ? geometry.bodyLeft : 0) + left * pointsToPixels
      const y = (style.getPropertyValue('--page-top-origin').trim() === 'margin' ? geometry.bodyTop : 0) + top * pointsToPixels
      element.appendChild(object)
      object.classList.add('paged-on-page')
      Object.assign(object.style, { position: 'absolute', left: `${x}px`, top: `${y}px`, margin: '0' })
    }
  }

  /**
   * A section aligned to the centre or the bottom of the page (w:vAlign, ECMA-376 17.6.23): the page's text moves down by the
   * room left under it (half of it to centre), as Word prints it (test-data/paged-sides/vertical-alignment-v2.docx, Word's PDF).
   * The text's height is what the page's first column holds; a full page keeps its place. Justified is drawn at the top.
   */
  private alignVertically(body: HTMLElement, geometry: PageGeometry, bodyHeight: number, section: PagedSection, isRetry = false): void {
    const alignment = section.verticalAlignment
    if (alignment !== 'Center' && alignment !== 'Bottom') return
    // a page is filled before it is put in the strip: measured on the next frame, once it is there (a thumbnail drawn off the
    // document stays at the top)
    if (!body.isConnected) {
      if (!isRetry) this.document.defaultView?.requestAnimationFrame(() => { if (!this.isDisposed) this.alignVertically(body, geometry, bodyHeight, section, true) })
      return
    }
    const bodyRect = body.getBoundingClientRect()
    const scale = bodyRect.width / geometry.bodyWidth
    if (!(scale > 0)) return
    const range = this.document.createRange()
    let bottom = 0
    // the lines and boxes of the page's own column (the next pages' columns lie far to the side); an empty paragraph that only
    // holds the section's settings (its hr.section-break) does not count, as Word centres the page without it
    // (vertical-alignment-v2.docx, Word's PDF: "Bottom text" ends at the bottom margin with the section's mark paragraph after it)
    const rects: DOMRect[] = []
    for (const block of body.querySelectorAll<HTMLElement>('.paged-block')) {
      const isSectionMark = (block.textContent ?? '').trim() === '' && block.querySelector('hr.section-break') !== null
        && block.querySelector('img, svg, canvas, object, table') === null
      if (isSectionMark) continue
      range.selectNodeContents(block)
      rects.push(...range.getClientRects(), ...[...block.querySelectorAll('img, svg, table, hr:not(.section-break)')].map(e => e.getBoundingClientRect()))
      // the paragraph's space after counts too (Word's PDF: the last line ends that far above the bottom margin)
      const root = block.firstElementChild as HTMLElement | null
      if (root) {
        const after = parseFloat(getComputedStyle(root).marginBottom) * scale || 0
        for (const piece of root.getClientRects()) rects.push(new DOMRect(piece.left, piece.top, piece.width, piece.height + after))
      }
    }
    for (const rect of rects) {
      if (rect.height === 0 || rect.left >= bodyRect.left + geometry.bodyWidth * scale || rect.right <= bodyRect.left) continue
      bottom = Math.max(bottom, (rect.bottom - bodyRect.top) / scale)
    }
    const room = bodyHeight - Math.min(bottom, bodyHeight)
    if (room <= 0.5) return
    body.style.top = `${geometry.bodyTop + (alignment === 'Center' ? room / 2 : room)}px`
  }

  /** The page's header and footer: the section's story for the page's kind (first / even / default), page fields filled. */
  private addHeaderFooter(element: HTMLElement, entry: StripEntry): void {
    const section = this.layout.sections[entry.section]!
    // an empty page from page breaks has no run page: its section's paper, never the section's first page
    const page = entry.run ? entry.run.pages[entry.pageIndex!]! : null
    const isFirst = page !== null && this.layout.isSectionFirst(page.start)
    const kind: PageKind = isFirst && section.hasTitlePage ? 'first' : entry.number % 2 === 0 && section.hasEvenAndOddHeaders ? 'even' : 'default'
    const stories = this.layout.headers.stories(section, kind)
    const placement = this.layout.headers.placement(section)
    const geometry = this.sideGeometry(page?.geometry ?? this.layout.geometryAt(entry.paperBlock ?? entry.start.block), entry)
    const make = (id: number, className: string, style: Partial<CSSStyleDeclaration>) => {
      const html = this.layout.headers.storyHtml(id)
      if (!html) return
      const story = this.document.createElement('div')
      story.className = `${className} word-document`
      Object.assign(story.style, { left: `${geometry.bodyLeft}px`, width: `${geometry.bodyWidth}px`, ...style })
      story.innerHTML = html
      element.appendChild(story)
    }
    make(stories.header, 'paged-page-header', { top: `${placement.headerTop}px` })
    make(stories.footer, 'paged-page-footer', { bottom: `${placement.footerBottom}px` })
    if (!stories.header && !stories.footer) {
      // a page without a header or footer: the page number under the body, as the view's own marker
      const number = this.document.createElement('div')
      number.className = 'paged-page-number'
      number.style.top = `${geometry.pageHeight - Math.min(geometry.pageHeight - geometry.bodyTop - geometry.bodyHeight, 48) / 2 - 6}px`
      element.appendChild(number)
      this.updateNumber(element, entry)
    }
  }

  /** Fills the page fields of a page (body, notes, header, footer) from the page index (PAGINATION-CONTRACT.md §5). */
  private fillFields(element: HTMLElement, entry: StripEntry): void {
    const sections = this.layout.sections
    const section = sections[entry.section]!
    const estimate = (isExact: boolean, text: string) => isExact ? text : text
    for (const field of element.querySelectorAll<HTMLElement>('.field-page-placeholder[data-field]')) {
      const format = field.dataset.format ?? section.pageNumberFormat ?? null
      const name = field.dataset.field
      let text: string | null = null
      if (name === 'PAGE' && field.dataset.block === undefined) text = estimate(entry.isExact, formatPageNumber(entry.number, format))
      else if (name === 'NUMPAGES') text = formatPageNumber(this.totalPages(), format)
      else if (name === 'SECTIONPAGES') text = formatPageNumber(this.sectionPages(entry.section), format)
      else if (name === 'SECTION') text = formatPageNumber(entry.section + 1, format)
      else if (field.dataset.block !== undefined) {
        const target = this.numberAtBlock(Number(field.dataset.block))
        text = formatPageNumber(target.number, field.dataset.format ?? sections[target.section]!.pageNumberFormat ?? null)
      } else if (name === 'PAGEREF' && field.dataset.bookmark && this.source.findBookmark) {
        const bookmark = field.dataset.bookmark
        void this.bookmarkBlock(bookmark).then(block => {
          if (block === null) return
          const target = this.numberAtBookmark(block, bookmark)
          if (field.dataset.relative !== undefined) field.textContent = target.number < entry.number ? 'above' : 'below'
          else field.textContent = formatPageNumber(target.number, field.dataset.format ?? sections[target.section]!.pageNumberFormat ?? null)
          field.classList.add('paged-field')
        })
        continue
      }
      if (text !== null) { field.textContent = text; field.classList.add('paged-field'); if (!entry.isExact) field.title = 'estimated: the pages before are not measured' }
    }
  }

  private readonly bookmarks = new Map<string, Promise<number | null>>()
  private bookmarkBlock(name: string): Promise<number | null> {
    let request = this.bookmarks.get(name)
    if (!request) { request = this.source.findBookmark!(name).catch(() => null); this.bookmarks.set(name, request) }
    return request
  }

  /** A page's footnotes at the foot of its body: Word's separator, then each note (or the part of it on this page). */
  private notesArea(notes: PagedPageNote[], geometry: { bodyLeft: number; bodyTop: number; bodyWidth: number; bodyHeight: number; pageHeight: number },
                    textHeight: number): HTMLElement {
    const area = this.document.createElement('div')
    area.className = 'paged-page-notes'
    area.dir = this.source.isRightToLeft ? 'rtl' : 'ltr'
    Object.assign(area.style, {
      left: `${geometry.bodyLeft}px`, width: `${geometry.bodyWidth}px`,
      bottom: `${geometry.pageHeight - geometry.bodyTop - geometry.bodyHeight}px`, maxHeight: `${Math.max(0, geometry.bodyHeight - textHeight)}px`,
    })
    const separator = this.document.createElement('div')
    separator.className = 'paged-notes-separator' + ((notes[0]?.from ?? 0) > 0 ? ' paged-notes-continued' : '')
    area.appendChild(separator)
    for (const note of notes) {
      const body = this.cache.peek(note.block)?.notes?.filter(n => n.kind === 'footnote')[note.ordinal]
      if (!body) continue
      const element = this.document.createElement('div')
      element.className = 'paged-note word-document'
      // which footnote this is (the reference in the text carries the same block and position): the host links the two
      element.dataset.noteBlock = String(note.block)
      element.dataset.noteOrdinal = String(note.ordinal)
      element.innerHTML = body.html
      if ((note.from ?? 0) > 0 || note.to !== undefined) {
        // the part of a note this page shows: the rest is on the page before or after
        const clip = this.document.createElement('div')
        clip.className = 'paged-note-part'
        clip.style.overflow = 'clip'
        if (note.to !== undefined) clip.style.height = `${note.to - (note.from ?? 0)}px`
        element.style.marginTop = `${-(note.from ?? 0)}px`
        clip.appendChild(element)
        area.appendChild(clip)
      } else area.appendChild(element)
    }
    return area
  }

  /**
   * Footnotes numbered again on every page (the section's pageFootnotes): the footnote references on this page and their
   * note bodies get the page's own numbers from the section's start, in reference order - the notes shown here whose
   * reference is here, then the ones pushed whole to the next page. A note continued from an earlier page keeps the number
   * of the page holding its reference. Custom marks take no number (Word does not count them). The library drew
   * per-section numbers; only the paged view knows the pages.
   */
  private numberFootnotesByPage(element: HTMLElement, body: HTMLElement, entry: StripEntry): void {
    const rule = this.layout.sections[entry.section]?.pageFootnotes
    if (!rule) return
    const run = entry.run!, pageIndex = entry.pageIndex!
    const key = (note: { block: number; ordinal: number }) => `${note.block}:${note.ordinal}`
    const isAutoNumbered = (note: { block: number; ordinal: number }) =>
      (this.cache.peek(note.block)?.notes?.filter(n => n.kind === 'footnote')[note.ordinal]?.number ?? 1) > 0
    // the footnotes whose reference is on page k, in order (shown there, then carried whole to the next page)
    const referencedOn = (k: number): string[] => {
      const page = run.pages[k]!
      const carriedIn = new Set((page.start.carry ?? []).map(key))
      const next = run.pages[k + 1]?.start ?? run.next
      const notes = [...page.notes, ...(next?.carry ?? [])].filter(note => !carriedIn.has(key(note)) && isAutoNumbered(note)).map(key)
      return [...new Set(notes)]
    }
    const labels = new Map<string, string>()
    referencedOn(pageIndex).forEach((note, i) => labels.set(note, formatPageNumber(rule.start + i, rule.format)))
    // continued notes: the page holding the reference (a note can run over several pages)
    for (const carried of run.pages[pageIndex]!.start.carry ?? []) {
      for (let k = pageIndex - 1; k >= 0; k--) {
        const position = referencedOn(k).indexOf(key(carried))
        if (position >= 0) { labels.set(key(carried), formatPageNumber(rule.start + position, rule.format)); break }
        if (!(run.pages[k]!.start.carry ?? []).some(c => key(c) === key(carried))) break      // not here, not carried in: lost
      }
    }
    const page = run.pages[pageIndex]!
    const carriedIn = new Set((page.start.carry ?? []).map(key))
    for (const note of page.notes) {
      const label = labels.get(key(note))
      if (label === undefined) continue                     // a custom mark, or continued from another run: kept as drawn
      if (!carriedIn.has(key(note))) {
        const reference = body.querySelector(`.paged-block[data-block="${note.block}"]`)
          ?.querySelectorAll('.note-reference[data-note-kind="footnote"]:not(.paged-repeated-header *)')[note.ordinal]
        if (reference && (reference.textContent ?? '').trim() !== '') reference.textContent = label
      }
      const mark = element.querySelector(`.paged-note[data-note-block="${note.block}"][data-note-ordinal="${note.ordinal}"] .note-mark`)
      if (mark && (mark.textContent ?? '').trim() !== '') mark.textContent = label
    }
    // references here whose notes were pushed whole to the next page: numbered here too
    const next = run.pages[pageIndex + 1]?.start ?? run.next
    for (const note of next?.carry ?? []) {
      const label = labels.get(key(note))
      if (label === undefined || carriedIn.has(key(note))) continue
      const reference = body.querySelector(`.paged-block[data-block="${note.block}"]`)
        ?.querySelectorAll('.note-reference[data-note-kind="footnote"]:not(.paged-repeated-header *)')[note.ordinal]
      if (reference && (reference.textContent ?? '').trim() !== '') reference.textContent = label
    }
  }

  private updateNumber(element: HTMLElement, entry: StripEntry): void {
    const section = this.layout.sections[entry.section]
    const text = formatPageNumber(entry.number, section?.pageNumberFormat ?? null)
    const label = entry.isExact ? text : `≈${text}`
    const number = element.querySelector('.paged-page-number')
    if (number && number.textContent !== label) number.textContent = label
  }
}
