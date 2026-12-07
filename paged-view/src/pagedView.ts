import type { PagedBorderSide, PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { PagedBlockCache } from './pagedBlockCache'
import { PagedMeasurer, textNodes } from './pagedMeasurer'
import { FOOTNOTE_SEPARATOR_HEIGHT, PagedLayout, type PagedLayoutSnapshot, type PagedChange, type PagedGap, type PagedPageNote, type PagedRun } from './pagedLayout'
import { sectionIndexAt, startsNewPage, type PageGeometry } from './pagedGeometry'
import { formatPageNumber } from './pagedNumbers'
import type { PageKind } from './pagedHeaders'
import { blockStart, buildFlow, LEAF_OFFSET_BASE, PAGED_FLOW_CSS, type PageStart } from './pagedFlow'
import type { PagedPageList } from './pagedPageList'
import { LOOSE_WORD_GAP, widestWordGap } from './pagedWordGaps'
import { PagedStrip, STRIP_BLANK, STRIP_GAP, STRIP_NONE, STRIP_PAGE } from './pagedStrip'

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
  /** The format of the view's own page-number marker (formatPageNumber), over the section's; null = the section's. */
  markerNumberFormat?: string | null
  /**
   * Columns that end a few lines apart on a drawn page are levelled: a short column gains a line (a paragraph's word spaces
   * open, or the column before hands one over), its gaps between paragraphs grow, then, a little, its line pitch - until its
   * last line sits level with the lowest. Drawing only - the page cuts stay as measured.
   */
  levelColumnEnds?: boolean
}

/** The paginator's version: bump it when the page cuts change, so a layout saved by an older version is never used. */
export const PAGED_LAYOUT_VERSION = 20   // 20: a reference line orphan control moves on keeps its next line, its note cut shorter; 19: a footnote page's last line needs only its text above the notes (multiple spacing gap after the line); 18: line heights in em to 4 decimals; 17: the last footnote's space after counts again (14 undone); exact lines exactly high (runs line-height 0); 16: references in a cut block's part on the page before are not this page's; 15: a reference line stays and its note is cut or moved whole as in Word; 14: the last footnote's space after may pass the bottom margin; 13: a paragraph ending with a break keeps its mark's line on the next page; 12: no negative space before at the top of a column; 11: the footnote separator story's own height; 10: the larger of space after / before between paragraphs where Word takes it; 2: empty pages between page breaks; breaks inside table cells ignored; 3: merged cells crossing a page; 4: header rows over a cut row; 5: rows shown before are hidden, not removed (whole-block offsets); 6: objects placed on the page are out of the flow; 7: empty spans before a break removed (leaf indices); 8: auto line height from the text faces; 9: continuous sections after notes start a page

/** A view's pages and its reading position, to open the same document again exactly where the reader was. */
export interface PagedViewSnapshot {
  layout: PagedLayoutSnapshot
  anchor: ReadingAnchor | null
}

/** A reading position: a page start plus a distance below it, or a block inside a gap. */
export interface ReadingAnchor { block: number; offset: number; delta: number }

/** Space kept at each side of the text column when the zoom fits the text (CSS px at zoom 1). */
const TEXT_FIT_PADDING = 12

const VIEW_CSS = `
.paged-view { position: relative; direction: ltr; }
.paged-view-layer { position: absolute; top: 0; left: 0; transform-origin: 0 0; }
.paged-page { scroll-snap-align: start; position: absolute; background: var(--paged-page-background, #fff); color: var(--paged-page-color, #000);
  box-shadow: 0 1px 3px rgba(0,0,0,.25); overflow: clip; }
.paged-page-body { position: absolute; overflow-x: visible; overflow-y: clip; column-fill: auto; direction: ltr; }
.paged-page-notes { position: absolute; overflow: clip; }
.paged-notes-separator { height: ${FOOTNOTE_SEPARATOR_HEIGHT}px; position: relative; }
.paged-notes-separator::after { content: ''; position: absolute; top: 60%; inset-inline-start: 0; width: 144px; border-top: 1px solid currentColor; }
.paged-note { display: flow-root; }
/* the page number: sized with the text around it (the host's font size), centred on its spot */
.paged-page-number { position: absolute; left: 0; right: 0; text-align: center; unicode-bidi: isolate; font-size: .85em; line-height: 1; transform: translateY(-50%); opacity: .6; }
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
  private readonly levelColumnEnds: boolean
  private readonly document: Document
  private readonly window: Window
  /** The page strip: measured pages, blank pages and gaps of estimated pages with their y (zoom 1), as columns (pagedStrip.ts). */
  private readonly strip = new PagedStrip()
  /** The arrangement the strip was built for (its entries' places and extents are derived with it). */
  private stripIsSideways = false
  private stripIsRightToLeftHost = false
  private stripSpread: PagedSpreadMode = 'none'
  /** A page start to ask the layout about while the strip is built (no object per page). */
  private readonly probeStart: PageStart = { block: 0, offset: 0, y0: 0 }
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
    this.markerNumberFormat = options.markerNumberFormat ?? null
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
    this.levelColumnEnds = options.levelColumnEnds ?? false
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
    const first = this.firstPageEntry()
    if (first < 0 || !this.fit || this.host.clientWidth <= 0 || this.host.clientHeight <= 0) return null
    const geometry = this.entryPages(first).geometryAt(this.strip.pageIndex[first]!)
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
    const first = this.firstPageEntry()
    if (first < 0 || this.isSideways()) return
    const geometry = this.sideGeometry(this.entryPages(first).geometryAt(this.strip.pageIndex[first]!), this.entrySection(first), this.strip.number[first]!)
    const layerLeft = Math.max(0, (this.host.clientWidth - this.stripWidth * this.zoom) / 2)
    const left = Math.max(0, layerLeft + (this.entryX(first) + geometry.bodyLeft + geometry.bodyWidth / 2) * this.zoom - this.host.clientWidth / 2)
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
    const entry = this.entryAt(this.viewRange()[0])
    let page = this.strip.ordinal[entry]! + 1
    const gap = this.strip.gap(entry)
    if (gap) {
      const fraction = Math.min(1, Math.max(0, (this.viewRange()[0] - this.strip.y[entry]!) / this.entryHeight(entry)))
      page += Math.floor(fraction * this.layout.estimatedPages(gap))
    }
    return { page: Math.min(page, Math.max(1, total)), total: Math.max(1, total), isExact: this.layout.isComplete }
  }

  /** Shows page `page` (1-based) at the top. With the whole-document layout it waits until that page is laid out. */
  async goToPage(page: number): Promise<void> {
    this.rebuildStrip()
    const wanted = Math.max(1, Math.floor(page)) - 1
    const isLaidOut = () => {
      for (let i = 0; i < this.strip.length; i++) if (!this.strip.isGap(i) && this.strip.ordinal[i]! >= wanted) return true
      return this.layout.isComplete
    }
    if (this.wholeDocument && !isLaidOut()) {
      // an estimate is not a page: wait until the page exists (the layout must reach it)
      await this.waitUntil(isLaidOut)
      if (this.isDisposed) return
      this.rebuildStrip()
    }
    let entry = -1
    for (let i = 0; i < this.strip.length; i++) {
      if (this.strip.isGap(i)) continue
      entry = i
      if (this.strip.ordinal[i]! >= wanted) break
    }
    if (entry < 0) return
    const isBlank = this.strip.isBlank(entry), entryY = this.strip.y[entry]!
    this.jumpAnchor = { block: this.entryBlock(entry), offset: this.entryOffset(entry), delta: 0 }
    this.restoreAnchor(this.jumpAnchor)
    if (isBlank) {
      // an empty page shares its start with the page after it (it holds no text): the anchor finds that page, so the empty
      // one is shown by its own place in the strip, and not held there by the anchor while the layout goes on
      this.jumpAnchor = null
      this.scrollAlongAxis(Math.round(entryY * this.zoom))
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
    const gap = this.firstGapEntry()
    return gap >= 0 ? this.strip.y[gap]! : null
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
    const y = this.strip.y
    const hereY = y[here]!
    let target = -1
    if (step > 0) {
      for (let i = here; i < this.strip.length; i++) if (y[i]! > hereY + 0.5) { target = i; break }
    } else {
      for (let i = here; i >= 0; i--) if (y[i]! < hereY - 0.5) { target = this.entryAt(y[i]!); break }
    }
    if (target < 0 || this.strip.isGap(target)) return false
    const targetY = y[target]!
    // straight to the row's position (a blank page shares its page's start, so an anchor would land on the page after it)
    this.jumpAnchor = null
    this.scrollAlongAxis(targetY <= this.pageGap && target === 0 ? 0 : Math.round(targetY * this.zoom))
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
        ? { kind: 'run', pages: region.run.pages.length, first: region.run.pages.length > 0 ? region.run.pages.startAt(0) : undefined, next: region.run.next }
        : { kind: 'gap', first: region.gap.first, end: region.gap.end, estimatedPages: this.layout.estimatedPages(region.gap) }),
      measuredPages: runs.reduce((sum, region) => sum + region.run.pages.length, 0),
      pagesWithNotes: runs.reduce((sum, region) => {
        let withNotes = 0
        for (let i = 0; i < region.run.pages.length; i++) if (region.run.pages.notesAt(i).length > 0) withNotes++
        return sum + withNotes
      }, 0),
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
      visiblePages: this.visibleEntries().filter(entry => this.strip.isPage(entry)).map(entry => ({
        ordinal: this.strip.ordinal[entry]! + 1, isExact: this.strip.isExact(entry), start: this.entryStart(entry),
        notes: this.entryPages(entry).notesAt(this.strip.pageIndex[entry]!).length,
      })),
    }
  }

  /** Estimated total pages (exact once everything is measured). */
  totalPages(): number {
    this.rebuildStrip()
    const last = this.strip.length - 1
    if (last < 0) return 0
    const gap = this.strip.gap(last)
    return this.strip.ordinal[last]! + (gap ? this.layout.estimatedPages(gap) : 1)
  }

  /**
   * Checks the pages in the DOM show what was measured: on each, the next page's first character is cut off (past the first
   * column, or below the body). Returns the pages that do not (empty = all consistent). For tests.
   */
  verifyMountedPages(): { block: number; offset: number; problem: string }[] {
    const problems: { block: number; offset: number; problem: string }[] = []
    const range = this.document.createRange()
    for (let entry = 0; entry < this.strip.length; entry++) {
      const run = this.strip.run(entry)
      if (!run) continue
      const pageIndex = this.strip.pageIndex[entry]!
      const element = this.mounted.get(this.pageKey(entry))
      if (!element || element.classList.contains('paged-page-loading')) continue
      const next = pageIndex + 1 < run.pages.length ? run.pages.startAt(pageIndex + 1) : run.next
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
        problems.push({ ...run.pages.startAt(pageIndex), problem: `next page's first character (block ${next.block} offset ${next.offset}) is shown on this page` })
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
    const strip = this.strip
    for (let i = this.entryAt(focusTop - reach); i < strip.length && strip.y[i]! <= focusBottom + reach; i++) {
      const gap = strip.gap(i)
      const y = strip.y[i]!, height = this.entryHeight(i)
      if (!gap || y + height < focusTop || y > focusBottom) continue
      const previous = i > 0 ? strip.run(i - 1) : undefined
      if (previous && previous.next && y >= focusTop - reach) { const run = previous; return Object.assign(() => this.layout.planExtend(run), { label: `gap-extend ${gap.first}` }) }
      const next = i + 1 < strip.length ? strip.run(i + 1) : undefined
      if (next && y + height <= focusBottom + reach) { const run = next; return Object.assign(() => this.layout.planBefore(run), { label: `gap-before ${gap.first}-${gap.end}` }) }
      const fraction = Math.min(1, Math.max(0, (Math.max(focusTop, y) - y) / height))
      const target = this.layout.blockAtFraction(gap, fraction)
      return Object.assign(() => this.layout.planIsland(target), { label: `island ${target}` })
    }
    for (let i = this.entryAt(focusTop - reach); i < strip.length && strip.y[i]! <= focusBottom + reach; i++) {
      const run = strip.run(i)
      if (!run || strip.y[i]! + this.entryHeight(i) < focusTop - reach) continue
      const pageIndex = strip.pageIndex[i]!
      if (pageIndex === run.pages.length - 1 && run.next) return Object.assign(() => this.layout.planExtend(run), { label: `extend ${JSON.stringify(run.next)}` })
      if (pageIndex === 0 && i > 0 && strip.isGap(i - 1)) { const block = this.entryBlock(i); return Object.assign(() => this.layout.planBefore(run), { label: `before ${block}` }) }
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
  private entryWidth(entry: number): number {
    const gap = this.strip.gap(entry)
    if (gap) return this.layout.geometryAt(gap.first).pageWidth
    if (this.strip.isBlank(entry)) return this.layout.geometryAt(this.blankPaper(entry)).pageWidth
    return this.entryPages(entry).geometryAt(this.strip.pageIndex[entry]!).pageWidth
  }

  /**
   * The section of the empty pages before the page starting at (`block`, `offset`): before a section's first page they
   * belong to the section before (its paper, its numbering).
   */
  private blankSectionAt(block: number, offset: number): number {
    const section = sectionIndexAt(this.layout.sections, block)
    this.probeStart.block = block
    this.probeStart.offset = offset
    return this.layout.isSectionFirst(this.probeStart) && section > 0 ? section - 1 : section
  }

  /** The paper of the empty pages before the page starting at (`block`, `offset`): the block whose page geometry they take. */
  private blankPaperAt(block: number, offset: number): number {
    const sections = this.layout.sections
    const section = sectionIndexAt(sections, block)
    return this.blankSectionAt(block, offset) === section ? block : sections[section]!.firstBlockIndex - 1
  }

  /** A blank page's paper: the block whose page geometry it takes (its page's start for the parity blank). */
  private blankPaper(entry: number): number {
    const block = this.entryBlock(entry)
    return this.strip.blankIndex(entry) === STRIP_NONE ? block : this.blankPaperAt(block, this.entryOffset(entry))
  }

  /** The page list of a page or blank entry (a blank's is the run of the page it stands before). */
  private entryPages(entry: number): PagedPageList {
    return (this.strip.regions[this.strip.region[entry]!] as { kind: 'run'; run: PagedRun }).run.pages
  }

  /** The block an entry starts in: a page's (or its blank's) start block, or a gap's first block. */
  private entryBlock(entry: number): number {
    const gap = this.strip.gap(entry)
    return gap ? gap.first : this.entryPages(entry).blockAt(this.strip.pageIndex[entry]!)
  }

  /** The offset an entry starts at in its block (0 for a gap). */
  private entryOffset(entry: number): number {
    return this.strip.isGap(entry) ? 0 : this.entryPages(entry).offsetAt(this.strip.pageIndex[entry]!)
  }

  /** The section of an entry (an empty page before a section's first page: the section before). */
  private entrySection(entry: number): number {
    const block = this.entryBlock(entry)
    if (this.strip.blankIndex(entry) !== STRIP_NONE) return this.blankSectionAt(block, this.entryOffset(entry))
    return sectionIndexAt(this.layout.sections, block)
  }

  /**
   * An entry's extent along the scrolling axis (zoom 1): a page's height, or in a sideways row its width; a gap: its
   * estimated pages with the gaps between them. `sideways` defaults to the arrangement the strip was built for.
   */
  private entryHeight(entry: number, sideways = this.stripIsSideways): number {
    const gap = this.strip.gap(entry)
    if (gap) {
      const pages = this.layout.estimatedPages(gap)
      if (sideways) return pages * (this.entryWidth(entry) + this.pageGap) - this.pageGap
      return pages * (this.layout.geometryAt(gap.first).pageHeight + this.pageGap) - this.pageGap
    }
    if (sideways) return this.entryWidth(entry)
    const pageIndex = this.strip.pageIndex[entry]!
    if (this.strip.blankIndex(entry) !== STRIP_NONE) return this.layout.geometryAt(this.blankPaper(entry)).pageHeight
    return this.entryPages(entry).geometryAt(pageIndex).pageHeight         // a page, or the parity blank before it (its paper)
  }

  /** An entry's left edge in the strip (zoom 1): centred in one column; in rows, from its row (placeEntries' rule). */
  private entryX(entry: number): number {
    const strip = this.strip
    if (this.stripIsSideways) return 0
    const width = this.stripWidth
    if (strip.rowCount === 0) return (width - this.entryWidth(entry)) / 2
    const row = strip.rowOf(entry), first = strip.rowStarts[row]!, end = strip.rowEnd(row)
    if (strip.isGap(first)) return (width - this.entryWidth(first)) / 2
    const gap = this.pageGap
    const lone = this.isLoneRow(first, end, row)
    const full = this.rowWidth(first, end, lone)
    let x = (width - full) / 2
    if (lone) return this.source.isRightToLeft ? x : x + this.entryWidth(first) + gap
    if (this.source.isRightToLeft) {
      let right = x + full
      for (let i = first; i < end; i++) { const w = this.entryWidth(i); if (i === entry) return right - w; right -= w + gap }
    } else {
      for (let i = first; i < end; i++) { if (i === entry) return x; x += this.entryWidth(i) + gap }
    }
    return x
  }

  /** Where an entry is drawn (zoom 1): (x, y) in a column or rows; along a sideways row its place from the row's start. */
  private entryLeft(entry: number): number {
    if (!this.stripIsSideways) return this.entryX(entry)
    const distance = this.strip.y[entry]!
    return this.stripIsRightToLeftHost ? this.stripWidth - distance - this.entryHeight(entry) : distance
  }

  private entryTop(entry: number): number {
    return this.stripIsSideways ? this.pageGap : this.strip.y[entry]!
  }

  /** The width of row [first, end): its entries and the gaps between them; a lone first page keeps its partner's slot. */
  private rowWidth(first: number, end: number, loneSlot: boolean): number {
    let sum = 0
    for (let i = first; i < end; i++) sum += this.entryWidth(i)
    return sum + this.pageGap * (end - first - 1 + (loneSlot ? 1 : 0)) + (loneSlot ? this.entryWidth(first) : 0)
  }

  /** The lone first page of a single-first spread (the other slot stays empty, as a book opened at its first page). */
  private isLoneRow(first: number, end: number, row: number): boolean {
    return this.stripSpread === 'single-first' && row === 0 && end - first === 1 && !this.strip.isGap(first)
  }

  /** Where an entry starts in the document, as a fresh object: a page's (or its blank's) start, or a gap's first block. */
  private entryStart(entry: number): PageStart {
    return this.strip.isGap(entry) ? blockStart(this.entryBlock(entry)) : this.entryPages(entry).startAt(this.strip.pageIndex[entry]!)
  }

  /** True when an entry starts inside a table at a row boundary after its repeated header rows. */
  private entryRepeatsHeader(entry: number): boolean {
    return !this.strip.isGap(entry) && this.entryPages(entry).repeatsHeaderAt(this.strip.pageIndex[entry]!)
  }

  /** The first measured page (not a blank) in the strip, or -1. */
  private firstPageEntry(): number {
    for (let i = 0; i < this.strip.length; i++) if (this.strip.isPage(i)) return i
    return -1
  }

  /** The first gap in the strip, or -1. */
  private firstGapEntry(): number {
    for (let i = 0; i < this.strip.length; i++) if (this.strip.isGap(i)) return i
    return -1
  }

  /**
   * Gives every entry its x (and, where several pages share a row, its y): rows of `pagesPerRow()` pages, each row centred,
   * the first page at the right in a right-to-left document. A gap (pages not laid out yet) is a row of its own. One column
   * keeps the y the sequential build gave. Returns the strip's size.
   */
  private placeEntries(widest: number, columnHeight: number): { width: number; height: number } {
    const gap = this.pageGap
    const strip = this.strip
    this.stripIsSideways = this.isSideways()
    this.stripIsRightToLeftHost = this.isRightToLeftHost()
    this.stripSpread = this.spread
    if (this.stripIsSideways) return this.placeSideways()
    const perRow = this.pagesPerRow()
    if (perRow === 1) return { width: widest + 2 * gap, height: columnHeight }   // x: centred (entryX)
    // rows of pages (a gap flushes the row before it and stands alone): row r is entries [rowStarts[r], rowStarts[r + 1])
    let rowSize = this.spread === 'single-first' ? 1 : perRow   // single-first: page 1 alone, then pairs
    let inRow = 0                                               // entries in the open row (0: none open)
    for (let i = 0; i < strip.length; i++) {
      if (strip.isGap(i)) { strip.addRowStart(i); inRow = 0; rowSize = perRow; continue }
      if (inRow === 0) strip.addRowStart(i)
      inRow++
      if (inRow >= rowSize) { inRow = 0; rowSize = perRow }
    }
    let width = 0
    for (let row = 0; row < strip.rowCount; row++) {
      const first = strip.rowStarts[row]!, end = strip.rowEnd(row)
      width = Math.max(width, this.rowWidth(first, end, this.isLoneRow(first, end, row)))
    }
    width += 2 * gap
    // each row's y; the x of its pages follows from the row (entryX), the first page at the right in a right-to-left document
    let y = gap
    for (let row = 0; row < strip.rowCount; row++) {
      const first = strip.rowStarts[row]!, end = strip.rowEnd(row)
      let height = -Infinity
      for (let i = first; i < end; i++) height = Math.max(height, this.entryHeight(i, false))
      for (let i = first; i < end; i++) strip.y[i] = y
      y += height + gap
    }
    return { width, height: y }
  }

  /**
   * One row, scrolled sideways: along the scrolling axis an entry's `y` is its distance from the start of the row and its
   * height its width (a gap: its estimated pages' widths), so everything that windows by y works unchanged; entryLeft /
   * entryTop are where it is drawn. The row starts at the right in a right-to-left host (where scrollLeft 0 is the right end).
   * Returns the strip's size.
   */
  private placeSideways(): { width: number; height: number } {
    const gap = this.pageGap
    const strip = this.strip
    let tallest = 0, distance = gap
    for (let i = 0; i < strip.length; i++) {
      const entryGap = strip.gap(i)
      tallest = Math.max(tallest, entryGap ? this.layout.geometryAt(entryGap.first).pageHeight : this.entryHeight(i, false))
      strip.y[i] = distance
      distance = distance + this.entryHeight(i, true) + gap
    }
    return { width: distance, height: tallest + 2 * gap }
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
    const strip = this.strip
    const regions = this.layout.regions
    strip.reset(regions)
    const probe = this.probeStart
    let y = this.pageGap, ordinal = 0, width = 0, number = 0
    for (let regionIndex = 0; regionIndex < regions.length; regionIndex++) {
      const region = regions[regionIndex]!
      if (region.kind === 'run') {
        const pages = region.run.pages
        for (let pageIndex = 0; pageIndex < pages.length; pageIndex++) {
          const block = pages.blockAt(pageIndex), offset = pages.offsetAt(pageIndex), geometry = pages.geometryAt(pageIndex)
          probe.block = block
          probe.offset = offset
          const isSectionFirst = this.layout.isSectionFirst(probe)
          const section = sectionIndexAt(sections, block)
          let pageNumber = number + 1
          // empty pages before this one (page breaks in a row): blank paper, numbered like pages; before a section's first
          // page they belong to the section before (its paper, its numbering) - blankSectionAt / blankPaperAt
          const blanksBefore = pages.blanksBeforeAt(pageIndex)
          const blankGeometry = blanksBefore > 0 ? this.layout.geometryAt(this.blankPaperAt(block, offset)) : geometry
          const blankHeight = blankGeometry.pageHeight
          if (blanksBefore > 0) width = Math.max(width, blankGeometry.pageWidth)
          for (let blank = 0; blank < blanksBefore; blank++) {
            strip.add(STRIP_BLANK, y, ordinal, pageNumber, regionIndex, pageIndex, blank)
            y += blankHeight + this.pageGap
            ordinal++
            pageNumber++
          }
          if (isSectionFirst) {
            const setup = sections[section]!
            if (setup.pageNumberStart >= 0) pageNumber = setup.pageNumberStart
            // an odd / even page start that lands on the wrong side: Word prints a blank page first (ECMA-376 17.18.77)
            if ((setup.start === 'OddPage' && pageNumber % 2 === 0) || (setup.start === 'EvenPage' && pageNumber % 2 === 1)) {
              strip.add(STRIP_BLANK, y, ordinal, pageNumber, regionIndex, pageIndex, STRIP_NONE)
              y += geometry.pageHeight + this.pageGap
              ordinal++
              pageNumber++
            }
          }
          strip.add(STRIP_PAGE, y, ordinal, pageNumber, regionIndex, pageIndex, STRIP_NONE)
          y += geometry.pageHeight + this.pageGap
          ordinal++
          number = pageNumber
          width = Math.max(width, geometry.pageWidth)
        }
      } else {
        const pages = this.layout.estimatedPages(region.gap)
        if (pages === 0) continue
        const geometry = this.layout.geometryAt(region.gap.first)
        const height = pages * (geometry.pageHeight + this.pageGap) - this.pageGap
        strip.add(STRIP_GAP, y, ordinal, number + 1, regionIndex, STRIP_NONE, STRIP_NONE)
        y += height + this.pageGap
        ordinal += pages
        // the last restart inside the gap sets where its numbering ends
        let restart = -1
        for (let i = sectionIndexAt(sections, region.gap.first); i < sections.length && sections[i]!.firstBlockIndex < region.gap.end; i++) {
          if (sections[i]!.firstBlockIndex > region.gap.first && sections[i]!.pageNumberStart >= 0 && startsNewPage(sections[i]!)) restart = i
        }
        number = restart < 0 ? number + pages
          : sections[restart]!.pageNumberStart - 1 + Math.max(1, Math.round(this.layout.weight(sections[restart]!.firstBlockIndex, region.gap.end) / this.layout.weightPerPage))
        width = Math.max(width, geometry.pageWidth)
      }
    }
    this.maxPageWidth = width
    const placed = this.placeEntries(width, y)
    this.stripSignature = this.arrangementSignature()           // with the page width just found (wrapped rows are counted with it)
    this.stripWidth = placed.width
    this.stripHeight = placed.height
    this.applyZoom()
    // a wider page found by the layout, or the first page laid out: the fit is made again (after this rebuild, not inside it)
    if (this.fit && this.fittedStripWidth !== this.stripWidth && strip.length > 0) queueMicrotask(() => this.applyFit())
  }

  /** The printed page number of the page holding `block` (estimated inside a gap). */
  private numberAtBlock(block: number): { number: number; isExact: boolean; section: number } {
    this.rebuildStrip()
    const strip = this.strip
    let low = 0, high = strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      // the page where the block starts: a page that starts inside it (offset > 0, or a table page repeating its header rows,
      // whose offset can be 0) holds its continuation, not its start
      const startBlock = this.entryBlock(middle)
      if (startBlock < block || (startBlock === block && this.entryOffset(middle) === 0 && !this.entryRepeatsHeader(middle))) { found = middle; low = middle + 1 } else high = middle - 1
    }
    if (strip.length === 0) return { number: 1, isExact: false, section: 0 }
    const gap = strip.gap(found)
    if (gap) {
      const fraction = this.layout.weight(gap.first, block) / Math.max(1, this.layout.weight(gap.first, gap.end))
      return { number: strip.number[found]! + Math.floor(fraction * this.layout.estimatedPages(gap)), isExact: false, section: this.entrySection(found) }
    }
    return { number: strip.number[found]!, isExact: strip.isExact(found), section: this.entrySection(found) }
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
    const strip = this.strip
    let low = 0, high = strip.length - 1, found = -1
    while (low <= high) {
      const middle = (low + high) >> 1
      const startBlock = this.entryBlock(middle), startOffset = this.entryOffset(middle)
      const isBefore = startBlock < block || (startBlock === block && startOffset <= offset && startOffset < LEAF_OFFSET_BASE)
      if (isBefore) { found = middle; low = middle + 1 } else high = middle - 1
    }
    // the bookmark is inside a gap (not measured) or before any page: the block's page, estimated as before
    if (found < 0 || strip.isGap(found) || this.entryBlock(found) !== block) return this.numberAtBlock(block)
    return { number: strip.number[found]!, isExact: strip.isExact(found), section: this.entrySection(found) }
  }

  /** Pages of section `section` (estimated where it is not measured). */
  private sectionPages(section: number): number {
    let pages = 0
    for (let entry = 0; entry < this.strip.length; entry++) {
      const gap = this.strip.gap(entry)
      if (gap) {
        const sections = this.layout.sections
        const first = Math.max(gap.first, sections[section]!.firstBlockIndex)
        const end = Math.min(gap.end, sections[section + 1]?.firstBlockIndex ?? Number.MAX_SAFE_INTEGER)
        if (end > first) pages += Math.max(1, Math.round(this.layout.weight(first, end) / this.layout.weightPerPage))
      } else if (this.entrySection(entry) === section) pages++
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
    const ys = this.strip.y
    let low = 0, high = this.strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      if (ys[middle]! <= y) { found = middle; low = middle + 1 } else high = middle - 1
    }
    while (found > 0 && ys[found - 1] === ys[found]) found--      // pages of one row share y: the row's first
    return found
  }

  /** The entries in view (their indices). */
  private visibleEntries(): number[] {
    const [top, bottom] = this.viewRange()
    const result: number[] = []
    for (let i = this.entryAt(top); i < this.strip.length && this.strip.y[i]! <= bottom; i++) if (this.strip.y[i]! + this.entryHeight(i) >= top) result.push(i)
    return result
  }

  /** The reading position at the top of the view; `rebuild: false` reads it from the strip as it is (a resize changed what the strip would be). */
  private captureAnchor(rebuild = true): ReadingAnchor | null {
    if (rebuild) this.rebuildStrip()
    if (this.strip.length === 0) return null
    const [top] = this.viewRange()
    const entry = this.entryAt(top)
    const strip = this.strip
    const gap = strip.gap(entry)
    if (!gap) return { block: this.entryBlock(entry), offset: this.entryOffset(entry), delta: strip.isBlank(entry) ? 0 : top - strip.y[entry]! }
    const fraction = Math.min(1, Math.max(0, (top - strip.y[entry]!) / this.entryHeight(entry)))
    return { block: this.layout.blockAtFraction(gap, fraction), offset: 0, delta: 0 }
  }

  /** The strip y (zoom 1) of a reading anchor: binary search by document position. */
  private anchorY(anchor: ReadingAnchor): number {
    if (this.strip.length === 0) return 0
    const strip = this.strip
    let low = 0, high = strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      const startBlock = this.entryBlock(middle)
      const order = startBlock !== anchor.block ? startBlock - anchor.block : this.entryOffset(middle) - anchor.offset
      if (order <= 0) { found = middle; low = middle + 1 } else high = middle - 1
    }
    const y = strip.y[found]!, height = this.entryHeight(found)
    const gap = strip.gap(found)
    if (gap) {
      const block = Math.min(Math.max(anchor.block, gap.first), gap.end)
      const fraction = this.layout.weight(gap.first, block) / Math.max(1, this.layout.weight(gap.first, gap.end))
      return y + Math.min(1, fraction) * height
    }
    const isSame = this.entryBlock(found) === anchor.block && this.entryOffset(found) === anchor.offset
    return y + (isSame ? Math.min(Math.max(0, anchor.delta), height) : 0)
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

  private pageKey(entry: number): string {
    const pages = this.entryPages(entry), pageIndex = this.strip.pageIndex[entry]!
    // mirrored margins: a page whose number changes parity (an estimate made exact) is built again on its other side
    const side = this.layout.sections[this.entrySection(entry)]?.hasMirrorMargins ? `:${this.strip.number[entry]! % 2}` : ''
    return `page:${pages.blockAt(pageIndex)}:${pages.offsetAt(pageIndex)}:${pages.bodyHeightAt(pageIndex)}:${pages.geometryAt(pageIndex).key}${side}`
  }

  /**
   * The page's geometry on its side: with mirrored margins an even page (a left page) has the left and right margins swapped
   * (LibreOffice PageStyleLayout_MIRRORED from w:mirrorMargins, writerfilter PropertyMap.cxx:1919-1921 and 1558-1571), so the
   * text area moves; its width, and so the layout, stay the same.
   */
  private sideGeometry(geometry: PageGeometry, section: number, number: number): PageGeometry {
    if (!this.layout.sections[section]?.hasMirrorMargins || number % 2 !== 0) return geometry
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
    const strip = this.strip
    for (let i = this.entryAt(top - margin); i < strip.length && strip.y[i]! <= bottom + margin; i++) {
      const y = strip.y[i]!, height = this.entryHeight(i)
      if (y + height < top - margin) continue
      const gap = strip.gap(i), isBlank = strip.isBlank(i), blankIndex = this.strip.blankIndex(i)
      const key = gap ? `gap:${this.isSideways() ? 'row:' : ''}${gap.first}:${gap.end}`
        : isBlank ? `blank:${this.entryBlock(i)}:${this.entryOffset(i)}:${blankIndex !== STRIP_NONE ? blankIndex : 'side'}` : this.pageKey(i)
      wanted.add(key)
      let element = this.mounted.get(key)
      if (!element) {
        element = gap ? this.mountGap(gap) : isBlank ? this.mountBlank(i) : this.mountPage(key, i)
        this.mounted.set(key, element)
        this.layer.appendChild(element)
      }
      element.style.top = `${this.entryTop(i)}px`
      const placed = `${this.stripVersion}:${this.stripSignature}`
      if (element.dataset.stripVersion !== placed) { element.dataset.stripY = String(y); element.dataset.stripHeight = String(height); element.dataset.stripVersion = placed }
      element.style.left = `${this.entryLeft(i)}px`
      const number = strip.number[i]!, isExact = strip.isExact(i), section = this.entrySection(i)
      if (gap) {
        if (this.isSideways()) element.style.width = `${height}px`
        else element.style.height = `${height}px`
      }
      else if ((!isBlank || blankIndex !== STRIP_NONE) && element.dataset.number !== String(number) + isExact) {
        element.dataset.number = String(number) + isExact
        this.updateNumber(element, number, isExact, section)
        if (!element.classList.contains('paged-page-loading')) this.fillFields(element, number, isExact, section)
        element.dataset.fields = fieldsVersion
      }
      else if ((!isBlank || blankIndex !== STRIP_NONE) && element.dataset.fields !== fieldsVersion && !element.classList.contains('paged-page-loading')) {
        element.dataset.fields = fieldsVersion
        this.fillFields(element, number, isExact, section)
      }
    }
    // a page drawn before stays while it is within three times the margin: a zoom step that shrinks the view range (zoom
    // in) and grows it back must not take a page out and build it again (a whole page's layout and paint, each step)
    const keep = margin * 3
    for (const [key, element] of this.mounted) {
      if (wanted.has(key)) continue
      const y = Number(element.dataset.stripY), height = Number(element.dataset.stripHeight)
      if (Number.isFinite(y) && y + height >= top - keep && y <= bottom + keep && element.dataset.stripVersion === `${this.stripVersion}:${this.stripSignature}`) continue
      element.remove(); this.mounted.delete(key)
    }
  }


  private mountGap(gap: PagedGap): HTMLElement {
    const geometry = this.layout.geometryAt(gap.first)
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

  private mountPage(key: string, entry: number): HTMLElement {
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
  private buildPage(entry: number, isWanted: () => boolean, onFailed: () => void, isThumbnail: boolean,
                    place?: (element: HTMLElement) => void): HTMLElement & { filled?: Promise<void> } {
    // what the page needs later (it fills when its blocks arrive, after the strip may have been rebuilt): read now
    const run = this.strip.run(entry)!, pageIndex = this.strip.pageIndex[entry]!
    const sectionIndex = this.entrySection(entry), number = this.strip.number[entry]!, isExact = this.strip.isExact(entry)
    const page = { start: run.pages.startAt(pageIndex), geometry: run.pages.geometryAt(pageIndex), bodyHeight: run.pages.bodyHeightAt(pageIndex), notes: run.pages.notesAt(pageIndex) }
    const geometry = this.sideGeometry(page.geometry, sectionIndex, number)
    const section = this.layout.sections[sectionIndex]!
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
    const next = pageIndex + 1 < run.pages.length ? run.pages.startAt(pageIndex + 1) : run.next
    const count = this.layout.blockCount
    const lastNeeded = next === null ? count : next.offset > 0 ? next.block + 1 : next.block
    const first = page.start.block
    // a page that ends where a continuous section starts (the layout started it on the next page: footnotes from before it on
    // this page, pagedLayout.continuousSectionAfterNotes): drawn up to that block, with nothing of the section after it
    const endsAtContinuousSection = next !== null && next.offset === 0 && this.layout.sections.some(section => section.firstBlockIndex === next.block && section.start === 'Continuous')
    const end = endsAtContinuousSection ? next!.block : Math.min(count, Math.max(lastNeeded, first + 1) + 2)
    const fill = () => {
      if (!isWanted()) return
      const items = []
      // a thumbnail is drawn once and kept: no search marks (they change with the query)
      for (let i = first; i < end; i++) items.push({ index: i, html: isThumbnail ? this.cache.peek(i)?.html ?? '' : this.markedHtml(i) })
      buildFlow(body, items, this.layout.sections, page.start, first > 0 ? this.cache.peek(first - 1)?.html : undefined)
      if (page.notes.length > 0) element.appendChild(this.notesArea(page.notes, geometry, page.bodyHeight))
      this.numberFootnotesByPage(element, body, run, pageIndex, sectionIndex)
      this.addHeaderFooter(element, sectionIndex, number, isExact, this.layout.isSectionFirst(page.start), page.geometry)
      this.decorate(element)
      this.fillFields(element, number, isExact, sectionIndex)
      // after the host's decoration and the fields: they can change the text's height
      this.alignVertically(body, geometry, page.bodyHeight, section)
      if (this.levelColumnEnds) this.levelColumns(body)
      this.placeOnPage(element, body, geometry)
      element.classList.remove('paged-page-loading')
      if (!isThumbnail) this.onPageFilled(element)
    }
    // placed in the document before it is filled: the host's decorate (tab stops, equations) measures what is on screen
    place?.(element)
    const noteBlocks = [...new Set(page.notes.map(note => note.block))]
    const from = Math.max(0, first - 1)                                    // with the block before: its space after spaces the first (buildFlow previousHtml)
    const ready = () => this.cache.has(from, end - from) && noteBlocks.every(block => this.cache.has(block, 1)) && (noteBlocks.length === 0 || this.layout.isSeparatorReady())
    const result = element as HTMLElement & { filled?: Promise<void> }
    if (ready()) { fill(); result.filled = Promise.resolve() }
    else {
      result.filled = Promise.all([this.cache.get(from, end - from), ...noteBlocks.map(block => this.cache.get(block, 1)), this.layout.headers.prepare(section), this.layout.prepareSeparator()]).then(fill, error => {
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
    const gap = this.firstGapEntry()
    return gap < 0 ? this.strip.length : this.strip.ordinal[gap]!
  }

  /** Width / height of page `page` (1-based) when it is laid out, else of the first page's paper. */
  pageAspect(page: number): number {
    const entry = this.pageEntry(page)
    const geometry = entry >= 0 && this.strip.isPage(entry) ? this.entryPages(entry).geometryAt(this.strip.pageIndex[entry]!)
      : this.layout.geometryAt(entry >= 0 ? this.entryBlock(entry) : 0)
    return geometry.pageWidth / geometry.pageHeight
  }

  /** The printed number of page `page` (1-based, section restarts and formats applied) when it is laid out. */
  pageLabel(page: number): string | null {
    const entry = this.pageEntry(page)
    if (entry < 0) return null
    return formatPageNumber(this.strip.number[entry]!, this.layout.sections[this.entrySection(entry)]?.pageNumberFormat ?? null)
  }

  /**
   * Draws page `page` (1-based) into `container`, `width` CSS px wide: the page's own drawing, scaled by a transform (nothing
   * is laid out again). Resolves true once its text is in; false when the page is not laid out yet. The container is
   * emptied first. The page's text comes from the bounded block cache (a window is fetched where missing).
   */
  async drawThumbnail(page: number, container: HTMLElement, width: number): Promise<boolean> {
    const entry = this.pageEntry(page)
    if (entry < 0 || this.isDisposed) return false
    const isBlank = this.strip.isBlank(entry)
    const geometry = isBlank ? this.layout.geometryAt(this.blankPaper(entry)) : this.entryPages(entry).geometryAt(this.strip.pageIndex[entry]!)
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
    if (isBlank) { element = this.mountBlank(entry); place(element) }
    else element = this.buildPage(entry, () => !this.isDisposed && frame.isConnected, () => {}, true, place)
    try { await element.filled } catch { return false }                             // logged where it failed
    return !element.classList.contains('paged-page-loading')
  }

  /** The strip entry of page `page` (1-based) when it is laid out (not inside a gap): binary search by ordinal. */
  private pageEntry(page: number): number {
    this.rebuildStrip()
    const ordinal = Math.floor(page) - 1
    let low = 0, high = this.strip.length - 1
    while (low <= high) {
      const middle = (low + high) >> 1
      const entryOrdinal = this.strip.ordinal[middle]!
      if (entryOrdinal === ordinal && !this.strip.isGap(middle)) return middle
      if (entryOrdinal <= ordinal) low = middle + 1; else high = middle - 1
    }
    return -1
  }

  /** A blank page (an odd / even section start): paper only. */
  private mountBlank(entry: number): HTMLElement {
    // read now: the header loads later, after the strip may have been rebuilt
    const sectionIndex = this.entrySection(entry), number = this.strip.number[entry]!, isExact = this.strip.isExact(entry)
    const blankIndex = this.strip.blankIndex(entry), start = this.entryStart(entry)
    const geometry = this.layout.geometryAt(this.blankPaper(entry))
    const element = this.document.createElement('div')
    element.className = 'paged-page paged-page-blank'
    Object.assign(element.style, { left: `${(this.stripWidth - geometry.pageWidth) / 2}px`, width: `${geometry.pageWidth}px`, height: `${geometry.pageHeight}px` })
    if (blankIndex !== STRIP_NONE) {
      // an empty page left by page breaks is an ordinary page in Word (it holds an empty paragraph): its section's header,
      // footer and page number. A blank page an odd / even section start adds stays bare paper (LibreOffice prints none).
      const section = this.layout.sections[sectionIndex]!
      void this.layout.headers.prepare(section).then(() => {
        if (this.isDisposed) return
        this.addHeaderFooter(element, sectionIndex, number, isExact, false, geometry)
        this.decorate(element)
        this.fillFields(element, number, isExact, sectionIndex)
        delete element.dataset.number          // the next render refreshes the number if it changed while the header loaded
      }, error => console.error('PagedView: an empty page\'s header / footer could not be read', { page: start, error }))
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
   * A block with nothing of its own in the text: no text, and no picture or table in the flow - an empty paragraph holding the
   * section's settings (hr.section-break; Word aligns the page without it) or only objects placed on the page (drawn there,
   * placeOnPage).
   */
  private static holdsNothingShown(block: HTMLElement): boolean {
    if ((block.textContent ?? '').trim() !== '') return false
    const inFlow = [...block.querySelectorAll('img, svg, canvas, object, table')].some(element => !element.closest('[style*="--page-top:"]'))
    return !inFlow && (block.querySelector('hr.section-break') !== null || block.querySelector('[style*="--page-top:"]') !== null)
  }

  /**
   * levelColumnEnds: a column is a page of its own - each column of a column wrapper on this page ends where the lowest one
   * does. The means, mildest first: the space between paragraphs grows, word spaces open, the line pitch grows a few percent.
   * - A short column whose own paragraph gaps and line pitch can take what it lacks: they grow, nothing else moves.
   * - Otherwise a line is gained: the column before lends its last line (its own gaps, then its line pitch, grow until that
   *   line moves over), or the word spaces of one paragraph - in this column or one before - open until its text takes one
   *   line more (the least opening that does it, never one that leaves a line's words spread apart). What is still missing goes to the short column's gaps and line pitch.
   * - Before that line is gained, the paragraph that starts the next column, if kept whole, is freed to be cut (the short column fills).
   * Nothing is kept if a line would leave the page or (a line gained) a paragraph's line would come to stand alone.
   */
  private levelColumns(body: HTMLElement, isRetry = false): void {
    if (!body.isConnected) {
      if (!isRetry) this.document.defaultView?.requestAnimationFrame(() => { if (!this.isDisposed) this.levelColumns(body, true) })
      return
    }
    const view = this.document.defaultView
    if (!view) return
    const page = body.getBoundingClientRect()
    const scale = page.width / body.offsetWidth || 1
    const range = this.document.createRange()
    type Line = { column: number; top: number; bottom: number; width: number; node: Node }
    /** The lines on the page, and how many text boxes of the wrapper lie off it (the same after a change, or a line left the page). */
    type Lines = Line[] & { off: number }
    type Property = 'height' | 'columnFill' | 'marginBottom' | 'lineHeight' | 'wordSpacing' | 'breakInside' | 'orphans' | 'widows'
    const MAX_GAP_GROWTH = 0.75, MAX_PITCH_GROWTH = 0.06, WORD_SPACE_STEPS = 5, WORD_SPACE_STEP = 0.03
    const unitOf = (node: Node) => node.parentElement?.closest<HTMLElement>('.paged-paragraph') ?? node.parentElement?.closest<HTMLElement>('.paged-block') ?? null
    const unitsIn = (list: Line[]) => [...new Set(list.map(l => unitOf(l.node)).filter((u): u is HTMLElement => u !== null))]
    const linesOf = (list: Line[], unit: HTMLElement) => list.filter(l => unitOf(l.node) === unit)
    const rowsOf = (list: Line[]) => new Set(list.map(l => Math.round(l.top))).size
    for (const wrapper of body.querySelectorAll<HTMLElement>('.paged-columns')) {
      const count = Number(wrapper.style.columnCount) || 1
      if (count < 2) continue
      // the text lines of this page only (the wrapper's later pages lie far to the side), by column
      const columnWidth = page.width / count
      // columns in reading order: the first is the right one in a right-to-left wrapper
      const isRightToLeft = wrapper.dir === 'rtl'
      const readLines = () => {
        const found: Lines = Object.assign([] as Line[], { off: 0 })
        const walker = this.document.createTreeWalker(wrapper, NodeFilter.SHOW_TEXT)
        for (let text = walker.nextNode(); text; text = walker.nextNode()) {
          if (!(text as Text).data.trim()) continue
          range.selectNodeContents(text)
          for (const r of range.getClientRects()) {
            const centre = (r.left + r.right) / 2
            if (r.height < 2) continue
            if (centre < page.left || centre > page.right || r.bottom > page.bottom + 1) { found.off++; continue }
            const across = Math.min(count - 1, Math.floor((centre - page.left) / columnWidth))
            found.push({ column: isRightToLeft ? count - 1 - across : across, top: r.top, bottom: r.bottom, width: r.width, node: text })
          }
        }
        return found
      }
      const bottomsOf = (list: Line[]) => Array.from({ length: count }, (_, c) => Math.max(-Infinity, ...list.filter(l => l.column === c).map(l => l.bottom)))
      /** How far apart the columns end (the columns that hold text). */
      const spreadOf = (list: Line[]) => {
        const ends = bottomsOf(list).filter(Number.isFinite)
        return ends.length === 0 ? 0 : Math.max(...ends) - Math.min(...ends)
      }
      const totalRows = (list: Line[]) => Array.from({ length: count }, (_, c) => rowsOf(list.filter(l => l.column === c))).reduce((a, b) => a + b, 0)
      /** How many paragraphs cut between two columns have one line alone in one of them. */
      const loneLines = (list: Line[]) => {
        let lone = 0
        for (const unit of unitsIn(list)) {
          const mine = linesOf(list, unit)
          const columns = [...new Set(mine.map(l => l.column))]
          if (columns.length > 1 && columns.some(column => rowsOf(mine.filter(l => l.column === column)) === 1)) lone++
        }
        return lone
      }
      let lines = readLines()
      if (lines.length === 0) continue
      let bottoms = bottomsOf(lines)
      let lowest = Math.max(...bottoms)
      const adopt = (moved: Lines) => { lines = moved; bottoms = bottomsOf(lines); lowest = Math.max(...bottoms) }
      // every style set here, with what it was: taken back if a line left its column (see the end)
      const changed: { element: HTMLElement; property: Property; was: string }[] = []
      const set = (element: HTMLElement, property: Property, value: string) => {
        changed.push({ element, property, was: element.style[property] })
        element.style[property] = value
      }
      const takeBack = (from: number) => {
        for (const change of changed.splice(from).reverse()) change.element.style[change.property] = change.was
      }
      // the line pitch: the usual step from one line's top to the next
      const steps: number[] = []
      for (let c = 0; c < count; c++) {
        const tops = [...new Set(lines.filter(l => l.column === c).map(l => Math.round(l.top)))].sort((a, b) => a - b)
        for (let i = 1; i < tops.length; i++) steps.push(tops[i]! - tops[i - 1]!)
      }
      steps.sort((a, b) => a - b)
      const pitch = (steps[steps.length >> 1] ?? 0) / scale
      if (!(pitch > 0)) continue
      // a balanced wrapper wholly on this page: fixed at its height and filled column after column, so the added space stays
      // in its column (balancing again would move lines)
      if (!wrapper.classList.contains('paged-columns-unbalanced') && wrapper.getClientRects().length === 1) {
        // its exact height (a rounded one can be a fraction short: the last line would start a column too many)
        set(wrapper, 'height', `${wrapper.getBoundingClientRect().height / scale}px`)
        set(wrapper, 'columnFill', 'auto')
      }
      const inColumn = (column: number) => lines.filter(l => l.column === column)
      /** The paragraphs that end in a column above its last line: the space after each can grow. */
      const endsIn = (column: number) => {
        const own = inColumn(column)
        return unitsIn(own).filter(unit => Math.max(...linesOf(own, unit).map(l => l.bottom)) < bottoms[column]! - 1)
      }
      /** The boxes of the paragraphs wholly in a column (their line pitch can grow), and how many lines they hold. */
      const pitchBoxes = (column: number) => {
        const own = inColumn(column)
        const boxes = new Set<HTMLElement>()
        let rows = 0
        for (const unit of unitsIn(own)) {
          if (lines.some(l => l.column !== column && unitOf(l.node) === unit)) continue
          const mine = linesOf(own, unit)
          for (const l of mine) {
            let box = l.node.parentElement
            while (box && box !== unit && view.getComputedStyle(box).display.startsWith('inline')) box = box.parentElement
            if (box) boxes.add(box)
          }
          rows += rowsOf(mine)
        }
        return { boxes, rows }
      }
      /** What a column's own gaps and line pitch can take. */
      const capacity = (column: number) => endsIn(column).length * pitch * MAX_GAP_GROWTH + pitchBoxes(column).rows * pitch * MAX_PITCH_GROWTH
      /** The space after a column's paragraphs grows by `amount` in all (each up to its limit); returns what was added. */
      const growGaps = (column: number, amount: number) => {
        const ends = endsIn(column)
        if (ends.length === 0) return 0
        const each = Math.min(amount / ends.length, pitch * MAX_GAP_GROWTH)
        for (const unit of ends) set(unit, 'marginBottom', `${(parseFloat(view.getComputedStyle(unit).marginBottom) || 0) + each}px`)
        return each * ends.length
      }
      /** A column's lines sit further apart, by `amount` in all (each up to its limit); returns what was added. */
      const growPitch = (column: number, amount: number) => {
        const { boxes, rows } = pitchBoxes(column)
        if (rows === 0) return 0
        const extra = Math.min(amount / rows, pitch * MAX_PITCH_GROWTH)
        for (const box of boxes) {
          const own = parseFloat(view.getComputedStyle(box).lineHeight)
          if (own > 0) set(box, 'lineHeight', `${own + extra}px`)
        }
        return extra * rows
      }
      /** Column `c` gains a line from outside its own gaps (see the method's summary); true when the columns came closer. */
      const gainLine = (c: number, gap: number): boolean => {
        const spread = spreadOf(lines)
        const isBetter = (moved: Lines) => moved.off === lines.off && spreadOf(moved) < spread - pitch * scale * 0.5 && loneLines(moved) <= loneLines(lines)
        // the column before, full to the foot, lends its last line: it opens by what makes both end level
        if (c > 0 && bottoms[c - 1]! > lowest - 2 * scale && gap < pitch * 2.2) {
          const mark = changed.length
          const wanted = Math.max(2, pitch * 2 - gap)
          let added = growGaps(c - 1, wanted)
          if (added < wanted - 1) added += growPitch(c - 1, wanted - added)
          const moved = added >= wanted - 1 ? readLines() : null
          if (moved && isBetter(moved)) { adopt(moved); return true }
          takeBack(mark)
        }
        // word spaces: the least opening, in the paragraph that takes it - first those whose last line is fullest
        const lastLineWidth = (unit: HTMLElement) => {
          const mine = linesOf(lines, unit)
          const last = Math.max(...mine.map(l => l.bottom))
          return mine.filter(l => l.bottom > last - 2).reduce((sum, l) => sum + l.width, 0)
        }
        const candidates = unitsIn(lines.filter(l => l.column <= c)).filter(unit => rowsOf(linesOf(lines, unit)) >= 2)
          .map(unit => ({ unit, width: lastLineWidth(unit) })).sort((a, b) => b.width - a.width).slice(0, 6).map(entry => entry.unit)
        const rows = totalRows(lines)
        // a line left with a few words spread across the column is worse than uneven columns: such an opening is not taken
        const columnOf = (rect: DOMRect) => Math.floor(((rect.left + rect.right) / 2 - page.left) / columnWidth)
        const looseBefore = new Map(candidates.map(unit => [unit, widestWordGap(unit, columnOf)]))
        const isTooLoose = (unit: HTMLElement) => {
          const gap = widestWordGap(unit, columnOf)
          return gap > LOOSE_WORD_GAP && gap > looseBefore.get(unit)! + 0.1
        }
        for (let step = 1; step <= WORD_SPACE_STEPS; step++) {
          for (const unit of candidates) {
            const was = unit.style.wordSpacing
            unit.style.wordSpacing = `${(pitch * WORD_SPACE_STEP * step).toFixed(2)}px`
            const moved = readLines()
            if (totalRows(moved) - rows === 1 && isBetter(moved) && !isTooLoose(unit)) {
              changed.push({ element: unit, property: 'wordSpacing', was })
              adopt(moved)
              return true
            }
            unit.style.wordSpacing = was
          }
        }
        return false
      }
      /**
       * A paragraph kept whole (break-inside: avoid) that starts column c + 1 may be cut with one line alone: column c fills up
       * (level columns come before a line standing alone). Only a paragraph this page holds whole, and only when the columns
       * end closer for it; the text on the page does not change, so the page's start and end stay where the layout put them.
       */
      const freed = new Set<HTMLElement>()
      const freeBesideShort = (c: number): boolean => {
        const next = lines.filter(l => l.column === c + 1)
        if (next.length === 0) return false
        const node = next.reduce((first, l) => (l.top < first.top ? l : first)).node
        let kept: HTMLElement | null = null
        for (let box = node.parentElement; box && box !== wrapper; box = box.parentElement) {
          if (view.getComputedStyle(box).breakInside === 'avoid') { kept = box; break }
        }
        if (!kept || freed.has(kept)) return false
        freed.add(kept)
        // a paragraph the page starts inside has only its tail here: not decided from this page
        if (kept.querySelector('.paged-cut-hidden') || parseFloat(kept.closest<HTMLElement>('.paged-block')?.style.marginTop ?? '') < 0) return false
        const mark = changed.length
        const spread = spreadOf(lines)
        set(kept, 'breakInside', 'auto'); set(kept, 'orphans', '1'); set(kept, 'widows', '1')
        const moved = readLines()
        if (moved.off === lines.off && spreadOf(moved) < spread - pitch * scale * 0.5) { adopt(moved); return true }
        takeBack(mark)
        return false
      }
      // in passes: a line gained in one column can leave another a line short - the next pass levels that one
      for (let pass = 0; pass < 3; pass++) {
        const passMark = pass === 0 ? 0 : changed.length
        const spreadBefore = spreadOf(lines), loneBefore = loneLines(lines), offBefore = lines.off
        for (let c = 0; c < count; c++) {
          if (inColumn(c).length === 0) continue
          let gap = (lowest - bottoms[c]!) / scale - 0.5
          // more than a few lines short: the column ends there (the text's end), left as it is
          if (!(gap > 1) || gap > pitch * 3.5) continue
          // a line or more short, and more than its own gaps and line pitch can take: a line is gained
          if (gap > pitch * 0.8 && gap > capacity(c) && (freeBesideShort(c) || gainLine(c, gap))) gap = (lowest - bottoms[c]!) / scale - 0.5
          if (!(gap > 0.5)) continue
          gap -= growGaps(c, gap)
          if (gap > 0.5) growPitch(c, gap)
        }
        if (changed.length === passMark) break
        // a line may change column (that is how a line is lent); the pass is not kept only when a line left the page, a
        // paragraph's line came to stand alone, or the columns ended further apart
        const settled = readLines()
        if (settled.off !== offBefore || loneLines(settled) > loneBefore || spreadOf(settled) > spreadBefore + 1) { takeBack(passMark); break }
        adopt(settled)
        if (spreadOf(lines) <= 3 * scale) break
      }
      // nothing levelled: the wrapper is left as it was (not fixed at a height its text may yet outgrow)
      if (changed.every(change => change.element === wrapper)) takeBack(0)
    }
  }

  /**
   * A section aligned to the centre or the bottom of the page (w:vAlign, ECMA-376 17.6.23): the page's text moves down by the
   * room left under it (half of it to centre), as Word prints it (test-data/paged-sides/vertical-alignment-v2.docx, Word's PDF).
   * The text's height is what the page's first column holds; a full page keeps its place. Justified shares the room out between
   * the page's paragraphs.
   */
  private alignVertically(body: HTMLElement, geometry: PageGeometry, bodyHeight: number, section: PagedSection, isRetry = false): void {
    const alignment = section.verticalAlignment
    if (alignment !== 'Center' && alignment !== 'Bottom' && alignment !== 'Justified') return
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
      if (PagedView.holdsNothingShown(block)) continue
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
    if (alignment === 'Justified') {
      // the room is shared out between the page's paragraphs: the first stays at the top, the last ends at the bottom margin,
      // the lines inside a paragraph keep their spacing (Word's PDF of vertical-justified-v1.docx: four paragraphs at 72.1 /
      // 279.8 / 487.6 / 695.3 pt, equal gaps; one paragraph stays at the top). Moved, not laid out again.
      // a page with text columns: not spread (no Word fact for it yet)
      if ([...body.querySelectorAll<HTMLElement>(':scope > .paged-columns')].some(columns => { const rect = columns.getBoundingClientRect(); return rect.height > 0 && rect.left < bodyRect.left + geometry.bodyWidth * scale && rect.right > bodyRect.left })) return
      const shown = [...body.querySelectorAll<HTMLElement>(':scope > .paged-block')].filter(block => {
        if (PagedView.holdsNothingShown(block)) return false
        const rect = block.getBoundingClientRect()
        return rect.height > 0 && rect.left < bodyRect.left + geometry.bodyWidth * scale && rect.right > bodyRect.left && rect.bottom > bodyRect.top
      })
      if (shown.length < 2) return
      const gap = room / (shown.length - 1)
      shown.forEach((block, i) => { if (i > 0) Object.assign(block.style, { position: 'relative', top: `${gap * i}px` }) })
      return
    }
    body.style.top = `${geometry.bodyTop + (alignment === 'Center' ? room / 2 : room)}px`
  }

  /**
   * The section's page border, behind the text, as Word draws it (Word's PDF of test-data/paged-borders/page-borders-v1.docx):
   * from the page edge a line's outer edge is its distance from the edge; from the text its inner edge is its distance outside
   * the text (the margins); a double line of width w is drawn three times as wide (two lines of w with a gap of w).
   */
  private addPageBorder(element: HTMLElement, section: PagedSection, geometry: PageGeometry, isSectionFirst: boolean): void {
    const borders = section.pageBorders
    if (!borders) return
    // w:display: on every page of the section, its first page only, or all but its first
    if ((borders.display === 'FirstPage' && !isSectionFirst) || (borders.display === 'NotFirstPage' && isSectionFirst)) return
    const px = (points: number) => points * 4 / 3
    const sides = { top: borders.top, left: borders.left, bottom: borders.bottom, right: borders.right }
    const width = (side?: PagedBorderSide | null) => side ? px(side.widthEighths / 8) * (side.style === 'double' ? 3 : 1) : 0
    const box = this.document.createElement('div')
    box.className = 'paged-page-border'
    const style: Record<string, string> = { position: 'absolute', boxSizing: 'border-box', pointerEvents: 'none' }
    // the box's outer edges: from the page edge at each side's distance; from the text, the margin less distance and width
    const edge = (name: 'top' | 'left' | 'bottom' | 'right', textEdge: number) => {
      const side = sides[name]
      const distance = side ? px(side.spacePoints) : 0
      return borders.isFromPageEdge ? distance : Math.max(0, textEdge - distance - width(side))
    }
    style.left = `${edge('left', geometry.bodyLeft)}px`
    style.top = `${edge('top', geometry.bodyTop)}px`
    style.right = `${edge('right', geometry.pageWidth - geometry.bodyLeft - geometry.bodyWidth)}px`
    style.bottom = `${edge('bottom', geometry.pageHeight - geometry.bodyTop - geometry.bodyHeight)}px`
    for (const name of ['top', 'left', 'bottom', 'right'] as const) {
      const side = sides[name]
      if (!side || side.widthEighths <= 0) continue
      const line = side.style === 'double' ? 'double' : side.style === 'dotted' ? 'dotted' : side.style.startsWith('dash') ? 'dashed' : 'solid'
      style[`border${name[0]!.toUpperCase()}${name.slice(1)}`] = `${width(side)}px ${line} ${side.color ? '#' + side.color : 'currentColor'}`
    }
    Object.assign(box.style, style)
    element.prepend(box)
  }

  /**
   * `isFirst`: the page begins its section (an empty page from page breaks never does); `paper`: the page's geometry (an
   * empty page's: its section's paper), before the mirrored-margins side is applied.
   */
  /** The page's header and footer: the section's story for the page's kind (first / even / default), page fields filled. */
  private addHeaderFooter(element: HTMLElement, sectionIndex: number, number: number, isExact: boolean, isFirst: boolean, paper: PageGeometry): void {
    const section = this.layout.sections[sectionIndex]!
    const kind: PageKind = isFirst && section.hasTitlePage ? 'first' : number % 2 === 0 && section.hasEvenAndOddHeaders ? 'even' : 'default'
    const stories = this.layout.headers.stories(section, kind)
    const placement = this.layout.headers.placement(section)
    const geometry = this.sideGeometry(paper, sectionIndex, number)
    this.addPageBorder(element, section, geometry, isFirst)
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
      const marker = this.document.createElement('div')
      marker.className = 'paged-page-number'
      // the footer spot by default; the host's CSS may move it to the header (--paged-number-header-top) and to either
      // edge of the text (--paged-number-left / --paged-number-right, the body's insets), by data-parity
      const bodyBottom = geometry.bodyTop + geometry.bodyHeight
      const footerTop = bodyBottom + (geometry.pageHeight - bodyBottom) / 2 // the middle of the bottom margin
      marker.style.top = `var(--paged-number-top, ${footerTop}px)`
      marker.style.setProperty('--paged-number-footer-top', `${footerTop}px`)
      marker.style.setProperty('--paged-number-header-top', `${geometry.bodyTop / 2}px`)
      marker.style.setProperty('--paged-number-left', `${geometry.bodyLeft}px`)
      marker.style.setProperty('--paged-number-right', `${geometry.pageWidth - geometry.bodyLeft - geometry.bodyWidth}px`)
      element.appendChild(marker)
      this.updateNumber(element, number, isExact, sectionIndex)
    }
  }

  /** Fills the page fields of a page (body, notes, header, footer) from the page index (PAGINATION-CONTRACT.md §5). */
  private fillFields(element: HTMLElement, number: number, isExact: boolean, sectionIndex: number): void {
    const entry = { number, isExact, section: sectionIndex }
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
  private notesArea(notes: readonly PagedPageNote[], geometry: { bodyLeft: number; bodyTop: number; bodyWidth: number; bodyHeight: number; pageHeight: number },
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
    separator.style.height = `${this.layout.separatorHeight(geometry.bodyWidth)}px`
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
  private numberFootnotesByPage(element: HTMLElement, body: HTMLElement, run: PagedRun, pageIndex: number, section: number): void {
    const rule = this.layout.sections[section]?.pageFootnotes
    if (!rule) return
    const pages = run.pages
    const nextCarry = (k: number) => k + 1 < pages.length ? pages.carryAt(k + 1) : run.next?.carry
    const key = (note: { block: number; ordinal: number }) => `${note.block}:${note.ordinal}`
    const isAutoNumbered = (note: { block: number; ordinal: number }) =>
      (this.cache.peek(note.block)?.notes?.filter(n => n.kind === 'footnote')[note.ordinal]?.number ?? 1) > 0
    // the footnotes whose reference is on page k, in order (shown there, then carried whole to the next page)
    const referencedOn = (k: number): string[] => {
      const carriedIn = new Set((pages.carryAt(k) ?? []).map(key))
      const notes = [...pages.notesAt(k), ...(nextCarry(k) ?? [])].filter(note => !carriedIn.has(key(note)) && isAutoNumbered(note)).map(key)
      return [...new Set(notes)]
    }
    const labels = new Map<string, string>()
    referencedOn(pageIndex).forEach((note, i) => labels.set(note, formatPageNumber(rule.start + i, rule.format)))
    // continued notes: the page holding the reference (a note can run over several pages)
    for (const carried of pages.carryAt(pageIndex) ?? []) {
      for (let k = pageIndex - 1; k >= 0; k--) {
        const position = referencedOn(k).indexOf(key(carried))
        if (position >= 0) { labels.set(key(carried), formatPageNumber(rule.start + position, rule.format)); break }
        if (!(pages.carryAt(k) ?? []).some(c => key(c) === key(carried))) break      // not here, not carried in: lost
      }
    }
    const carriedIn = new Set((pages.carryAt(pageIndex) ?? []).map(key))
    for (const note of pages.notesAt(pageIndex)) {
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
    for (const note of nextCarry(pageIndex) ?? []) {
      const label = labels.get(key(note))
      if (label === undefined || carriedIn.has(key(note))) continue
      const reference = body.querySelector(`.paged-block[data-block="${note.block}"]`)
        ?.querySelectorAll('.note-reference[data-note-kind="footnote"]:not(.paged-repeated-header *)')[note.ordinal]
      if (reference && (reference.textContent ?? '').trim() !== '') reference.textContent = label
    }
  }

  private readonly markerNumberFormat: string | null

  private updateNumber(element: HTMLElement, number: number, isExact: boolean, sectionIndex: number): void {
    const section = this.layout.sections[sectionIndex]
    const text = formatPageNumber(number, this.markerNumberFormat ?? section?.pageNumberFormat ?? null)
    // the number in its own bidi isolate (FSI…PDI), so a Hebrew number's geresh and the ≈ do not reorder around it
    const label = isExact ? text : `≈⁨${text}⁩`
    const marker = element.querySelector<HTMLElement>('.paged-page-number')
    if (marker && marker.textContent !== label) marker.textContent = label
    const parity = number % 2 === 0 ? 'even' : 'odd'
    if (marker && marker.dataset.parity !== parity) marker.dataset.parity = parity
  }
}
