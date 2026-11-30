import type { PagedDocumentSource } from './pagedDocumentSource'
import { PagedBlockCache } from './pagedBlockCache'
import { PagedMeasurer, textNodes } from './pagedMeasurer'
import { FOOTNOTE_SEPARATOR_HEIGHT, PagedLayout, type PagedChange, type PagedGap, type PagedRun } from './pagedLayout'
import { buildFlow, compareStarts, LEAF_OFFSET_BASE, PAGED_FLOW_CSS, type PageStart } from './pagedFlow'

export interface PagedViewOptions {
  /** Initial zoom (1 = 96 dpi). */
  zoom?: number
  /** Space between pages and around the strip (CSS px at zoom 1). */
  pageGap?: number
  /** Pages measured beyond the viewport, above and below. */
  lookaheadPages?: number
}

/** A row of the page strip: a measured page, or a gap of estimated pages. */
interface StripEntry {
  y: number
  height: number
  /** Pages above this entry (estimated where a gap is above). */
  ordinal: number
  isExact: boolean
  /** Where the entry starts in the document: a page's start, or a gap's first block. */
  start: PageStart
  run?: PagedRun
  pageIndex?: number
  gap?: PagedGap
}

/** A reading position: a page start plus a distance below it, or a block inside a gap. */
interface ReadingAnchor { block: number; offset: number; delta: number }

const VIEW_CSS = `
.paged-view { position: relative; }
.paged-view-layer { position: absolute; top: 0; left: 0; transform-origin: 0 0; }
.paged-page { position: absolute; background: var(--paged-page-background, #fff); color: var(--paged-page-color, #000);
  box-shadow: 0 1px 3px rgba(0,0,0,.25); overflow: hidden; }
.paged-page-body { position: absolute; overflow-x: visible; overflow-y: clip; column-fill: auto; direction: ltr; }
.paged-page-notes { position: absolute; overflow: clip; }
.paged-notes-separator { height: ${FOOTNOTE_SEPARATOR_HEIGHT}px; position: relative; }
.paged-notes-separator::after { content: ''; position: absolute; top: 60%; inset-inline-start: 0; width: 144px; border-top: 1px solid currentColor; }
.paged-note { display: flow-root; }
.paged-page-number { position: absolute; left: 0; right: 0; text-align: center; font: 11px/1 sans-serif; opacity: .6; }
.paged-page-loading .paged-page-body { opacity: .35; }
.paged-gap { position: absolute; }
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
  private readonly onScroll = () => this.schedule()
  private readonly onInput = () => { this.jumpAnchor = null }
  private readonly resizeObserver: ResizeObserver
  private resolveReady: () => void = () => {}
  /** Resolves when the first pages are shown (the index may still be building behind them). */
  readonly ready: Promise<void>
  /** The last error a measuring task or a block fetch hit (the view goes on; the next scroll retries). */
  lastError: unknown = null

  constructor(private readonly host: HTMLElement, private readonly source: PagedDocumentSource, options: PagedViewOptions = {}) {
    this.zoom = options.zoom ?? 1
    this.pageGap = options.pageGap ?? 16
    this.lookaheadPages = options.lookaheadPages ?? 2
    if (getComputedStyle(host).overflowY === 'visible') host.style.overflowY = 'auto'
    this.root = document.createElement('div')
    this.root.className = 'paged-view'
    const style = document.createElement('style')
    style.textContent = source.stylesheet + '\n' + PAGED_FLOW_CSS + VIEW_CSS
    this.sizer = document.createElement('div')
    this.layer = document.createElement('div')
    this.layer.className = 'paged-view-layer'
    this.root.append(style, this.sizer, this.layer)
    host.appendChild(this.root)
    this.cache = new PagedBlockCache(source)
    this.measurer = new PagedMeasurer(this.root)
    this.layout = new PagedLayout(source, this.cache, this.measurer)
    host.addEventListener('scroll', this.onScroll, { passive: true })
    for (const type of ['wheel', 'pointerdown', 'keydown', 'touchstart']) host.addEventListener(type, this.onInput, { passive: true })
    this.resizeObserver = new ResizeObserver(() => this.schedule())
    this.resizeObserver.observe(host)
    this.ready = new Promise(resolve => { this.resolveReady = resolve })
    void document.fonts.ready.then(() => this.pump())
  }

  dispose(): void {
    this.isDisposed = true
    this.host.removeEventListener('scroll', this.onScroll)
    for (const type of ['wheel', 'pointerdown', 'keydown', 'touchstart']) this.host.removeEventListener(type, this.onInput)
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
    this.host.scrollLeft = Math.max(0, (this.host.scrollWidth - this.host.clientWidth) / 2)
    this.render()
  }

  getZoom(): number { return this.zoom }

  /** Shows block `block` at the top, measuring around it. */
  async jumpToBlock(block: number): Promise<void> {
    this.jumpAnchor = { block, offset: 0, delta: 0 }
    this.restoreAnchor(this.jumpAnchor)
    this.isStalled = false
    await this.pump()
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
        ordinal: entry.ordinal + 1, isExact: entry.isExact, start: entry.start, notes: entry.run!.pages[entry.pageIndex!].notes.length,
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
    const range = document.createRange()
    for (const entry of this.strip) {
      if (!entry.run) continue
      const page = entry.run.pages[entry.pageIndex!]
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
          if (/[\s\p{M}]/u.test(run.node.data[i])) continue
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

  private schedule(): void {
    if (this.frameRequested || this.isDisposed) return
    this.frameRequested = true
    requestAnimationFrame(() => {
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
        if (!task) {
          this.jumpAnchor = null
          this.render()
          this.resolveReady()
          if (this.source.isIndexComplete()) break
          // an on-demand index still building: extend it (positions only - nothing is read for display), so the estimate
          // of pages below, the scrollbar and the restart points grow to the whole document
          try { await this.source.scan(20000) } catch (error) { this.lastError = error; break }
          if (this.isDisposed) return
          this.apply(() => { this.layout.refreshBlockCount(); return true })
          continue
        }
        let change: PagedChange | null = null
        try { change = await task() } catch (error) { this.lastError = error }
        if (this.isDisposed) return
        // a task that changes nothing stalls the loop until the reader scrolls (never spin on the same task)
        if (!change || !this.apply(change)) this.isStalled = true
        await new Promise(resolve => requestAnimationFrame(resolve))
      }
    } finally {
      this.isPumping = false
    }
  }

  /** Applies a measured change in one synchronous step, keeping what the reader sees in place. */
  private apply(change: PagedChange): boolean {
    const anchor = this.jumpAnchor ?? this.captureAnchor()
    const changed = change()
    if (changed) { this.restoreAnchor(anchor); this.render() }
    return changed
  }

  /** What to measure next: a seam between runs, a gap in view, a run's end or start near the view - nearest first. */
  private nextTask(): ((() => Promise<PagedChange | null>) & { label?: string }) | null {
    const task = this.findTask()
    return task
  }

  private findTask(): ((() => Promise<PagedChange | null>) & { label?: string }) | null {
    // two runs that touch with no gap between them must meet, else the text between the first's end and the second's start
    // would be missing: the first is measured on until a page start is the same in both
    const regions = this.layout.regions
    for (let i = 0; i + 1 < regions.length; i++) {
      const region = regions[i], following = regions[i + 1]
      if (region.kind === 'run' && following.kind === 'run' && region.run.next) { const run = region.run; return Object.assign(() => this.layout.planExtend(run), { label: 'seam' }) }
    }
    const [top, bottom] = this.viewRange()
    const focusTop = this.jumpAnchor ? this.anchorY(this.jumpAnchor) : top
    const focusBottom = focusTop + (bottom - top)
    const reach = this.lookaheadPages * 1100
    for (let i = this.entryAt(focusTop - reach); i < this.strip.length && this.strip[i].y <= focusBottom + reach; i++) {
      const entry = this.strip[i]
      if (!entry.gap || entry.y + entry.height < focusTop || entry.y > focusBottom) continue
      const previous = this.strip[i - 1]
      if (previous?.run && previous.run.next && entry.y >= focusTop - reach) { const run = previous.run; return Object.assign(() => this.layout.planExtend(run), { label: `gap-extend ${entry.gap.first}` }) }
      const next = this.strip[i + 1]
      if (next?.run && entry.y + entry.height <= focusBottom + reach) { const run = next.run; return Object.assign(() => this.layout.planBefore(run), { label: `gap-before ${entry.gap.first}-${entry.gap.end}` }) }
      const fraction = Math.min(1, Math.max(0, (Math.max(focusTop, entry.y) - entry.y) / entry.height))
      const target = this.layout.blockAtFraction(entry.gap, fraction)
      return Object.assign(() => this.layout.planIsland(target), { label: `island ${target}` })
    }
    for (let i = this.entryAt(focusTop - reach); i < this.strip.length && this.strip[i].y <= focusBottom + reach; i++) {
      const entry = this.strip[i]
      if (!entry.run || entry.y + entry.height < focusTop - reach) continue
      if (entry.pageIndex === entry.run.pages.length - 1 && entry.run.next) { const run = entry.run; return Object.assign(() => this.layout.planExtend(run), { label: `extend ${JSON.stringify(run.next)}` }) }
      if (entry.pageIndex === 0 && this.strip[i - 1]?.gap) { const run = entry.run; return Object.assign(() => this.layout.planBefore(run), { label: `before ${entry.start.block}` }) }
    }
    return null
  }

  // ── the strip: entries with their y (zoom 1); rebuilt only when the layout changed ─────────────────────────

  private rebuildStrip(): void {
    this.layout.refreshBlockCount()
    if (this.stripVersion === this.layout.version) return
    this.stripVersion = this.layout.version
    const entries: StripEntry[] = []
    let y = this.pageGap, ordinal = 0, isExact = true, width = 0
    for (const region of this.layout.regions) {
      if (region.kind === 'run') {
        region.run.pages.forEach((page, pageIndex) => {
          entries.push({ y, height: page.geometry.pageHeight, ordinal, isExact, start: page.start, run: region.run, pageIndex })
          y += page.geometry.pageHeight + this.pageGap
          ordinal++
          width = Math.max(width, page.geometry.pageWidth)
        })
      } else {
        const pages = this.layout.estimatedPages(region.gap)
        if (pages === 0) continue
        const geometry = this.layout.geometryAt(region.gap.first)
        const height = pages * (geometry.pageHeight + this.pageGap) - this.pageGap
        entries.push({ y, height, ordinal, isExact, start: { block: region.gap.first, offset: 0, y0: 0 }, gap: region.gap })
        y += height + this.pageGap
        ordinal += pages
        isExact = false
        width = Math.max(width, geometry.pageWidth)
      }
    }
    this.strip = entries
    this.stripWidth = width + 2 * this.pageGap
    this.stripHeight = y
    this.applyZoom()
  }

  private applyZoom(): void {
    this.sizer.style.height = `${Math.ceil(this.stripHeight * this.zoom)}px`
    this.sizer.style.width = `${Math.ceil(this.stripWidth * this.zoom)}px`
    this.layer.style.transform = `scale(${this.zoom})`
  }

  private viewRange(): [number, number] {
    const top = this.host.scrollTop / this.zoom
    return [top, top + this.host.clientHeight / this.zoom]
  }

  /** The last entry starting at or above `y`. */
  private entryAt(y: number): number {
    let low = 0, high = this.strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      if (this.strip[middle].y <= y) { found = middle; low = middle + 1 } else high = middle - 1
    }
    return found
  }

  private visibleEntries(): StripEntry[] {
    const [top, bottom] = this.viewRange()
    const result: StripEntry[] = []
    for (let i = this.entryAt(top); i < this.strip.length && this.strip[i].y <= bottom; i++) if (this.strip[i].y + this.strip[i].height >= top) result.push(this.strip[i])
    return result
  }

  private captureAnchor(): ReadingAnchor | null {
    this.rebuildStrip()
    if (this.strip.length === 0) return null
    const [top] = this.viewRange()
    const entry = this.strip[this.entryAt(top)]
    if (entry.run) return { block: entry.start.block, offset: entry.start.offset, delta: top - entry.y }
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
      if (compareStarts(this.strip[middle].start, position) <= 0) { found = middle; low = middle + 1 } else high = middle - 1
    }
    const entry = this.strip[found]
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
    this.host.scrollTop = Math.round(this.anchorY(anchor) * this.zoom)
  }

  // ── rendering: only the pages near the viewport are in the DOM ─────────────────────────────────────────────

  private pageKey(entry: StripEntry): string {
    const page = entry.run!.pages[entry.pageIndex!]
    return `page:${page.start.block}:${page.start.offset}:${page.bodyHeight}:${page.geometry.key}`
  }

  private render(): void {
    if (this.isDisposed) return
    this.rebuildStrip()
    this.layer.style.left = `${Math.max(0, (this.host.clientWidth - this.stripWidth * this.zoom) / 2)}px`
    const [top, bottom] = this.viewRange()
    const margin = (bottom - top) * 0.5
    const wanted = new Set<string>()
    for (let i = this.entryAt(top - margin); i < this.strip.length && this.strip[i].y <= bottom + margin; i++) {
      const entry = this.strip[i]
      if (entry.y + entry.height < top - margin) continue
      const key = entry.gap ? `gap:${entry.gap.first}:${entry.gap.end}` : this.pageKey(entry)
      wanted.add(key)
      let element = this.mounted.get(key)
      if (!element) {
        element = entry.gap ? this.mountGap(entry) : this.mountPage(key, entry)
        this.mounted.set(key, element)
        this.layer.appendChild(element)
      }
      element.style.top = `${entry.y}px`
      if (entry.gap) element.style.height = `${entry.height}px`
      else this.updateNumber(element, entry)
    }
    for (const [key, element] of this.mounted) if (!wanted.has(key)) { element.remove(); this.mounted.delete(key) }
  }

  private mountGap(entry: StripEntry): HTMLElement {
    const geometry = this.layout.geometryAt(entry.gap!.first)
    const element = document.createElement('div')
    element.className = 'paged-gap'
    Object.assign(element.style, {
      width: `${geometry.pageWidth}px`, left: `${(this.stripWidth - geometry.pageWidth) / 2}px`,
      backgroundImage: `linear-gradient(to bottom, var(--paged-page-background, #fff) ${geometry.pageHeight}px, transparent ${geometry.pageHeight}px)`,
      backgroundSize: `100% ${geometry.pageHeight + this.pageGap}px`, opacity: '0.5',
    })
    return element
  }

  private mountPage(key: string, entry: StripEntry): HTMLElement {
    const run = entry.run!
    const page = run.pages[entry.pageIndex!]
    const geometry = page.geometry
    const element = document.createElement('div')
    element.className = 'paged-page paged-page-loading'
    Object.assign(element.style, { left: `${(this.stripWidth - geometry.pageWidth) / 2}px`, width: `${geometry.pageWidth}px`, height: `${geometry.pageHeight}px` })
    const body = document.createElement('div')
    body.className = 'paged-page-body'
    Object.assign(body.style, {
      left: `${geometry.bodyLeft}px`, top: `${geometry.bodyTop}px`, width: `${geometry.bodyWidth}px`, height: `${page.bodyHeight}px`,
      // the next page's column sits far off the page (the page box hides it); vertically the body is cut where the page
      // ends, sideways content wider than the text (a wide table) runs into the margin as in Word
      columnWidth: `${geometry.bodyWidth}px`, columnGap: `${Math.ceil(geometry.pageWidth * 2)}px`,
    })
    const number = document.createElement('div')
    number.className = 'paged-page-number'
    number.style.top = `${geometry.pageHeight - Math.min(geometry.pageHeight - geometry.bodyTop - geometry.bodyHeight, 48) / 2 - 6}px`
    element.append(body, number)
    element.dataset.block = String(page.start.block)
    element.dataset.offset = String(page.start.offset)

    // the blocks from the page's start to the next page's start, plus two (keep-with-next and widows look ahead)
    const next = run.pages[entry.pageIndex! + 1]?.start ?? run.next
    const count = this.layout.blockCount
    const lastNeeded = next === null ? count : next.offset > 0 ? next.block + 1 : next.block
    const first = page.start.block
    const end = Math.min(count, Math.max(lastNeeded, first + 1) + 2)
    const fill = () => {
      if (this.mounted.get(key) !== element) return
      const items = []
      for (let i = first; i < end; i++) items.push({ index: i, html: this.cache.peek(i)?.html ?? '' })
      buildFlow(body, items, this.layout.sections, page.start)
      if (page.notes.length > 0) element.appendChild(this.notesArea(page.notes, geometry, page.bodyHeight))
      element.classList.remove('paged-page-loading')
    }
    this.mounted.set(key, element)                                                // before filling: fill checks it is still mounted
    const noteBlocks = [...new Set(page.notes.map(note => note.block))]
    if (this.cache.has(first, end - first) && noteBlocks.every(block => this.cache.has(block, 1))) fill()
    else {
      Promise.all([this.cache.get(first, end - first), ...noteBlocks.map(block => this.cache.get(block, 1))]).then(fill, error => {
        this.lastError = error
        if (this.mounted.get(key) === element) { element.remove(); this.mounted.delete(key) }    // mounted again (retried) on the next render
      })
    }
    return element
  }

  /** A page's footnotes at the foot of its body: Word's separator, then each note in reference order. */
  private notesArea(notes: { block: number; ordinal: number }[], geometry: { bodyLeft: number; bodyTop: number; bodyWidth: number; bodyHeight: number; pageHeight: number },
                    textHeight: number): HTMLElement {
    const area = document.createElement('div')
    area.className = 'paged-page-notes'
    area.dir = this.source.isRightToLeft ? 'rtl' : 'ltr'
    Object.assign(area.style, {
      left: `${geometry.bodyLeft}px`, width: `${geometry.bodyWidth}px`,
      bottom: `${geometry.pageHeight - geometry.bodyTop - geometry.bodyHeight}px`, maxHeight: `${Math.max(0, geometry.bodyHeight - textHeight)}px`,
    })
    const separator = document.createElement('div')
    separator.className = 'paged-notes-separator'
    area.appendChild(separator)
    for (const note of notes) {
      const body = this.cache.peek(note.block)?.notes?.filter(n => n.kind === 'footnote')[note.ordinal]
      if (!body) continue
      const element = document.createElement('div')
      element.className = 'paged-note word-document'
      element.innerHTML = body.html
      area.appendChild(element)
    }
    return area
  }

  private updateNumber(element: HTMLElement, entry: StripEntry): void {
    const label = entry.isExact ? String(entry.ordinal + 1) : `≈${entry.ordinal + 1}`
    const number = element.querySelector('.paged-page-number')
    if (number && number.textContent !== label) number.textContent = label
  }
}
