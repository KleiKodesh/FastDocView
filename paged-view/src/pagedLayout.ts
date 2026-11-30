import type { PagedDocumentSource } from './pagedDocumentSource'
import { DEFAULT_SECTION, pageGeometry, sectionIndexAt, startsNewPage, type PageGeometry } from './pagedGeometry'
import { blockStart, compareStarts, sameStart, type PageStart } from './pagedFlow'
import type { PagedBlockCache } from './pagedBlockCache'
import type { MeasuredNoteReference, MeasuredPass, PagedMeasurer } from './pagedMeasurer'

/** A footnote shown on a page: the block holding its reference and which footnote of that block it is. */
export interface PagedPageNote {
  block: number
  ordinal: number
}

/** One measured page. */
export interface PagedPage {
  start: PageStart
  geometry: PageGeometry
  /** The text's height on this page: the page body less its footnotes (CSS px). */
  bodyHeight: number
  /** The footnotes at the page's foot, in reference order. */
  notes: PagedPageNote[]
}

/**
 * Consecutive measured pages. `next` is where the page after the last one starts (measuring continues there); null = the
 * document's end (the index was complete and every block was measured). A run that starts at block 0 is numbered exactly;
 * any other run started at a restart point (a forced page start, a saved page break, or a plain block boundary near where
 * the reader jumped) and is joined to the run after it where their page starts meet (docs/paged-view/PAGED-VIEW-DESIGN.md §2.5).
 */
export interface PagedRun {
  pages: PagedPage[]
  next: PageStart | null
}

/** A stretch of blocks [first, end) not measured yet, shown as estimated pages. */
export interface PagedGap {
  first: number
  end: number
}

export type PagedRegion = { kind: 'run'; run: PagedRun } | { kind: 'gap'; gap: PagedGap }

/** A measured change, applied later in one synchronous step (the viewer keeps the reading position around it). */
export type PagedChange = () => boolean

/** Pages measured per pass: a pass is a few ms, so the view never waits long. */
const PAGES_PER_PASS = 6
const MAX_BLOCKS_PER_PASS = 400
/** A restart point further than this (estimated pages) before the target is not used: the target block is. */
const MAX_RESTART_DISTANCE_PAGES = 6
/** A block's weight on top of its text length: an empty paragraph still takes a line. */
const BLOCK_WEIGHT_OVERHEAD = 40
/** The footnote separator's height (CSS px): Word's separator paragraph, a line in the default size (ftnfrm.cxx:258-272). */
export const FOOTNOTE_SEPARATOR_HEIGHT = 18
/** Footnote layout passes per page before the best consistent one is taken. */
const MAX_FOOTNOTE_PASSES = 6

/**
 * The page index of a paged view: measured runs and unmeasured gaps, in block order, covering the document. Only what is
 * near the viewport is ever measured; nothing walks the whole document. The layout holds positions (page starts), never
 * content: blocks come from the bounded cache, a pass at a time. Every change bumps `version`.
 */
export class PagedLayout {
  regions: PagedRegion[] = []
  version = 0
  /** Calibrated from measured pages: estimated weight (text length + overhead) per page. */
  weightPerPage = 2400
  private measuredWeight = 0
  private measuredPages = 0
  private prefix: Float64Array = new Float64Array(1)
  private restartBlocks: number[] = []
  private prefixCount = -1
  private prefixWeights: Int32Array | null = null
  private prefixSections: unknown = null
  private prefixAnchors: unknown = null
  private readonly noteHeights = new Map<string, number>()
  /** Total time spent measuring (ms) and passes run, for the speed numbers. */
  measureMilliseconds = 0
  passes = 0

  constructor(
    private readonly source: PagedDocumentSource,
    private readonly cache: PagedBlockCache,
    private readonly measurer: PagedMeasurer,
  ) {
    this.refreshBlockCount()
  }

  get sections() { return this.source.sections.length > 0 ? this.source.sections : [DEFAULT_SECTION] }
  get blockCount() { return this.source.knownBlockCount() }

  /**
   * Re-reads the known block count (an on-demand index grows): new blocks join the last gap, or a new gap. Per frame this
   * is a few comparisons; the weight sums are rebuilt only when the index changed.
   */
  refreshBlockCount(): void {
    const count = this.blockCount
    const weights = this.source.weights
    if (count === this.prefixCount && weights === this.prefixWeights && this.source.sections === this.prefixSections && this.source.anchors === this.prefixAnchors) return
    this.prefixCount = count
    this.prefixWeights = weights
    this.prefixSections = this.source.sections
    this.prefixAnchors = this.source.anchors
    const prefix = new Float64Array(count + 1)
    let known = 0, knownCount = 0
    for (let i = 0; i < Math.min(count, weights.length); i++) { known += weights[i]; knownCount++ }
    const average = knownCount > 0 ? known / knownCount : 200
    for (let i = 0; i < count; i++) prefix[i + 1] = prefix[i] + (i < weights.length ? weights[i] : average) + BLOCK_WEIGHT_OVERHEAD
    this.prefix = prefix
    this.restartBlocks = [...new Set([
      0,
      ...this.sections.filter((section, index) => index > 0 && startsNewPage(section)).map(section => section.firstBlockIndex),
      ...this.source.anchors.filter(anchor => anchor.isAtBlockStart).map(anchor => anchor.blockIndex),
    ])].filter(block => block < count).sort((a, b) => a - b)

    const last = this.regions[this.regions.length - 1]
    const coveredEnd = !last ? 0 : last.kind === 'gap' ? last.gap.end : last.run.next === null ? count : last.run.next.block + (last.run.next.offset > 0 ? 1 : 0)
    if (coveredEnd < count) {
      if (last?.kind === 'gap') last.gap.end = count
      else this.regions.push({ kind: 'gap', gap: { first: coveredEnd, end: count } })
    }
    this.version++
  }

  /** Estimated weight of blocks [first, end). */
  weight(first: number, end: number): number {
    const count = this.prefix.length - 1
    return this.prefix[Math.min(Math.max(end, 0), count)] - this.prefix[Math.min(Math.max(first, 0), count)]
  }

  /** Estimated pages of a gap (at least one when it holds blocks). */
  estimatedPages(gap: PagedGap): number {
    return gap.end <= gap.first ? 0 : Math.max(1, Math.round(this.weight(gap.first, gap.end) / this.weightPerPage))
  }

  /** The block at a fraction of a gap's weight. */
  blockAtFraction(gap: PagedGap, fraction: number): number {
    const target = this.prefix[gap.first] + fraction * this.weight(gap.first, gap.end)
    let low = gap.first, high = gap.end - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if (this.prefix[middle] <= target) low = middle; else high = middle - 1
    }
    return low
  }

  geometryAt(block: number): PageGeometry {
    const sections = this.sections
    return pageGeometry(sections[sectionIndexAt(sections, block)])
  }

  /** True when every region is a run: the whole document is measured (page numbers and the page count are exact). */
  get isComplete(): boolean { return this.regions.every(region => region.kind === 'run') && this.source.isIndexComplete() }

  /** The footnote body minimum of the source (see PagedDocumentSource.footnoteBodyMinimum). */
  private get footnoteBodyMinimum() { return this.source.footnoteBodyMinimum ?? 0.2 }

  // ── planning: measure (async), then return the change to apply (sync) ──────────────────────────────────────

  /** Measures the pass after run `run`; the change appends it and joins the run after it where page starts meet. */
  async planExtend(run: PagedRun): Promise<PagedChange | null> {
    if (run.next === null) return null
    const start = run.next
    const pass = await this.measurePass(start)
    if (!pass) return null
    return () => {
      const index = this.regions.findIndex(region => region.kind === 'run' && region.run === run)
      if (index < 0 || run.next === null || !sameStart(run.next, start)) return false   // changed meanwhile: measure again
      this.appendPages(index, pass.pages, pass.next)
      this.calibrate(pass)
      return true
    }
  }

  /** Starts a run at a restart point at or before block `target` inside a gap and measures its first pass. */
  async planIsland(target: number): Promise<PagedChange | null> {
    const gapIndex = this.gapIndexAt(target)
    if (gapIndex < 0) return null
    const gap = (this.regions[gapIndex] as { kind: 'gap'; gap: PagedGap }).gap
    // the gap's first block, partly measured by the run before it: that run goes on (its next page starts inside the block)
    const previous = this.regions[gapIndex - 1]
    if (previous?.kind === 'run' && previous.run.next && previous.run.next.block === gap.first && previous.run.next.offset > 0
        && this.weight(gap.first, target) <= MAX_RESTART_DISTANCE_PAGES * this.weightPerPage) return this.planExtend(previous.run)
    let restart = this.restartPoint(gap, target)
    if (previous?.kind === 'run' && previous.run.next && previous.run.next.offset > 0 && restart === gap.first) restart = Math.min(gap.end - 1, gap.first + 1)
    if (restart < gap.first || restart >= gap.end) return null
    const pass = await this.measurePass(blockStart(restart))
    if (!pass) return null
    return () => {
      const index = this.regions.findIndex(region => region.kind === 'gap' && region.gap === gap)
      if (index < 0 || restart < gap.first || restart >= gap.end) return false
      const before: PagedRegion[] = restart > gap.first ? [{ kind: 'gap', gap: { first: gap.first, end: restart } }] : []
      const run: PagedRun = { pages: [], next: blockStart(restart) }
      const after: PagedRegion[] = [{ kind: 'gap', gap: { first: restart, end: gap.end } }]
      this.regions.splice(index, 1, ...before, { kind: 'run', run }, ...after)
      this.appendPages(index + before.length, pass.pages, pass.next)
      this.calibrate(pass)
      return true
    }
  }

  /** Starts a run a few pages before run `run` (whose start the reader scrolled up to). */
  async planBefore(run: PagedRun): Promise<PagedChange | null> {
    const index = this.regions.findIndex(region => region.kind === 'run' && region.run === run)
    const previous = this.regions[index - 1]
    if (index <= 0 || previous.kind !== 'gap' || run.pages.length === 0) return null
    const end = run.pages[0].start.block
    let target = Math.min(end, previous.gap.end) - 1
    const wanted = PAGES_PER_PASS * this.weightPerPage
    while (target > previous.gap.first && this.weight(target, end) < wanted) target--
    return this.planIsland(Math.max(previous.gap.first, target))
  }

  private gapIndexAt(block: number): number {
    return this.regions.findIndex(region => region.kind === 'gap' && block >= region.gap.first && block < region.gap.end)
  }

  /** A restart point for `target` in `gap`: a forced page start or a saved page break shortly before it, else the target. */
  private restartPoint(gap: PagedGap, target: number): number {
    let low = 0, high = this.restartBlocks.length - 1, found = -1
    while (low <= high) {
      const middle = (low + high) >> 1
      if (this.restartBlocks[middle] <= target) { found = middle; low = middle + 1 } else high = middle - 1
    }
    const candidate = found >= 0 ? this.restartBlocks[found] : -1
    if (candidate >= gap.first && this.weight(candidate, target) <= MAX_RESTART_DISTANCE_PAGES * this.weightPerPage) return candidate
    return target
  }

  private calibrate(pass: { pages: PagedPage[]; next: PageStart | null; end: number }): void {
    if (pass.pages.length === 0) return
    const first = pass.pages[0].start.block
    const measuredEnd = pass.next === null ? pass.end : pass.next.block
    this.measuredWeight += this.weight(first, measuredEnd)
    this.measuredPages += pass.pages.length
    if (this.measuredPages >= 3) this.weightPerPage = this.measuredWeight / this.measuredPages
  }

  /**
   * Adds measured pages (and the next start) to the run at `index`, eating the gap after it; when the pages reach the run
   * after that gap, its pages before the reached start are dropped (measured from a later restart point, they lose) and the
   * two runs join where a page start is the same in both.
   */
  private appendPages(index: number, pages: PagedPage[], next: PageStart | null): void {
    this.version++
    const run = (this.regions[index] as { kind: 'run'; run: PagedRun }).run
    for (const page of pages) {
      if (run.next && compareStarts(page.start, run.next) < 0) continue          // already measured (never: a pass starts at next)
      if (this.joinFollowing(index, page.start)) return
      run.pages.push(page)
    }
    run.next = next
    if (next === null) { this.regions.splice(index + 1); return }               // the document's end: nothing follows
    if (this.joinFollowing(index, next)) return
    const following = this.regions[index + 1]
    if (following?.kind === 'gap') {
      following.gap.first = Math.max(following.gap.first, next.block)
      if (following.gap.first >= following.gap.end) this.regions.splice(index + 1, 1)
    }
  }

  /** If `start` reaches the run after run `index` (past an emptied gap), drops its earlier pages; joins on an equal start. */
  private joinFollowing(index: number, start: PageStart): boolean {
    const run = (this.regions[index] as { kind: 'run'; run: PagedRun }).run
    let followingIndex = index + 1
    if (this.regions[followingIndex]?.kind === 'gap') {
      const gap = (this.regions[followingIndex] as { kind: 'gap'; gap: PagedGap }).gap
      if (start.block < gap.end) return false
      followingIndex++
    }
    const following = this.regions[followingIndex]
    if (following?.kind !== 'run') return false
    const pages = following.run.pages
    while (pages.length > 0 && compareStarts(pages[0].start, start) < 0) pages.shift()
    if (pages.length > 0 && sameStart(pages[0].start, start)) {
      run.pages.push(...pages)
      run.next = following.run.next
      this.regions.splice(index + 1, followingIndex - index)
      return true
    }
    if (pages.length === 0) {
      // the following run lay entirely before `start`: it goes; what it covered after `start` becomes a gap to measure
      const followingNext = following.run.next
      const end = followingNext === null ? this.blockCount : followingNext.block + (followingNext.offset > 0 ? 1 : 0)
      const replacement: PagedRegion[] = end > start.block ? [{ kind: 'gap', gap: { first: start.block, end } }] : []
      this.regions.splice(index + 1, followingIndex - index, ...replacement)
      return this.joinFollowing(index, start)
    }
    return false
  }

  // ── measuring ─────────────────────────────────────────────────────────────────────────────────────────────

  /**
   * One measuring pass from `start`: the pages found, and where the next pass starts (null = the document's end). Pages
   * without footnotes come from one layout at the full body height; from the first page with a footnote reference, that
   * page alone is laid out again with its notes taken off the body (footnoteFixpoint) and the pass ends there.
   */
  private async measurePass(start: PageStart): Promise<{ pages: PagedPage[]; next: PageStart | null; end: number } | null> {
    const sections = this.sections
    const geometry = this.geometryAt(start.block)
    let wanted = (PAGES_PER_PASS + 1) * this.weightPerPage
    for (;;) {
      // blocks from the start: same page geometry, about PAGES_PER_PASS pages of weight
      let end = start.block + 1
      let endsAtBoundary = false
      const isGeometryBoundary = (block: number) => {
        const section = sections[sectionIndexAt(sections, block)]
        return section.firstBlockIndex === block && startsNewPage(section) && pageGeometry(section).key !== geometry.key
      }
      while (end < this.blockCount && end - start.block < MAX_BLOCKS_PER_PASS && this.weight(start.block, end) < wanted) {
        if (isGeometryBoundary(end)) { endsAtBoundary = true; break }
        end++
      }
      if (!endsAtBoundary && end < this.blockCount) endsAtBoundary = isGeometryBoundary(end)
      const reachesEnd = end >= this.blockCount
      if (reachesEnd && !this.source.isIndexComplete()) {
        await this.source.scan(5000)
        if (this.blockCount > end) { this.refreshBlockCount(); continue }
      }
      const blocks = await this.cache.get(start.block, end - start.block)
      const items = blocks.map(block => ({ index: block.index, html: block.html }))
      const isEnd = endsAtBoundary || (reachesEnd && this.source.isIndexComplete())
      const pass = this.measurer.measure(geometry, sections, start, items, isEnd)
      this.measureMilliseconds += pass.milliseconds
      this.passes++
      if (!pass.isComplete && pass.starts.length < 2) {
        if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) { wanted *= 2; continue }
        if (!isEnd) return null                                                  // the index has not reached further yet: try later
      }
      const pageCount = pass.isComplete ? pass.starts.length : pass.starts.length - 1
      const firstNotePage = [...pass.footnotes.keys()].filter(column => column < pageCount).sort((a, b) => a - b)[0]
      if (firstNotePage === undefined) {
        const next = pass.isComplete ? (endsAtBoundary ? blockStart(end) : null) : pass.starts[pageCount]
        return { pages: pass.starts.slice(0, pageCount).map(s => ({ start: s, geometry, bodyHeight: geometry.bodyHeight, notes: [] })), next, end }
      }
      if (firstNotePage > 0) {
        // the pages before the first footnote are final; the note page starts the next pass
        return { pages: pass.starts.slice(0, firstNotePage).map(s => ({ start: s, geometry, bodyHeight: geometry.bodyHeight, notes: [] })), next: pass.starts[firstNotePage], end }
      }
      // the note page alone: its text only shrinks below what the full-height layout put on it, so the blocks up to the
      // next page's start (plus a few for keep-with-next and widows) are all it can hold
      const limit = pass.starts.length > 1 ? Math.min(end, pass.starts[1].block + 3) : end
      const page = this.footnoteFixpoint(geometry, start, blocks.filter(block => block.index < limit), isEnd && limit >= end)
      const next = page.next ?? (isEnd ? (endsAtBoundary ? blockStart(end) : null) : null)
      if (page.next === null && !isEnd) { wanted *= 2; if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) continue; return null }
      return { pages: [page.page], next, end }
    }
  }

  /**
   * One page with footnotes, LibreOffice's rules (docs/paged-view/research-libreoffice-pagination.md §3): the notes of the
   * references on the page come off the body; the body keeps at least footnoteBodyMinimum of the page (ftnfrm.cxx:2721-2724);
   * when the notes do not fit, the last reference's line moves to the next page with its note, unless it is the page's first
   * line (txtftn.cxx:867-919). Laid out again until the height settles; of the layouts whose notes fit, the tallest body wins.
   */
  private footnoteFixpoint(geometry: PageGeometry, start: PageStart, blocks: { index: number; html: string; notes?: { kind: string; html: string }[] }[],
                           isEnd: boolean): { page: PagedPage; next: PageStart | null } {
    const sections = this.sections
    const items = blocks.map(block => ({ index: block.index, html: block.html }))
    const full = geometry.bodyHeight
    const minimum = full * this.footnoteBodyMinimum
    const noteHeight = (reference: MeasuredNoteReference) => {
      const key = `${reference.block}:${reference.ordinal}:${geometry.bodyWidth}`
      let height = this.noteHeights.get(key)
      if (height === undefined) {
        const notes = blocks.find(block => block.index === reference.block)?.notes?.filter(note => note.kind === 'footnote') ?? []
        height = notes[reference.ordinal] ? this.measurer.noteHeight(notes[reference.ordinal].html, geometry.bodyWidth) : 0
        if (this.noteHeights.size > 20000) this.noteHeights.clear()
        this.noteHeights.set(key, height)
      }
      return height
    }
    let height = full
    let best: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[] } | null = null
    let last: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[] } | null = null
    const tried = new Set<number>()
    for (let attempt = 0; attempt < MAX_FOOTNOTE_PASSES; attempt++) {
      tried.add(Math.round(height))
      const pass = this.measurer.measure(geometry, sections, start, items, isEnd, height)
      this.measureMilliseconds += pass.milliseconds
      this.passes++
      const references = pass.footnotes.get(0) ?? []
      const need = references.length === 0 ? 0 : FOOTNOTE_SEPARATOR_HEIGHT + references.reduce((sum, reference) => sum + noteHeight(reference), 0)
      last = { height, pass, references }
      const fits = need <= full - height + 0.5
      if (fits && (!best || height > best.height)) best = last
      let target: number
      if (references.length > 0 && need > full - minimum) {
        // the notes cannot fit: the last reference's line goes to the next page (not the page's first line)
        const lastLine = references[references.length - 1].lineTop
        target = lastLine > 1 ? Math.max(minimum, Math.min(height, lastLine)) : minimum
        if (lastLine <= 1) { if (!best) best = last; break }
      } else target = Math.max(minimum, full - need)
      if (Math.abs(target - height) < 0.5 || tried.has(Math.round(target))) break
      height = target
    }
    const chosen = best ?? last!
    const next = chosen.pass.starts.length > 1 ? chosen.pass.starts[1] : null
    return {
      page: { start, geometry, bodyHeight: chosen.height, notes: chosen.references.map(reference => ({ block: reference.block, ordinal: reference.ordinal })) },
      next,
    }
  }
}
