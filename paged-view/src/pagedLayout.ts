import { PagedWeights } from './pagedWeights'
import { mergeDirtyRanges, renumberedRanges, takeDirty, type DirtyRange } from './pagedDirtyRanges'
import type { PagedBlock, PagedDocumentSource } from './pagedDocumentSource'
import { DEFAULT_SECTION, pageGeometry, sectionColumns, sectionIndexAt, startsNewPage, type PageGeometry } from './pagedGeometry'
import { blockStart, compareStarts, isSamePage, sameStart, textBeforeStart, type FlowItem, type NoteCarry, type PageStart } from './pagedFlow'
import { PagedHeaderFooters } from './pagedHeaders'
import { isSupersededFetchError, type PagedBlockCache } from './pagedBlockCache'
import { MeasuredKind, type MeasuredNoteReference, type MeasuredPass, type NoteLines, type PagedMeasurer } from './pagedMeasurer'
import { shortenFlow, type BlockHeight } from './pagedKeptHeights'
import { PagedPageList, type PagedPageNote } from './pagedPageList'

export type { PagedPageNote } from './pagedPageList'

/** One page a measuring pass found, before it joins its run's page list. */
interface PagedMeasuredPage {
  start: PageStart
  geometry: PageGeometry
  /** The text's height on this page: the page body less its footnotes (CSS px). */
  bodyHeight: number
  /** How far it is drawn below that: its last line's gap (withLastLineGap). */
  lastLineGap?: number
  /** It ends before the next page's first line, whose floating object does not fit here (MeasuredPass.floatCut). */
  endsAtNext?: boolean
  /** The footnotes at the page's foot, in reference order. */
  notes: PagedPageNote[]
}

/**
 * Consecutive measured pages. `next` is where the page after the last one starts (measuring continues there); null = the
 * document's end (the index was complete and every block was measured). The first run starts at block 0 and is numbered exactly;
 * a run after it holds the pages an edit left after its own, renumbered, and its page numbers are estimates until the run before
 * reaches it: the two are joined where their page starts meet (joinFollowing).
 */
export interface PagedRun {
  pages: PagedPageList
  next: PageStart | null
}

/** The blocks [first, end) after the last page laid out, not measured yet, counted as estimated pages. */
export interface PagedGap {
  first: number
  end: number
}

/** What a view keeps of its layout between two openings of the same document. */
export interface PagedLayoutSnapshot {
  regions: PagedRegion[]
  weightPerPage: number
  measuredWeight: number
  measuredPages: number
}

export type PagedRegion = { kind: 'run'; run: PagedRun } | { kind: 'gap'; gap: PagedGap }

/** A measured change, applied later in one synchronous step (the viewer keeps the reading position around it). */
export type PagedChange = () => boolean

/**
 * Passes an edit measures at most after its first one, to reach the last page shown (a pass ends early at a page with
 * footnotes). Past it (a paste over more pages than that) the rest is laid out as always, a pass a frame.
 */
const MAX_MORE_EDIT_PASSES = 40
/** Passes measured in a row before the page gets a turn (keys, a later edit). */
const EDIT_PASSES_PER_TURN = 4
/** Tries of an edit's pass whose blocks an edit made stale while they were fetched, and the wait between them (ms) from the third on. */
const MAX_EDIT_TRIES = 25
const EDIT_RETRY_WAIT = 40
/** Pages measured per pass at most: a pass is a few ms, so the view never waits long. */
const PAGES_PER_PASS = 6
/**
 * What one pass's layout may cost (ms): the pages a pass aims at are fitted to it from the passes before (their ms per page), so a
 * pass never makes a long frame on a slower machine or denser text (LibreOffice's SwLayAction lays out a page at a time and stops
 * when input waits, IsInterrupt; a pass here cannot stop inside its one layout, so it is sized to stay short).
 */
const PASS_BUDGET_MS = 25
/** A background pass given up for input (PagedLayout.measurePass isInterrupted). */
const INTERRUPTED = Symbol('interrupted')
const MAX_BLOCKS_PER_PASS = 400
/** A block's weight on top of its text length: an empty paragraph still takes a line. */
const BLOCK_WEIGHT_OVERHEAD = 40
/** The footnote separator's height (CSS px) when the document has no separator story of its own (ftnfrm.cxx:258-272). */
export const FOOTNOTE_SEPARATOR_HEIGHT = 18
/** Tries of a pass whose first page's end was not where the kept heights foretold it; the next one lays out every block. */
const MAX_KEPT_TRIES = 3
/** Footnote layout passes per page before the best consistent one is taken. */
const MAX_FOOTNOTE_PASSES = 6

/** The pages laid out before an edit that made blocks up to `newLast` of those up to `oldLast`: they bound its passes; `aim`: the pages a pass aims at. */
interface OldPages { oldLast: number; newLast: number; aim: number }

/** A place numbered as after an edit, by the numbers before it (in blocks the edit added: its last old one). */
const beforeEdit = (start: PageStart, oldLast: number, newLast: number): PageStart =>
  newLast === oldLast ? start : { ...start, block: start.block > newLast ? start.block - (newLast - oldLast) : Math.min(start.block, oldLast) }

/**
 * The page index of a paged view: runs of pages in block order, then a gap for what no page was laid out for yet. Two runs
 * stand beside each other after an edit: the pages after it stay where they were, renumbered, and the run before them goes on
 * from its `next` until a page of it starts where one of them does (joinFollowing) - as LibreOffice keeps the pages below an
 * edit, only invalid, until it formats them (layact.cxx SwLayAction::InternalAction). The blocks between the two are on no
 * page until then. The layout holds positions (page starts), never content: blocks come from the bounded cache, a pass at a
 * time. Every change bumps `version`.
 */
export class PagedLayout {
  regions: PagedRegion[] = []
  version = 0
  /**
   * The last edit's changed pages from its cut on, when the new pages met the old ones again; null when they did
   * not (every page after it may change as the layout goes on).
   */
  lastEditPages: number | null = null
  /** Bumped by every edit: a pass measured before it (the old numbering) is not applied. */
  private editEpoch = 0
  /** Calibrated from measured pages: estimated weight (text length + overhead) per page. */
  weightPerPage = 2400
  private measuredWeight = 0
  private measuredPages = 0
  private weights = new PagedWeights()
  /** The index data `weights` was made from: another array is the index read again. */
  private weightsFrom: Int32Array | null = null
  /** The block count and the sections as last seen (refreshBlockCount). */
  private seenCount = -1
  private seenSections: unknown = null
  private readonly noteHeights = new Map<string, number>()
  private readonly noteLines = new Map<string, NoteLines>()
  /** Total time spent measuring (ms) and passes run, for the speed numbers. */
  measureMilliseconds = 0
  passes = 0
  /** The body heights (px) of the pages measured and kept: measurements per page = measurer.measured's total / this. */
  keptBodyHeight = 0
  readonly headers: PagedHeaderFooters

  constructor(
    private readonly source: PagedDocumentSource,
    private readonly cache: PagedBlockCache,
    private readonly measurer: PagedMeasurer,
    /** Pages a pass aims at, fixed (checks lay the same document out with another value: the pages must not depend on it); none: fitted to PASS_BUDGET_MS. */
    fixedPagesPerPass?: number,
  ) {
    this.pagesPerPass = fixedPagesPerPass ?? PAGES_PER_PASS
    this.fitsPassToBudget = fixedPagesPerPass === undefined
    this.headers = new PagedHeaderFooters(source, measurer)
    this.refreshBlockCount()
  }

  /** Pages a pass aims at now. */
  private pagesPerPass: number
  private readonly fitsPassToBudget: boolean

  /** A pass's layout took `ms` for `pages` pages: the next passes aim at the pages that fit PASS_BUDGET_MS at that cost. */
  private passTook(ms: number, pages: number): void {
    if (!this.fitsPassToBudget || pages <= 0) return
    // a pass lays out about one page past its aim (measurePass: (aim + 1) pages of weight), and often more
    const fitted = Math.floor(PASS_BUDGET_MS / (ms / pages)) - 1
    // a pass over fewer pages than aimed at (a note page, a section's end) tells less: it only lowers the aim
    if (pages >= this.pagesPerPass || fitted < this.pagesPerPass) this.pagesPerPass = Math.max(1, Math.min(PAGES_PER_PASS, fitted))
  }

  private separatorHtml: string | null | undefined
  private separatorRequest: Promise<void> | null = null
  private readonly separatorHeights = new Map<number, number>()

  /** Fetches the document's footnote separator story once (PagedDocumentSource.renderFootnoteSeparator). */
  prepareSeparator(): Promise<void> {
    if (this.separatorHtml !== undefined || !this.source.renderFootnoteSeparator) return Promise.resolve()
    return this.separatorRequest ??= this.source.renderFootnoteSeparator().then(html => { this.separatorHtml = html }, () => { this.separatorHtml = null })
  }

  /** Whether the separator story is known (prepareSeparator done, or the source has none): a restored layout's pages wait for it. */
  isSeparatorReady(): boolean { return this.separatorHtml !== undefined || !this.source.renderFootnoteSeparator }

  /** The footnote separator's height at `width` (CSS px): its story measured as a note is, else the default. */
  separatorHeight(width: number): number {
    if (!this.separatorHtml) return FOOTNOTE_SEPARATOR_HEIGHT
    let height = this.separatorHeights.get(width)
    if (height === undefined) { height = this.measurer.noteHeight(this.separatorHtml, width); this.separatorHeights.set(width, height) }
    return height
  }

  get sections() { return this.source.sections.length > 0 ? this.source.sections : [this.source.isRightToLeft ? { ...DEFAULT_SECTION, isRightToLeft: true } : DEFAULT_SECTION] }
  get blockCount() { return this.source.knownBlockCount() }
  /** Blocks a pass may lay out: those whose section is final (PagedDocumentSource.settledBlockCount) while the index builds. */
  get settledBlockCount() {
    const count = this.blockCount
    return this.source.isIndexComplete() ? count : Math.min(count, this.source.settledBlockCount?.() ?? count)
  }

  /**
   * Re-reads the known block count (an on-demand index grows): new blocks join the last gap, or a new gap. Per frame this
   * is a few comparisons; the weights are read whole only when the index was read again (PagedDocumentSource.weights), an edit changes its own (blocksEdited).
   */
  refreshBlockCount(): void {
    const count = this.blockCount
    if (count === this.seenCount && this.source.weights === this.weightsFrom && this.source.sections === this.seenSections) return
    this.readWeights()
    this.seenCount = count
    this.seenSections = this.source.sections
    const last = this.regions[this.regions.length - 1]
    const coveredEnd = !last ? 0 : last.kind === 'gap' ? last.gap.end : last.run.next === null ? count : last.run.next.block + (last.run.next.offset > 0 ? 1 : 0)
    if (coveredEnd < count) {
      if (last?.kind === 'gap') last.gap.end = count
      else this.regions.push({ kind: 'gap', gap: { first: coveredEnd, end: count } })
    }
    this.version++
  }

  /**
   * The measured pages as plain data (page starts, geometry, notes): a reopened view restores it and shows the same pages
   * at once, instead of measuring again from wherever the reader lands (which cuts the pages elsewhere).
   */
  snapshot(): PagedLayoutSnapshot {
    return { regions: this.regions.map(region => region.kind === 'run' ? { kind: 'run', run: region.run } : { kind: 'gap', gap: { ...region.gap } }),
      weightPerPage: this.weightPerPage, measuredWeight: this.measuredWeight, measuredPages: this.measuredPages }
  }

  /** Takes a snapshot of the same document; the known block count then extends or trims its last region. */
  restore(snapshot: PagedLayoutSnapshot): void {
    this.regions = snapshot.regions.map(region => region.kind === 'run' ? { kind: 'run', run: region.run } : { kind: 'gap', gap: { ...region.gap } })
    this.weightPerPage = snapshot.weightPerPage
    this.measuredWeight = snapshot.measuredWeight
    this.measuredPages = snapshot.measuredPages
    this.seenCount = -1                                       // refreshBlockCount re-reads the covered end
    this.refreshBlockCount()
  }

  private readWeights(): void {
    if (this.source.weights === this.weightsFrom) return
    this.weightsFrom = this.source.weights
    this.weights = new PagedWeights(this.weightsFrom)
    this.unweighed = []
  }

  /** Blocks an edit changed since the index was read, not read themselves yet: the pass that reads them weighs them (weighRead). */
  private unweighed: DirtyRange[] = []

  /** An edit replaced blocks [first, oldLast] by [first, newLast]: the weights follow the new numbering at once, as the source's count does. */
  blocksEdited(first: number, oldLast: number, newLast: number): void {
    this.readWeights()                                          // (index data not seen yet is from before this edit)
    if (newLast !== oldLast) {
      this.weights.splice(first, oldLast, newLast, this.source.weighedBlockCount?.())
      this.unweighed = renumberedRanges(this.unweighed, { first, oldLast, newLast })
    }
    this.blocksChangedInPlace([first, newLast])
  }

  /** The blocks of `pairs` ([first, last, ...], ascending) were changed in place. */
  blocksChangedInPlace(pairs: readonly number[]): void { this.unweighed = mergeDirtyRanges(this.unweighed, pairs) }

  /** `blocks` (in a row) were read: those an edit changed weigh what their text is long, as the index counts it (a drawn label counts here too). */
  private weighRead(blocks: readonly PagedBlock[]): void {
    if (this.unweighed.length === 0 || blocks.length === 0) return
    const from = blocks[0]!.index, { span, kept } = takeDirty(this.unweighed, from, from + blocks.length - 1)
    if (!span) return
    this.unweighed = kept
    this.weights.weigh(span.first, blocks.slice(span.first - from, span.last - from + 1).map(({ html }) => html.replace(/<[^>]*>/g, '').replace(/&[^;]*;/g, ' ').length))
  }

  /** The estimated weight of the blocks before `end`; one past the index data weighs as the source says (the endnotes), or the average. */
  private weightBefore(end: number): number {
    const count = this.blockCount, { weights } = this, known = Math.min(count, weights.length)
    end = Math.min(Math.max(end, 0), count)
    const past = Math.max(0, end - known)
    return weights.before(Math.min(end, known)) + (past > 0 ? past * (this.source.weightPast ?? (known > 0 ? weights.total / weights.length : 200)) : 0) + end * BLOCK_WEIGHT_OVERHEAD
  }

  /** Estimated weight of blocks [first, end). */
  weight(first: number, end: number): number {
    return this.weightBefore(end) - this.weightBefore(first)
  }

  /** Estimated pages of a gap (at least one when it holds blocks). */
  estimatedPages(gap: PagedGap): number {
    return gap.end <= gap.first ? 0 : Math.max(1, this.pagesBetween(gap.first, gap.end))
  }

  /** Estimated pages of blocks [first, end): 0 when they are less than half a page. */
  pagesBetween(first: number, end: number): number { return Math.round(this.weight(first, end) / this.weightPerPage) }

  /** The block at a fraction of a gap's weight. */
  blockAtFraction(gap: PagedGap, fraction: number): number {
    const target = this.weightBefore(gap.first) + fraction * this.weight(gap.first, gap.end)
    let low = gap.first, high = gap.end - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if (this.weightBefore(middle) <= target) low = middle; else high = middle - 1
    }
    return low
  }

  geometryAt(block: number): PageGeometry {
    const sections = this.sections
    return pageGeometry(sections[sectionIndexAt(sections, block)]!)
  }

  /** True when every page is laid out and each run meets the next: page numbers and the page count are exact. */
  get isComplete(): boolean { return this.regions.every(region => region.kind === 'run' && region.run.next === null) && this.source.isIndexComplete() }

  /** The last page is the document's last: there are no more pages to come after it, though an edit's may not have met those after them yet. */
  get isLaidOutToEnd(): boolean {
    const last = this.regions[this.regions.length - 1]
    return this.source.isIndexComplete() && (!last || (last.kind === 'run' && last.run.next === null))
  }

  /** `block` is on a page, and so is the block after it. */
  isLaidOutTo(block: number): boolean {
    return this.regions.some(region => region.kind === 'run' && region.run.pages.length > 0 && region.run.pages.compareStartAt(0, blockStart(block)) <= 0
      && (region.run.next === null || region.run.next.block > block + 1))
  }

  /** The footnote body minimum of the source (see PagedDocumentSource.footnoteBodyMinimum). */
  private get footnoteBodyMinimum() { return this.source.footnoteBodyMinimum ?? 0.2 }

  // ── planning: measure (async), then return the change to apply (sync) ──────────────────────────────────────

  /** Measures the pass after run `run`; the change appends it and joins the run after it where page starts meet. */
  async planExtend(run: PagedRun): Promise<PagedChange | null> {
    if (run.next === null) return null
    const start = run.next
    const epoch = this.editEpoch
    const inputs = this.inputCount()
    // decided when the blocks come: a jump asked meanwhile, or a gap scrolled into view, keeps the pass
    const pass = await this.measurePass(start, undefined, () => this.isBackground() && this.inputCount() !== inputs)
    // input came while its blocks were read (SwLayAction::CheckIdleEnd -> IsInterrupt): nothing measured; the loop asks again
    if (pass === INTERRUPTED) return () => true
    if (!pass) return null
    return () => {
      if (epoch !== this.editEpoch) return true                                    // measured before an edit: measured again after it
      const index = this.regions.findIndex(region => region.kind === 'run' && region.run === run)
      if (index < 0 || run.next === null || !sameStart(run.next, start)) return false   // changed meanwhile: measure again
      this.appendPages(index, pass.pages, pass.next)
      this.calibrate(pass)
      return true
    }
  }

  /**
   * Input events seen in the view's window so far (the view counts them): the background layout's own pass gives way to input
   * as SwLayIdle's SwLayAction does (layact.cxx SetInputType(VCL_INPUT_ANY & ~TIMER), CheckIdleEnd -> Application::AnyInput).
   */
  inputCount: () => number = () => 0
  /** The pass is the layout's own background work (no jump waits for it, no gap in view): only such a pass gives way to input. */
  isBackground: () => boolean = () => true
  /** Background passes given up because input came while their blocks were read (for the host's log and the tests). */
  interruptedPasses = 0

  /** An edit was announced: a pass of the layout's own under way is not applied (an edit's own pass: isNumbered). */
  editStarted(): void { this.editEpoch++ }

  /** Edits measured (planBlocksChanged), however many passes each took: the test of a windowed refetch counts them. */
  editPasses = 0
  /** Tries of an edit's pass made again because its blocks went stale while they were fetched (for the host's log). */
  editRetries = 0

  /** The pages an edit's passes measured replace every page shown after the edit: they meet a page kept, or go past `shownEnd`. */
  private isEditReplaced(pages: readonly PagedMeasuredPage[], next: PageStart, first: number, oldLast: number, newLast: number, shownEnd: PageStart | null, untilJoined: boolean): boolean {
    // the edit's last block is on no page yet (the caret goes there after a paste); not waited for when the pages shown end
    // inside the edited blocks (every block read again): only what is shown is measured then
    const endsInside = shownEnd !== null && shownEnd.block >= first && shownEnd.block < newLast
    if (!endsInside && compareStarts(next, blockStart(newLast)) <= 0) return false
    if (pages.some(page => this.isKeptStart(page.start, first, oldLast, newLast)) || this.isKeptStart(next, first, oldLast, newLast)) return true
    // a changed range laid out on its own (dirty, often off screen): only the joint ends it, as LibreOffice formats the changed
    // frame and the frames it pushes until one lands where it was (layact.cxx SwLayAction::FormatContent: a valid frame is
    // not formatted again, only moved) - never a pass past the shown pages that leaves every page after it to the pump
    if (untilJoined) return false
    return shownEnd === null || (pages.length > 0 && compareStarts(pages[pages.length - 1]!.start, shownEnd) >= 0)
  }

  /** A page after the block after the edited ones (PagedPageList.pagesAfter) starts at `start` (by the new numbering) already: the new pages join the old ones there. */
  private isKeptStart(start: PageStart, first: number, oldLast: number, newLast: number): boolean {
    if (start.block <= newLast + 1) return false
    const before = (block: number) => block > newLast ? block - (newLast - oldLast) : block
    const old: PageStart = { ...start, block: before(start.block) }
    if (start.carry) old.carry = start.carry.map(carry => ({ ...carry, block: before(carry.block) }))
    for (const region of this.regions) {
      if (region.kind !== 'run') continue
      const pages = region.run.pages
      let low = 0, high = pages.length - 1
      while (low <= high) {
        const middle = (low + high) >> 1, order = pages.compareStartAt(middle, old)
        if (order === 0) return !pages.carriesFrom(middle, first, oldLast) && isSamePage(pages.startAt(middle), old)
        if (order < 0) low = middle + 1
        else high = middle - 1
      }
    }
    return false
  }

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast] (the cache already holds the new numbering). Only what
   * the edit can move is measured again, as an editor lays out again from the edited line on: the run holding the edit is
   * cut one page before the page where block `first` starts, and one pass is measured from there now; the pages after the
   * edited blocks stay, renumbered, and the new pages join them where a page start meets (appendPages). Where they do not
   * meet (a line more moves every page break after it), both stay, side by side, and the layout goes on from the new pages as
   * it always does, a pass a frame, dropping the old pages it passes. The pass is measured before anything changes: the change (one synchronous
   * step) does not take a shown page, whose text may hold the caret, from the view: passes go on (MAX_MORE_EDIT_PASSES at
   * most) until the new pages meet the old ones, or pass `shownEnd` (where the last page shown ends, by the new numbering).
   * `isNumbered`: no later edit changed the block count. Null when one did: the pass is numbered the old way, and nothing
   * changes - the view measures this edit's blocks with the later edit. A pass overtaken by typing or a block read again
   * holds, and the later edit measures its own block after it.
   */
  async planBlocksChanged(first: number, oldLast: number, newLast: number, shownEnd: PageStart | null, isNumbered: () => boolean, untilJoined = false): Promise<PagedChange | null> {
    let epoch = this.editEpoch + 1
    this.editEpoch = epoch
    // the notes measured so far are named by block: renumbered or edited, measured again
    this.noteHeights.clear()
    // the next note page's start is named by block too
    this.notePageAhead = null
    this.noteLines.clear()
    const restart = this.editRestart(first, oldLast)
    // blocks changed in place (any edit that keeps the block count: typing in one paragraph, a Replace All, its undo / redo): the pages as they were bound each pass's blocks (measurePass)
    // ... and an edit that changed it: those after it moved by as much. No more is aimed at than the pages shown need (isEditReplaced): LibreOffice formats
    // the visible pages and leaves the rest to the idle layout (layact.cxx SwLayAction::IsShortCut)
    const old: OldPages = { oldLast, newLast, aim: restart && shownEnd && !untilJoined ? this.pagesToShown(restart, shownEnd, oldLast, newLast) : this.pagesPerPass }
    let pass: Awaited<ReturnType<PagedLayout['measurePass']>> = null
    // a failed pass still renumbers (the layout goes on from the cut).
    // A later edit splices the block cache under the pass (its fetches are dropped, so a block can come back "not
    // delivered"): that pass was overtaken, not failed, and is not an error - measured again while the numbering holds.
    if (restart) this.editPasses++
    for (let tries = 1; restart && pass === null && isNumbered(); tries++) try {
      epoch = this.editEpoch
      pass = await this.measurePass(restart.start, old)
      if (pass === null) break                                                     // the index has not reached further yet
      for (let more = 0; pass.next && !this.isEditReplaced(pass.pages, pass.next, first, oldLast, newLast, shownEnd, untilJoined) && more < MAX_MORE_EDIT_PASSES && isNumbered(); more++) {
        // past what the pages shown held: one page more is what the check above waits for
        if (shownEnd && !untilJoined && compareStarts(pass.next, shownEnd) >= 0) old.aim = 1
        const following: { pages: PagedMeasuredPage[]; next: PageStart | null; end: number } | null = await this.measurePass(pass.next, old)
        if (!following) break
        if ((more + 1) % EDIT_PASSES_PER_TURN === 0) await new Promise(resolve => setTimeout(resolve))
        pass = { ...following, pages: [...pass.pages, ...following.pages] }
      }
    } catch (error) {
      // a fetch an edit made pointless says nothing about the pages: measured again while the numbering holds, never cut
      // without a replacement. A block its splice dropped (BlockNotDeliveredError after a later edit), or the host's own word
      // (staleFetch): the content changed under the fetch - the edit typed just before comes back from the file -, or the fetch
      // began before the file had the edit (this try waits for that). Any other failure, or no end to these, is logged.
      const isStale = typeof error === 'object' && error !== null && (error as { staleFetch?: unknown }).staleFetch === true
      if ((isStale || (isSupersededFetchError(error) && epoch !== this.editEpoch)) && tries < MAX_EDIT_TRIES) {
        pass = null
        this.editRetries++
        if (tries > 1) await new Promise(resolve => setTimeout(resolve, EDIT_RETRY_WAIT))
        continue
      }
      if (isNumbered()) console.error('PagedLayout: measuring an edit failed', { tries }, error)
      break
    }
    if (!isNumbered()) return null
    return () => {
      this.version++
      const delta = newLast - oldLast
      const move = (block: number) => block > oldLast ? block + delta : block
      const endOf = (next: PageStart) => next.block + (next.offset > 0 ? 1 : 0)
      // the cut found again on the regions as they are now (the view measures nothing else meanwhile: the same one)
      const cut = this.editRestart(first, oldLast)
      // the runs only: no gap is ever made before pages laid out, and the one after the last page is found again (refreshBlockCount)
      const regions: PagedRegion[] = []
      let cutIndex = -1
      for (const region of this.regions) {
        if (region.kind === 'gap') continue
        const run = region.run
        if (cut !== null && cut.run === run) {
          const oldNext = run.next
          const after = run.pages.pagesAfter(first, oldLast, delta)
          run.pages.truncate(cut.pageIndex)
          run.next = cut.start
          cutIndex = regions.length
          regions.push(region)
          if (after.length > 0) regions.push({ kind: 'run', run: { pages: after, next: oldNext && { ...oldNext, block: move(oldNext.block) } } })
          continue
        }
        const runEnd = run.next === null ? Number.MAX_SAFE_INTEGER : endOf(run.next)
        if (runEnd <= first) { regions.push(region); continue }                        // wholly before the edit
        // its pages after the edited blocks stay, renumbered; the run before it goes on over the others
        const after = run.pages.pagesAfter(first, oldLast, delta)
        if (after.length > 0) regions.push({ kind: 'run', run: { pages: after, next: run.next && { ...run.next, block: move(run.next.block) } } })
      }
      this.regions = regions
      this.seenCount = -1
      this.refreshBlockCount()
      this.lastEditPages = null
      if (cutIndex >= 0 && pass && restart && cut && sameStart(cut.start, restart.start)) {
        const isJoined = this.appendPages(cutIndex, pass.pages, pass.next)
        // joined to the pages after the edit (they were taken into the cut run): only the pass's pages changed
        if (isJoined) this.lastEditPages = pass.pages.reduce((sum, page) => sum + 1 + (page.start.blanksBefore ?? 0), 1)
      }
      return true
    }
  }

  /**
   * Where an edit of block `first` is measured again from: the run covering the block, and the start of the page before the
   * one where the block starts (keep-with-next and widows can pull its lines back). Where the edit's first block starts on no page
   * yet, but pages after that place start in the edited blocks (typing in a paragraph that began before the first page kept, a
   * Backspace that takes it into the one before), the start of that block: the pages the reader edits stay in view, and the work
   * is theirs, however many blocks before them are not laid out yet. Null when no page holds the edited blocks: nothing to redo.
   */
  private editRestart(first: number, oldLast: number): { run: PagedRun; pageIndex: number; start: PageStart } | null {
    for (const region of this.regions) {
      if (region.kind !== 'run' || region.run.pages.length === 0) continue
      const run = region.run, pages = run.pages
      if (pages.blockAt(0) > oldLast) continue
      if (pages.compareStartAt(0, blockStart(first)) > 0) return { run, pageIndex: 0, start: blockStart(first) }
      const covers = run.next === null || run.next.block > first || (run.next.block === first && run.next.offset > 0)
      if (!covers) continue
      // the last page starting at or before the block's start (binary search: the starts are in order)
      const probe = blockStart(first)
      let low = 0, high = pages.length - 1, page = 0
      while (low <= high) {
        const middle = (low + high) >> 1
        if (pages.compareStartAt(middle, probe) <= 0) { page = middle; low = middle + 1 } else high = middle - 1
      }
      const pageIndex = Math.max(0, page - 1)
      return { run, pageIndex, start: pages.startAt(pageIndex) }
    }
    return null
  }

  /** Lays out the first pages: nothing is laid out yet. */
  async planStart(): Promise<PagedChange | null> {
    const epoch = this.editEpoch
    const start = blockStart(0)
    const pass = await this.measurePass(start)
    if (!pass) return null
    return () => {
      if (epoch !== this.editEpoch) return true                                    // measured before an edit: measured again after it
      if (this.regions[0]?.kind !== 'gap') return false
      this.regions.unshift({ kind: 'run', run: { pages: new PagedPageList(), next: start } })
      this.appendPages(0, pass.pages, pass.next)
      this.calibrate(pass)
      return true
    }
  }

  /**
   * The end (exclusive) of the blocks the measured pages from `start` over `pages` pages held: one past the block where the
   * page after them starts (it holds that page's first lines too). `start` and the end are numbered as after the edit, the pages as before it. Null when
   * no run holds `start`, the run ends sooner, or it ends inside the edited blocks.
   */
  private oldPagesEnd(start: PageStart, pages: number, { oldLast, newLast }: OldPages): number | null {
    start = beforeEdit(start, oldLast, newLast)
    for (const region of this.regions) {
      if (region.kind !== 'run' || region.run.pages.length === 0) continue
      const list = region.run.pages
      if (list.compareStartAt(0, start) > 0 || (region.run.next !== null && compareStarts(region.run.next, start) <= 0)) continue
      let low = 0, high = list.length - 1, at = -1
      while (low <= high) {
        const middle = (low + high) >> 1
        if (list.compareStartAt(middle, start) <= 0) { at = middle; low = middle + 1 } else high = middle - 1
      }
      const target = at + pages
      if (target >= list.length) return null
      const block = list.blockAt(target)
      return newLast === oldLast ? block + 1 : block > oldLast ? block + newLast - oldLast + 1 : null
    }
    return null
  }

  /** The pages an edit's pass aims at (measurePass takes one more): those from the page it is measured from to `shownEnd`, and one that starts past it. An edit after the
   * pages shown (another view's, an undo) needs none of them: a pass as long as the background layout's, so its paragraph is on pages up to its end, or 6 pages of it. */
  private pagesToShown({ run, pageIndex }: { run: PagedRun; pageIndex: number }, shownEnd: PageStart, oldLast: number, newLast: number): number {
    const end = beforeEdit(shownEnd, oldLast, newLast)
    if (run.pages.compareStartAt(pageIndex, end) >= 0) return this.pagesPerPass
    let pages = 1
    while (pages < this.pagesPerPass && pageIndex + pages - 1 < run.pages.length && run.pages.compareStartAt(pageIndex + pages - 1, end) < 0) pages++
    return pages
  }

  /** Blocks laid out themselves and passes, those tried again because their first page was not decided, and those that then laid out every block (tests). */
  readonly keptCounts = { blocks: 0, passes: 0, again: 0, whole: 0 }
  /** Lays out every block after each shortened flow and counts the page starts and note lines that differ: [compared, different]. Tests only, never in the app. */
  verifyKept = false
  readonly keptChecks = [0, 0]
  /** The last flow laid out had kept boxes: its time says nothing of a whole one's. */
  private wasShortened = false

  /**
   * One flow from `start`, every page end laid out and the blocks between of known height as boxes (pagedKeptHeights.ts): what it costs follows the
   * pages and the changed blocks, not the blocks on the pages. Its pages up to the first undecided one are the whole flow's; the pass that comes
   * after goes on from there, its place then known exactly. When not even the first page is decided, its end is laid out where it now shows.
   */
  private layOut(geometry: PageGeometry, start: PageStart, items: FlowItem[], isEnd: boolean, height: number, previousHtml: string | undefined, kind: MeasuredKind): MeasuredPass {
    // blocks read before an edit that came meanwhile stand under the old numbers (the pass is thrown away, planBlocksChanged isNumbered, planExtend): their
    // heights are another block's in the cache
    const isCurrent = items.every(item => this.cache.isHeldAs(item.index, item.html)) && (previousHtml === undefined || this.cache.isHeldAs(start.block - 1, previousHtml))
    const learn = isCurrent ? (index: number, block: BlockHeight) => this.cache.keepHeight(index, block) : undefined
    const real: [number, number][] = []
    for (let tries = 1; ; tries++) {
      const flow = tries > MAX_KEPT_TRIES || !isCurrent ? items : this.shortened(geometry, start, items, height, real)
      const pass = this.measurer.measure(geometry, this.sections, start, flow, isEnd, height, previousHtml, learn)
      this.counted(pass, kind)
      this.wasShortened = flow !== items
      this.keptCounts.passes++
      for (const item of flow) if (!item.kept) this.keptCounts.blocks++
      if (tries > MAX_KEPT_TRIES) this.keptCounts.whole++
      if (pass.undecidedAt === undefined || pass.starts.length > 1) {
        if (this.verifyKept && this.wasShortened) this.compareWhole(pass, this.measurer.measure(geometry, this.sections, start, items, isEnd, height, previousHtml))
        return pass
      }
      this.keptCounts.again++
      real.push([pass.undecidedAt - 4, pass.undecidedAt + 5])
    }
  }

  private shortened(geometry: PageGeometry, start: PageStart, items: FlowItem[], bodyHeight: number, real: [number, number][]): readonly FlowItem[] {
    if (!items.some(item => this.cache.heightOf(item.index)?.isExact)) return items
    const sections = this.sections, keys = new Map<number, string>()
    const heightOf = (index: number) => {
      const height = this.cache.heightOf(index)
      if (!height) return undefined
      const section = sectionIndexAt(sections, index)
      let key = keys.get(section)
      if (key === undefined) keys.set(section, key = this.measurer.heightKey(geometry, sections[section]!))
      return height.key === key ? height : undefined
    }
    return shortenFlow({ items, start, bodyHeight, unitsPerPixel: this.measurer.unitsPerPixel(), heightOf, real,
      estimate: index => this.weight(index, index + 1) / this.weightPerPage * geometry.bodyHeight,
      isFirstOfSection: index => sections[sectionIndexAt(sections, index)]!.firstBlockIndex === index })
  }

  private compareWhole(pass: MeasuredPass, whole: MeasuredPass): void {
    const told = (one: MeasuredPass) => JSON.stringify([one.starts.slice(0, pass.starts.length), pass.isComplete ? [one.starts.length, one.trailingBlanks] : null,
      [...one.footnotes].filter(([page]) => pass.isComplete || page < pass.starts.length - 1)])
    this.keptChecks[0]!++
    if (told(pass) === told(whole)) return
    this.keptChecks[1]!++
    console.error('[paged] kept heights laid out other pages', told(pass), told(whole))
  }

  /** Set while cutAtSection lays its page out again (its passes are counted apart). */
  private measuringSectionCut = false

  /** A measuring pass's time and laid-out height, counted under `kind`. */
  private counted(pass: MeasuredPass, kind: MeasuredKind): void {
    this.measureMilliseconds += pass.milliseconds
    this.passes++
    this.measurer.measured[kind]! += pass.laidOutHeight
    this.measurer.measuredColumns[kind]! += pass.laidOutColumnsHeight
  }

  /** Content laid out per page kept (1 = every page laid out once), its parts by MeasuredKind, and the total counting whole columns. */
  measurementsPerPage(): { total: number; byKind: number[]; columns: number } {
    const kept = Math.max(1, this.keptBodyHeight)
    const byKind = [...this.measurer.measured].map(height => height / kept)
    const columns = [...this.measurer.measuredColumns].reduce((sum, height) => sum + height, 0) / kept
    return { total: byKind.reduce((sum, value) => sum + value, 0), byKind, columns }
  }

  private calibrate(pass: { pages: PagedMeasuredPage[]; next: PageStart | null; end: number }): void {
    if (pass.pages.length === 0) return
    for (const page of pass.pages) this.keptBodyHeight += page.geometry.bodyHeight
    const first = pass.pages[0]!.start.block
    const measuredEnd = pass.next === null ? pass.end : pass.next.block
    // pages inside one block (a long table) measure no block's weight: counting them would drive the estimate to 0, and a
    // pass's block range (wanted = pages x weight per page) could then never grow
    if (measuredEnd <= first) return
    this.measuredWeight += this.weight(first, measuredEnd)
    this.measuredPages += pass.pages.length
    if (this.measuredPages >= 3) this.weightPerPage = this.measuredWeight / this.measuredPages
  }

  /**
   * Adds measured pages (and the next start) to the run at `index`, from the gap after it; where the pages reach the
   * run after it, its pages before the reached start are dropped (they are from before the edit) and the two runs join where a page start is the same in both: true then (the pages from there on are the ones already there).
   */
  private appendPages(index: number, pages: PagedMeasuredPage[], next: PageStart | null): boolean {
    this.version++
    const run = (this.regions[index] as { kind: 'run'; run: PagedRun }).run
    for (const page of pages) {
      if (run.next && compareStarts(page.start, run.next) < 0) continue          // already measured (never: a pass starts at next)
      if (this.joinFollowing(index, page.start)) return true
      run.pages.push(page.start, page.geometry, page.bodyHeight, page.notes, page.lastLineGap, page.endsAtNext)
    }
    run.next = next
    if (next === null) { this.regions.splice(index + 1); return false }               // the document's end: nothing follows
    if (this.joinFollowing(index, next)) return true
    const following = this.regions[index + 1]
    if (following?.kind === 'gap') {
      following.gap.first = Math.max(following.gap.first, next.block)
      if (following.gap.first >= following.gap.end) this.regions.splice(index + 1, 1)
    }
    return false
  }

  /** If `start` reaches the run after run `index`, drops its earlier pages (and one at `start` with other footnotes going on there); joins on an equal start. */
  private joinFollowing(index: number, start: PageStart): boolean {
    const run = (this.regions[index] as { kind: 'run'; run: PagedRun }).run
    const following = this.regions[index + 1]
    if (following?.kind !== 'run') return false
    const pages = following.run.pages
    while (pages.length > 0 && (pages.compareStartAt(0, start) < 0 || (pages.compareStartAt(0, start) === 0 && !isSamePage(pages.startAt(0), start)))) pages.dropFirst()
    if (pages.length > 0 && pages.compareStartAt(0, start) === 0) {
      // the empty pages before the joint were counted by the run that reached it
      pages.setBlanksBefore(0, start.blanksBefore ?? 0)
      run.pages.pushAll(pages)
      run.next = following.run.next
      this.regions.splice(index + 1, 1)
      return true
    }
    if (pages.length === 0) {
      // the following run lay entirely before `start`: it goes; the next one may meet `start`, else what follows is the gap
      this.regions.splice(index + 1, 1)
      const next = this.regions[index + 1]
      if (next?.kind === 'gap') next.gap.first = Math.min(next.gap.first, start.block)
      else if (!next && start.block < this.blockCount) this.regions.push({ kind: 'gap', gap: { first: start.block, end: this.blockCount } })
      return this.joinFollowing(index, start)
    }
    return false
  }

  // ── measuring ─────────────────────────────────────────────────────────────────────────────────────────────

  /** True when `start` begins its section's first page (a section that starts a new page, at its first block). */
  isSectionFirst(start: PageStart): boolean {
    if (start.offset !== 0) return false
    const sections = this.sections
    const section = sections[sectionIndexAt(sections, start.block)]!
    return section.firstBlockIndex === start.block && (start.block === 0 || startsNewPage(section))
  }

  /** The geometry a page from `start` is measured at: its section's page with the body moved by the header and footer. */
  measuringGeometry(start: PageStart): PageGeometry {
    const sections = this.sections
    return this.headers.bodyGeometry(sections[sectionIndexAt(sections, start.block)]!, this.isSectionFirst(start))
  }

  /**
   * One measuring pass from `start`: the pages found, and where the next pass starts (null = the document's end). Pages
   * without footnotes come from one layout at the full body height. The pass ends early where a page needs a layout of its
   * own: a page with a footnote reference or a continued footnote (laid out again with its notes taken off the body,
   * footnoteFixpoint), a page whose body differs (a section's first page with its own header), a page that starts inside a
   * table and repeats its header rows.
   */
  /**
   * `isInterrupted`: the background layout's own pass only - checked once its blocks have come (a read can wait behind an edit
   * in the service): when true nothing is measured and INTERRUPTED comes back, as SwLayAction stops at IsInterrupt between
   * frames. An edit's passes never give way.
   */
  private async measurePass(start: PageStart, old?: OldPages): Promise<{ pages: PagedMeasuredPage[]; next: PageStart | null; end: number } | null>
  private async measurePass(start: PageStart, old: undefined, isInterrupted: () => boolean): Promise<{ pages: PagedMeasuredPage[]; next: PageStart | null; end: number } | null | typeof INTERRUPTED>
  private async measurePass(start: PageStart, old?: OldPages, isInterrupted?: () => boolean): Promise<{ pages: PagedMeasuredPage[]; next: PageStart | null; end: number } | null | typeof INTERRUPTED> {
    // the start's own section must be final before its paper is read
    while (!this.source.isIndexComplete() && this.settledBlockCount <= start.block) {
      const known = this.blockCount
      await this.source.scan(5000)
      if (this.blockCount === known && !this.source.isIndexComplete()) break
      this.refreshBlockCount()
    }
    const baseKey = this.geometryAt(start.block).key
    const aim = Math.min(this.pagesPerPass, old?.aim ?? this.pagesPerPass)
    let wanted = (aim + 1) * this.weightPerPage
    let isFirstTry = true
    // an edit: the pages laid out before it still say where the aimed-at pages end (as LibreOffice's
    // frames keep their place until formatted again, SwLayAction::FormatContent). The weight estimate alone can miss a stretch
    // of light blocks by several times (measured: a pass aimed at 3 pages laid out 12, 70-90 ms in one frame). A first try
    // that comes out short grows past this bound as without it.
    const oldEnd = old ? this.oldPagesEnd(start, aim + 1, old) : null
    for (;;) {
      const sections = this.sections
      const reach = this.settledBlockCount
      // blocks from the start: same paper, about pagesPerPass pages of weight
      let end = start.block + 1
      let endsAtBoundary = false
      const isGeometryBoundary = (block: number) => {
        const section = sections[sectionIndexAt(sections, block)]!
        return section.firstBlockIndex === block && startsNewPage(section) && pageGeometry(section).key !== baseKey
      }
      while (end < reach && end - start.block < MAX_BLOCKS_PER_PASS && this.weight(start.block, end) < wanted && (oldEnd === null || !isFirstTry || end < oldEnd)) {
        if (isGeometryBoundary(end)) { endsAtBoundary = true; break }
        end++
      }
      if (!endsAtBoundary && end < reach) endsAtBoundary = isGeometryBoundary(end)
      const reachesEnd = end >= reach
      if (reachesEnd && !this.source.isIndexComplete()) {
        await this.source.scan(5000)
        this.refreshBlockCount()
        if (this.settledBlockCount > end || this.source.isIndexComplete()) continue
      }
      // the headers and footers of every section the pass touches, before any body height is known
      const touched = new Set<number>()
      for (let i = sectionIndexAt(sections, start.block); i < sections.length && sections[i]!.firstBlockIndex < end; i++) touched.add(i)
      await Promise.all([...[...touched].map(i => this.headers.prepare(sections[i]!)), this.prepareSeparator()])
      // from the block before the start: its space after spaces the first block (buildFlow previousHtml)
      const blocks = await this.cache.get(Math.max(0, start.block - 1), end - Math.max(0, start.block - 1))
      this.weighRead(blocks)
      if (isInterrupted?.()) {
        this.interruptedPasses++
        // the live test's log (set by the test rig only): whether a background pass's blocks came back after a key and were dropped
        if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings) {
          performance.measure(`paged pass ${start.block}-${end} given up for input`, { start: performance.now(), end: performance.now() })
          console.debug(`[paged] background pass ${start.block}-${end} given up for input (${this.interruptedPasses} so far)`)
        }
        return INTERRUPTED
      }
      // the next pass's blocks are asked for now, while this one measures (one request, nothing waits on it)
      if (end < this.blockCount) void this.cache.get(end, Math.max(1, end - start.block)).catch(() => {})   // a failure shows when the next pass asks for them itself
      for (const carried of start.carry ?? []) if (!blocks.some(block => block.index === carried.block)) blocks.push(...await this.cache.get(carried.block, 1))
      const items = blocks.filter(block => block.index >= start.block).map(block => ({ index: block.index, html: block.html }))
      const isEnd = endsAtBoundary || (reachesEnd && this.source.isIndexComplete())
      const geometry = this.measuringGeometry(start)
      const nextAfterAll = endsAtBoundary ? blockStart(end) : null
      if (start.carry?.length) {
        // the page holds at most about the blocks of two pages' weight (it loses room to the continued notes): laid out alone
        // over those, not over the whole pass (the fixpoint lays it out up to MAX_FOOTNOTE_PASSES times)
        const room = 2 * wanted / (aim + 1)
        let limit = start.block + 1
        while (limit < end && this.weight(start.block, limit) < room) limit++
        limit = Math.min(end, limit + 3)
        let page = this.footnoteFixpoint(geometry, start, blocks.filter(block => block.index < limit), isEnd && limit >= end)
        // the page held more than the estimate: laid out over the whole pass's blocks after all
        if (page.next === null && limit < end) page = this.footnoteFixpoint(geometry, start, blocks, isEnd)
        const sectionCut = this.continuousSectionAfterNotes(start, page)
        if (sectionCut !== null) return this.cutAtSection(geometry, start, blocks, sectionCut, end)
        // (the next try goes past the bounds of the first one: with them it would read the same blocks again, without end)
        isFirstTry = false
        if (page.next === null && !isEnd) { wanted *= 2; if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) continue; return null }
        return { pages: [page.page], next: page.next ?? this.nextAfterNotes(geometry, start, blocks, page.carry, nextAfterAll), end }
      }
      const previousHtml = blocks.find(block => block.index === start.block - 1)?.html
      // a pass that meets a footnote reference is cut at the first page holding one: laid out first only to a page past the
      // first block with a footnote (noteBoundedPass); the whole pass when that layout does not decide the same pages
      const laying = performance.now()
      const laidOutBefore = this.keptCounts.blocks
      const bounded = isFirstTry ? this.noteBoundedPass(geometry, start, blocks.filter(block => block.index >= start.block), end, previousHtml) : null
      const pass = bounded?.pass ?? this.layOut(geometry, start, items, isEnd, geometry.bodyHeight, previousHtml, MeasuredKind.Pass)
      // (a flow with kept boxes tells nothing of what a whole one takes)
      if (!this.wasShortened) this.passTook(performance.now() - laying, pass.starts.length)
      // the live test's frame log: each pass's pages and cost (set by the test rig only)
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings)
        performance.measure(`paged pass ${start.block}-${end} ${pass.starts.length} pages (aim ${aim}), ${this.keptCounts.blocks - laidOutBefore} blocks laid out`, { start: laying, end: performance.now() })
      isFirstTry = false
      if (!pass.isComplete && pass.starts.length < 2) {
        if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) { wanted *= 2; continue }
        if (!isEnd) return null                                                  // the index has not reached further yet: try later
      }
      const pageCount = pass.isComplete ? pass.starts.length : pass.starts.length - 1
      // the first later page that needs a layout of its own
      let cut = pageCount
      for (let k = 1; k < pageCount; k++) {
        if (pass.starts[k]!.repeatsHeader || pass.starts[k]!.cutsTable || this.measuringGeometry(pass.starts[k]!).key !== geometry.key) { cut = k; break }
      }
      // a page that ends before a floating object's line: the first one does so in this flow, a later one in a pass of its own
      if (pass.floatCut !== undefined) cut = Math.min(cut, Math.max(1, pass.floatCut))
      const firstNotePage = [...pass.footnotes.keys()].filter(column => column < cut).sort((a, b) => a - b)[0]
      if (firstNotePage === 0) {
        // the note page alone: its text only shrinks below what the full-height layout put on it, so the blocks up to the
        // next page's start (plus a few for keep-with-next and widows) are all it can hold
        const limit = pass.starts.length > 1 ? Math.min(end, pass.starts[1]!.block + 3) : end
        // the bounded pass over exactly the blocks below the limit is the fixpoint's first layout (full height, same flow)
        const firstLayout = bounded && bounded.end === limit ? pass : undefined
        let page = this.footnoteFixpoint(geometry, start, blocks.filter(block => block.index < limit), isEnd && limit >= end, firstLayout)
        // headings kept with a text past those blocks, whose floating object does not fit here: they stayed on this page without it, and no page came after
        if (page.next === null && limit < end) page = this.footnoteFixpoint(geometry, start, blocks, isEnd)
        const sectionCut = this.continuousSectionAfterNotes(start, page)
        if (sectionCut !== null) return this.cutAtSection(geometry, start, blocks, sectionCut, end)
        if (page.next === null && !isEnd) { wanted *= 2; if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) continue; return null }
        return { pages: [page.page], next: page.next ?? this.nextAfterNotes(geometry, start, blocks, page.carry, nextAfterAll), end }
      }
      if (firstNotePage !== undefined && firstNotePage < cut) cut = firstNotePage
      // the note page the next pass starts at, and its next page's start here: the next pass's bounded layout ends there
      if (firstNotePage !== undefined && firstNotePage === cut && firstNotePage + 1 < pass.starts.length) this.notePageAhead = { start: pass.starts[firstNotePage]!, next: pass.starts[firstNotePage + 1]! }
      const pages = pass.starts.slice(0, cut).map((s, i) => ({ start: s, geometry, bodyHeight: geometry.bodyHeight, notes: [], endsAtNext: i === pass.floatCut }))
      // a forced break right before a new-page section leaves empty pages: the section's first page counts them
      const nextAtBoundary = nextAfterAll && pass.trailingBlanks > 0 ? { ...nextAfterAll, blanksBefore: pass.trailingBlanks } : nextAfterAll
      const next = cut < pageCount ? pass.starts[cut]! : pass.isComplete ? nextAtBoundary : pass.starts[pageCount]!
      return { pages, next, end }
    }
  }

  /** A note page found by a pass (laid out there at full height in the pass's flow) and the start of the page after it. */
  private notePageAhead: { start: PageStart; next: PageStart } | null = null

  /**
   * The pass laid out only up to about a page past its first block with a footnote, when that decides the same pages as the
   * whole pass: a pass is cut at its first page with a footnote reference (footnoteFixpoint lays that page out on its own), so
   * the pages after it were laid out for nothing. Chromium breaks a column by what is in it and at its end - the block cut
   * there whole, the next blocks' keep / avoid and widows - so a column whose next column starts at block b lays out the same
   * when the flow holds the blocks through b + 2 (the bound footnote pages use already, limit below). The layout decides when
   * its first note page's next page starts at least 3 blocks before its end, and the end splits no paragraph of inline blocks
   * and no section of columns (balanced over all of its blocks). Null: no footnote, or not decided - the whole pass is laid out.
   */
  private noteBoundedPass(geometry: PageGeometry, start: PageStart, items: { index: number; html: string; notes?: { kind: string }[] }[], end: number,
                          previousHtml: string | undefined): { pass: MeasuredPass; end: number } | null {
    const noteBlock = items.find(item => item.notes?.some(note => note.kind === 'footnote'))?.index
    if (noteBlock === undefined) return null
    // the page after the note page as the pass before saw it (where this pass starts), else about a page of weight on
    const ahead = this.notePageAhead && sameStart(this.notePageAhead.start, start) ? this.notePageAhead.next : null
    this.notePageAhead = null
    let bound: number
    if (ahead) bound = ahead.block + 3
    else {
      bound = noteBlock + 1
      while (bound < end && this.weight(noteBlock, bound) < this.weightPerPage) bound++
      bound += 3
    }
    if (bound >= end || !this.isFlowEnd(items, bound)) return null
    const pass = this.layOut(geometry, start, items.filter(item => item.index < bound), false, geometry.bodyHeight, previousHtml, MeasuredKind.Pass)
    const pageCount = pass.starts.length - 1
    let cut = pageCount
    for (let k = 1; k < pageCount; k++) {
      if (pass.starts[k]!.repeatsHeader || pass.starts[k]!.cutsTable || this.measuringGeometry(pass.starts[k]!).key !== geometry.key) { cut = k; break }
    }
    const firstNotePage = [...pass.footnotes.keys()].filter(column => column < cut).sort((a, b) => a - b)[0]
    // decided: the note page and every column before it laid out as in the whole pass (its next page's start, 3 blocks
    // inside the flow's end)
    if (firstNotePage === undefined || firstNotePage + 1 >= pass.starts.length || pass.starts[firstNotePage + 1]!.block + 3 > bound) return null
    return { pass, end: bound }
  }

  /** True when the flow of `items` may end before block `end`: it continues no paragraph of inline blocks and splits no section of columns. */
  private isFlowEnd(items: { index: number; html: string }[], end: number): boolean {
    const after = items.find(item => item.index === end)
    if (!after || /^\s*<[^>]*\bdata-paged-inline\b/.test(after.html)) return false
    const sections = this.sections
    const section = sectionIndexAt(sections, end)
    if (section !== sectionIndexAt(sections, end - 1)) return true
    return sectionColumns(sections[section]!, section === sections.length - 1).count <= 1
  }

  /**
   * Where the pages go on after one that holds the last of the text up to a section's page break (`boundary`) or the document's end (null). Notes it has no room for go on there: on that
   * section's first page, or on a page of their own, as LibreOffice puts one in where none follows (ftnfrm.cxx SwFrame::GetNextFootnoteLeaf: InsertPage).
   */
  private nextAfterNotes(geometry: PageGeometry, start: PageStart, blocks: readonly FlowItem[], carry: NoteCarry[], boundary: PageStart | null): PageStart | null {
    if (carry.length === 0) return boundary
    return { ...(boundary ?? this.measurer.startAfter(blocks.find(block => block.index === this.blockCount - 1)!, this.sections, geometry, start)), carry }
  }

  /**
   * The footnote page laid out again without the continuous section starting at block `sectionCut`: what it holds ends there
   * at the latest. Its own next start when that is earlier (a reference line that moved on with its note), else the section's
   * first block; a note cut at the page's foot goes on there (its carry).
   */
  private cutAtSection(geometry: PageGeometry, start: PageStart, blocks: { index: number; html: string; notes?: { kind: string; html: string }[] }[],
                       sectionCut: number, end: number): { pages: PagedMeasuredPage[]; next: PageStart; end: number } {
    this.measuringSectionCut = true
    let relaid
    try { relaid = this.footnoteFixpoint(geometry, start, blocks.filter(block => block.index < sectionCut), true) } finally { this.measuringSectionCut = false }
    const sectionStart = blockStart(sectionCut)
    const next = relaid.next && compareStarts(relaid.next, sectionStart) < 0 ? relaid.next
               : relaid.carry.length > 0 ? { ...sectionStart, carry: relaid.carry } : sectionStart
    return { pages: [relaid.page], next, end }
  }

  /**
   * A continuous section that starts on a page holding footnote references from before it starts the next page instead, as
   * Word lays it out (word-pdf.yml page starts: continuous-note-before-v1.docx - a note in the paragraph that ends section 1 -
   * is 4 pages, continuous-note-after-v1 / continuous-no-notes-v1 - a note only after the break, or none - are 3). The first
   * block of such a section on this page (after its start, before the next page's), or null.
   */
  private continuousSectionAfterNotes(start: PageStart, page: { page: PagedMeasuredPage; next: PageStart | null }): number | null {
    const carried = new Set((start.carry ?? []).map(note => `${note.block}:${note.ordinal}`))
    const referenced = page.page.notes.filter(note => !carried.has(`${note.block}:${note.ordinal}`)).map(note => note.block)
    if (referenced.length === 0) return null
    const nextBlock = page.next === null ? Number.MAX_SAFE_INTEGER : page.next.offset > 0 ? page.next.block + 1 : page.next.block
    for (const section of this.sections) {
      const first = section.firstBlockIndex
      if (first <= start.block || first >= nextBlock || section.start !== 'Continuous') continue
      if (referenced.some(block => block < first)) return first
    }
    return null
  }

  /**
   * Word's multiple line spacing puts a line's gap after the line, so the page's last line needs only its text height
   * (PagedMeasurer.nextPageFirstLineGap; Word's PDF of hon-yosef.doc page 5: its last line's text ends at 615.3 pt, the
   * separator at 615.76 pt, the line's gap below that). The next page's first line comes onto this page when it fits so and
   * its notes still fit; the body height (the notes area's top) stays, and the page is drawn with the gap below it (lastLineGapAt): drawn at the body height
   * alone, Chromium 147 put a table row with that line on the next page, which began after it, and the row was on neither (abi11870-2.odt).
   */
  private withLastLineGap(geometry: PageGeometry, start: PageStart, items: { index: number; html: string }[], isEnd: boolean,
                          blocks: { index: number; html: string }[], chosen: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[]; lastLineGap?: number },
                          needOf: (references: MeasuredNoteReference[]) => number, full: number) {
    const next = chosen.pass.starts[1]
    if (!next || chosen.pass.starts.length < 2) return chosen
    // a page whose notes already fill the notes area (a cut note) has no room for another reference's notes either
    if (needOf(chosen.references) > full - chosen.height + 0.5) return chosen
    const previousHtml = blocks.find(block => block.index === start.block - 1)?.html
    const measure = (height: number) => this.layOut(geometry, start, items, isEnd, height, previousHtml, MeasuredKind.LastLineGap)
    // the chosen layout in the measuring box again (another pass may have come after it; when none did, the box holds it)
    const again = this.measurer.isShowing(chosen.pass) ? chosen.pass : measure(chosen.height)
    const gap = this.measurer.nextPageFirstLineGap(geometry, again.starts[1] ?? next)
    if (gap < 0.5 || chosen.height + gap > full + 0.5) return chosen
    const pass = measure(chosen.height + gap)
    const moved = pass.starts[1]
    // one more line: of the same block, or its last line (the next page then starts at the following block); never a
    // further block (an empty paragraph, a space before dropped at the top)
    // (letters came up: a place without text further down the same block, named by its height, is an empty paragraph that went whole)
    const oneLine = moved && (moved.block === next.block ? textBeforeStart(moved.offset) > textBeforeStart(next.offset) : moved.block === next.block + 1 && moved.offset === 0)
    if (!moved || !oneLine) return chosen
    // the line came up only when its text ends above the notes' top (Word's PDF of hon-yosef.doc: page 5's last line's
    // text ends 0.46 pt above the notes, page 2's next line's would end 1.4 pt below them and goes on)
    const textBottom = this.measurer.firstColumnLastTextBottom(geometry)
    if (textBottom === null || textBottom > chosen.height + 0.5) return chosen
    const references = pass.footnotes.get(0) ?? []
    if (needOf(references) > full - chosen.height + 0.5) return chosen
    return { height: chosen.height, pass, references, lastLineGap: gap }
  }

  /**
   * One page with footnotes, LibreOffice's rules (docs/paged-view/research-libreoffice-pagination.md §3): the notes of the
   * references on the page (after any continued from the page before) come off the body; the body keeps at least
   * footnoteBodyMinimum of the page (ftnfrm.cxx:2721-2724); when the notes do not fit, the last reference's line moves to the
   * next page with its note, unless it is the page's first line (txtftn.cxx:867-919) - then the notes are cut where the
   * page ends and continue at the next page's foot (ftnfrm.cxx AddChained). Laid out again until the height settles; of the
   * layouts whose notes fit, the tallest body wins.
   */
  private footnoteFixpoint(geometry: PageGeometry, start: PageStart, blocks: { index: number; html: string; notes?: { kind: string; html: string }[] }[],
                           isEnd: boolean, firstLayout?: MeasuredPass): { page: PagedMeasuredPage; next: PageStart | null; carry: NoteCarry[] } {
    const items = blocks.filter(block => block.index >= start.block).map(block => ({ index: block.index, html: block.html }))
    const full = geometry.bodyHeight
    const minimum = full * this.footnoteBodyMinimum
    const noteHeight = (block: number, ordinal: number) => {
      const key = `${block}:${ordinal}:${geometry.bodyWidth}`
      let height = this.noteHeights.get(key)
      if (height === undefined) {
        const notes = blocks.find(b => b.index === block)?.notes?.filter(note => note.kind === 'footnote') ?? []
        height = notes[ordinal] ? this.measurer.noteHeight(notes[ordinal].html, geometry.bodyWidth) : 0
        if (this.noteHeights.size > 20000) this.noteHeights.clear()
        this.noteHeights.set(key, height)
      }
      return height
    }
    const carried = (start.carry ?? []).map(c => ({ ...c, height: Math.max(0, noteHeight(c.block, c.ordinal) - c.shown) }))
    const carriedNeed = carried.reduce((sum, c) => sum + c.height, 0)
    // every note's space after counts, the last one's too (Word's PDF of hon-yosef.doc: pages 2 and 4's notes areas are the
    // separator plus every note's lines and space after, to the bottom margin)
    const needOf = (references: MeasuredNoteReference[]) =>
      references.length === 0 && carried.length === 0 ? 0 : this.separatorHeight(geometry.bodyWidth) + carriedNeed + references.reduce((sum, r) => sum + noteHeight(r.block, r.ordinal), 0)
    // where a page may cut a note (PagedMeasurer.noteLines), asked only for one that does not fit whole
    const linesOf = (block: number, ordinal: number) => {
      const key = `${block}:${ordinal}:${geometry.bodyWidth}`
      let lines = this.noteLines.get(key)
      if (lines === undefined) {
        const notes = blocks.find(b => b.index === block)?.notes?.filter(note => note.kind === 'footnote') ?? []
        lines = notes[ordinal] ? this.measurer.noteLines(notes[ordinal].html, geometry.bodyWidth) : { lines: [], leastHeight: 0 }
        if (this.noteLines.size > 20000) this.noteLines.clear()
        this.noteLines.set(key, lines)
      }
      return lines
    }
    // the least of a note this page takes
    const firstLines = (block: number, ordinal: number) => linesOf(block, ordinal).leastHeight
    let height = Math.max(minimum, full - (carried.length ? this.separatorHeight(geometry.bodyWidth) + carriedNeed : 0))
    let best: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[] } | null = null
    let last: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[] } | null = null
    // a page whose last reference line's notes do not all fit (Word's PDFs: test-data/paged-notes/*-v1.docx keep the line and cut
    // its note, the body ending at that line; hon-yosef.doc page 4 keeps the line, moves the note whose first two lines do not
    // fit whole to the next page and fills the body on)
    let cut: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[] } | null = null
    let cutHeight = -1, cutReference = '', cutPitch = 0, cutLine = 0, cutLimit = 0, orphanTried = false
    const tried = new Map<number, { height: number; pass: MeasuredPass; references: MeasuredNoteReference[] }>()
    const lastReferenceOf = (references: MeasuredNoteReference[]) => references.length ? `${references[references.length - 1]!.block}:${references[references.length - 1]!.ordinal}` : ''
    for (let attempt = 0; attempt < MAX_FOOTNOTE_PASSES; attempt++) {
      // the first layout at the full height may be given: the same flow laid out already (measurePass's bounded pass)
      const given = attempt === 0 && firstLayout && height === full ? firstLayout : undefined
      const pass = given ?? this.layOut(geometry, start, items, isEnd, height, blocks.find(block => block.index === start.block - 1)?.html,
        this.measuringSectionCut ? MeasuredKind.SectionCut : MeasuredKind.Fixpoint)
      const references = pass.footnotes.get(0) ?? []
      const need = needOf(references)
      last = { height, pass, references }
      tried.set(Math.round(height), last)
      if (need <= full - height + 0.5 && (!best || height > best.height)) best = last
      // the planned height keeps the planned line last (a body never grows past a measured pass here: checked all the same)
      if (Math.abs(height - cutHeight) < 0.5 && lastReferenceOf(references) === cutReference) { cut = last; break }
      // the body ending at a cut note's reference line left that line alone - a paragraph's first line, which orphan control
      // moves on - Word keeps the next line too and cuts the note shorter (its PDF of hon-yosef.doc page 17: notes 39 and 40
      // on a 4-line paragraph's first line, the body down to its second line, note 39 cut to 8 of 10 lines; one-line
      // paragraphs - test-data/paged-notes/fill-on-*-v1.docx - end at the reference line)
      // (only when the line went: another cause keeps it; the line taller stays within the planning pass and leaves the
      // line's first note its first two lines)
      const lineGone = !references.some(r => `${r.block}:${r.ordinal}` === cutReference)
      if (Math.abs(height - cutHeight) < 0.5 && cutPitch > 0 && !orphanTried && lineGone
          && cutLine + cutPitch > cutHeight + 0.5 && cutLine + cutPitch <= cutLimit + 0.5) {
        orphanTried = true
        cutHeight = cutLine + cutPitch
        height = cutHeight
        continue
      }
      let target: number
      const lastLine = references.length > 0 ? references[references.length - 1]!.lineTop : 0
      const onLine = references.filter(r => Math.abs(r.lineTop - lastLine) < 1)
      const lineBottom = Math.max(...onLine.map(r => r.lineBottom), lastLine)
      // the last reference line would not stay with all its notes
      if (need > full - minimum || (references.length > 0 && full - need < lineBottom - 0.5)) {
        const before = references.filter(r => !onLine.includes(r))
        const beforeNeed = this.separatorHeight(geometry.bodyWidth) + carriedNeed + before.reduce((sum, r) => sum + noteHeight(r.block, r.ordinal), 0)
        // the line stays when its first note gets a place: whole, or its first two lines; then the line's notes fill the notes
        // area in order, a note cut where at least its first two lines fit (the body ends at the line), else moved whole with
        // every note after it (the body takes the room the placed notes leave)
        let room = full - lineBottom - beforeNeed
        let placed = 0, isCut = false
        for (const r of onLine) {
          const whole = noteHeight(r.block, r.ordinal)
          if (whole <= room + 0.5) { room -= whole; placed++; continue }
          isCut = firstLines(r.block, r.ordinal) <= room + 0.5
          break
        }
        // the body without that line, those above it whole: to its middle (its top is that of a raised mark, over the bottom of the line above), and no notes before it lose their room
        const aboveLine = Math.min(height, Math.max(lastLine, Math.min((lastLine + lineBottom) / 2, full - needOf(before))))
        if (lastLine > 1 && lineBottom <= height + 0.5 && (placed > 0 || isCut)) {
          cutHeight = isCut ? lineBottom : Math.min(height, lineBottom + Math.max(0, room))
          cutLine = lineBottom; cutPitch = lineBottom - lastLine
          cutLimit = Math.min(height, full - beforeNeed - firstLines(onLine[0]!.block, onLine[0]!.ordinal))
          cutReference = lastReferenceOf(references)
          if (Math.abs(cutHeight - height) < 0.5) { cut = last; break }
          target = cutHeight
        } else if (need > full - minimum) {
          // the notes cannot fit: the last reference's line goes to the next page (not the page's first line)
          if (lastLine <= 1) break                                      // nothing to move: the notes are cut and continue
          target = Math.max(minimum, aboveLine)
        // the line goes to the next page with its note, and only it: the lines above it stay (txtftn.cxx SwTextFormatter::NewFootnotePortion, SetStop), also where the note would have
        // taken their room
        } else target = Math.max(minimum, full - need, aboveLine)
      } else target = Math.max(minimum, full - need)
      if (Math.abs(target - height) < 0.5) break
      const earlier = tried.get(Math.round(target))
      if (earlier) {
        // measured before: it serves as the planned cut when it keeps the planned line last
        if (Math.abs(target - cutHeight) < 0.5 && lastReferenceOf(earlier.references) === cutReference) cut = earlier
        break
      }
      height = target
    }
    let chosen: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[]; lastLineGap?: number } = cut && (!best || cut.height > best.height) ? cut : best ?? last!
    // (a page that ends before a floating object's line has room below its last line)
    if (chosen.pass.floatCut !== 0) chosen = this.withLastLineGap(geometry, start, items, isEnd, blocks, chosen, needOf, full)
    // the notes shown here, in order; what does not fit the notes area continues on the next page
    let room = full - chosen.height - this.separatorHeight(geometry.bodyWidth)
    const notes: PagedPageNote[] = []
    const carry: NoteCarry[] = []
    const all = [
      ...carried.map(c => ({ block: c.block, ordinal: c.ordinal, from: c.shown, height: c.height })),
      ...chosen.references.map(r => ({ block: r.block, ordinal: r.ordinal, from: 0, height: noteHeight(r.block, r.ordinal) })),
    ]
    for (const note of all) {
      if (carry.length > 0) { carry.push({ block: note.block, ordinal: note.ordinal, shown: note.from }); continue }
      if (note.height <= room + 0.5) { notes.push({ block: note.block, ordinal: note.ordinal, from: note.from }); room -= note.height; continue }
      // cut after the last line that fits; the room under it stands above the separator (LibreOffice: the notes' container is as high as its notes, at the page's foot)
      const { lines, leastHeight } = linesOf(note.block, note.ordinal)
      let fitting = 0, end = 0
      for (; fitting < lines.length && lines[fitting]!.end <= note.from + room + 0.5; fitting++) if (!lines[fitting]!.isAlone) end = lines[fitting]!.end
      // (only its space after does not fit: nothing of it goes on)
      if (fitting > 0 && fitting === lines.length) { notes.push({ block: note.block, ordinal: note.ordinal, from: note.from }); room = 0; continue }
      const goesOn = carried.length > 0 && note === all[0]
      if (note.from === 0 && !goesOn && room < Math.max(12, leastHeight)) end = 0
      // (a line higher than the whole notes area of a page it goes on to: cut through, or the notes would never end)
      const shown = end > note.from + 0.5 ? end - note.from : goesOn ? room : 0
      if (shown > 0) notes.push({ block: note.block, ordinal: note.ordinal, from: note.from, to: note.from + shown })
      carry.push({ block: note.block, ordinal: note.ordinal, shown: note.from + shown })
      room = 0
    }
    let next = chosen.pass.starts.length > 1 ? chosen.pass.starts[1]! : null
    if (carry.length > 0 && next) next = { ...next, carry }                           // (null: nextAfterNotes)
    return { page: { start, geometry, bodyHeight: chosen.height, lastLineGap: chosen.lastLineGap, notes, endsAtNext: chosen.pass.floatCut === 0 }, next, carry }
  }
}
