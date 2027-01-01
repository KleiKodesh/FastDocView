import { PagedWeights } from './pagedWeights'
import { mergeDirtyRanges, renumberedRanges, takeDirty, type DirtyRange } from './pagedDirtyRanges'
import type { PagedBlock, PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { DEFAULT_SECTION, pageGeometry, sectionColumns, sectionIndexAt, startsNewPage, type PageGeometry } from './pagedGeometry'
import { numberAfter } from './pagedNumbers'
import { blockStart, compareStarts, isSamePage, sameStart, textBeforeStart, type FlowItem, type NoteCarry, type PageStart } from './pagedFlow'
import { PagedHeaderFooters } from './pagedHeaders'
import { isSupersededFetchError, type PagedBlockCache } from './pagedBlockCache'
import { MeasuredKind, TABLE_EDGE, type MeasuredNoteReference, type MeasuredPass, type NoteLine, type PagedMeasurer } from './pagedMeasurer'
import { objectOf } from './pagedReach'
import { isLongTable, refusedShape, SAME_ON_SCREEN } from './pagedOwnRows'
import { placesOf, sliceFor, type TableSlice } from './pagedTableSlice'
import { shortenFlow, type BlockHeight } from './pagedKeptHeights'
import { PagedPageList, type PagedPageNote } from './pagedPageList'

export type { PagedPageNote } from './pagedPageList'

/** One page a measuring pass found, before it joins its run's page list. */
interface PagedMeasuredPage {
  start: PageStart
  /** Its printed number, counted on from the pass's first page (its side of the sheet decides its header). */
  number: number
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
  /** The browser's steps in a pixel all of it was measured in (pagedSteps.ts); 0: in more than one. */
  steps: number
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
/** The most blocks in a row that stay with the next one looked at behind an edit (restartAt): a heading or a few. */
const MOST_KEPT_APART = 8

/** Tries of a pass whose first page's end was not where the kept heights foretold it; the next one lays out every block. */
const MAX_KEPT_TRIES = 3

/** The pages laid out before an edit that made blocks up to `newLast` of those up to `oldLast`: they bound its passes; `aim`: the pages a pass aims at. */
interface OldPages { oldLast: number; newLast: number; aim: number }

/** What a measuring pass found: its pages, and where the next one starts (null: the document's end). */
interface MeasuredPages { pages: PagedMeasuredPage[]; next: PageStart | null; end: number }

/** Page starts a pass found behind its end, the first one a page that gets a layout of its own (flowAhead); where the page after them begins, their body, and the block the pass read to. */
interface FlowAhead { starts: PageStart[]; next: PageStart | null; geometry: PageGeometry; end: number }

/** Whether a page begins beside a cell over several rows, and only so needs a layout of its own: the pages behind it are those of a flow with its body and no header rows made again. */
const isBesideCell = (start: PageStart) => start.cutsTable === true && start.cut !== undefined && !start.repeatsHeader && start.handsOnRow === undefined && !start.carry?.length

/** Whether a page laid out by itself goes on where the flow had it: the same page (isSamePage), laid out the same way. */
const goesOnAt = (a: PageStart, b: PageStart | null) => b !== null && isSamePage(a, b) && a.cutsTable === b.cutsTable && a.repeatsHeader === b.repeatsHeader

/**
 * Whether `next` can be the page after `at`: it begins further on, or at the same place with less left of the footnotes that went on to `at`. Or lower in the block at an earlier letter: a picture as high as
 * most of a column, whose page is drawn from above its first letter (as before; the lines above are there twice). Such a layout comes to its end, for a block has only its height.
 */
function movesOn(at: PageStart, next: PageStart): boolean {
  const further = compareStarts(next, at)
  if (further < 0 && next.block === at.block && at.y0 > 0 && next.y0 > at.y0) return true
  if (further !== 0 || !at.carry?.length) return further > 0
  const [first] = at.carry, now = next.carry?.[0]
  return !now || next.carry!.length < at.carry.length || (now.block === first!.block && now.ordinal === first!.ordinal && now.shown > first!.shown)
}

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
  /** PagedLayoutSnapshot.steps; undefined: nothing is measured yet. */
  private steps: number | undefined
  private weights = new PagedWeights()
  /** The index data `weights` was made from: another array is the index read again. */
  private weightsFrom: Int32Array | null = null
  /** The block count and the sections as last seen (refreshBlockCount). */
  private seenCount = -1
  private seenSections: unknown = null
  private readonly noteHeights = new Map<string, number>()
  private readonly noteLines = new Map<string, NoteLine[]>()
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

  /** The footnote separator's height on a page (CSS px): its story measured as a note is, else the default; at most half the page, so that a page has room for a note (our limit). */
  separatorHeight({ bodyWidth: width, bodyHeight }: { bodyWidth: number; bodyHeight: number }): number {
    if (!this.separatorHtml) return Math.min(FOOTNOTE_SEPARATOR_HEIGHT, bodyHeight / 2)
    let height = this.separatorHeights.get(width)
    if (height === undefined) { height = this.measurer.noteHeight(this.separatorHtml, width); this.separatorHeights.set(width, height) }
    return Math.min(height, bodyHeight / 2)
  }

  get sections() { return this.source.sections.length > 0 ? this.source.sections : [this.source.isRightToLeft ? { ...DEFAULT_SECTION, isRightToLeft: true } : DEFAULT_SECTION] }
  private ownHeaders: { sections: unknown; has: boolean } | null = null
  /** A section has a header or footer: the document says itself which pages show a number and where, so the view adds none of its own. Read once per sections array (index data, no story is fetched). */
  get hasOwnHeaders(): boolean {
    const { sections } = this.source
    if (this.ownHeaders?.sections !== sections) this.ownHeaders = { sections, has: sections.some(({ headers }) => headers !== undefined && Object.values(headers).some(id => id > 0)) }
    return this.ownHeaders.has
  }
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
      weightPerPage: this.weightPerPage, measuredWeight: this.measuredWeight, measuredPages: this.measuredPages, steps: this.steps ?? 0 }
  }

  /**
   * Takes a snapshot of the same document; the known block count then extends or trims its last region. One made on a screen of another scale is not taken: lines are a hair higher or lower there, and a page that begins some hundred lines
   * down a table began in the middle of one.
   */
  restore(snapshot: PagedLayoutSnapshot): void {
    if (snapshot.steps !== this.measurer.unitsPerPixel()) return
    this.steps = snapshot.steps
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

  /** The sections pages were laid out in. */
  laidOutSections(): PagedSection[] {
    const last = this.regions[this.regions.length - 1]
    return last?.kind === 'gap' ? this.sections.filter(section => section.firstBlockIndex <= last.gap.first) : this.sections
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
    // decided when the blocks come: a jump asked meanwhile, or a gap scrolled into view, keeps the pass; an edit does not (its blocks are other ones by now: a start in their old text is no place in them)
    const pass = await this.measurePass(start, this.numberOfNext(run), undefined, () => epoch !== this.editEpoch || (this.isBackground() && this.inputCount() !== inputs))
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
    if (pages.some(page => this.isKeptStart(page.start, page.number, first, oldLast, newLast)) || this.isKeptStart(next, this.numberAfterPages(pages, next), first, oldLast, newLast)) return true
    // a changed range laid out on its own (dirty, often off screen): only the joint ends it, as LibreOffice formats the changed
    // frame and the frames it pushes until one lands where it was (layact.cxx SwLayAction::FormatContent: a valid frame is
    // not formatted again, only moved) - never a pass past the shown pages that leaves every page after it to the pump
    if (untilJoined) return false
    return shownEnd === null || (pages.length > 0 && compareStarts(pages[pages.length - 1]!.start, shownEnd) >= 0)
  }

  /** A page after the block after the edited ones (PagedPageList.pagesAfter) starts at `start` (page `number`, by the new numbering) already, with the body it should have: the new pages join the old ones there. */
  private isKeptStart(start: PageStart, number: number, first: number, oldLast: number, newLast: number): boolean {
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
        if (order === 0) return !pages.carriesFrom(middle, first, oldLast) && isSamePage(pages.startAt(middle), old) && this.isRightBody(start, pages.geometryAt(middle), number)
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
    // the next note page's start is named by block too, and the pages a pass found behind its end
    this.notePageAhead = null
    this.rowCutAhead = null
    this.flowAhead = null
    this.noteLines.clear()
    const restart = this.editRestart(first, oldLast), number = restart ? this.numberOf(restart.run, restart.pageIndex) : 1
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
      pass = await this.measurePass(restart.start, number, old)
      if (pass === null) break                                                     // the index has not reached further yet
      for (let more = 0; pass.next && !this.isEditReplaced(pass.pages, pass.next, first, oldLast, newLast, shownEnd, untilJoined) && more < MAX_MORE_EDIT_PASSES && isNumbered(); more++) {
        // past what the pages shown held: one page more is what the check above waits for
        if (shownEnd && !untilJoined && compareStarts(pass.next, shownEnd) >= 0) old.aim = 1
        const following: MeasuredPages | null = await this.measurePass(pass.next, this.numberAfterPages(pass.pages, pass.next), old)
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
      // (the edited block begins its page, and the page before it begins inside a block: that may be a table's last row, there only because this block did not fit under it. Another block may:
      // measured from the page the row left; pagedFlow.ts movedRow)
      const isMoved = page > 1 && pages.compareStartAt(page, probe) === 0 && pages.offsetAt(page - 1) > 0
      // (or only paragraphs that stay with it stand on the page before its own, which had no room for it: another block may let them go back to the page before that)
      const isKeptApart = page > 1 && pages.compareStartAt(page, probe) === 0 && pages.offsetAt(page - 1) === 0 && first - pages.blockAt(page - 1) <= MOST_KEPT_APART
        && Array.from({ length: first - pages.blockAt(page - 1) }, (_, i) => this.cache.heightOf(first - 1 - i)).every(height => height?.keepsNext === true)
      const pageIndex = Math.max(0, page - (isMoved || isKeptApart ? 2 : 1))
      return { run, pageIndex, start: pages.startAt(pageIndex) }
    }
    return null
  }

  /** Lays out the first pages: nothing is laid out yet. */
  async planStart(): Promise<PagedChange | null> {
    const epoch = this.editEpoch
    const start = blockStart(0)
    const pass = await this.measurePass(start, this.numberAfter(0, start))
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
  private layOut(geometry: PageGeometry, start: PageStart, items: FlowItem[], isEnd: boolean, height: number, previousHtml: string | undefined, kind: MeasuredKind, pages?: number): MeasuredPass {
    // blocks read before an edit that came meanwhile stand under the old numbers (the pass is thrown away, planBlocksChanged isNumbered, planExtend): their
    // heights are another block's in the cache
    const isCurrent = items.every(item => this.cache.isHeldAs(item.index, item.html)) && (previousHtml === undefined || this.cache.isHeldAs(start.block - 1, previousHtml))
    const learn = isCurrent ? (index: number, block: BlockHeight) => this.cache.keepHeight(index, block) : undefined
    const real: [number, number][] = []
    this.isEndOfFlow = isEnd
    for (let tries = 1; ; tries++) {
      const flow = tries > MAX_KEPT_TRIES || !isCurrent ? items : this.shortened(geometry, start, items, height, real)
      const pass = (isCurrent ? this.layOutSlices(geometry, start, flow, height, previousHtml, learn, pages) : null) ?? this.measurer.measure(geometry, this.sections, start, flow, isEnd, height, previousHtml, learn, pages), steps = this.measurer.unitsPerPixel()
      this.steps = (this.steps ?? steps) === steps ? steps : 0
      if (isCurrent && this.slices?.pass !== pass) for (const [index, shape] of this.measurer.tableShapes) this.cache.keepShape(index, shape)
      this.counted(pass, kind)
      this.wasShortened = flow !== items
      this.keptCounts.passes++
      for (const item of flow) if (!item.kept) this.keptCounts.blocks++
      if (tries > MAX_KEPT_TRIES) this.keptCounts.whole++
      if (pass.undecidedAt === undefined || pass.starts.length > 1) {
        if (this.verifyKept && this.wasShortened) this.compareWhole(pass, this.measurer.measure(geometry, this.sections, start, items, isEnd, height, previousHtml, undefined, pages))
        return pass
      }
      this.keptCounts.again++
      real.push([pass.undecidedAt - 4, pass.undecidedAt + 5])
    }
  }

  /** The long tables of the last flow that were given as some of their rows, and that flow's pass. */
  private slices: { pass: MeasuredPass; slices: Map<number, TableSlice> } | null = null
  /** How many pages the pass under way looks for. */
  private wantedPages = PAGES_PER_PASS

  /** As PagedMeasurer.measure, a long table given as its rows near the pages looked for (pagedTableSlice.ts). Null: none here is, or one whose rows alone come out otherwise. */
  private layOutSlices(geometry: PageGeometry, start: PageStart, items: readonly FlowItem[], height: number, previousHtml: string | undefined, learn: ((index: number, block: BlockHeight) => void) | undefined, pages?: number): MeasuredPass | null {
    for (let reach = (pages ?? this.wantedPages) + 3; ; reach *= 2) {
      const slices = new Map<number, TableSlice>(), flow: FlowItem[] = []
      let isCut = false
      for (const item of items) {
        const slice = this.sliceOf(item, geometry, start, reach)
        flow.push(slice ? { index: item.index, html: slice.html } : item)
        if (slice) { slices.set(item.index, slice); if (!slice.isToEnd) { isCut = true; break } }
      }
      if (slices.size === 0) return null
      const isLast = !isCut && flow.length === items.length && this.isEndOfFlow
      const found = this.measurer.measure(geometry, this.sections, slices.get(start.block)?.into(start) ?? start, flow, isLast, height, previousHtml, learn && ((index, block) => { if (!slices.has(index)) learn(index, block) }), pages)
      const pass = this.outOfSlices(found, slices, height)
      if (pass) { this.slices = { pass, slices }; return pass }
    }
  }
  private isEndOfFlow = false
  /** `start` as the measurer laid it out in `pass`, if that is the last one. */
  private inSlice(pass: MeasuredPass, start: PageStart): PageStart { return (this.slices?.pass === pass && this.slices.slices.get(start.block)?.into(start)) || start }

  /** What the measurer found in `slices`, as of the whole tables; without the page starts for which too few rows stood behind. Null: none but the pass's own is left. */
  private outOfSlices(pass: MeasuredPass, slices: Map<number, TableSlice>, height: number): MeasuredPass | null {
    const out = (start: PageStart) => slices.get(start.block)?.out(start) ?? start
    pass.starts = pass.starts.map(out)
    if (pass.withoutHeaderRows) pass.withoutHeaderRows = out(pass.withoutHeaderRows)
    for (const list of pass.footnotes.values()) for (const note of list) { const slice = slices.get(note.block); if (slice) note.ordinal = slice.noteOut(note.ordinal) }
    const last = [...slices.values()].at(-1)!
    if (last.isToEnd || pass.withoutHeaderRows) return pass
    const columns = Math.max(1, this.sections[sectionIndexAt(this.sections, last.index)]!.columnCount), safe = last.shape.tops[last.end]! - columns * height
    const count = pass.starts.findIndex((start, i) => i > 0 && start.block === last.index && last.depthOf(start) > safe)
    if (count === 1 || (count < 0 && pass.starts.length === 1)) return null
    if (count < 0) return pass
    pass.starts.length = count
    for (const page of [...pass.footnotes.keys()]) if (page >= count) pass.footnotes.delete(page)
    if (pass.floatCut !== undefined && pass.floatCut >= count - 1) pass.floatCut = undefined
    if (pass.rowsEnd && pass.rowsEnd.page >= count - 1) pass.rowsEnd = undefined
    return pass
  }

  private sliceOf(item: FlowItem, geometry: PageGeometry, start: PageStart, reach: number): TableSlice | null {
    if (item.kept || !isLongTable(item.html)) return null
    const { sections } = this, section = sections[sectionIndexAt(sections, item.index)]!, key = this.measurer.columnsKey(geometry.bodyWidth, section)
    let shape = this.cache.shapeOf(item.index, key)
    if (!shape) {
      const made = this.measurer.shapeOf(item, sections, geometry)
      if (!made && /<img\b/i.test(item.html)) return null                // (its pictures may be still to come)
      this.cache.keepShape(item.index, shape = made ?? refusedShape(key))
    }
    const places = shape.isRefused ? null : placesOf(item.html, shape.joints.length - 1)
    const slice = places && sliceFor(item.index, shape, item.index === start.block && start.offset > 0 ? start : null, reach * geometry.bodyHeight * Math.max(1, section.columnCount))
    if (!slice || slice.isWhole) return null
    const { document } = this.measurer
    slice.make(places, document)
    const rowsOf = () => this.measurer.rowsOfSlice({ index: item.index, html: slice.html }, sections, geometry)
    let rows = rowsOf()
    const left = rows.sides ? shape.left - rows.sides.left : 0, right = rows.sides ? shape.right - rows.sides.right : 0
    if (Math.abs(left) > SAME_ON_SCREEN || Math.abs(right) > SAME_ON_SCREEN) {
      slice.make(places, document, { left, right, marginLeft: rows.marginLeft, marginRight: rows.marginRight })
      rows = rowsOf()
    }
    if (slice.takeTops(rows.tops, this.measurer.unitsPerPixel())) return slice
    shape.isRefused = true
    return null
  }

  /** The first page of the flow just laid out (`shown`) with a body `height` high, lower than it was. A flow of that page alone still stands in the box; one of several pages is
   * laid out as that page alone, whose table then stands ready for the next one. */
  private layOutLower(shown: MeasuredPass, geometry: PageGeometry, start: PageStart, items: FlowItem[], isEnd: boolean, height: number, previousHtml: string | undefined, kind: MeasuredKind): MeasuredPass {
    if (!this.measurer.isShowing(shown) || !this.measurer.isStandingAt(start)) return this.layOut(geometry, start, items, isEnd, height, previousHtml, kind, 1)
    const slices = this.slices?.pass === shown ? this.slices.slices : null, inSlice = slices?.get(start.block)?.into(start) ?? start
    const found = this.measurer.measureLower(geometry, this.sections, inSlice, isEnd && !slices, height), pass = found && slices ? this.outOfSlices(found, slices, height) : found
    if (!pass) return this.layOut(geometry, start, items, isEnd, height, previousHtml, kind, 1)
    this.counted(pass, kind)
    return pass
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
    // (what is taken of it: the pages from one on that ends before a floating object's line are laid out in a pass of their own, measurePass)
    const pages = pass.floatCut === undefined ? pass.starts.length : Math.min(pass.starts.length, Math.max(1, pass.floatCut) + 1), isWhole = pass.isComplete && pages === pass.starts.length && pass.floatCut === undefined
    const told = (one: MeasuredPass) => JSON.stringify([one.floatCut === 0, one.starts.slice(0, pages), isWhole ? [one.starts.length, one.trailingBlanks] : null,
      [...one.footnotes].filter(([page]) => isWhole || page < pages - 1)])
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
      if (this.joinFollowing(index, page.start, page.number)) return true
      run.pages.push(page.start, page.geometry, page.bodyHeight, page.notes, page.lastLineGap, page.endsAtNext)
    }
    run.next = next
    if (next === null) { this.regions.splice(index + 1); return false }               // the document's end: nothing follows
    if (this.joinFollowing(index, next, this.numberAfterPages(pages, next), true)) return true
    const following = this.regions[index + 1]
    if (following?.kind === 'gap') {
      following.gap.first = Math.max(following.gap.first, next.block)
      if (following.gap.first >= following.gap.end) this.regions.splice(index + 1, 1)
    }
    return false
  }

  /**
   * If `start` (page `number`) reaches the run after run `index`, drops its earlier pages (and one at `start` with other footnotes going on there, or another body than its header leaves it); joins on an
   * equal start. `isNext`: no page of `start` is laid out yet, so one with the wrong body stays until it is.
   */
  private joinFollowing(index: number, start: PageStart, number: number, isNext = false): boolean {
    const run = (this.regions[index] as { kind: 'run'; run: PagedRun }).run
    const following = this.regions[index + 1]
    if (following?.kind !== 'run') return false
    const pages = following.run.pages
    while (pages.length > 0 && (pages.compareStartAt(0, start) < 0 || (pages.compareStartAt(0, start) === 0 && !isSamePage(pages.startAt(0), start)))) pages.dropFirst()
    const isMet = pages.length > 0 && pages.compareStartAt(0, start) === 0
    if (isMet && !this.isRightBody(start, pages.geometryAt(0), number)) {
      if (isNext) return false
      pages.dropFirst()
    } else if (isMet) {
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
      return this.joinFollowing(index, start, number, isNext)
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

  /** The geometry a page from `start` with the printed number `number` is measured at: its section's page with the body moved by its own header and footer. */
  measuringGeometry(start: PageStart, number: number): PageGeometry {
    const sections = this.sections
    return this.headers.bodyGeometry(sections[sectionIndexAt(sections, start.block)]!, this.isSectionFirst(start), number % 2 === 0)
  }

  /** A page laid out with `geometry` has the body its header and footer leave it, now that it is page `number` (true while they are not read: nothing is known then). */
  isRightBody(start: PageStart, geometry: PageGeometry, number: number): boolean {
    const sections = this.sections
    return !this.headers.isReady(sections[sectionIndexAt(sections, start.block)]!) || this.measuringGeometry(start, number).key === geometry.key
  }

  /** The printed number of page `page` of `run`, and the one its next page will have: the view's strip counts them (PagedStrip). */
  numberOf: (run: PagedRun, page: number) => number = () => 1
  numberOfNext: (run: PagedRun) => number = () => 1

  /** The printed number of the page at `start` after page `previous`. */
  numberAfter(previous: number, start: PageStart): number {
    const sections = this.sections
    return numberAfter(previous, start.blanksBefore ?? 0, this.isSectionFirst(start) ? sections[sectionIndexAt(sections, start.block)]! : null)
  }
  private numberAfterPages(pages: readonly PagedMeasuredPage[], next: PageStart): number { return this.numberAfter(pages.at(-1)?.number ?? 0, next) }
  /** The numbers of pages that follow each other, the first one's `number`. */
  private numbersFrom(number: number, starts: readonly PageStart[]): number[] {
    const numbers = [number]
    for (let k = 1; k < starts.length; k++) numbers.push(this.numberAfter(numbers[k - 1]!, starts[k]!))
    return numbers
  }

  /** The first of `count` pages of a pass, after its first, that needs a layout of its own: `count` when none does. */
  private ownLayoutAt(geometry: PageGeometry, starts: MeasuredPass['starts'], numbers: readonly number[], count: number): number {
    for (let k = 1; k < count; k++) if (starts[k]!.repeatsHeader || starts[k]!.cutsTable || this.measuringGeometry(starts[k]!, numbers[k]!).key !== geometry.key) return k
    return count
  }

  /**
   * The run ends before its page `page`, which has another body than its header and footer leave it now: the pages from it on stand after it as those after an edit do, and the layout goes on from
   * there until a page starts where one of them does and has the body it should (joinFollowing). LibreOffice: a page of the wrong format gets the right one and is formatted again, and the
   * pages after it as far as that moves them (pagechg.cxx SwFrame::CheckPageDescs, case 5; ssfrm.cxx SwLayoutFrame::SetFrameFormat).
   */
  cutBefore(run: PagedRun, page: number): void {
    const index = this.regions.findIndex(region => region.kind === 'run' && region.run === run)
    if (index < 0) return
    const start = run.pages.startAt(page), pages = run.pages.pagesFrom(page)
    run.pages.truncate(page)
    this.regions.splice(index + 1, 0, { kind: 'run', run: { pages, next: run.next } })
    run.next = start
    this.version++
    this.editEpoch++                                                             // a pass under way goes on from where the run ended
  }

  /**
   * One measuring pass from `start`: the pages found, and where the next pass starts (null = the document's end). Pages
   * without footnotes come from one layout at the full body height. The pass ends early where a page needs a layout of its
   * own: a page with a footnote reference or a continued footnote (laid out again with its notes taken off the body,
   * footnoteFixpoint), a page whose body differs (a section's first page with its own header), a page that starts inside a
   * table and repeats its header rows.
   */
  /**
   * `number`: the printed number of the page at `start`. `isInterrupted`: the background layout's own pass only - checked once its blocks have come (a read can wait behind an edit
   * in the service): when true nothing is measured and INTERRUPTED comes back, as SwLayAction stops at IsInterrupt between
   * frames. An edit's passes never give way.
   */
  private async measurePass(start: PageStart, number?: number, old?: OldPages): Promise<MeasuredPages | null>
  private async measurePass(start: PageStart, number: number, old: undefined, isInterrupted: () => boolean): Promise<MeasuredPages | null | typeof INTERRUPTED>
  private async measurePass(start: PageStart, number = 1, old?: OldPages, isInterrupted?: () => boolean): Promise<MeasuredPages | null | typeof INTERRUPTED> {
    const pass = await this.measureOn(start, number, old, isInterrupted)
    if (!pass || pass === INTERRUPTED) return pass
    // (how many the time below says, not what passes of many pages took)
    const most = this.fitsPassToBudget ? PAGES_PER_PASS : this.pagesPerPass, aim = Math.min(most, old?.aim ?? most), isOneByOne = (at: PageStart) => this.isOneByOne(at)
    // such pages are laid out one by one: as many as a pass may take (the layout of one more like the last)
    for (let took = this.layingTook; pass.next && pass.pages.length < aim && took + this.layingTook <= PASS_BUDGET_MS && isOneByOne(start) && isOneByOne(pass.next); took += this.layingTook) {
      const more: MeasuredPages | null | typeof INTERRUPTED = await this.measureOn(pass.next, this.numberAfterPages(pass.pages, pass.next), old, isInterrupted)
      if (!more || more === INTERRUPTED) break
      pass.pages.push(...more.pages)
      pass.next = more.next
      pass.end = more.end
    }
    return pass
  }

  /**
   * A page laid out by itself: beside one of another height (odd and even pages' headers), or one that begins in a table with its header rows made again or with a row handed on (each ends the flow of the pass
   * before it), and those after it in that table: it stays in the box from page to page, with the rows near the page (PagedTableRows).
   */
  private isOneByOne(start: PageStart): boolean {
    return start.repeatsHeader === true || start.handsOnRow !== undefined || this.measurer.isStandingAt(start) || (this.rowCutAhead !== null && isSamePage(this.rowCutAhead, start)) || this.headers.hasOwnHeightsByKind(this.sections[sectionIndexAt(this.sections, start.block)]!)
  }
  /** The page the last pass stopped at, for a row with an object ends it (MeasuredPass.isCutByRow): each page after it goes by its own rows, so they are laid out one by one. */
  private rowCutAhead: PageStart | null = null

  /** Checks: the places where a page took nothing and the layout ended it itself (measureOn). None in a document that is laid out right; each is told on the console, which every check reads (playwright/endless.mjs). */
  readonly endlessAt: string[] = []

  /**
   * measureFrom, each page's next one beginning after it (movesOn). One that does not is no page to go on from: the same page would come without end. As LibreOffice, whose loop control takes the frames
   * of a page that is formatted again and again as they stand and goes on after them (layouter.cxx SwLooping::Control, Drastic: ValidateThisAndAllLowers; for a table's rows tabfrm.cxx Split,
   * lcl_RecalcRow): the page keeps what it holds and the next one begins below it. One with a table's header rows is laid out again without them first (Split, bOmitHeadline).
   */
  private async measureOn(start: PageStart, number: number, old?: OldPages, isInterrupted?: () => boolean): Promise<MeasuredPages | null | typeof INTERRUPTED> {
    const pass = await this.measureFrom(start, number, old, isInterrupted)
    if (!pass || pass === INTERRUPTED) return pass
    const stuck = pass.pages.findIndex((page, i) => { const next = pass.pages[i + 1]?.start ?? pass.next; return next !== null && !movesOn(page.start, next) })
    if (stuck < 0) return pass
    // (the pages before it stand; it is laid out again as a pass's first)
    if (stuck > 0) { pass.next = pass.pages[stuck]!.start; pass.pages.length = stuck; return pass }
    const page = pass.pages[0]!, onward = pass.pages[1]?.start ?? pass.next!, [block] = await this.cache.get(page.start.block, 1)
    if (!block) return pass
    // a row that fits but for half of its table's border was put on the next page, which began with it again: a page may be drawn that much lower than its text (lastLineGap)
    const items = await this.cache.get(page.start.block, Math.min(this.blockCount, page.start.block + 3) - page.start.block), isEnd = page.start.block + items.length >= this.blockCount && this.source.isIndexComplete()
    const lower = this.layOut(page.geometry, page.start, items, isEnd, page.bodyHeight + TABLE_EDGE, undefined, MeasuredKind.LastLineGap, 1), following = lower.starts[1] ?? null
    if (following ? movesOn(page.start, following) : lower.isComplete && isEnd) return { ...pass, pages: [{ ...page, lastLineGap: TABLE_EDGE }], next: following && onward.carry ? { ...following, carry: onward.carry } : following }
    const below = this.measurer.startBelow({ index: block.index, html: block.html }, this.sections, page.geometry, page.start, page.bodyHeight)
    if (page.start.repeatsHeader) return this.measureOn(below.start, number, old, isInterrupted)
    const place = `${page.start.block}:${page.start.offset} -> ${onward.block}:${onward.offset}`
    this.endlessAt.push(place)
    console.error(`[paged] endless ${place}`)
    const after = below.next ?? (block.index + 1 < this.blockCount ? blockStart(block.index + 1) : null)
    pass.pages.length = 1
    pass.next = after && onward.carry ? { ...after, carry: onward.carry } : after
    return pass
  }

  /** What the last pass's layout took (ms). */
  private layingTook = 0

  private async measureFrom(start: PageStart, number: number, old?: OldPages, isInterrupted?: () => boolean): Promise<MeasuredPages | null | typeof INTERRUPTED> {
    // the start's own section must be final before its paper is read
    while (!this.source.isIndexComplete() && this.settledBlockCount <= start.block) {
      const known = this.blockCount
      await this.source.scan(5000)
      if (this.blockCount === known && !this.source.isIndexComplete()) break
      this.refreshBlockCount()
    }
    const baseKey = this.geometryAt(start.block).key
    // odd and even pages of different heights: the page after this one has another body, so each is laid out by itself (measurePass goes on with the next)
    const startSection = this.sections[sectionIndexAt(this.sections, start.block)]!
    if (startSection.hasEvenAndOddHeaders) await this.headers.prepare(startSection)
    const flow = this.takeFlowAhead(start, number), isOneByOne = flow !== null || this.isOneByOne(start)
    const aim = isOneByOne ? 1 : Math.min(this.pagesPerPass, old?.aim ?? this.pagesPerPass)
    let wanted = (aim + 1) * this.weightPerPage
    this.wantedPages = aim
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
      // a paragraph with an object stands by what follows it (pagedReach.ts): not the last of a pass
      while (!endsAtBoundary && end < reach && objectOf(blocks.at(-1)!.html) !== null) {
        if (isGeometryBoundary(end)) endsAtBoundary = true
        else blocks.push(...await this.cache.get(end++, 1))
      }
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
      const geometry = this.measuringGeometry(start, number)
      const nextAfterAll = endsAtBoundary ? blockStart(end) : null
      if (start.carry?.length) {
        // the page holds at most about the blocks of two pages' weight (it loses room to the continued notes): laid out alone
        // over those, not over the whole pass (the fixpoint lays it out two or three times)
        const room = 2 * wanted / (aim + 1)
        let limit = start.block + 1
        while (limit < end && this.weight(start.block, limit) < room) limit++
        limit = Math.min(end, limit + 3)
        let page = this.footnoteFixpoint(geometry, start, blocks.filter(block => block.index < limit), isEnd && limit >= end)
        // the page held more than the estimate: laid out over the whole pass's blocks after all
        if (page.next === null && limit < end) page = this.footnoteFixpoint(geometry, start, blocks, isEnd)
        const sectionCut = this.continuousSectionAfterNotes(start, page, end)
        if (sectionCut !== null) return this.cutAtSection(geometry, start, number, blocks, sectionCut, end)
        // (the next try goes past the bounds of the first one: with them it would read the same blocks again, without end)
        isFirstTry = false
        if (page.next === null && !isEnd) { wanted *= 2; if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) continue; if (reachesEnd && await this.isSettledPast(end)) continue; return null }
        return { pages: [{ ...page.page, number }], next: page.next ?? this.nextAfterNotes(geometry, start, blocks, page.carry, nextAfterAll), end }
      }
      const previousHtml = blocks.find(block => block.index === start.block - 1)?.html
      // a pass that meets a footnote reference is cut at the first page holding one: laid out first only to a page past the
      // first block with a footnote (noteBoundedPass); the whole pass when that layout does not decide the same pages
      const laying = performance.now()
      const laidOutBefore = this.keptCounts.blocks
      const bounded = isFirstTry ? this.noteBoundedPass(geometry, start, number, blocks.filter(block => block.index >= start.block), end, previousHtml) : null
      if (bounded?.pass.withoutHeaderRows) return this.measureFrom(bounded.pass.withoutHeaderRows, number, old, isInterrupted)
      const pass = bounded?.pass ?? this.layOut(geometry, start, items, isEnd, geometry.bodyHeight, previousHtml, MeasuredKind.Pass, isOneByOne ? 1 : undefined)
      if (pass.withoutHeaderRows) return this.measureFrom(pass.withoutHeaderRows, number, old, isInterrupted)
      // (a flow with kept boxes tells nothing of what a whole one takes, nor one that ended at a table's repeated header rows or in a row with an object, with the whole table in it)
      if (!this.wasShortened && !isOneByOne && !pass.isCutByRow && !pass.starts.at(-1)!.repeatsHeader) this.passTook(performance.now() - laying, pass.starts.length)
      this.layingTook = performance.now() - laying
      // the live test's frame log: each pass's pages and cost (set by the test rig only)
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings)
        performance.measure(`paged pass ${start.block}-${end} ${pass.starts.length} pages (aim ${aim}), ${this.keptCounts.blocks - laidOutBefore} blocks laid out`, { start: laying, end: performance.now() })
      isFirstTry = false
      if (!pass.isComplete && pass.starts.length < 2) {
        if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) { wanted *= 2; continue }
        if (!isEnd) { if (reachesEnd && await this.isSettledPast(end)) continue; return null }
      }
      if (pass.rowsEnd?.page === 0 && !pass.footnotes.has(0)) {
        const ended = this.layOutLower(pass, geometry, start, items, isEnd, pass.rowsEnd.height, previousHtml, MeasuredKind.Pass)
        if (ended.starts.length > 1) return { pages: [{ start, number, geometry, bodyHeight: pass.rowsEnd.height, notes: [], endsAtNext: ended.floatCut === 0 }], next: ended.starts[1]!, end }
      }
      const pageCount = pass.isComplete ? pass.starts.length : pass.starts.length - 1
      // the first later page that needs a layout of its own
      const numbers = this.numbersFrom(number, pass.starts)
      let cut = this.ownLayoutAt(geometry, pass.starts, numbers, pageCount)
      // a page that ends before a floating object's line: the first one does so in this flow, a later one in a pass of its own
      if (pass.floatCut !== undefined) cut = Math.min(cut, Math.max(1, pass.floatCut))
      if (pass.rowsEnd) cut = Math.min(cut, Math.max(1, pass.rowsEnd.page))
      this.rowCutAhead = pass.isCutByRow && cut === pass.floatCut && pass.starts[cut]!.y0 > 0 ? pass.starts[cut]! : null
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
        const sectionCut = this.continuousSectionAfterNotes(start, page, end)
        if (sectionCut !== null) return this.cutAtSection(geometry, start, number, blocks, sectionCut, end)
        if (page.next === null && !isEnd) { wanted *= 2; if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) continue; if (reachesEnd && await this.isSettledPast(end)) continue; return null }
        return { pages: [{ ...page.page, number }], next: page.next ?? this.nextAfterNotes(geometry, start, blocks, page.carry, nextAfterAll), end }
      }
      if (firstNotePage !== undefined && firstNotePage < cut) cut = firstNotePage
      // the page after the one laid out by itself begins where the flow before had it: so do those behind it
      if (flow && cut === 1 && pass.starts.length > 1 && goesOnAt(pass.starts[1]!, flow.starts[1] ?? flow.next)) return this.pagesOfFlow(flow, number)
      // the note page the next pass starts at, and its next page's start here: the next pass's bounded layout ends there
      if (firstNotePage !== undefined && firstNotePage === cut && firstNotePage + 1 < pass.starts.length) this.notePageAhead = { start: pass.starts[firstNotePage]!, next: pass.starts[firstNotePage + 1]! }
      const pages = pass.starts.slice(0, cut).map((s, i) => ({ start: s, number: numbers[i]!, geometry, bodyHeight: geometry.bodyHeight, notes: [], endsAtNext: i === pass.floatCut }))
      // a forced break right before a new-page section leaves empty pages: the section's first page counts them
      const nextAtBoundary = nextAfterAll && pass.trailingBlanks > 0 ? { ...nextAfterAll, blanksBefore: pass.trailingBlanks } : nextAfterAll
      const next = cut < pageCount ? pass.starts[cut]! : pass.isComplete ? nextAtBoundary : pass.starts[pageCount]!
      // (as far as no page has footnotes, which take room this flow left to the text, or ends before an object's line)
      const known = Math.min(pageCount, ...pass.footnotes.keys(), pass.floatCut ?? pageCount, pass.rowsEnd?.page ?? pageCount)
      if (cut < known && isBesideCell(pass.starts[cut]!)) this.flowAhead = { starts: pass.starts.slice(cut, known), next: known < pageCount ? pass.starts[known]! : pass.isComplete ? nextAtBoundary : pass.starts[pageCount]!, geometry, end }
      return { pages, next, end }
    }
  }

  /**
   * The pages a pass found behind the one it ended at, that begins beside a cell over several rows and gets a layout of its own (cutsTable). That layout moves the rows under the cell, seldom the page's end: the pages
   * behind it stand where it ends as they were found, and are not laid out again, each time with all that is left of the table (as an edit's pages do, joinFollowing; LibreOffice formats on only as far as a frame
   * still moves, SwLayAction::FormatContent).
   */
  private flowAhead: FlowAhead | null = null
  private takeFlowAhead(start: PageStart, number: number): FlowAhead | null {
    const flow = this.flowAhead
    this.flowAhead = null
    return flow && isSamePage(flow.starts[0]!, start) && this.measuringGeometry(start, number).key === flow.geometry.key ? flow : null
  }

  /** The first page of `flow`, laid out, and those behind it up to the next one that needs a layout of its own. */
  private pagesOfFlow({ starts, next, geometry, end }: FlowAhead, number: number): MeasuredPages {
    const numbers = this.numbersFrom(number, starts), cut = this.ownLayoutAt(geometry, starts, numbers, starts.length)
    if (cut < starts.length && isBesideCell(starts[cut]!)) this.flowAhead = { starts: starts.slice(cut), next, geometry, end }
    return { pages: starts.slice(0, cut).map((start, i) => ({ start, number: numbers[i]!, geometry, bodyHeight: geometry.bodyHeight, notes: [], endsAtNext: false })), next: starts[cut] ?? next, end }
  }

  /**
   * Waits until blocks past `end` are settled (or the index is complete): a page that begins before it needs them to end. The settled count can stand while
   * the index grows (a .doc's partial index is made again every half second, DocBinaryWindowedDocument.IsRefreshDue); a pass that gave up then stopped the
   * layout for good. False: the index grows no more.
   */
  private async isSettledPast(end: number): Promise<boolean> {
    while (this.settledBlockCount <= end && !this.source.isIndexComplete()) {
      const known = this.source.knownBlockCount()
      await this.source.scan(5000)
      this.refreshBlockCount()
      if (this.source.knownBlockCount() === known && this.settledBlockCount <= end && !this.source.isIndexComplete()) return false
    }
    return true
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
  private noteBoundedPass(geometry: PageGeometry, start: PageStart, number: number, items: { index: number; html: string; notes?: { kind: string }[] }[], end: number,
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
    const cut = this.ownLayoutAt(geometry, pass.starts, this.numbersFrom(number, pass.starts), pageCount)
    const firstNotePage = [...pass.footnotes.keys()].filter(column => column < cut).sort((a, b) => a - b)[0]
    // decided: the note page and every column before it laid out as in the whole pass (its next page's start, 3 blocks
    // inside the flow's end)
    if (firstNotePage === undefined || firstNotePage + 1 >= pass.starts.length || pass.starts[firstNotePage + 1]!.block + 3 > bound) return null
    return { pass, end: bound }
  }

  /** True when the flow of `items` may end before block `end`: it continues no paragraph of inline blocks and splits no section of columns. */
  private isFlowEnd(items: { index: number; html: string }[], end: number): boolean {
    const after = items.find(item => item.index === end)
    if (!after || /^\s*<[^>]*\bdata-paged-inline\b/.test(after.html) || objectOf(items.find(item => item.index === end - 1)?.html ?? '') !== null) return false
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
  private cutAtSection(geometry: PageGeometry, start: PageStart, number: number, blocks: { index: number; html: string; notes?: { kind: string; html: string }[] }[],
                       sectionCut: number, end: number): MeasuredPages {
    this.measuringSectionCut = true
    let relaid
    try { relaid = this.footnoteFixpoint(geometry, start, blocks.filter(block => block.index < sectionCut), true) } finally { this.measuringSectionCut = false }
    const sectionStart = blockStart(sectionCut)
    const next = relaid.next && compareStarts(relaid.next, sectionStart) < 0 ? relaid.next
               : relaid.carry.length > 0 ? { ...sectionStart, carry: relaid.carry } : sectionStart
    return { pages: [{ ...relaid.page, number }], next, end }
  }

  /**
   * A continuous section that starts on a page holding footnote references from before it starts the next page instead, as
   * Word lays it out (word-pdf.yml page starts: continuous-note-before-v1.docx - a note in the paragraph that ends section 1 -
   * is 4 pages, continuous-note-after-v1 / continuous-no-notes-v1 - a note only after the break, or none - are 3). The first
   * block of such a section on this page (after its start, before the next page's), or null. `end`: where the blocks laid out for it end; a page without a next one
   * holds those alone (a section that begins a page stands after them, or blocks not read yet), not all of the document.
   */
  private continuousSectionAfterNotes(start: PageStart, page: { page: Omit<PagedMeasuredPage, 'number'>; next: PageStart | null }, end: number): number | null {
    const carried = new Set((start.carry ?? []).map(note => `${note.block}:${note.ordinal}`))
    const referenced = page.page.notes.filter(note => !carried.has(`${note.block}:${note.ordinal}`)).map(note => note.block)
    if (referenced.length === 0) return null
    const nextBlock = page.next === null ? end : page.next.offset > 0 ? page.next.block + 1 : page.next.block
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
    const gap = this.measurer.nextPageFirstLineGap(geometry, this.inSlice(again, again.starts[1] ?? next))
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
   * One page with footnotes, as LibreOffice fills it line by line (txtftn.cxx SwTextFormatter::NewFootnotePortion, SwTextFrame::ConnectFootnote; ftnfrm.cxx SwFootnoteBossFrame::SetFootnoteDeadLine).
   * The page laid out without its notes tells where each reference's line stands; `place` goes down those lines: a line's notes get the room below it that the notes before them left, the first that
   * does not fit is cut and the notes after it go on to the next page. A line with nothing of its notes on the page stays when there are notes on the page and one more line fits, or in a table, or as
   * the page's first; else it goes on with them and the page ends above it. The body gets all the room the notes do not take, at least footnoteBodyMinimum of the page. Laid out again at that height
   * the page may hold fewer references (a paragraph kept with the next one): placed again, only ever lower, so it ends.
   * Differences: in columns, which have one height, a line beside a column that reaches lower stays; and objects of the paragraphs before a line do not count for its bottom (lcl_GetFootnoteLower).
   */
  private footnoteFixpoint(geometry: PageGeometry, start: PageStart, blocks: { index: number; html: string; notes?: { kind: string; html: string }[] }[],
                           isEnd: boolean, firstLayout?: MeasuredPass): { page: Omit<PagedMeasuredPage, 'number'>; next: PageStart | null; carry: NoteCarry[] } {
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
      references.length === 0 && carried.length === 0 ? 0 : this.separatorHeight(geometry) + carriedNeed + references.reduce((sum, r) => sum + noteHeight(r.block, r.ordinal), 0)
    // where a page may cut a note (PagedMeasurer.noteLines), asked only for one that does not fit whole
    const linesOf = (block: number, ordinal: number) => {
      const key = `${block}:${ordinal}:${geometry.bodyWidth}`
      let lines = this.noteLines.get(key)
      if (lines === undefined) {
        const notes = blocks.find(b => b.index === block)?.notes?.filter(note => note.kind === 'footnote') ?? []
        lines = notes[ordinal] ? this.measurer.noteLines(notes[ordinal].html, geometry.bodyWidth) : []
        if (this.noteLines.size > 20000) this.noteLines.clear()
        this.noteLines.set(key, lines)
      }
      return lines
    }
    const separator = this.separatorHeight(geometry)
    type Page = { height: number; pass: MeasuredPass; references: MeasuredNoteReference[]; lastLineGap?: number }
    /** A line that takes the next one with it (`held` below): its first reference, and the next line's height. */
    let held: { line: string; pitch: number } | null = null
    const lineOf = (r: MeasuredNoteReference) => `${r.block}:${r.ordinal}`
    /**
     * The bottom of the text the page surely takes: of its first line, read once laid out (0: no text left), or of the line down to which Chromium does not part it (widow control, a row that may not
     * split). It stays whole, whatever the notes from the page before take, and a line above it does not go on with its note. With the notes' side (`put`) this is why the pages end: a page takes some of
     * the text, or a line of its first note; and once the text is over that note gets at least the half of the page the separator leaves.
     */
    let firstLine = 0
    /** The notes of a page with these references in its text, the body's height with them, and the last line with a note here (`least`: the lowest that line may end); `left`: the bottom of the line that goes on with its note; `columns`: how low the columns reach
     * that a line with a note here stands behind. */
    const place = (references: MeasuredNoteReference[], height: number) => {
      const notes: PagedPageNote[] = [], carry: NoteCarry[] = []
      let used = 0, body = full, lowest = 0, left = 0
      let noted: { line: string; bottom: number; pitch: number; least: number } | null = null, columns = 0
      const taken = () => notes.length > 0 ? separator + used : 0
      /** Whether any of the note is on this page. */
      const put = (note: { block: number; ordinal: number; from: number; height: number }, bottom: number, isCarried = false) => {
        const { block, ordinal, from } = note
        if (carry.length > 0) { carry.push({ block, ordinal, shown: from }); return false }
        const room = full - Math.max(minimum, firstLine, bottom) - separator - used
        // (what fits by half a pixel takes none of the text's lines: Chromium 131 cuts a line of 16 px in a page of 15.5)
        const take = (height: number) => { used += Math.min(height, Math.max(0, full - Math.max(firstLine, bottom) - separator - used)) }
        if (note.height <= room + 0.5) { notes.push({ block, ordinal, from }); take(note.height); return true }
        // cut after the last line that fits; the room under it is the body's (the notes' container is as high as its notes, at the page's foot)
        const lines = linesOf(block, ordinal)
        let fitting = 0, end = 0
        for (; fitting < lines.length && lines[fitting]!.end <= from + room + 0.5; fitting++) if (!lines[fitting]!.isAlone) end = lines[fitting]!.end
        // (only its space after does not fit: nothing of it goes on)
        if (fitting > 0 && fitting === lines.length) { notes.push({ block, ordinal, from }); used += Math.max(0, room); return true }
        // the page's first note, from the page before, keeps no orphans (widorp.cxx WidowsAndOrphans, bResetFlags) and takes a line where the body's minimum would leave it none; a line higher than the
        // room beside the first line of the text is cut through (ours: LibreOffice leaves it out of the page), or it would never end
        if (end <= from + 0.5 && isCarried && notes.length === 0) {
          const line = lines[fitting - 1]?.end ?? 0
          end = line > from + 0.5 ? line : Math.min(lines[fitting]?.end ?? Infinity, from + Math.max(0, full - firstLine - separator))
        }
        const shown = end > from + 0.5 ? end - from : 0
        if (shown > 0 && end >= lines.at(-1)!.end) { notes.push({ block, ordinal, from }); take(shown); return true }
        if (shown > 0) { notes.push({ block, ordinal, from, to: from + shown }); take(shown) }
        carry.push({ block, ordinal, shown: from + shown })
        return shown > 0
      }
      for (const c of carried) put({ block: c.block, ordinal: c.ordinal, from: c.shown, height: c.height }, 0, true)
      for (let i = 0; i < references.length;) {
        const first = references[i]!, line = references.slice(i, i + 1)
        while (i + line.length < references.length && Math.abs(references[i + line.length]!.lineTop - first.lineTop) < (first.lineBottom - first.lineTop) / 2) line.push(references[i + line.length]!)
        i += line.length
        const lineBottom = Math.max(...line.map(r => r.lineBottom)), pitch = lineBottom - first.lineTop
        const bottom = Math.min(height, lineBottom + (held?.line === lineOf(first) ? held.pitch : 0)), before = taken(), isBeside = first.lineTop < lowest - pitch / 2
        lowest = Math.max(lowest, lineBottom)
        const least = full - separator - used - (carry.length > 0 ? 0 : Math.min(noteHeight(first.block, first.ordinal), linesOf(first.block, first.ordinal).find(one => !one.isAlone)?.end ?? 0))
        const isHere = line.map(r => put({ block: r.block, ordinal: r.ordinal, from: 0, height: noteHeight(r.block, r.ordinal) }, bottom)).includes(true)
        if (isHere) { noted = { line: lineOf(first), bottom: lineBottom, pitch, least }; columns = Math.max(columns, ...line.map(r => r.columnsBottom ?? 0)) }
        else if (first.lineTop > 1 && lineBottom > firstLine + 0.5 && !first.isInTable && !isBeside && (notes.length === 0 || lineBottom + pitch > full - before + 0.5)) {
          // the page ends above it: at its middle, so that the line above it surely stays
          body = Math.min((first.lineTop + lineBottom) / 2, full - before)
          left = lineBottom
          break
        }
      }
      return { notes, carry, noted, columns, left, body: Math.max(1, Math.min(full - taken(), Math.max(minimum, firstLine, body))) }
    }
    const previousHtml = blocks.find(block => block.index === start.block - 1)?.html
    // the page's first three lines (widow control holds no more together), read in a page of the whole height: a lower one than a line cuts it into two columns (Chromium 131)
    let firstLines: number[] | null = null
    const lines = () => {
      if (firstLines) return firstLines
      this.layOut(geometry, start, items, isEnd, full, previousHtml, MeasuredKind.Fixpoint)
      return firstLines = this.measurer.firstLineBottoms(geometry, 3)
    }
    let height = place([], full).body
    let chosen: Page
    let planned: ReturnType<typeof place>['noted'] = null, wider: { page: Page; left: number; columns: number } | null = null
    for (let isFirst = true; ; isFirst = false) {
      // the first layout at the full height may be given: the same flow laid out already (measurePass's bounded pass)
      const pass = isFirst && firstLayout && height === full ? firstLayout
        : this.layOut(geometry, start, items, isEnd, height, previousHtml, this.measuringSectionCut ? MeasuredKind.SectionCut : MeasuredKind.Fixpoint)
      const references = pass.footnotes.get(0) ?? []
      chosen = { height, pass, references }
      const isStuck = pass.starts[1] !== undefined && compareStarts(pass.starts[1], start) <= 0
      const first = isFirst && (carried.length > 0 || references.length > 0) ? this.measurer.firstLineBottoms(geometry, 1)[0] ?? 0 : 0
      // the notes leave its first line no room, or the page took nothing: it holds the next line too
      const least = first > height - 0.5 ? lines()[0] : isStuck && !wider ? lines().find(bottom => bottom > Math.max(firstLine, height)) : undefined
      if (first > 0) firstLine = Math.min(full, first)
      if (least !== undefined) {
        firstLine = Math.min(full, least)
        const room = place([], full).body
        if (room > height + 0.01) { height = room; continue }
      }
      // a column after the page's first begins with a line higher than the body: it goes to no further page, so the body holds it whole too
      const high = height < full - 0.5 ? Math.min(full, this.measurer.highLineOfLaterColumns(geometry, height)) : 0
      if (high > firstLine + 0.5) {
        firstLine = high
        const room = place([], full).body
        if (room > height + 0.01) { height = room; wider = null; continue }
      }
      let placed = place(references, height)
      // nothing of the text stays above the line that was to go on: it stays too. Or a line with a note went on, in a later column, since the columns before it did not fit above the note: they keep their
      // height and the note gets what is left. (Each time a lower place of the page, so it ends)
      const keeps = !wider ? 0 : isStuck ? wider.left : planned && !references.some(r => lineOf(r) === planned!.line) ? wider.columns : 0
      if (wider && keeps > firstLine + 0.5) {
        firstLine = keeps
        chosen = wider.page
        height = chosen.height
        placed = place(chosen.references, height)
        wider = null
      }
      if (placed.body < height - 0.5) {
        wider = placed.left > 0 || placed.columns > 0 ? { page: chosen, left: placed.left, columns: placed.columns } : null
        height = placed.body
        planned = placed.noted
        continue
      }
      // the page ends at a line with a note, a paragraph's first, and orphan control moved it on: Word keeps the next line too and cuts the note shorter (its PDF of hon-yosef.doc page 17: notes 39
      // and 40 on a 4-line paragraph's first line, the body down to its second line, note 39 cut to 8 of 10 lines). Once, and only where the least of the note is left
      if (held || !planned || references.some(r => lineOf(r) === planned!.line) || planned.bottom + planned.pitch <= height + 0.5 || planned.bottom + planned.pitch > planned.least + 0.5) break
      // (a pixel more: a line's bottom is read from its text, up to half a pixel above the line's own)
      held = { line: planned.line, pitch: planned.pitch + 1 }
      height = planned.bottom + held.pitch
    }
    // (a page that ends before a floating object's line, or between tied rows, has room below its last line)
    if (chosen.pass.rowsEnd?.page !== 0 && chosen.pass.floatCut !== 0) chosen = this.withLastLineGap(geometry, start, items, isEnd, blocks, chosen, needOf, full)
    // (also where it ends so only with that line's gap)
    if (chosen.pass.rowsEnd?.page === 0) {
      const { height } = chosen.pass.rowsEnd, pass = this.layOutLower(chosen.pass, geometry, start, items, isEnd, height, previousHtml, MeasuredKind.Fixpoint)
      if (pass.starts.length > 1) chosen = { height, pass, references: pass.footnotes.get(0) ?? [] }
    }
    const { notes, carry } = place(chosen.references, chosen.height)
    let next = chosen.pass.starts.length > 1 ? chosen.pass.starts[1]! : null
    if (carry.length > 0 && next) next = { ...next, carry }                           // (null: nextAfterNotes)
    return { page: { start, geometry, bodyHeight: chosen.height, lastLineGap: chosen.lastLineGap, notes, endsAtNext: chosen.pass.floatCut === 0 }, next, carry }
  }
}
