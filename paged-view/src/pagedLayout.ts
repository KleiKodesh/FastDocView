import type { PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { DEFAULT_SECTION, pageGeometry, sectionColumns, sectionIndexAt, startsNewPage, type PageGeometry } from './pagedGeometry'
import { blockStart, compareStarts, isTextOffset, placeOffset, sameCarry, sameCells, sameStart, textBeforeStart, type NoteCarry, type PageStart } from './pagedFlow'
import { PagedHeaderFooters } from './pagedHeaders'
import { isSupersededFetchError, type PagedBlockCache } from './pagedBlockCache'
import { MeasuredKind, type MeasuredNoteReference, type MeasuredPass, type PagedMeasurer } from './pagedMeasurer'
import { PagedPageList, type PagedPageNote } from './pagedPageList'

export type { PagedPageNote } from './pagedPageList'

/** One page a measuring pass found, before it joins its run's page list. */
interface PagedMeasuredPage {
  start: PageStart
  geometry: PageGeometry
  /** The text's height on this page: the page body less its footnotes (CSS px). */
  bodyHeight: number
  /** How far its last line's box reaches below that (withLastLineGap). */
  lastLineGap?: number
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
  pages: PagedPageList
  next: PageStart | null
}

/** A stretch of blocks [first, end) not measured yet, shown as estimated pages. */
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

/** What a measuring pass found: its pages, where the next pass starts (null: the document's end) and the block its flow ended before. */
interface PassResult { pages: PagedMeasuredPage[]; next: PageStart | null; end: number }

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
/** A restart point further than this (estimated pages) before the target is not used: the target block is. */
const MAX_RESTART_DISTANCE_PAGES = 6
/** A block's weight on top of its text length: an empty paragraph still takes a line. */
const BLOCK_WEIGHT_OVERHEAD = 40
/** The footnote separator's height (CSS px) when the document has no separator story of its own (ftnfrm.cxx:258-272). */
export const FOOTNOTE_SEPARATOR_HEIGHT = 18
/** Footnote layout passes per page before the best consistent one is taken. */
const MAX_FOOTNOTE_PASSES = 6

/**
 * Whether the first of `pages`, which begins at the place `start` names, is the page laid out from `start`: not with the cells of a cut row cut
 * otherwise, with a note going on from another place, or under other rules (header rows repeated above it, lines broken anywhere) - that one is
 * laid out again.
 */
const isSamePage = (pages: PagedPageList, start: PageStart) => sameCells(pages.cellsAt(0), start.cells) && sameCarry(pages.carryAt(0), start.carry)
  && pages.repeatsHeaderAt(0) === (start.repeatsHeader === true) && pages.breaksAnywhereAt(0) === (start.breaksAnywhere === true)

/** `start` with every block number in it taken through `move`, the notes going on there too (as PagedPageList.pagesAfter). */
const movedStart = (start: PageStart | null, move: (block: number) => number): PageStart | null =>
  start && { ...start, block: move(start.block), ...(start.carry ? { carry: start.carry.map(note => ({ ...note, block: move(note.block) })) } : {}) }

/**
 * The page index of a paged view: measured runs and unmeasured gaps, in block order, covering the document. Only what is
 * near the viewport is ever measured; nothing walks the whole document. The layout holds positions (page starts), never
 * content: blocks come from the bounded cache, a pass at a time. Every change bumps `version`.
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
  private prefix: Float64Array = new Float64Array(1)
  private restartBlocks: number[] = []
  private prefixCount = -1
  private prefixWeights: Int32Array | null = null
  private prefixSections: unknown = null
  private prefixAnchors: unknown = null
  private readonly noteHeights = new Map<string, number>()
  private readonly noteFirstLines = new Map<string, number>()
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

  private nextTask(): Promise<void> { return new Promise(resolve => this.hostWindow().setTimeout(resolve)) }
  /** The task after the window's next frame (the view sets it; a hidden window renders none). */
  nextFrame: () => Promise<void> = () => this.nextTask()
  /** The window the pages are measured in, for its timers (a measurer without one - a test's stand-in - : the global). */
  private hostWindow(): Window & typeof globalThis { return (this.measurer as { view?: Window & typeof globalThis }).view ?? globalThis as Window & typeof globalThis }

  /** Pages a pass aims at now. */
  private pagesPerPass: number
  /** Blocks a page held in the last pass that laid out more than one page, by paper (geometry key). */
  private readonly blocksPerPage = new Map<string, number>()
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
    for (let i = 0; i < Math.min(count, weights.length); i++) { known += weights[i]!; knownCount++ }
    const average = knownCount > 0 ? known / knownCount : 200
    for (let i = 0; i < count; i++) prefix[i + 1] = prefix[i]! + (i < weights.length ? weights[i]! : average) + BLOCK_WEIGHT_OVERHEAD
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
    this.staleNext = null
    this.changedNotes.clear()
    this.regions = snapshot.regions.map(region => region.kind === 'run' ? { kind: 'run', run: region.run } : { kind: 'gap', gap: { ...region.gap } })
    this.weightPerPage = snapshot.weightPerPage
    this.measuredWeight = snapshot.measuredWeight
    this.measuredPages = snapshot.measuredPages
    this.prefixCount = -1                                       // refreshBlockCount re-reads the covered end
    this.refreshBlockCount()
  }

  /** Estimated weight of blocks [first, end). */
  weight(first: number, end: number): number {
    const count = this.prefix.length - 1
    return this.prefix[Math.min(Math.max(end, 0), count)]! - this.prefix[Math.min(Math.max(first, 0), count)]!
  }

  /** Estimated pages of a gap (at least one when it holds blocks). */
  estimatedPages(gap: PagedGap): number {
    return gap.end <= gap.first ? 0 : Math.max(1, Math.round(this.weight(gap.first, gap.end) / this.weightPerPage))
  }

  /** The block at a fraction of a gap's weight. */
  blockAtFraction(gap: PagedGap, fraction: number): number {
    const target = this.prefix[gap.first]! + fraction * this.weight(gap.first, gap.end)
    let low = gap.first, high = gap.end - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if (this.prefix[middle]! <= target) low = middle; else high = middle - 1
    }
    return low
  }

  geometryAt(block: number): PageGeometry {
    const sections = this.sections
    return pageGeometry(sections[sectionIndexAt(sections, block)]!)
  }

  /**
   * True when the whole document is measured, to its end (page numbers and the page count are exact). A run that has not met the pages after an
   * edit yet, no gap between them, is not: its next pass takes some of those pages away.
   */
  get isComplete(): boolean { return this.regions.every(region => region.kind === 'run' && region.run.next === null) && this.source.isIndexComplete() }

  /** The footnote body minimum of the source (see PagedDocumentSource.footnoteBodyMinimum). */
  private get footnoteBodyMinimum() { return this.source.footnoteBodyMinimum ?? 0.2 }

  // ── planning: measure (async), then return the change to apply (sync) ──────────────────────────────────────

  /** `pass`, or given up when an edit took its blocks away while they were read: no error, it is measured again after the edit. */
  private async unlessOvertaken<T>(epoch: number, pass: Promise<T>): Promise<T | typeof INTERRUPTED> {
    try { return await pass } catch (error) {
      if (epoch !== this.editEpoch && isSupersededFetchError(error)) return INTERRUPTED
      throw error
    }
  }

  /** Measures the pass after run `run`; the change appends it and joins the run after it where page starts meet. */
  async planExtend(run: PagedRun): Promise<PagedChange | null> {
    if (run.next === null) return null
    const start = run.next
    const epoch = this.editEpoch
    const inputs = this.inputCount()
    // decided when the blocks come: a jump asked meanwhile, or a gap scrolled into view, keeps the pass
    const pass = await this.unlessOvertaken(epoch, this.measurePass(start, false, () => this.isBackground() && this.inputCount() !== inputs))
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

  /**
   * Sections' paper changed (blocks [first, last]): every page laid out over them takes its section's new paper at once, as
   * LibreOffice's SwPageFrame::UpdateAttr_ (RES_FRM_SIZE) sets each page frame of the changed page style to the new size before
   * any content is formatted again. The page starts stay until the view lays the blocks out again (they are dirty).
   * `ranges`, `sections`: as when the paper changed; `numbered`: the number a block of these pages had then (an edit before the
   * change is not laid out yet).
   */
  repaper(ranges: readonly { first: number; last: number }[], sections: PagedSection[], numbered: (block: number) => number = block => block): void {
    this.version++
    for (const region of this.regions) {
      if (region.kind !== 'run') continue
      const pages = region.run.pages
      // both ascending: one walk
      for (let i = 0, k = 0; i < pages.length && k < ranges.length; i++) {
        const block = numbered(pages.blockAt(i))
        while (k < ranges.length && ranges[k]!.last < block) k++
        if (k < ranges.length && block >= ranges[k]!.first) pages.replaceGeometry(i, this.geometryOf({ ...pages.startAt(i), block }, sections))
      }
    }
  }

  /** Edits measured (planBlocksChanged), however many passes each took: the test of a windowed refetch counts them. */
  editPasses = 0
  /** Tries of an edit's pass made again because its blocks went stale while they were fetched (for the host's log). */
  editRetries = 0

  /** The pages an edit's passes measured replace every page shown after the edit: they meet a page kept, or go past `shownEnd`. */
  private isEditReplaced(pages: readonly PagedMeasuredPage[], next: PageStart, first: number, oldLast: number, newLast: number, shownEnd: PageStart | null, untilJoined: boolean, isOldPaper: ((block: number) => boolean) | null): boolean {
    // the edit's last block is on no page yet (the caret goes there after a paste); not waited for when the pages shown end
    // inside the edited blocks (every block read again): only what is shown is measured then
    // a page setup change: the pages after the range were cut for the old paper, so no page start of theirs comes again - the
    // whole range laid out is enough, and the next old page is joined where the pass ends (appendPages `reflows`; dirty still)
    // (and only that: a page kept or the shown end never ends it early - the old page joined would hold the blocks left out)
    // (pages laid out on the new paper already, those the reader was at, are no old pages: with a new start and their old end they would hold
    // too much or too little for good, as nothing lays them out again. The pass goes on until it meets a start of theirs, or old paper)
    if (isOldPaper) return this.coversRange(next, newLast) && (isOldPaper(next.block) || this.isKeptStart(next, oldLast, newLast))
    if (!this.endsInside(shownEnd, first, newLast) && compareStarts(next, blockStart(newLast)) <= 0) return false
    if (pages.some(page => this.isKeptStart(page.start, oldLast, newLast)) || this.isKeptStart(next, oldLast, newLast)) return true
    // a changed range laid out on its own (dirty, often off screen): only the joint ends it, as LibreOffice formats the changed
    // frame and the frames it pushes until one lands where it was (layact.cxx SwLayAction::FormatContent: a valid frame is
    // not formatted again, only moved) - never a pass past the shown pages that leaves every page after it to the pump
    if (untilJoined) return false
    return shownEnd === null || (pages.length > 0 && compareStarts(pages[pages.length - 1]!.start, shownEnd) >= 0)
  }

  /** `next` lies past block `last` (its start inside it counts only past its first line): every block up to `last` is on a page. */
  private coversRange(next: PageStart, last: number): boolean {
    return compareStarts(next, blockStart(last)) > 0
  }

  /** The pages shown end inside the edited blocks [first, newLast]: only what is shown is measured with the edit. */
  private endsInside(shownEnd: PageStart | null, first: number, newLast: number): boolean {
    return shownEnd !== null && shownEnd.block >= first && shownEnd.block < newLast
  }

  /** A page after the edited blocks starts at `start` (by the new numbering) already: the new pages join the old ones there. */
  private isKeptStart(start: PageStart, oldLast: number, newLast: number): boolean {
    if (start.block <= newLast) return false
    const old = { ...start, block: start.block - (newLast - oldLast) }
    for (const region of this.regions) {
      if (region.kind !== 'run') continue
      const pages = region.run.pages
      let low = 0, high = pages.length - 1
      while (low <= high) {
        const middle = (low + high) >> 1, order = pages.compareStartAt(middle, old)
        if (order === 0) return true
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
   * meet (a line more moves every page break after it), the layout goes on from the new pages as it always does, a pass a
   * frame, dropping the old pages it passes. The pass is measured before anything changes: the change (one synchronous
   * step) does not take a shown page, whose text may hold the caret, from the view: passes go on (MAX_MORE_EDIT_PASSES at
   * most) until the new pages meet the old ones, or pass `shownEnd` (where the last page shown ends, by the new numbering).
   * `isNumbered`: no later edit changed the block count. Null when one did: the pass is numbered the old way, and nothing
   * changes - the view measures this edit's blocks with the later edit. A pass overtaken by typing or a block read again
   * holds, and the later edit measures its own block after it.
   */
  async planBlocksChanged(first: number, oldLast: number, newLast: number, shownEnd: PageStart | null, isNumbered: () => boolean, untilJoined = false,
                          isOldPaper: ((block: number) => boolean) | null = null): Promise<PagedChange | null> {
    const reflows = isOldPaper !== null
    let epoch = this.editEpoch + 1
    this.editEpoch = epoch
    // the notes measured so far are named by block: renumbered or edited, measured again
    this.noteHeights.clear()
    this.measurer.forgetTable()
    // the next note page's start is named by block too
    this.notePageAhead = null
    this.noteFirstLines.clear()
    const restart = this.editRestart(first)
    // blocks changed in place (any edit that keeps the block count: typing in one paragraph, a Replace All, its undo / redo): the pages as they were bound each pass's blocks (measurePass)
    const inPlace = newLast === oldLast
    let pass: Awaited<ReturnType<PagedLayout['measurePass']>> = null
    // a failed pass still renumbers (the layout goes on from the cut).
    // A later edit splices the block cache under the pass (its fetches are dropped, so a block can come back "not
    // delivered"): that pass was overtaken, not failed, and is not an error - measured again while the numbering holds.
    // the shown pages' blocks are asked for at once, up to a page past them: the passes below would ask for them one after the
    // other, each waiting a round trip behind the one before (run 50937788814: 32 + 63 ms before the replaced text was shown).
    // VS Code draws the viewport's lines in one step, from its first line to its last (viewLayer.ts ViewLayerRenderer.render)
    if (restart && !untilJoined && shownEnd !== null && this.endsInside(shownEnd, first, newLast)) {
      const from = Math.max(0, restart.start.block - 1), end = (inPlace ? this.oldPagesEnd(shownEnd, 1) : null) ?? shownEnd.block + 1
      void this.cache.get(from, Math.min(end - from, MAX_BLOCKS_PER_PASS)).catch(() => {})      // a failure shows when a pass asks for them itself
    }
    if (restart) this.editPasses++
    for (let tries = 1; restart && pass === null && isNumbered(); tries++) try {
      epoch = this.editEpoch
      pass = await this.measurePass(restart.start, inPlace)
      if (pass === null) break                                                     // the index has not reached further yet
      for (let more = 0; pass.next && !this.isEditReplaced(pass.pages, pass.next, first, oldLast, newLast, shownEnd, untilJoined, isOldPaper) && (reflows || more < MAX_MORE_EDIT_PASSES) && isNumbered(); more++) {
        // a reflowing step (a paper change, many passes) and an idle step (untilJoined) wait for a frame before every further pass:
        // one pass a frame at most. After the pass, the first further one ran in the same task (run 50657067206: two passes in one
        // Response.arrayBuffer.then task, 100-190 ms frames); a task each still made one frame (29 + 50 ms: 95 ms, run 51044624601)
        if (reflows || untilJoined || (more > 0 && more % EDIT_PASSES_PER_TURN === 0)) {
          await (reflows || untilJoined ? this.nextFrame() : this.nextTask())
          if (!isNumbered()) break                                                 // an edit came meanwhile: the loop's own check
        }
        // past the pages shown, a pass only has to reach a page kept or the end of the shown ones: aimed at one page, so the frame
        // that applies the shown pages is not held by pages nobody sees (run 50697812445: 8 pages, 47 ms, in the Replace All's
        // frame); LibreOffice formats the visible area first and leaves the rest to later actions (SwLayAction::IsShortCut)
        // only where nothing further on is waited for (isEditReplaced): past the edited blocks (a kept page can be met), or an
        // edited range that goes on past the shown pages (a Replace All to the document's end)
        const aim: number | undefined = !untilJoined && !reflows && shownEnd !== null && compareStarts(pass.next, shownEnd) >= 0
          && (compareStarts(pass.next, blockStart(newLast)) > 0 || this.endsInside(shownEnd, first, newLast)) ? 1 : undefined
        const following: Awaited<ReturnType<PagedLayout['measurePass']>> = await this.measurePass(pass.next, inPlace, undefined, aim)
        if (!following) break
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
        if (tries > 1) await new Promise(resolve => this.hostWindow().setTimeout(resolve, EDIT_RETRY_WAIT))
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
      // blocks renumbered, pages measured again: the place the last stale pass ended at is no place of these pages any more
      this.staleNext = null
      this.changedNotes = new Set([...this.changedNotes].map(block => move(block > newLast && block <= oldLast ? newLast : block)))
      const moveFirst = (block: number) => block < first ? block : block > oldLast ? block + delta : first
      const moveEnd = (end: number) => end <= first ? end : end > oldLast + 1 ? end + delta : newLast + 1
      const endOf = (next: PageStart) => next.block + (next.offset > 0 ? 1 : 0)
      // the cut found again on the regions as they are now (the view measures nothing else meanwhile: the same one)
      const cut = this.editRestart(first)
      const regions: PagedRegion[] = []
      let cutIndex = -1
      for (const region of this.regions) {
        if (region.kind === 'gap') {
          const gap = { first: moveFirst(region.gap.first), end: moveEnd(region.gap.end) }
          if (gap.first < gap.end) regions.push({ kind: 'gap', gap })
          continue
        }
        const run = region.run
        if (cut !== null && cut.run === run) {
          const oldNext = run.next
          const after = run.pages.pagesAfter(oldLast, move)
          run.pages.truncate(cut.pageIndex)
          run.next = cut.start
          cutIndex = regions.length
          regions.push(region)
          if (after.length > 0) {
            const hole = { first: cut.start.block, end: after.blockAt(0) }
            if (hole.first < hole.end) regions.push({ kind: 'gap', gap: hole })
            regions.push({ kind: 'run', run: { pages: after, next: movedStart(oldNext, move) } })
          } else if (oldNext !== null && cut.start.block < moveEnd(endOf(oldNext))) {
            regions.push({ kind: 'gap', gap: { first: cut.start.block, end: moveEnd(endOf(oldNext)) } })
          }
          continue
        }
        const runEnd = run.next === null ? Number.MAX_SAFE_INTEGER : endOf(run.next)
        if (runEnd <= first) { regions.push(region); continue }                        // wholly before the edit
        if (run.pages.length === 0 || run.pages.blockAt(0) > oldLast) {               // wholly after it: renumbered
          regions.push({ kind: 'run', run: { pages: run.pages.pagesAfter(-1, move), next: movedStart(run.next, move) } })
          continue
        }
        // a run starting inside the edited blocks: its pages after them stay, what it covered of them becomes a gap
        const after = run.pages.pagesAfter(oldLast, move)
        const gapFirst = moveFirst(run.pages.blockAt(0))
        const gapEnd = after.length > 0 ? after.blockAt(0) : run.next === null ? this.blockCount : moveEnd(runEnd)
        if (gapFirst < gapEnd) regions.push({ kind: 'gap', gap: { first: gapFirst, end: gapEnd } })
        if (after.length > 0) regions.push({ kind: 'run', run: { pages: after, next: movedStart(run.next, move) } })
      }
      // a gap that began inside the edited blocks starts at the edit's first block now: it keeps only what no region before it covers
      // (without this every Replace All added one more gap over the whole document, and its estimated pages)
      const cutRegion = regions[cutIndex]
      let covered = 0
      this.regions = regions.filter(region => {
        if (region.kind === 'run') { covered = region.run.next === null ? Number.MAX_SAFE_INTEGER : region.run.next.block; return true }
        region.gap.first = Math.max(region.gap.first, covered)
        covered = Math.max(covered, region.gap.end)
        return region.gap.first < region.gap.end
      })
      if (cutRegion) cutIndex = this.regions.indexOf(cutRegion)
      this.prefixCount = -1
      this.refreshBlockCount()
      this.lastEditPages = null
      if (cutIndex >= 0 && pass && restart && cut && sameStart(cut.start, restart.start)) {
        // joined past a gap only when the pass laid out the whole range (else that old page would hold every block left out)
        const isJoined = this.appendPages(cutIndex, pass.pages, pass.next, reflows && (pass.next === null || this.coversRange(pass.next, newLast)))
        // joined to the pages after the edit (they were taken into the cut run): only the pass's pages changed
        if (isJoined) this.lastEditPages = pass.pages.reduce((sum, page) => sum + 1 + (page.start.blanksBefore ?? 0), 1)
      }
      return true
    }
  }

  /**
   * Where an edit of block `first` is measured again from: the run covering the block, and the start of the page before the
   * one where the block starts (keep-with-next and widows can pull its lines back). Null when no run covers it (a gap:
   * nothing measured there to redo).
   */
  private editRestart(first: number): { run: PagedRun; pageIndex: number; start: PageStart } | null {
    for (const region of this.regions) {
      if (region.kind !== 'run' || region.run.pages.length === 0) continue
      const run = region.run, pages = run.pages
      if (pages.blockAt(0) > first) continue
      const covers = run.next === null || run.next.block > first || (run.next.block === first && run.next.offset > 0)
      if (!covers) continue
      // the last page starting at or before the block's start (binary search: the starts are in order)
      const probe = blockStart(first)
      let low = 0, high = pages.length - 1, page = 0
      while (low <= high) {
        const middle = (low + high) >> 1
        if (pages.compareStartAt(middle, probe) <= 0) { page = middle; low = middle + 1 } else high = middle - 1
      }
      // a page ended at the next one's block (endsPageBefore): what it holds may be drawn back with that block, one page further back
      while (page > 1 && pages.endsPageBeforeAt(page)) page--
      const pageIndex = Math.max(0, page - 1)
      // a run starting inside the edited block (an offset in its old text): not a start to measure from
      if (pages.blockAt(pageIndex) === first && pages.offsetAt(pageIndex) > 0) return null
      return { run, pageIndex, start: pages.startAt(pageIndex) }
    }
    return null
  }

  /** The block an edit of block `first` is laid out again from (editRestart), or null. */
  blockLaidOutFrom(first: number): number | null { return this.editRestart(first)?.start.block ?? null }

  /**
   * One pass over changed blocks from `first` on whose pages stand as they were before the change (a Replace All's, laid out when idle):
   * its pages take the place of the old ones up to where it ends, the old ones after it stay until the next pass takes them, so the document
   * keeps its length and the reader's place, and each page is laid out once (LibreOffice: a frame not formatted again yet keeps its old
   * size and place, SwLayAction::FormatContent; input ends the action after a page, and the pages done stay, SwLayAction::CheckIdleEnd).
   * `from` = the first block measured, `next` = the block the next pass goes on from (-1: the document's end was reached), not laid out to its
   * end yet when the pass ended inside it. `staleTo` >= 0: the pass's end is not where an old page begins, or that page is another one now
   * (isSamePage, a changed note going on): the blocks up to that one are to be laid out again, though they did not change.
   * `isStale`: the blocks changed and not laid out yet. Null: given up (`isWanted`), or no page holds the block.
   */
  async planStalePass(first: number, isStale: (block: number) => boolean, isWanted: () => boolean): Promise<{ change: PagedChange; from: number; next: number; staleTo: number } | null> {
    const kept = this.staleNext
    this.staleNext = null
    // right after the pass before: from its last page's end, not from a page before it (a pass of one page with footnotes would never
    // get past the page before `first`), and with all that is known of that end, not only what the page list holds (beginsPass)
    const found = this.editRestart(first)
    const isKept = kept !== null && kept.start.block <= first && this.isAfterPage(kept)
    const restart = isKept && (found === null || compareStarts(kept.start, found.start) > 0) ? kept : found
    if (!restart) return null
    const { run, start } = restart, epoch = this.editEpoch
    const pass = await this.unlessOvertaken(epoch, this.measurePass(start, true, () => !isWanted()))
    if (pass === INTERRUPTED || pass === null || pass.pages.length === 0 || epoch !== this.editEpoch || !isWanted()) return null
    const { next } = pass
    if (next !== null && compareStarts(next, start) <= 0) {
      // (never: measurePass goes on from every page. LibreOffice bounds its loops too, layouter.cxx SwLayouter::LoopControl)
      console.error('PagedLayout: a pass over changed blocks did not go on', { start, next })
      return null
    }
    const after = next === null ? new PagedPageList() : run.pages.pagesAfter(next.block - 1, block => block)
    while (next !== null && after.length > 0 && after.compareStartAt(0, next) < 0) after.dropFirst()
    // a note going on at the pass's end that changed: the old pages hold the rest of the old one, wherever it was cut
    const carried = new Set((next?.carry ?? []).map(({ block }) => block).filter(block => isStale(block) || this.changedNotes.has(block)))
    const isJoined = next === null || after.length === 0 || (after.compareStartAt(0, next) === 0 && isSamePage(after, next) && carried.size === 0)
    const change = () => {
      this.version++
      let index = 0
      while (index < run.pages.length && run.pages.compareStartAt(index, start) < 0) index++
      const oldNext = run.next
      run.pages.truncate(index)
      run.next = start
      const regionIndex = this.regions.findIndex(region => region.kind === 'run' && region.run === run)
      for (const { block } of start.carry ?? []) this.changedNotes.delete(block)
      for (const block of this.changedNotes) if (block >= start.block && (next === null || block <= next.block)) this.changedNotes.delete(block)
      for (const block of carried) this.changedNotes.add(block)
      if (after.length > 0) {
        for (const page of pass.pages) run.pages.push(page.start, page.geometry, page.bodyHeight, page.notes, page.lastLineGap)
        // (as joinFollowing: what only the page before knows)
        if (isJoined) after.replaceStart(0, { ...after.startAt(0), blanksBefore: next!.blanksBefore, endsPageBefore: next!.endsPageBefore })
        run.pages.pushAll(after)
        run.next = oldNext
        this.staleNext = { run, last: pass.pages[pass.pages.length - 1]!.start, start: next! }
      } else {
        // past the run's old end: the blocks between are measured after it
        const end = oldNext === null ? this.blockCount : oldNext.block + (oldNext.offset > 0 ? 1 : 0)
        if (next !== null && next.block < end) {
          const following = this.regions[regionIndex + 1]
          if (following?.kind === 'gap') following.gap.first = next.block
          else this.regions.splice(regionIndex + 1, 0, { kind: 'gap', gap: { first: next.block, end } })
        }
        this.appendPages(regionIndex, pass.pages, next)
      }
      this.prefixCount = -1
      this.refreshBlockCount()
      this.lastEditPages = null
      return true
    }
    return { change, from: start.block, next: next === null ? -1 : next.block, staleTo: isJoined ? -1 : after.blockAt(0) }
  }

  /**
   * Where the last planStalePass ended: the next one goes on from there, never from a page before it. `last` = the start of its last
   * page. Dropped by every change of blocks (planBlocksChanged: an edit, an undo, a redo): it names a block by its number.
   */
  private staleNext: { run: PagedRun; last: PageStart; start: PageStart } | null = null

  /** The blocks of notes that changed and go on past the last stale pass: an old page that carries one is not joined, whatever it shows of it. */
  private changedNotes = new Set<number>()

  /** Whether `place.last` is a page of the run now, and no page starts between it and `place.start`. */
  private isAfterPage({ run, last, start }: { run: PagedRun; last: PageStart; start: PageStart }): boolean {
    if (!this.regions.some(region => region.kind === 'run' && region.run === run)) return false
    const { pages } = run
    let low = 0, high = pages.length
    while (low < high) {
      const middle = (low + high) >> 1
      if (pages.compareStartAt(middle, last) < 0) low = middle + 1
      else high = middle
    }
    if (low === pages.length || pages.compareStartAt(low, last) !== 0) return false
    return low + 1 < pages.length ? pages.compareStartAt(low + 1, start) >= 0 : run.next !== null && sameStart(run.next, start)
  }

  /** A document without a block is one empty page, as Word and LibreOffice show it (their text always has a paragraph). */
  async planEmpty(): Promise<PagedChange> {
    const start = blockStart(0)
    await this.headers.prepare(this.sections[0]!)
    return () => {
      if (this.blockCount > 0 || this.regions.length > 0) return true                    // blocks came meanwhile
      const pages = new PagedPageList(), geometry = this.measuringGeometry(start)
      pages.push(start, geometry, geometry.bodyHeight, [])
      this.regions.push({ kind: 'run', run: { pages, next: null } })
      this.version++
      return true
    }
  }

  /** Starts a run at a restart point at or before block `target` inside a gap and measures its first pass. */
  async planIsland(target: number): Promise<PagedChange | null> {
    const gapIndex = this.gapIndexAt(target)
    if (gapIndex < 0) return null
    const gap = (this.regions[gapIndex] as { kind: 'gap'; gap: PagedGap }).gap
    // the gap's first block, partly measured by the run before it: that run goes on (its next page starts inside the block)
    const previous = this.regions[gapIndex - 1]!
    if (previous?.kind === 'run' && previous.run.next && previous.run.next.block === gap.first && previous.run.next.offset > 0
        && this.weight(gap.first, target) <= MAX_RESTART_DISTANCE_PAGES * this.weightPerPage) return this.planExtend(previous.run)
    let restart = this.restartPoint(gap, target)
    if (previous?.kind === 'run' && previous.run.next && previous.run.next.offset > 0 && restart === gap.first) restart = Math.min(gap.end - 1, gap.first + 1)
    if (restart < gap.first || restart >= gap.end) return null
    const epoch = this.editEpoch
    const pass = await this.unlessOvertaken(epoch, this.measurePass(blockStart(restart)))
    if (pass === INTERRUPTED) return () => true
    if (!pass) return null
    return () => {
      if (epoch !== this.editEpoch) return true                                    // measured before an edit: measured again after it
      const index = this.regions.findIndex(region => region.kind === 'gap' && region.gap === gap)
      if (index < 0 || restart < gap.first || restart >= gap.end) return false
      const before: PagedRegion[] = restart > gap.first ? [{ kind: 'gap', gap: { first: gap.first, end: restart } }] : []
      const run: PagedRun = { pages: new PagedPageList(), next: blockStart(restart) }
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
    const previous = this.regions[index - 1]!
    if (index <= 0 || previous.kind !== 'gap' || run.pages.length === 0) return null
    const end = run.pages.blockAt(0)
    let target = Math.min(end, previous.gap.end) - 1
    const wanted = this.pagesPerPass * this.weightPerPage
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
      if (this.restartBlocks[middle]! <= target) { found = middle; low = middle + 1 } else high = middle - 1
    }
    const candidate = found >= 0 ? this.restartBlocks[found]! : -1
    if (candidate >= gap.first && this.weight(candidate, target) <= MAX_RESTART_DISTANCE_PAGES * this.weightPerPage) return candidate
    return target
  }

  /**
   * The end (exclusive) of the blocks the measured pages from `start` over `pages` pages held: one past the block where the
   * page after them starts (it holds that page's first lines too). Null when no run holds `start` or the run ends sooner.
   */
  private oldPagesEnd(start: PageStart, pages: number): number | null {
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
      if (target < list.length) return list.blockAt(target) + 1
      return null
    }
    return null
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
    const weight = this.weight(first, measuredEnd)
    this.measuredWeight += weight
    this.measuredPages += pass.pages.length
    if (this.measuredPages >= 3) this.weightPerPage = this.measuredWeight / this.measuredPages
    // per paper too: a landscape or narrow-margin section holds another weight a page, and a pass aimed at its pages by the
    // document's average laid out twice the aim (live run 50629982010: 10 pages a pass aimed at 5, a 118 ms frame)
    const key = pass.pages[0]!.geometry.key
    if (!this.paperGeometry.has(key)) this.paperGeometry.set(key, { bodyWidth: pass.pages[0]!.geometry.bodyWidth, bodyHeight: pass.pages[0]!.geometry.bodyHeight })
    const own = this.weightByPaper.get(key) ?? { weight: 0, pages: 0 }
    this.weightByPaper.set(key, { weight: own.weight + weight, pages: own.pages + pass.pages.length })
  }

  /** Measured block weight and pages per paper (geometry key): small, one entry per page setup in the document. */
  private readonly weightByPaper = new Map<string, { weight: number; pages: number }>()

  /** The weight a page of this paper holds: measured on it once 3 pages were, else the document's average scaled by text area. */
  private weightPerPageOf(key: string, geometry: { bodyWidth: number; bodyHeight: number }): number {
    const own = this.weightByPaper.get(key)
    if (own && own.pages >= 3) return own.weight / own.pages
    if (this.measuredPages < 3) return this.weightPerPage
    // scaled by text area against the first paper measured
    const first = this.weightByPaper.entries().next().value as [string, { weight: number; pages: number }] | undefined
    const firstGeometry = first ? this.paperGeometry.get(first[0]) : undefined
    if (!firstGeometry) return this.weightPerPage
    const ratio = (geometry.bodyWidth * geometry.bodyHeight) / Math.max(1, firstGeometry.bodyWidth * firstGeometry.bodyHeight)
    return Math.max(1, this.weightPerPage * ratio)
  }
  private readonly paperGeometry = new Map<string, { bodyWidth: number; bodyHeight: number }>()

  /**
   * Adds measured pages (and the next start) to the run at `index`, eating the gap after it; when the pages reach the run
   * after that gap, its pages before the reached start are dropped (measured from a later restart point, they lose) and the
   * two runs join where a page start is the same in both: true then (the pages from there on are the ones already there).
   */
  private appendPages(index: number, pages: PagedMeasuredPage[], next: PageStart | null, reflows = false): boolean {
    this.version++
    const run = (this.regions[index] as { kind: 'run'; run: PagedRun }).run
    for (const page of pages) {
      if (run.next && compareStarts(page.start, run.next) < 0) continue          // already measured (never: a pass starts at next)
      if (this.joinFollowing(index, page.start)) return true
      run.pages.push(page.start, page.geometry, page.bodyHeight, page.notes, page.lastLineGap)
    }
    run.next = next
    if (next === null) { this.regions.splice(index + 1); return false }               // the document's end: nothing follows
    if (this.joinFollowing(index, next, reflows)) return true
    const following = this.regions[index + 1]
    if (following?.kind === 'gap') {
      following.gap.first = Math.max(following.gap.first, next.block)
      if (following.gap.first >= following.gap.end) this.regions.splice(index + 1, 1)
    }
    return false
  }

  /** If `start` reaches the run after run `index` (past an emptied gap), drops its earlier pages; joins on an equal start. */
  private joinFollowing(index: number, start: PageStart, reflows = false): boolean {
    const run = (this.regions[index] as { kind: 'run'; run: PagedRun }).run
    let followingIndex = index + 1
    if (this.regions[followingIndex]?.kind === 'gap') {
      const gap = (this.regions[followingIndex] as { kind: 'gap'; gap: PagedGap }).gap
      if (start.block < gap.end && !reflows) return false                     // a page setup change: joined across it (below)
      followingIndex++
    }
    const following = this.regions[followingIndex]
    if (following?.kind !== 'run') return false
    const pages = following.run.pages
    while (pages.length > 0 && pages.compareStartAt(0, start) < 0) pages.dropFirst()
    if (pages.length > 0 && pages.compareStartAt(0, start) === 0 && !isSamePage(pages, start)) pages.dropFirst()
    if (pages.length > 0 && pages.compareStartAt(0, start) === 0) {
      // the empty pages before the joint were counted by the run that reached it (an island starting there cannot see them)
      // (nor whether the page before ends at it)
      pages.replaceStart(0, { ...pages.startAt(0), blanksBefore: start.blanksBefore, endsPageBefore: start.endsPageBefore })
      run.pages.pushAll(pages)
      run.next = following.run.next
      this.regions.splice(index + 1, followingIndex - index)
      return true
    }
    if (reflows && pages.length > 0) {
      // a page setup change (planBlocksChanged `reflows`): the next old page, cut for the old paper, starts at `start` from now
      // on - it holds the blocks up to its old end, its blocks dirty still (the view lays them out again), so the pages after
      // it stay in the rows rather than behind a gap until the idle steps reach them
      pages.replaceStart(0, start)
      run.pages.pushAll(pages)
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

  /** True when `start` begins its section's first page (a section that starts a new page, at its first block). */
  isSectionFirst(start: PageStart, sections = this.sections): boolean {
    if (start.offset !== 0) return false
    const section = sections[sectionIndexAt(sections, start.block)]!
    return section.firstBlockIndex === start.block && (start.block === 0 || startsNewPage(section))
  }

  /** The geometry a page from `start` is measured at: its section's page with the body moved by the header and footer. */
  measuringGeometry(start: PageStart): PageGeometry { return this.geometryOf(start, this.sections) }

  private geometryOf(start: PageStart, sections: PagedSection[]): PageGeometry {
    return this.headers.bodyGeometry(sections[sectionIndexAt(sections, start.block)]!, this.isSectionFirst(start, sections))
  }

  /**
   * One measuring pass (layOutPass), every page start of it and the next one after the one before it: a page that holds nothing would
   * begin again without end. LibreOffice guards the same place (SwTabFrame::Split's bKeepNextRow stops at the repeated rows,
   * tabfrm.cxx:1361-1395; MakeAll tries again without the row keep, :3236-3246). A pass that does not go on from its page k ends
   * before it; one that does not go on from its first page lays that page out again without the repeated header rows, then breaking
   * wherever it is full, and at last cuts the block at the page's height - each start stored as laid out, so it is drawn the same, and
   * nothing is skipped: the next page starts where this one's content ends.
   */
  private async measurePass(start: PageStart, boundByOldPages?: boolean, isInterrupted?: undefined, aimPages?: number): Promise<PassResult | null>
  private async measurePass(start: PageStart, boundByOldPages: boolean, isInterrupted: () => boolean): Promise<PassResult | null | typeof INTERRUPTED>
  private async measurePass(start: PageStart, boundByOldPages = false, isInterrupted?: () => boolean, aimPages?: number): Promise<PassResult | null | typeof INTERRUPTED> {
    let from = start
    for (;;) {
      const pass = await this.layOutPass(from, boundByOldPages, isInterrupted, aimPages)
      if (pass === null || pass === INTERRUPTED) return pass
      const follows = (k: number) => {
        const next = k + 1 < pass.pages.length ? pass.pages[k + 1]!.start : pass.next
        return next === null || compareStarts(next, pass.pages[k]!.start) > 0
      }
      let stuck = 0
      while (stuck < pass.pages.length && follows(stuck)) stuck++
      if (stuck === pass.pages.length) return pass
      if (stuck > 0) return { ...pass, pages: pass.pages.slice(0, stuck), next: pass.pages[stuck]!.start }
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings) console.debug('[paged] a page without progress', from)
      if (from.repeatsHeader) from = this.measurer.withoutHeader(from, this.sections, this.measuringGeometry(from))
      else if (!from.breaksAnywhere) from = { ...from, breaksAnywhere: true }
      else {
        const page = pass.pages[0]!
        const y0 = from.y0 + page.bodyHeight + (page.lastLineGap ?? 0)
        return { ...pass, pages: [page], next: this.measurer.blockHeight(from.block, this.sections, page.geometry) > y0 + 0.5
          ? { block: from.block, offset: placeOffset(from.offset > 0 && isTextOffset(from.offset) ? from.offset + 1 : textBeforeStart(from.offset), y0), y0 } : from.block + 1 < this.blockCount ? blockStart(from.block + 1) : null }
      }
    }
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
  private async layOutPass(start: PageStart, boundByOldPages: boolean, isInterrupted?: () => boolean, aimPages?: number): Promise<PassResult | null | typeof INTERRUPTED> {
    // the start's own section must be final before its paper is read
    while (!this.source.isIndexComplete() && this.settledBlockCount <= start.block) {
      const known = this.blockCount
      await this.source.scan(5000)
      if (this.blockCount === known && !this.source.isIndexComplete()) break
      this.refreshBlockCount()
    }
    const baseKey = this.geometryAt(start.block).key
    const paper = this.geometryAt(start.block)
    // `aimPages`: this pass's own aim (an edit's pass past the pages shown); its cost per page does not fit the next passes' aim
    const aim = aimPages ?? this.pagesPerPass
    let wanted = (aim + 1) * this.weightPerPageOf(baseKey, paper)
    let isFirstTry = true
    // the block count is unchanged: the pages laid out before the edit still say where the aimed-at pages end (as LibreOffice's
    // frames keep their place until formatted again, SwLayAction::FormatContent). The weight estimate alone can miss a stretch
    // of light blocks by several times (measured: a pass aimed at 3 pages laid out 12, 70-90 ms in one frame). A first try
    // that comes out short grows past this bound as without it.
    const oldEnd = boundByOldPages ? this.oldPagesEnd(start, aim + 1) : null
    // the blocks the last passes held a page, for this paper: the first try takes about the aimed pages' worth, so a weight
    // estimate gone stale (a paper change: the new paper has no measured weight per page yet) cannot make a pass lay out several
    // times its aim in one task (a pass aimed at 2 pages laid out 7, 44 ms, KleiKodeshProject run 50716057983) - as SwLayAction
    // formats page by page and checks CheckIdleEnd between pages
    const learned = this.blocksPerPage.get(baseKey)
    const blockCap = this.fitsPassToBudget && learned !== undefined ? Math.max(4, Math.ceil((aim + 1) * learned * 1.25)) : null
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
      while (end < reach && end - start.block < MAX_BLOCKS_PER_PASS && this.weight(start.block, end) < wanted && (oldEnd === null || !isFirstTry || end < oldEnd)
             && (blockCap === null || !isFirstTry || end - start.block < blockCap)) {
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
      const preparing = performance.now()
      await Promise.all([...[...touched].map(i => this.headers.prepare(sections[i]!)), this.prepareSeparator()])
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings && performance.now() - preparing > 2)
        performance.measure(`paged headers prepare ${touched.size} sections`, { start: preparing, end: performance.now() })
      const reading = performance.now()
      // from the block before the start: its space after spaces the first block (buildFlow previousHtml)
      const blocks = await this.cache.get(Math.max(0, start.block - 1), end - Math.max(0, start.block - 1))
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
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings && performance.now() - reading > 2)
        performance.measure(`paged pass blocks read ${start.block}-${end}`, { start: reading, end: performance.now() })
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
        return { pages: [page.page], next: this.afterNotes(geometry, start, page, nextAfterAll, blocks), end }
      }
      const previousHtml = blocks.find(block => block.index === start.block - 1)?.html
      // a pass that meets a footnote reference is cut at the first page holding one: laid out first only to a page past the
      // first block with a footnote (noteBoundedPass); the whole pass when that layout does not decide the same pages
      const laying = performance.now()
      const bounded = isFirstTry ? this.noteBoundedPass(geometry, start, blocks.filter(block => block.index >= start.block), end, previousHtml) : null
      const pass = bounded?.pass ?? this.measurer.measure(geometry, sections, start, items, isEnd, undefined, previousHtml, one => this.beginsItsPass(one, geometry, items), this.pagesOfPass(start, geometry, items))
      // a pass with its own aim (one page) says little of the cost per page (its fixed cost weighs more): it does not fit the aim
      if (aimPages === undefined) this.passTook(performance.now() - laying, pass.starts.length)
      if (pass.starts.length >= 2) {
        const held = pass.starts[pass.starts.length - 1]!.block - start.block
        if (held > 0) this.blocksPerPage.set(baseKey, held / (pass.starts.length - 1))
      }
      // the live test's frame log: each pass's pages and cost (set by the test rig only)
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings)
        performance.measure(`paged pass ${start.block}-${end} ${pass.starts.length} pages (aim ${aim})`, { start: laying, end: performance.now() })
      if (!bounded) this.counted(pass, MeasuredKind.Pass)
      isFirstTry = false
      if (!pass.isComplete && pass.starts.length < 2) {
        if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) { wanted *= 2; continue }
        if (!isEnd) return null                                                  // the index has not reached further yet: try later
      }
      // no keep-with-next check here: an incomplete pass drops its last page, and the layout never breaks a keep chain that fits on
      // a page (buildFlow gives a keeping paragraph, and a table that keeps as Word's, break-after / break-inside: avoid), so a chain
      // that runs on past the pass's last block lies whole on that dropped page and is laid out again, with its end, by the next
      // pass; a chain the layout breaks (longer than a page) breaks with its end too, as in LibreOffice (SwFlowFrame::
      // IsKeepFwdMoveAllowed, flowfrm.cxx:124-147, is false once the chain's first frame cannot move on).
      const pageCount = pass.isComplete ? pass.starts.length : pass.starts.length - 1
      // the first later page that needs a layout of its own
      // (a page that passes its bottom margin was laid out at a height of its own, one that breaks anywhere by a rule of its own)
      let cut = this.isPageOfItsOwn(pass, start, geometry) ? Math.min(1, pageCount) : pageCount
      for (let k = 1; k < cut; k++) {
        if (this.beginsItsPass(pass.starts[k]!, geometry, items)) { cut = k; break }
      }
      const firstNotePage = [...pass.footnotes.keys()].filter(column => column < cut).sort((a, b) => a - b)[0]
      if (firstNotePage === 0) {
        // the note page alone: its text only shrinks below what the full-height layout put on it, so the blocks up to the
        // next page's start (plus a few for keep-with-next and widows) are all it can hold
        const limit = pass.starts.length > 1 ? Math.min(end, pass.starts[1]!.block + 3) : end
        // the bounded pass over exactly the blocks below the limit is the fixpoint's first layout (full height, same flow)
        const firstLayout = bounded && bounded.end === limit && pass.bodyHeight === geometry.bodyHeight ? pass : undefined
        const page = this.footnoteFixpoint(geometry, start, blocks.filter(block => block.index < limit), isEnd && limit >= end, firstLayout)
        const sectionCut = this.continuousSectionAfterNotes(start, page)
        if (sectionCut !== null) return this.cutAtSection(geometry, start, blocks, sectionCut, end)
        if (page.next === null && !isEnd) { wanted *= 2; if (end - start.block < MAX_BLOCKS_PER_PASS && !reachesEnd) continue; return null }
        return { pages: [page.page], next: this.afterNotes(geometry, start, page, nextAfterAll, blocks), end }
      }
      if (firstNotePage !== undefined) cut = firstNotePage
      // the note page the next pass starts at, and its next page's start here: the next pass's bounded layout ends there
      if (firstNotePage !== undefined && firstNotePage + 1 < pass.starts.length) this.notePageAhead = { start: pass.starts[firstNotePage]!, next: pass.starts[firstNotePage + 1]! }
      const pages = pass.starts.slice(0, cut).map(s => ({ start: s, geometry, bodyHeight: pass.bodyHeight, notes: [] }))
      // a forced break right before a new-page section leaves empty pages: the section's first page counts them
      const nextAtBoundary = nextAfterAll && pass.trailingBlanks > 0 ? { ...nextAfterAll, blanksBefore: pass.trailingBlanks } : nextAfterAll
      const next = cut < pageCount ? pass.starts[cut]! : pass.isComplete ? nextAtBoundary : pass.starts[pageCount]!
      return { pages, next, end }
    }
  }

  /**
   * A page that is laid out from its own start, never as a later page of a pass: one with a text area of its own (header rows repeated on
   * top, another paper), and one that starts inside a table with rows that keep with the next. What such rows do on it depends on the rows above:
   * laid out from its start they are above the page (buildFlow keepRowsShownBefore), in a pass from further up they are rows of the page before,
   * and the same page could end at another place - the pages would depend on how many a pass takes.
   */
  private beginsItsPass(start: PageStart, geometry: PageGeometry, items: { index: number; html: string }[]): boolean {
    return start.repeatsHeader === true || start.beginsPass === true || this.measuringGeometry(start).key !== geometry.key
      || (start.offset > 0 && this.hasKeepingRow(items.find(item => item.index === start.block)?.html ?? ''))
  }

  /** Whether a row of the table keeps with the next: asked for every page in it, read once. */
  private hasKeepingRow(html: string): boolean {
    if (this.keepingRow.html !== html) this.keepingRow = { html, isThere: /<tr[^>]*\sdata-row-keep(?=[\s>=/])/.test(html) }
    return this.keepingRow.isThere
  }
  private keepingRow = { html: '', isThere: false }

  /** The pages a pass from `start` is for (PagedMeasurer.measure): one where each is likely to begin its own. */
  private pagesOfPass(start: PageStart, geometry: PageGeometry, items: { index: number; html: string }[]): number {
    return start.offset > 0 && this.beginsItsPass(start, geometry, items) ? 1 : this.pagesPerPass
  }

  /** Only the first page of `pass` is laid out as the pages after it would be on their own. */
  private isPageOfItsOwn(pass: MeasuredPass, start: PageStart, geometry: PageGeometry): boolean {
    return pass.bodyHeight !== geometry.bodyHeight || start.breaksAnywhere === true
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
    const pass = this.measurer.measure(geometry, this.sections, start, items.filter(item => item.index < bound), false, undefined, previousHtml, one => this.beginsItsPass(one, geometry, items), this.pagesOfPass(start, geometry, items))
    this.counted(pass, MeasuredKind.Pass)
    const pageCount = pass.starts.length - 1
    let cut = this.isPageOfItsOwn(pass, start, geometry) ? Math.min(1, pageCount) : pageCount
    for (let k = 1; k < cut; k++) {
      if (this.beginsItsPass(pass.starts[k]!, geometry, items)) { cut = k; break }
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
   * The start after a page with footnotes. A note cut on the last page before a section's own paper goes on on that section's first page, one cut on the
   * document's last page on a page of its own, with nothing but the rest of the note: LibreOffice takes the next page, whatever section it is of, and
   * inserts one where there is none (SwFrame::GetNextFootnoteLeaf, ftnfrm.cxx:734-815, called by SwContentFrame::MoveFootnoteCntFwd, :2929). That page starts
   * past the end of the last block, below its bottom, so nothing of the text is on it; a further one a page lower.
   */
  private afterNotes(geometry: PageGeometry, start: PageStart, page: { next: PageStart | null; carry: NoteCarry[] }, nextAfterAll: PageStart | null,
                     blocks: { index: number; notes?: { kind: string; html: string }[] }[]): PageStart | null {
    if (page.next || page.carry.length === 0) return page.next ?? nextAfterAll
    if (nextAfterAll) {
      const width = this.measuringGeometry(nextAfterAll).bodyWidth
      const htmlOf = (note: NoteCarry) => blocks.find(block => block.index === note.block)?.notes?.filter(one => one.kind === 'footnote')[note.ordinal]?.html ?? ''
      return { ...nextAfterAll, carry: width === geometry.bodyWidth ? page.carry
        : page.carry.map(note => note.shown > 0 ? { ...note, shown: this.measurer.notePlaceAt(htmlOf(note), geometry.bodyWidth, note.shown, width) } : note) }
    }
    const block = this.blockCount - 1, { text, height } = this.measurer.endOfBlock(block, this.sections, geometry)
    const y0 = start.block === block && start.y0 >= height ? start.y0 + geometry.bodyHeight : Math.ceil(height) + 1
    return { block, offset: placeOffset(text, y0), y0, carry: page.carry }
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
   * its notes still fit; the body height (the notes area's top) stays.
   */
  private withLastLineGap(geometry: PageGeometry, start: PageStart, items: { index: number; html: string }[], isEnd: boolean,
                          blocks: { index: number; html: string }[], chosen: { height: number; pass: MeasuredPass; references: MeasuredNoteReference[]; lastLineGap?: number },
                          needOf: (references: MeasuredNoteReference[]) => number, full: number) {
    const next = chosen.pass.starts[1]
    if (!next || chosen.pass.starts.length < 2) return chosen
    // a page whose notes already fill the notes area (a cut note) has no room for another reference's notes either
    if (needOf(chosen.references) > full - chosen.height + 0.5) return chosen
    const previousHtml = blocks.find(block => block.index === start.block - 1)?.html
    const measure = (height: number) => {
      const pass = this.measurer.measure(geometry, this.sections, start, items, isEnd, height, previousHtml, undefined, 1)
      this.counted(pass, MeasuredKind.LastLineGap)
      return pass
    }
    // the chosen layout in the measuring box again (another pass may have come after it; when none did, the box holds it)
    const again = this.measurer.isShowing(chosen.pass) ? chosen.pass : measure(chosen.height)
    const gap = this.measurer.nextPageFirstLineGap(geometry, again.starts[1] ?? next)
    if (gap < 0.5 || chosen.height + gap > full + 0.5) return chosen
    const pass = measure(chosen.height + gap)
    const moved = pass.starts[1]
    // one more line: of the same block, or its last line (the next page then starts at the following block); never a
    // further block (an empty paragraph, a space before dropped at the top)
    const oneLine = moved && (moved.block === next.block || (moved.block === next.block + 1 && moved.offset === 0))
    if (!moved || !oneLine || compareStarts(moved, next) <= 0) return chosen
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
    const sections = this.sections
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
    // the least of a note this page takes: its first two lines (PagedMeasurer.noteFirstLinesHeight)
    const firstLines = (block: number, ordinal: number) => {
      const key = `${block}:${ordinal}:${geometry.bodyWidth}`
      let height = this.noteFirstLines.get(key)
      if (height === undefined) {
        const notes = blocks.find(b => b.index === block)?.notes?.filter(note => note.kind === 'footnote') ?? []
        height = notes[ordinal] ? this.measurer.noteFirstLinesHeight(notes[ordinal].html, geometry.bodyWidth, 2) : 0
        if (this.noteFirstLines.size > 20000) this.noteFirstLines.clear()
        this.noteFirstLines.set(key, height)
      }
      return height
    }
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
      const pass = given ?? this.measurer.measure(geometry, sections, start, items, isEnd, height, blocks.find(block => block.index === start.block - 1)?.html, undefined, 1)
      if (!given) this.counted(pass, this.measuringSectionCut ? MeasuredKind.SectionCut : MeasuredKind.Fixpoint)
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
          target = Math.max(minimum, Math.min(height, lastLine))
        } else target = Math.max(minimum, full - need)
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
    chosen = this.withLastLineGap(geometry, start, items, isEnd, blocks, chosen, needOf, full)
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
      // cut: the part that fits stays (at least a line's worth, else all of it moves on)
      // (between two lines: a line cut in two stood half on each page)
      const html = blocks.find(b => b.index === note.block)?.notes?.filter(one => one.kind === 'footnote')[note.ordinal]?.html ?? ''
      const isEnough = room >= (note.from === 0 ? Math.max(12, firstLines(note.block, note.ordinal)) : 12)
      const shown = isEnough ? Math.max(0, this.measurer.noteCut(html, geometry.bodyWidth, note.from + room) - note.from) : 0
      if (shown > 0) notes.push({ block: note.block, ordinal: note.ordinal, from: note.from, to: note.from + shown })
      carry.push({ block: note.block, ordinal: note.ordinal, shown: note.from + shown })
      room = 0
    }
    let next = chosen.pass.starts.length > 1 ? chosen.pass.starts[1]! : null
    if (carry.length > 0) next = next ? { ...next, carry } : null
    return { page: { start, geometry, bodyHeight: chosen.height, lastLineGap: chosen.lastLineGap, notes }, next, carry }
  }
}
