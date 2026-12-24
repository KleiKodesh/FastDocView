import { mergeDirtyRanges, nextIdleRange, isOrderedPairs, takeDirty, type DirtyRange } from './pagedDirtyRanges'
import type { PagedBorderSide, PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { PagedBlockCache, isSupersededFetchError } from './pagedBlockCache'
import { NOTE_SPACE_LIMIT, PagedMeasurer, textNodes } from './pagedMeasurer'
import { FOOTNOTE_SEPARATOR_HEIGHT, needsBlankForSide, PagedLayout, restartedNumber, type PagedLayoutSnapshot, type PagedChange, type PagedPageNote, type PagedRun } from './pagedLayout'
import { sectionIndexAt, type PageGeometry } from './pagedGeometry'
import { formatPageNumber } from './pagedNumbers'
import { placeStoryObjects, type PageKind } from './pagedHeaders'
import { blockStart, buildFlow, compareStarts, isInlineBlock, isTextOffset, PAGED_FLOW_CSS, type CutCell, type PageStart } from './pagedFlow'
import type { PagedPageList } from './pagedPageList'
import { LOOSE_WORD_GAP, widestWordGap } from './pagedWordGaps'
import { PagedStrip, STRIP_BLANK, STRIP_GAP, STRIP_NONE, STRIP_PAGE } from './pagedStrip'
import { PagedRows, type PagedRowsChange } from './pagedRows'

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

/**
 * The scroller the host shows the pages in. The view never scrolls by itself: it hands the host ROWS (a page, a pair of
 * pages, a row of pages - one leaf of the arrangement each, with its exact size: PagedView.rowCount / rowSizes) and draws a
 * row into the element the host's scroller shows it in (PagedView.attachRow / detachRow); the host's scroller windows the
 * rows and tells the view where it is. Positions here are rows and CSS px into them; the view turns them into reading
 * positions.
 */
export interface PagedViewport {
  /** The first row showing at the viewport's start and how far (CSS px) the viewport's start lies past the row's start; null: nothing shown yet. */
  firstVisible(): { row: number; offset: number } | null
  /** The viewport's client size (CSS px). */
  size(): { width: number; height: number }
  /** Shows `row` at the viewport's start, `offset` px into it (a jump). Resolves true when shown; false when superseded. */
  showRow(row: number, offset: number): Promise<boolean>
  /** Moves the view by `px` along its axis at once (the last px of a jump: recoverStableView). None: a jump is as exact as its rows. */
  nudge?(px: number): void
  /** Scrolls across the rows (a vertical arrangement's horizontal scroll: the column centred, the text column of a 'text' fit). */
  scrollAcross(left: number): void
  /**
   * The rows changed (rowCount / rowSizes): `change` is the one contiguous run of rows that became others (none: only sizes
   * or drawings changed - `at` is the row count). The host lists the new rows, keeping the others in place, and draws the
   * rows it shows again (attachRow): a row's pages may have changed with its identity kept (a wrapped row gaining a page).
   */
  rowsChanged(change: PagedRowsChange): void
  /**
   * Resolves once the scroller has rendered the rows told so far (rowsChanged) and held its anchor after them - its own reads and
   * writes for the change are over. A background relayout writes its pages only then, so the scroller's reads lay out none of
   * them. None: a view without a scroller that updates on its own; resolved at once.
   */
  rowsSettled?(): Promise<void>
  /** The rows are a new list (the arrangement changed: see arrangement()): the host shows them from `start`. */
  rowsReplaced(start: { row: number; offset: number }): void
}

export interface PagedViewOptions {
  /** Checks: every page start's y0 found without the probe is checked against the probe (state().y0Checks). Off in the app. */
  verifyY0?: boolean
  /** Checks: the pages a layout pass aims at (default 6); page starts must be the same whatever it is. Unset in the app. */
  pagesPerPass?: number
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
  /** The scroller the pages are shown in (PagedViewport). None: a view that lays out and draws pages on request only (print, thumbnails). */
  viewport?: PagedViewport
  /**
   * Lays out what the host draws itself inside the rendered HTML (the app's tab stops, equations, shapes, Fontwork): called
   * on every flow the measurer lays out and on every page, note area and header / footer shown, so both see the same.
   */
  decorate?: (root: HTMLElement) => void
  /**
   * A snapshot of an earlier view of the same document (`PagedView.snapshot()`): the pages measured then are shown at once.
   * The document is laid out whole, page after page from the start, in the background (positions only: nothing is kept but
   * page starts): the pages are the same wherever the reader goes, a jump or a restored position never lands on pages that
   * later change, and the page count is exact. The rows grow as it goes; a jump past them waits for the layout.
   */
  snapshot?: PagedViewSnapshot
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
export const PAGED_LAYOUT_VERSION = 43   // 43 (36 to 39, 41 and 42 are other branches'): a page that goes on with a footnote always shows a piece of it, a long table is laid out in slices with the whole table's columns, a rest of a table row starts at each cell's own line; 40: an .odt's index titles are blocks, spaces past Word's limits as Word has them; 35: a page that starts in a cut table row goes on in each cell from that cell's own line, one inside a table with rows that keep or a merged cell cut is laid out from its own start; a page start without text is a fraction between text offsets, in order; 34: a page break between two paragraphs of a section of columns starts a page, not the next column; 33: the mark after a page break has a line of its own only where Word gives it one (hasMarkLineAfterPageBreak), a section after it starts on that page; no dashed rule above a paragraph with a page break before; 32: every page starts after the one before it; repeated header rows give way as in Word (from mode 15 on a page its first row does not fit under, before it where nothing would fit), header rows and rows that keep are not split while they fit on a page, the last row of a table keeps with the text after it; a box without width at a column's edge counts in its own column; 31: from compatibility mode 15 a kept table that does not fit on a page with its title starts the page after it, repeated header rows always keep; before it they are asked; tables of .doc, .rtf and .odt keep too; 30: tables whose rows keep with the next move whole, rows that keep stay together, as Word (29: branch wip/replace-speed); 28: measured without the host's CSS zoom; 27: an object a header's / footer's text runs through (a page background) takes no room in it; 26: a page starting inside a table cut by the page before is laid out on its own, as it is drawn; 25: an empty paragraph is one line, never split; a break-only paragraph leaves nothing past its break; 24: a page starting inside its block after a break of that block is not broken again by it; 23: a page start inside a block without text counts the block's pieces before it by the columns' own rule (their middle); 22: no block is laid out before its section is final (.docx while the index builds); 21: a page start inside a block without text where the page begins is named by its distance below the block top (the same whichever pass measures it); 20: a reference line orphan control moves on keeps its next line, its note cut shorter; 19: a footnote page's last line needs only its text above the notes (multiple spacing gap after the line); 18: line heights in em to 4 decimals; 17: the last footnote's space after counts again (14 undone); exact lines exactly high (runs line-height 0); 16: references in a cut block's part on the page before are not this page's; 15: a reference line stays and its note is cut or moved whole as in Word; 14: the last footnote's space after may pass the bottom margin; 13: a paragraph ending with a break keeps its mark's line on the next page; 12: no negative space before at the top of a column; 11: the footnote separator story's own height; 10: the larger of space after / before between paragraphs where Word takes it; 2: empty pages between page breaks; breaks inside table cells ignored; 3: merged cells crossing a page; 4: header rows over a cut row; 5: rows shown before are hidden, not removed (whole-block offsets); 6: objects placed on the page are out of the flow; 7: empty spans before a break removed (leaf indices); 8: auto line height from the text faces; 9: continuous sections after notes start a page

/** A view's pages and its reading position, to open the same document again exactly where the reader was. */
export interface PagedViewSnapshot {
  layout: PagedLayoutSnapshot
  anchor: ReadingAnchor | null
}

/** A reading position: a page start plus a distance below it, or a block inside a gap. */
export interface ReadingAnchor { block: number; offset: number; delta: number }

export type { PagedRowsChange } from './pagedRows'

/** Space kept at each side of the text column when the zoom fits the text (CSS px at zoom 1). */
const TEXT_FIT_PADDING = 12
/** An idle layout step is tried at the latest this long after it was asked (ms), idle or not; input since then still puts it off. */
const IDLE_STEP_TIMEOUT = 2000
/** Idle steps start only once no real edit was announced for this long (ms): a burst of edits is laid out first. */
const IDLE_QUIET_MS = 1500
/** The background layout, waiting for input to be quiet, looks again this often (ms): a jump asked meanwhile is not held back. */
const PUMP_INPUT_CHECK_MS = 100
/** The most blocks one idle step lays out again: a longer dirty range takes several steps. */
const IDLE_STEP_MAX_BLOCKS = 200
/** The blocks of an idle step over a paper change (it yields between its passes, so its size does not make a long frame). */
const IDLE_REFLOW_STEP_BLOCKS = 5000
/** The fewest blocks an idle step lays out (it always gets on). */
const IDLE_STEP_MIN_BLOCKS = 8
/** The first idle step's blocks (about the budget at the cost measured on GitHub: 80-116 ms for 200 blocks). */
const IDLE_STEP_FIRST_BLOCKS = 40
/** Rounds of layOutInPlace over the pages in the DOM before the rest is left to the idle steps (SwLayAction::IsShortCut). */
const MAX_SHOWN_ROUNDS = 6

/** The live test's trace of the layout steps (set by the test rig only, as __pagedViewTimings). */
function trace(what: string, detail: Record<string, unknown> | (() => Record<string, unknown>)): void {
  if (!(globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings) return
  console.info('[paged trace]', what, JSON.stringify({ t: Math.round(performance.now()), ...(typeof detail === 'function' ? detail() : detail) }))
}

/** Frames a page waits for at most before it goes on without one (a hidden window gets none). */
const FRAME_WAIT_MAX_MS = 100

/**
 * What one idle step may cost (ms): the next step's block count is fitted to it from the last step's time, so no idle step makes a
 * long frame (LibreOffice's SwLayIdle stops between frames when input waits; a step here cannot stop inside, so it is kept short).
 */
const IDLE_STEP_BUDGET_MS = 25
/**
 * How long (ms) the pump measures passes before it lets a frame through and looks at the input: as long as an idle step may take. A frame after every
 * short pass costs its own rendering each time (a long table's page is a pass of a few ms: about a fifth of the whole layout went to frames).
 */
const PUMP_FRAME_BUDGET_MS = 25
/** Without requestIdleCallback: the delay before an idle step (ms). */
const IDLE_STEP_FALLBACK_DELAY = 50

const VIEW_CSS = `
.paged-view { position: relative; direction: ltr; }
/* a page is sized by its paper (style width / height) and clips its content: contain strict keeps a row change (the scroller
   moving or resizing rows after a relayout) from laying out the pages' text again - 83 ms forced layout in one task, run 50688437678 */
/* a row narrower than the window stands in its middle */
.paged-row { position: relative; overflow: clip; margin-inline: auto; flex: none; }
.paged-view-layer { position: absolute; top: 0; left: 0; transform-origin: 0 0; direction: ltr; }
.paged-page { position: absolute; background: var(--paged-page-background, #fff); color: var(--paged-page-color, #000);
  box-shadow: 0 1px 3px rgba(0,0,0,.25); overflow: clip; contain: strict; }
.paged-page-body { position: absolute; overflow-x: visible; overflow-y: clip; column-fill: auto; direction: ltr; }
.paged-page-notes { position: absolute; overflow: clip; }
.paged-notes-separator { height: ${FOOTNOTE_SEPARATOR_HEIGHT}px; position: relative; }
.paged-notes-separator::after { content: ''; position: absolute; top: 60%; inset-inline-start: 0; width: 144px; border-top: 1px solid currentColor; }
.paged-note { display: flow-root; }
/* the page number: sized with the text around it (the host's font size), centred on its spot */
.paged-page-number { position: absolute; left: 0; right: 0; text-align: center; unicode-bidi: isolate; font-size: .85em; line-height: 1; transform: translateY(-50%); opacity: .6; }
.paged-page-loading .paged-page-body { animation: paged-pending 1.4s ease-in-out infinite; }
@keyframes paged-pending { 0%, 100% { opacity: .35; } 50% { opacity: .7; } }
/* under the page's text, as Word draws them; a stacking context of its own, so an object behind the story's text stays on the paper */
.paged-page-header, .paged-page-footer { position: absolute; display: flow-root; isolation: isolate; }
.paged-page .field-page-placeholder.paged-field { border: 0; padding: 0; color: inherit; font-size: inherit; }
.paged-notes-continued::after { width: 100%; }
`

/** Blocks [first, oldLast] became [first, newLast]. */
interface BlocksEdit { first: number; oldLast: number; newLast: number }

/** Two edits, `second` by the numbering `first` left, as one. */
function composedEdit(first: BlocksEdit, second: BlocksEdit): BlocksEdit {
  const last = Math.max(first.newLast, second.oldLast)                             // by the numbering between the two
  return {
    first: Math.min(first.first, second.first),
    oldLast: last - (first.newLast - first.oldLast),
    newLast: last + (second.newLast - second.oldLast),
  }
}

/** The number row `row` has after `change` (a row the change replaced: the one in its place, at most the last inserted). */
function rowAfter(row: number, change: PagedRowsChange): number {
  if (!change || (change.removed === 0 && change.inserted === 0) || row < change.at) return row
  if (row >= change.at + change.removed) return row + change.inserted - change.removed
  return change.at + Math.min(row - change.at, Math.max(0, change.inserted - 1))
}

/** Block ranges by the numbering after `edit`, without its own blocks (the edit measures them). */
function renumberedRanges(ranges: { first: number; last: number }[], edit: BlocksEdit): { first: number; last: number }[] {
  const { first, oldLast, newLast } = edit, delta = newLast - oldLast
  return ranges.flatMap(range => {
    if (range.last < first) return [range]
    if (range.first > oldLast) return [{ first: range.first + delta, last: range.last + delta }]
    const out: { first: number; last: number }[] = []
    if (range.first < first) out.push({ first: range.first, last: first - 1 })
    if (range.last > oldLast) out.push({ first: newLast + 1, last: range.last + delta })
    return out
  })
}

/**
 * A paged view of a windowed document. The document is laid out whole in the background (page starts only); only the
 * pages of the rows the host's scroller shows (PagedViewport) are in the DOM; blocks come through a bounded cache a window
 * at a time. Zoom is a transform: changing it lays out nothing.
 * docs/paged-view/PAGED-VIEW-DESIGN.md.
 */
export class PagedView {
  readonly layout: PagedLayout
  private readonly cache: PagedBlockCache
  private readonly measurer: PagedMeasurer
  private readonly root: HTMLElement
  private zoom: number
  private readonly pageGap: number
  private readonly decorate: (root: HTMLElement) => void
  private readonly levelColumnEnds: boolean
  private readonly document: Document
  private readonly viewport: PagedViewport | null
  /** The page strip: measured pages, blank pages and gaps of estimated pages with their y (zoom 1), as columns (pagedStrip.ts). */
  private readonly strip = new PagedStrip()
  /** The rows the scroller shows: the laid-out strip's leaves (pagedRows.ts). */
  private readonly rowList = new PagedRows()
  /** The zoom the rows' sizes were published at. */
  private rowsZoom = -1
  /** The arrangement the strip was built for (its entries' places and extents are derived with it). */
  private stripIsSideways = false
  private stripIsRightToLeftRow = false
  private stripSpread: PagedSpreadMode = 'none'
  /** A page start to ask the layout about while the strip is built (no object per page). */
  private readonly probeStart: PageStart = { block: 0, offset: 0, y0: 0 }
  private stripVersion = -1
  private stripWidth = 0
  private stripHeight = 0
  /** The pages drawn now, by page key: each in the row element of the row showing it. */
  private readonly mounted = new Map<string, HTMLElement>()
  /** Per built page: the blocks it draws [from, end) and the blocks of its footnotes - pinned in the cache while it is mounted. */
  private readonly pageBlocks = new WeakMap<HTMLElement, { from: number; end: number; notes: number[]; next: PageStart }>()

  /** The pages in view first (their blocks are pinned before any other mounted page's, up to the cache's bound). */
  private *shownBlockRanges(): Iterable<readonly [number, number]> {
    const inView = this.visibleEntries().map(entry => this.mounted.get(this.pageKey(entry))).filter((element): element is HTMLElement => !!element)
    for (const element of new Set([...inView, ...this.mounted.values()])) {
      const blocks = this.pageBlocks.get(element)
      if (!blocks) continue
      yield [blocks.from, blocks.end]
      for (const block of blocks.notes) yield [block, block + 1]
    }
  }
  /** The row elements the host's scroller shows now, with their rows (only those: a few screens' worth). */
  private readonly attached = new Map<HTMLElement, number>()
  private isPumping = false
  private isStalled = false
  private isDisposed = false
  private resolveReady: () => void = () => {}
  private readonly onLayoutProgress: (percent: number | null) => void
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
  /** Resolves when the first pages are laid out (the index may still be building behind them). */
  readonly ready: Promise<void>
  /** The last error a measuring task or a block fetch hit (the view goes on; the next move retries). */
  lastError: unknown = null

  /**
   * `host`: an element of the document the pages are drawn in, inside the document's stylesheet scope: the view keeps its
   * stylesheet and its measurer there (nothing visible). The pages are drawn into the rows of `options.viewport`.
   */
  constructor(host: HTMLElement, private readonly source: PagedDocumentSource, options: PagedViewOptions = {}) {
    this.zoom = options.zoom ?? 1
    this.markerNumberFormat = options.markerNumberFormat ?? null
    this.pageGap = options.pageGap ?? 16
    this.viewport = options.viewport ?? null
    // the window the view is drawn in (an app may draw several windows from one page): never the global window / document
    this.document = host.ownerDocument
    this.root = this.document.createElement('div')
    this.root.className = 'paged-view'
    const style = this.document.createElement('style')
    style.textContent = source.stylesheet + '\n' + PAGED_FLOW_CSS + VIEW_CSS
    this.root.append(style)
    host.appendChild(this.root)
    // the blocks of the pages on screen (and their footnotes) stay while the layout reads on through the document
    this.cache = new PagedBlockCache(source, undefined, undefined, () => this.shownBlockRanges())
    this.decorate = options.decorate ?? (() => {})
    this.levelColumnEnds = options.levelColumnEnds ?? false
    this.measurer = new PagedMeasurer(this.root, this.decorate)
    this.measurer.verifyY0 = options.verifyY0 ?? false
    this.layout = new PagedLayout(source, this.cache, this.measurer, options.pagesPerPass)
    this.layout.inputCount = () => this.inputs
    this.layout.nextFrame = () => this.afterNextFrame()
    this.layout.isBackground = () => this.isBackgroundLayout()
    this.onLayoutProgress = options.onLayoutProgress ?? (() => {})
    this.onPageFilled = options.onPageFilled ?? (() => {})
    this.fit = options.fit ?? null
    this.scrollMode = options.scrollMode ?? 'vertical'
    this.spread = options.spread ?? 'none'
    this.onZoomChange = options.onZoomChange ?? (() => {})
    if (options.snapshot) { this.layout.restore(options.snapshot.layout); this.startAnchor = options.snapshot.anchor }
    this.ready = new Promise(resolve => { this.resolveReady = resolve })
    void this.document.fonts.ready.then(() => this.pump())
  }

  /** Waits of afterNextFrame not over yet: each ends (resolves, its frame / timer / listener cancelled) on dispose. */
  private readonly frameWaits = new Set<() => void>()

  /**
   * The next task after the window's next rendered frame (the layout is clean then). A hidden window renders no frames: when it is
   * hidden, or turns hidden while waiting (visibilitychange on the view's own document), or no frame came in FRAME_WAIT_MAX_MS, the
   * next task. The losing frame / timer / listener is cancelled. VS Code's scheduleAtNextAnimationFrame (dom.ts) has no such fallback:
   * its view only renders when shown; here the relayout's promise (the edit's caller) must settle in a hidden window too.
   * `inFrame`: resolved inside the frame's animation callback instead (the write phase: what the caller writes is laid out and
   * painted in that very frame); the fallbacks are the same.
   */
  private afterNextFrame(inFrame = false): Promise<void> {
    const view = this.document.defaultView
    if (!view || this.isDisposed) return Promise.resolve()
    return new Promise<void>(resolve => {
      let frame = 0, timer = 0, next = 0
      const cleanUp = () => {
        if (frame) view.cancelAnimationFrame(frame)
        if (timer) view.clearTimeout(timer)
        this.document.removeEventListener('visibilitychange', onVisibility)
        this.frameWaits.delete(end)
      }
      const end = () => { cleanUp(); if (next) view.clearTimeout(next); resolve() }
      const go = () => { cleanUp(); next = view.setTimeout(() => { next = 0; this.frameWaits.delete(end); resolve() }); this.frameWaits.add(end) }
      const onVisibility = () => { if (this.document.visibilityState === 'hidden') go() }
      this.frameWaits.add(end)
      if (this.document.visibilityState === 'hidden') { go(); return }
      frame = view.requestAnimationFrame(() => { frame = 0; if (inFrame) end(); else go() })
      timer = view.setTimeout(() => { timer = 0; go() }, FRAME_WAIT_MAX_MS)
      this.document.addEventListener('visibilitychange', onVisibility)
    })
  }

  dispose(): void {
    for (const end of [...this.frameWaits]) end()
    this.isDisposed = true
    this.stopInputWatch?.()
    this.stopInputWatch = null
    this.endPumpWait?.()
    this.releaseWaiters()
    for (const element of this.mounted.values()) element.remove()
    this.mounted.clear()
    this.attached.clear()
    this.measurer.dispose()
    this.root.remove()
  }

  /** Zoom by transform: the pages are not laid out again, the rows only change size; the scroller holds the reading position. */
  setZoom(zoom: number): void {
    this.zoom = Math.min(5, Math.max(0.1, zoom))
    this.rebuildStrip()
    if (!this.isSideways()) this.centreColumn()      // a sideways row's position along the row is the reading position
  }

  /** One row of pages, scrolled sideways (either direction). */
  private isSideways(): boolean { return this.scrollMode === 'horizontal-rtl' || this.scrollMode === 'horizontal-ltr' }

  /**
   * How the host's scroller lists the rows: down, or sideways - starting at the right for `horizontal-rtl` (the scroller's
   * viewport reads right to left) and at the left for `horizontal-ltr`; `snap`: comes to rest at a page's top ('page').
   * Changes with setArrangement (the host then makes a new scroller: rowsChanged(null)).
   */
  arrangement(): { axis: 'vertical' | 'horizontal'; isRightToLeft: boolean; snap: boolean } {
    return { axis: this.isSideways() ? 'horizontal' : 'vertical', isRightToLeft: this.scrollMode === 'horizontal-rtl', snap: this.scrollMode === 'page' }
  }

  /** The column in the middle of the window, across the rows. */
  private centreColumn(): void {
    if (!this.viewport) return
    this.viewport.scrollAcross(Math.max(0, (this.rowCrossSize() - this.viewport.size().width) / 2))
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
    const { width, height } = this.viewport?.size() ?? { width: 0, height: 0 }
    if (first < 0 || !this.fit || width <= 0 || height <= 0) return null
    const geometry = this.entryPages(first).geometryAt(this.strip.pageIndex[first]!)
    // wrapped rows follow the zoom, so the fit counts one page across; a spread counts its two
    const widthFit = width / (this.isSideways() ? this.maxPageWidth + 2 * this.pageGap : this.scrollMode === 'wrapped' ?(this.spread === 'none' ? 1 : 2) * this.maxPageWidth + (this.spread === 'none' ? 0 : this.pageGap) + 2 * this.pageGap : this.stripWidth)
    let zoom: number
    switch (this.fit) {
      case 'width': zoom = widthFit; break
      case 'auto': zoom = Math.min(widthFit, 1); break
      case 'actual': zoom = 1; break
      case 'page': zoom = Math.min(widthFit, height / (geometry.pageHeight + 2 * this.pageGap)); break
      case 'text': zoom = width / (geometry.bodyWidth + 2 * TEXT_FIT_PADDING); break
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
    if (first < 0 || this.isSideways() || !this.viewport) return
    const geometry = this.sideGeometry(this.entryPages(first).geometryAt(this.strip.pageIndex[first]!), this.entrySection(first), this.strip.number[first]!)
    const width = this.viewport.size().width
    // a row narrower than the window stands in its middle
    const rowLeft = Math.max(0, (width - this.rowCrossSize()) / 2)
    this.viewport.scrollAcross(Math.max(0, rowLeft + (this.entryX(first) + geometry.bodyLeft + geometry.bodyWidth / 2) * this.zoom - width / 2))
  }

  /** The window the host shows the pages in changed size: wrapped rows may fit another number of pages, a fit zooms again. */
  viewportResized(): void {
    if (this.isDisposed) return
    this.rebuildStrip()
    this.applyFit()
  }

  /** The reader stopped moving: pages whose blocks could not be read are tried again. */
  viewportMoved(): void {
    if (this.isDisposed) return
    for (const [container, row] of this.attached) this.attachRow(row, container)
  }

  /** The pages measured so far and the reading position, to give to the next view of this document. */
  snapshot(): PagedViewSnapshot { return { layout: this.layout.snapshot(), anchor: this.captureAnchor() } }

  /**
   * Where the host's scroller opens: the row and the px into it of `anchor` (the top when null), once the layout has
   * reached it - the scroller is created only then, at that row (its start row is an argument, never a scroll afterwards).
   * A snapshot's own position, when it has one (hasSnapshotPosition), comes first.
   */
  async openingPosition(anchor: ReadingAnchor | null): Promise<{ row: number; offset: number }> {
    const target = this.startAnchor ?? anchor
    if (target) await this.whenLaidOut(target.block)
    else await this.ready
    if (this.isDisposed || !target) return { row: 0, offset: 0 }
    return this.rowPositionOf(target)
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
    // blocks changed and not laid out again yet (dirty): the count is the one known, not final until the idle steps end
    return { page: Math.min(page, Math.max(1, total)), total: Math.max(1, total), isExact: this.layout.isComplete && this.dirty.length === 0 && this.cleaning === 0 }
  }

  /** Shows page `page` (1-based) at the top, once the layout has reached it. */
  async goToPage(page: number): Promise<void> {
    this.rebuildStrip()
    const wanted = Math.max(1, Math.floor(page)) - 1
    const shownEntries = () => this.strip.firstGap < 0 ? this.strip.length : this.strip.firstGap
    const isLaidOut = () => {
      this.rebuildStrip()
      const end = shownEntries()
      return (end > 0 && this.strip.ordinal[end - 1]! >= wanted) || this.layout.isComplete
    }
    // an estimate is not a page: wait until the page exists (the layout must reach it)
    await this.waitUntil(isLaidOut)
    if (this.isDisposed) return
    this.rebuildStrip()
    let entry = -1
    for (let i = 0; i < shownEntries(); i++) {
      entry = i
      if (this.strip.ordinal[i]! >= wanted) break
    }
    // shown by its place in the strip: an empty page shares its start with the page after it (an anchor would find that one)
    if (entry >= 0) await this.showY(this.strip.y[entry]!)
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

  private releaseReadyWaiters(): void {
    for (let i = this.waiters.length - 1; i >= 0; i--) {
      if (this.waiters[i]!.isReady()) this.waiters.splice(i, 1)[0]!.resolve()
    }
  }

  /** Reports the layout's progress to the host and releases the jumps that wait for the layout. */
  private reportLayout(): void {
    this.releaseReadyWaiters()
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

  /** Shows block `block` at the top, once the pages up to it are laid out (else they would change after the jump). */
  async jumpToBlock(block: number): Promise<void> {
    await this.showAnchor({ block, offset: 0, delta: 0 })
  }

  /**
   * Turns to the next (`1`) or previous (`-1`) leaf: a page, or the pair of pages side by side, shown at the top as a book's
   * page is turned. Returns false at either end, or where the next pages are not laid out yet.
   */
  turnPage(step: 1 | -1): boolean {
    this.rebuildStrip()
    const rows = this.rowList
    if (rows.count === 0) return false
    // the row whose page top is at or above the view's top (a row starts one gap above its pages)
    const here = rows.rowAt(this.viewRange()[0] + 0.5)
    const target = here + step
    if (target < 0 || target >= rows.count) return false
    void this.showY(this.strip.y[rows.first[target]!]!)
    return true
  }

  /** The block's HTML as drawn: what the host marks for display (search matches) on top of the measured HTML. */
  private markedHtml(block: number): string {
    const html = this.cache.peek(block)?.html ?? ''
    return html && this.source.markForDisplay ? this.source.markForDisplay(block, html) : html
  }

  /** Edits being applied (blocksChanged): the layout's own passes wait for them. */
  private editsPending = 0
  /** How many edits changed the block count (a pass measured before one is numbered the old way), and those not laid out yet. */
  private renumberingCount = 0
  private renumberings: BlocksEdit[] = []
  /** Edits a later one overtook before they were laid out, as one: that one lays them out with its own. */
  private overtaken: BlocksEdit | null = null
  private edits: Promise<void> = Promise.resolve()

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast] (the source already gives the new blocks and count). Only
   * the pages from the edited one on are measured again (PagedLayout.planBlocksChanged), and only the mounted pages that
   * show an edited or renumbered block are drawn again - except `keep`, the page the reader typed into, while its start
   * and size stay (the browser drew the typing there already; drawing it again would take the caret and the input method).
   * Edits run one after another, in their order.
   */
  blocksChanged(first: number, oldLast: number, newLast: number, keep: HTMLElement | null = null, drawnHtml?: string): Promise<{ fromPage: number; toPage: number } | null> {
    return this.layOutBlocks(first, oldLast, newLast, keep, drawnHtml, 'edit')
  }

  /**
   * Real edits announced (blocksChanged): an idle step running when one comes gives way to it - LibreOffice's SwLayIdle stops
   * at input and every real action comes first (layact.cxx SwLayAction::IsInterrupt, SwLayIdle's SetInputType).
   */
  private realEdits = 0
  /** When the last real edit was announced (performance.now()): idle steps wait IDLE_QUIET_MS after it. */
  private lastRealEditAt = -Infinity
  /** When input last came in the view's window while idle steps were wanted: they wait IDLE_QUIET_MS after it too. */
  private lastInputAt = -Infinity

  /**
   * blocksChanged's work. `kind`: 'edit' - a real edit; 'dirty' - dirty blocks of the shown pages (their cache entries went when
   * they were marked: the cache is not touched, so a real edit's fetches are never dropped under it); 'idle' - an idle step:
   * as 'dirty', measured until its pages meet the kept ones (PagedLayout untilJoined), and given up for a real edit announced
   * after it (its blocks marked dirty again, an idle step later takes them).
   */
  private layOutBlocks(first: number, oldLast: number, newLast: number, keep: HTMLElement | null, drawnHtml: string | undefined,
                       kind: 'edit' | 'dirty' | 'idle', reflows = false): Promise<{ fromPage: number; toPage: number } | null> {
    // the cache follows the source at once (it gives the new numbering from now on); the layout follows in order
    if (this.isDisposed) return Promise.resolve(null)
    if (kind === 'edit') { this.realEdits++; this.lastRealEditAt = performance.now() }
    const realEditsAtStart = this.realEdits
    // an idle step gives way to a real edit, and to the shown pages' relayout (SwLayAction::InternalAction runs before SwLayIdle:
    // an idle step from the first page ran 418 ms ahead of a Columns undo's shown pages, shown after 615 ms, run 50717592511)
    const isGivenUp = () => kind === 'idle' && (this.realEdits !== realEditsAtStart || this.shownRuns > 0)
    const typed = drawnHtml !== undefined && first === oldLast && first === newLast ? this.cache.peek(first) : undefined
    // dirty ranges follow the new numbering (the edited blocks themselves are measured by this edit)
    if (newLast !== oldLast) {
      this.dirty = renumberedRanges(this.dirty, { first, oldLast, newLast })
      this.reflowing = renumberedRanges(this.reflowing, { first, oldLast, newLast })
      this.renumberings.push({ first, oldLast, newLast })
    }
    if (kind === 'edit') this.cache.splice(first, oldLast, newLast)
    // typing not sent yet: the block measured as the page shows it (its notes as they were)
    if (drawnHtml !== undefined && first === oldLast && first === newLast) this.cache.store({ ...(typed ?? { index: first }), index: first, html: drawnHtml })
    const numbering = this.renumberingCount += newLast !== oldLast ? 1 : 0
    const own = { first, oldLast, newLast }
    // the layout's own passes wait from now on: they would measure the new blocks at the old page starts
    this.editsPending++
    this.layout.editStarted()
    let changed: { fromPage: number; toPage: number } | null = null
    let isOvertaken = false
    const queuedAt = performance.now()
    const run = async () => {
      const startedAt = performance.now()
      trace('run start', () => ({ kind, first, oldLast, newLast, reflows, waitedMs: Math.round(startedAt - queuedAt) }))
      try {
        if (this.isDisposed) return
        this.renumberings = this.renumberings.slice(this.renumberings.length - (this.renumberingCount - numbering))
        // the edits before this one that it overtook (they changed nothing in the layout): measured with it, as one
        // an idle step a real edit came after: given up before measuring anything (its blocks dirty again)
        // (by the numbering of the edits announced since)
        if (isGivenUp()) { for (const range of this.renumberings.reduce(renumberedRanges, [{ first: own.first, last: own.oldLast }])) this.addDirty(range.first, range.last, reflows); return }
        const overtaken = this.overtaken
        this.overtaken = null
        const { first, oldLast, newLast } = overtaken ? composedEdit(overtaken, own) : own
        const delta = newLast - oldLast
        const touches = (from: number, end: number, notes: number[]) => overtaken !== null || delta !== 0
          ? end > first || notes.some(block => block >= first)                  // renumbered from here on: every page after
          : (from <= oldLast && end > first) || notes.some(block => block >= first && block <= oldLast)
        // where the last page shown ends, by the new numbering: every page shown has its replacement before it is cut
        let shownEnd: PageStart | null = null
        for (const element of this.mounted.values()) {
          const next = this.pageBlocks.get(element)?.next
          if (next && (!shownEnd || compareStarts(next, shownEnd) > 0)) shownEnd = next
        }
        if (shownEnd && shownEnd.block >= first) {
          shownEnd = { ...shownEnd, block: shownEnd.block >= oldLast ? shownEnd.block + delta : Math.min(shownEnd.block, newLast) }
        }
        // the first page measured again (the page before the one where the block starts), numbered before the change
        this.rebuildStrip()
        const fromPage = this.strip.length > 0 ? Math.max(1, this.strip.ordinal[this.entryAt(this.anchorY({ block: first, offset: 0, delta: 0 }))]!) : 1
        // an idle step: measured until its pages meet the kept ones (PagedLayout.isEditReplaced), stopped when a real edit comes
        const change = await this.layout.planBlocksChanged(first, oldLast, newLast, shownEnd,
                                                           () => this.renumberingCount === numbering && !this.isDisposed && !isGivenUp(),
                                                           kind === 'idle' && overtaken === null && !reflows, reflows && overtaken === null ? block => this.reflowing.some(range => range.first <= block && block <= range.last) : null)
        if (this.isDisposed) return
        if (change === null && isGivenUp() && this.renumberingCount === numbering) {
          // given up for a real edit (no count change meanwhile, else the branch below lays it out with that edit): dirty again
          if (overtaken !== null) this.overtaken = overtaken
          this.addDirty(own.first, own.oldLast, reflows)
          return
        }
        if (change === null) {
          // overtaken by a later edit that changed the block count (it is next in line, or after edits that are overtaken
          // too): the pages stay as they are until that one is laid out, with this one's blocks
          // - but blocks no page shows, their count unchanged, are only measured again when shown (a far edit would widen it)
          const isShown = () => [...this.mounted.values()].some(element => {
            const blocks = this.pageBlocks.get(element)
            return blocks !== undefined && touches(blocks.from, blocks.end, blocks.notes)
          })
          if (overtaken !== null || delta !== 0 || isShown()) this.overtaken = { first, oldLast, newLast }
          else for (const range of this.renumberings.reduce(renumberedRanges, [{ first, last: oldLast }])) this.addDirty(range.first, range.last, reflows)
          isOvertaken = true
          return
        }
        // the rows in view that still wait for their pages get them now, by the pages before this change: until the redraw below nothing
        // is drawn, and they would stand empty (a jump to pages not laid out yet starts this very relayout)
        if (kind === 'idle' || kind === 'dirty') this.drawOverscanInView()
        for (const [key, element] of [...this.mounted]) {
          const blocks = this.pageBlocks.get(element)
          if ((element === keep && overtaken === null) || (blocks && !touches(blocks.from, blocks.end, blocks.notes))) continue
          delete element.dataset.pageKey                       // taken out when its row is drawn again (attachRow)
          this.mounted.delete(key)
        }
        const pagesBefore = this.strip.length
        // the rows the scroller draws again on this change (PagedViewRow onUpdated -> attachRow) are only sized now; their pages are
        // drawn in the redraw task below - drawn in the scroller's update, in the same task as the pass and apply, they made a
        // 145 ms task with 100 ms forced layout (run 50689982517)
        if (kind === 'idle' || kind === 'dirty') this.deferRowDrawing = true
        const applying = performance.now()
        if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings) performance.measure(`paged before apply ${first}-${newLast} ${kind}`, { start: startedAt, end: applying })
        this.apply(change)
        if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings)
          performance.measure(`paged apply ${first}-${newLast} ${kind}`, { start: applying, end: performance.now() })
        // a page more or less: every page after it has another number
        const pages = this.strip.length === pagesBefore ? this.layout.lastEditPages : null
        changed = { fromPage, toPage: pages === null ? Number.MAX_SAFE_INTEGER : fromPage + pages }
      } catch (error) {
        this.lastError = error
        console.error('PagedView: laying out an edit failed', { first, oldLast, newLast, error })
      } finally {
        this.editsPending--
      }
      if (this.isDisposed || this.overtaken !== null || this.renumberingCount !== numbering) {
        if (this.deferRowDrawing) { this.deferRowDrawing = false; if (!this.isDisposed) { this.tellRowChanges(); for (const [container, row] of this.attached) this.attachRow(row, container) } }
        return
      }
      // an idle step draws its pages in a task of its own, after the one that laid them out: each stays short (the step's last
      // pass + apply, then the redraw), as SwLayIdle formats and paints in separate turns of the event loop
      // a shown-page relayout too (kind 'dirty'): pass + apply + redraw + the host's page hooks in one task made 126-136 ms
      // frames with 75-89 ms forced layout (run 50671836613) - the pass reads layout, the redraw writes it; in separate tasks
      // each stays short, as VS Code splits reads and writes (dom.ts scheduleAtNextAnimationFrame, measure before render)
      if (kind === 'idle' || kind === 'dirty') {
        await new Promise(resolve => (this.document.defaultView ?? globalThis).setTimeout(resolve))
        if (this.deferRowDrawing) {
          // given up below: the rows are told and drawn now all the same (another edit lays out over them next)
          if (this.isDisposed || this.overtaken !== null || this.renumberingCount !== numbering) {
            this.deferRowDrawing = false
            if (!this.isDisposed) { this.tellRowChanges(); for (const [container, row] of this.attached) this.attachRow(row, container) }
            return
          }
          await this.tellRowsThenWaitToWrite(`${first}-${newLast} ${kind}`)
          this.deferRowDrawing = false
          if (this.isDisposed) return
          if (this.overtaken !== null || this.renumberingCount !== numbering) {
            this.tellRowChanges()
            for (const [container, row] of this.attached) this.attachRow(row, container)
            return
          }
        }
        if (this.isDisposed || this.overtaken !== null || this.renumberingCount !== numbering) return
      }
      // a page drawn in one row may replace one of a row drawn after it (the rows got fewer): told again once all are drawn
      // the scroller learns the new rows now, in the same task as they are drawn: size, place and pages in one write
      this.tellRowChanges()
      const drawn: HTMLElement[] = this.drawnByEdit = []
      const drawing = performance.now()
      // a background relayout draws the rows in view now and the scroller's overscan rows in the next task (they keep their old
      // size and pages until then, out of view) - as VS Code renders only the viewport's lines (viewLayer.ts renderLines over
      // the visible range); an edit's own layout draws them all at once
      const inView = kind === 'edit' ? null : this.rowsInView()
      const later: [HTMLElement, number][] = []
      if (inView) this.settleRows()
      try {
        for (const [container, row] of this.attached) {
          if (inView && !inView.has(row)) later.push([container, row])
          else { this.overscanToDraw?.delete(container); this.attachRow(row, container) }
        }
      } finally {
        this.drawnByEdit = null
      }
      if (later.length > 0) this.waitForOverscan(later.map(([container]) => container))
      this.recoverStableView()
      if (this.attached.size > 1 || this.rowsDetached) this.tellFilled(drawn)
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings)
        performance.measure(`paged redraw ${first}-${newLast} ${kind} ${drawn.length} pages`, { start: drawing, end: performance.now() })
      this.rowsDetached = false
      this.isStalled = false
      const pumping = performance.now()
      trace('run end', () => ({ kind, first, oldLast, newLast, reflows, ms: Math.round(performance.now() - startedAt), pages: drawn.length }))
      void this.pump()
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings && performance.now() - pumping > 2)
        performance.measure(`paged after redraw ${first}-${newLast} ${kind}`, { start: pumping, end: performance.now() })
    }
    this.edits = this.edits.then(run, run)
    return this.edits.then(async () => {
      // overtaken: told once the edit that lays it out is in (until then the pages carry the numbers from before it)
      if (isOvertaken) do await this.edits; while (this.overtaken !== null && !this.isDisposed)
      return changed
    })
  }

  /**
   * Blocks [first, last] are to be read again, their count unchanged (the host found its drawing differs from the file):
   * nothing is measured now but the pages shown. The range is kept as dirty; a page is measured again (blocksChanged over
   * its own blocks) when it is shown - so a refetch over the whole document costs the shown pages, not every page in it.
   */
  blocksRefetched(first: number, last: number): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed || last < first) return Promise.resolve(null)
    // the old HTML out of the cache (a thumbnail or a page drawn later reads the new), the pages over the range told
    this.cache.dropRange(first, last)
    // the pages not shown are laid out when idle too (SwLayIdle): the page count is exact again once none is dirty
    this.addDirty(first, last)
    this.rebuildStrip()
    if (this.strip.length > 0) {
      const fromPage = Math.max(1, this.strip.ordinal[this.entryAt(this.anchorY({ block: first, offset: 0, delta: 0 }))]!)
      const toPage = Math.max(fromPage, this.strip.ordinal[this.entryAt(this.anchorY({ block: last, offset: 0, delta: 0 }))]!)
      this.onDirtyMeasured?.(Promise.resolve({ fromPage, toPage }))
    }
    let from = Number.MAX_SAFE_INTEGER, end = -1
    for (const element of this.mounted.values()) {
      const blocks = this.pageBlocks.get(element)
      if (blocks) { from = Math.min(from, blocks.from); end = Math.max(end, blocks.end) }
    }
    return end > from ? this.cleanDirty(from, end - 1) : Promise.resolve(null)
  }

  /** Dirty block ranges (blocksRefetched, blocksChangedInPlace), sorted and disjoint: measured again when a page over them is shown, or when idle. */
  private dirty: DirtyRange[] = []

  /**
   * Marks blocks dirty and asks for the idle step that lays them out: whoever gives a relayout up leaves none behind (LibreOffice marks
   * the frames themselves invalid, and SwViewShell::LayoutIdle, viewsh.cxx:835, starts a SwLayIdle at every idle time, which formats what is).
   */
  private addDirty(first: number, last: number, reflows = false): void {
    this.dirty = mergeDirtyRanges(this.dirty, [first, last])
    if (reflows) this.reflowing = mergeDirtyRanges(this.reflowing, [first, last])
    this.scheduleIdleLayout()
  }

  /**
   * An edit changed blocks in place, their count kept (a Replace All): `pairs` = [first, last, ...] ascending, the blocks
   * really changed. As LibreOffice invalidates only the frames of the changed nodes (SwTextFrame::InvalidateRange_) and lays
   * out the visible area first (SwLayAction::InternalAction / IsShortCut), then the rest when idle (SwLayIdle): the changed
   * blocks are marked dirty - every other block keeps its pages -, the pages shown are laid out again now, the others in
   * idle steps a key press interrupts (idleLayoutStep), and a page shown before its turn is laid out when shown (shownBlocks).
   * The page count is right once no block is dirty.
   */
  blocksChangedInPlace(pairs: readonly number[]): Promise<{ fromPage: number; toPage: number } | null> {
    return this.layOutInPlace(pairs, true)
  }

  /**
   * Sections' page setup changed (Layout > Margins / Orientation / Size, or its undo): the source's sections are the new ones, and
   * `pairs` ([first, last] ascending) are the blocks of the sections whose pages changed. Their HTML is the same (the cache keeps
   * it); as LibreOffice invalidates the pages of a changed page style and lays them out again - the visible ones first
   * (SwLayAction::InternalAction / IsShortCut), the rest when idle (SwLayIdle) - they are marked dirty and laid out the same way as
   * an edit in place (blocksChangedInPlace).
   */
  sectionsChanged(pairs: readonly number[]): Promise<{ fromPage: number; toPage: number } | null> {
    if (!this.isDisposed && pairs.length > 0 && isOrderedPairs(pairs)) {
      this.reflowing = mergeDirtyRanges(this.reflowing, pairs)
      // every page over them on the new paper first (SwPageFrame::UpdateAttr_), their starts laid out again after it and when idle
      this.repaperShown()
    }
    return this.layOutInPlace(pairs, false)
  }

  /**
   * Headers and footers changed: `stories`, the ones whose text did (typing in one), or null for any, their text or which one a section shows
   * (a command, an undo); `refresh` then reads the sections again. The pages shown draw theirs again; only sections whose first, even or
   * odd pages have another body now are laid out again, the pages shown first and the rest when idle, as LibreOffice's header frame gives the
   * page's body its new height only when its own changed (hffrm.cxx SwHeadFootFrame::FormatSize -> GrowFrame / ShrinkFrame).
   */
  async headersChanged(stories: readonly number[] | null, refresh: (() => Promise<void>) | null = null): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed) return null
    const { headers } = this.layout, before = this.layout.sections
    await refresh?.()
    let read: Map<number, string>, sections: PagedSection[]
    // (an edit that moved the sections meanwhile: their numbering is the new one, their stories the same)
    do { sections = this.layout.sections; read = await headers.readAgain(stories, before, sections) } while (!this.isDisposed && stories === null && sections.length !== this.layout.sections.length)
    if (this.isDisposed) return null
    sections = this.layout.sections
    const were = before.map(section => headers.bodiesKey(section))
    headers.take(read, stories === null)
    const pairs: number[] = []
    sections.forEach((section, i) => {
      if (headers.bodiesKey(section) === were[i]) return
      const first = section.firstBlockIndex, last = (sections[i + 1]?.firstBlockIndex ?? this.layout.blockCount) - 1
      if (last >= first) pairs.push(first, last)
    })
    for (const element of this.mounted.values()) this.drawnStories.get(element)?.()
    // (the host's page thumbnails show them too)
    if (this.strip.length > 0) this.onDirtyMeasured?.(Promise.resolve({ fromPage: 1, toPage: this.laidOutPageCount() }))
    if (stories === null) for (const container of [...this.attached.keys()]) this.attachRow(this.attached.get(container)!, container)
    return this.sectionsChanged(pairs)
  }

  /** Draws a page's header and footer again where they are; nothing on a page whose body is another now (it is built again: repaperShown). */
  private readonly drawnStories = new WeakMap<HTMLElement, () => void>()

  /** A page's header and footer drawn, and again whenever theirs change (headersChanged): by the number the page has then. */
  private keepStories(element: HTMLElement, sectionIndex: number, isFirst: boolean, paper: PageGeometry, isBlank: boolean): void {
    this.drawnStories.set(element, () => {
      const section = this.layout.sections[sectionIndex], told = element.dataset.number
      if (!section || !told || element.classList.contains('paged-page-loading')) return
      const number = parseInt(told, 10), isExact = told.endsWith('true'), { headers } = this.layout
      const isEven = isBlank ? number % 2 === 0 : headers.isEvenPage(section, number, paper)
      if (!isBlank && headers.bodyGeometry(section, isFirst, isEven).key !== paper.key) return
      for (const old of element.querySelectorAll(':scope > .paged-story, :scope > .paged-page-number')) old.remove()
      this.addStories(element, sectionIndex, number, isExact, isFirst, paper, isEven)
      for (const story of element.querySelectorAll<HTMLElement>(':scope > .paged-story')) this.decorate(story)
      this.fillFields(element, number, isExact, sectionIndex)
      this.onStoriesDrawn?.(element)
    })
  }

  /** Told when a page's header and footer were drawn again by themselves (the page kept). */
  onStoriesDrawn: ((page: HTMLElement) => void) | null = null

  /**
   * Blocks whose sections' paper changed and are not laid out again yet (a subset of `dirty`): their old pages were cut for the
   * old paper, so a step over them never meets an old page start again - it lays out its blocks and joins the next old page where
   * it ends (PagedLayout.planBlocksChanged `reflows`), as LibreOffice formats the pages of a changed page style one after the other
   * (SwLayAction / SwLayIdle) while the pages not reached yet stay as they were.
   */
  private reflowing: DirtyRange[] = []

  /** A background relayout applied its pages and draws them in a task of its own: attachRow meanwhile only sizes rows. */
  private get deferRowDrawing(): boolean { return this.isDrawingHeld }
  private set deferRowDrawing(isHeld: boolean) {
    this.isDrawingHeld = isHeld
    if (!isHeld) this.heldEmpty.clear()                          // the caller draws every row now
    this.tellDrawingState()
  }
  private isDrawingHeld = false

  /** Rows the scroller added while drawing is held back, without a page: drawn before the frame that shows them (drawHeldInView). */
  private readonly heldEmpty = new Set<HTMLElement>()

  /** For the live test only, which jumps in these states: a relayout holds drawing back, or its rows settle. */
  private tellDrawingState(): void {
    const rig = globalThis as { __pagedViewTimings?: boolean; __pagedDrawingState?: string }
    if (rig.__pagedViewTimings) rig.__pagedDrawingState = this.isDrawingHeld ? 'holding' : this.settling ? 'settling' : ''
  }

  /** The scroller learns a background relayout's rows, then the caller writes the pages (deferRowDrawing is still on when it returns). */
  private async tellRowsThenWaitToWrite(name: string): Promise<void> {
    // read phase, then writes (VS Code dom.ts scheduleAtNextAnimationFrame: measure runners before render runners): the
    // scroller is told the new rows while the pages are still the old ones - its patch and its anchor hold read the layout
    // before any page is written (onBeforeUpdate / onUpdated), so those reads lay out nothing of ours; the rows it updates
    // meanwhile only record their row (deferRowDrawing). Its flush is a microtask queued by the host's reactive rows.
    const rig = globalThis as { __pagedViewTimings?: boolean; __pagedReadPhases?: number }
    if (rig.__pagedViewTimings) rig.__pagedReadPhases = (rig.__pagedReadPhases ?? 0) + 1
    this.isReadPhase = true                                        // (the scroller gets the rows there are meanwhile: whenRows)
    const reading = performance.now()
    try { this.tellRowChanges(true); this.releaseReadyWaiters(); await this.stableView?.shown; await this.viewport?.rowsSettled?.() } finally { this.isReadPhase = false }
    if (rig.__pagedViewTimings) performance.measure(`paged read phase ${name}`, { start: reading, end: performance.now() })
    // the writes inside the next frame's animation callback (the write phase of VS Code's dom.ts scheduleAtNextAnimationFrame;
    // resolved there, so they are laid out and painted in that frame, never a frame later): whatever the scroller still does
    // for the told rows in this task's later microtasks (a window extension once the rows it asked for exist) runs before them,
    // on the old pages - in the same task after the writes, its anchor hold laid out the new pages (167 ms update, run
    // 50710714346). Rows it updates meanwhile still only record their row. A hidden window: the next task (afterNextFrame).
    await this.afterNextFrame(true)
  }

  /**
   * The shown pages on their sections' new paper, drawn in two phases like a background relayout. In line with the edits: a step
   * laid out before it ends first. The ranges and the sections are the ones of this change, never read again when its turn comes: an
   * edit announced meanwhile has renumbered `reflowing` and the sections already, and the pages only when its own turn comes.
   * Drawn in the task of the service's answer, the scroller's update wrote the new pages and then read the layout for its anchor:
   * 78 ms with 39 ms forced layout, a 107 ms frame together with an idle pass (notebook-live run 51041671126).
   */
  private isRepapering = false
  private repaperShown(): void {
    this.editsPending++
    const ranges = this.reflowing.map(range => ({ ...range })), sections = this.layout.sections
    const run = async () => {
      try {
        if (this.isDisposed) return
        this.drawOverscanInView()                                    // (as layOutBlocks: they would stand empty until the redraw)
        this.deferRowDrawing = true
        // an edit before the change that a later one overtook: its count change is not in the pages yet
        const edit = this.overtaken
        this.layout.repaper(ranges, sections, edit ? block => block > edit.oldLast ? block + edit.newLast - edit.oldLast : Math.min(block, Math.max(edit.first, edit.newLast)) : undefined)
        this.rebuildStrip()
        this.isRepapering = true
        try { await this.tellRowsThenWaitToWrite('paper') } finally { this.isRepapering = false }
      } catch (error) {
        this.lastError = error
        console.error('PagedView: drawing the pages on their new paper failed', error)
      } finally {
        this.editsPending--
        this.deferRowDrawing = false
      }
      if (this.isDisposed) return
      this.tellRowChanges()
      const inView = this.rowsInView()
      this.settleRows()
      const later: HTMLElement[] = []
      for (const [container, row] of this.attached) {
        if (inView.has(row)) { this.overscanToDraw?.delete(container); this.attachRow(row, container) } else later.push(container)
      }
      if (later.length > 0) this.waitForOverscan(later)
      this.recoverStableView()
    }
    this.edits = this.edits.then(run, run)
  }

  private layOutInPlace(pairs: readonly number[], dropsHtml: boolean): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed || pairs.length === 0) return Promise.resolve(null)
    trace('in place', () => ({ pairs: pairs.slice(0, 6), dropsHtml, editsPending: this.editsPending }))
    if (!isOrderedPairs(pairs)) throw new Error('PagedView: the ranges laid out in place are not ascending [first, last] pairs.')
    if (dropsHtml) for (let k = 0; k < pairs.length; k += 2) this.cache.dropRange(pairs[k]!, pairs[k + 1]!)
    this.dirty = mergeDirtyRanges(this.dirty, pairs)
    this.rebuildStrip()
    if (this.strip.length > 0) {
      const at = (block: number) => this.strip.ordinal[this.entryAt(this.anchorY({ block, offset: 0, delta: 0 }))]!
      const fromPage = Math.max(1, at(pairs[0]!))
      this.onDirtyMeasured?.(Promise.resolve({ fromPage, toPage: Math.max(fromPage, at(pairs[pairs.length - 1]!)) }))
    }
    this.scheduleIdleLayout()
    // the shown pages' blocks are numbered as laid out: an edit still being laid out (a count change) renumbers them when it is
    // applied, so the shown span is read after the edits in line (the pairs and the dirty ranges follow the new numbering already)
    this.shownRuns++
    return this.edits.then(() => {
      if (this.isDisposed) return null
      return this.cleanShown(null, 0)
    }).finally(() => { this.shownRuns-- })
  }

  /** Shown-page relayouts asked for and not finished (layOutInPlace -> cleanShown): idle steps wait for them and give way to them. */
  private shownRuns = 0

  /**
   * Lays out the dirty blocks of the pages in the DOM, then reads the pages in the DOM again and goes on while they still cover
   * dirty blocks: a step can make pages hold more (wider text, smaller margins), so the pages shown after it reach blocks the
   * first span did not. LibreOffice formats synchronously until the visible area is complete: SwLayAction::InternalAction walks
   * the pages and stops through SwLayAction::IsShortCut only at a page whose top is at or below the visible area's bottom
   * (sw/source/core/layout/layact.cxx). Bounded by MAX_SHOWN_ROUNDS; what is left goes to the idle steps (SwLayIdle).
   */
  private async cleanShown(acc: { fromPage: number; toPage: number } | null, round: number): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed || round >= MAX_SHOWN_ROUNDS) return acc
    // each run of pages in the DOM on its own, never their union: a page kept mounted far away (the scroller's anchor) made the
    // union span 20,000 blocks, all laid out at once (run 50657067206: Columns redo shown after 2686 ms, one 2532 ms run)
    // after the first round only the pages in view (SwLayAction::IsShortCut: formatting stops at the first page below the visible
    // area): the scroller's overscan pages above mounted the page above them in turn, a walk up the document a page a round
    // (run 50662314269: six rounds each step, each one page higher)
    const ranges = this.shownRanges(round > 0).filter(range => this.dirty.some(one => one.last >= range.from && one.first < range.end))
    trace('shown round', () => ({ round, mounted: [...this.mounted].map(([key, element]) => ({ key: key.slice(0, 24), blocks: this.pageBlocks.get(element) ? [this.pageBlocks.get(element)!.from, this.pageBlocks.get(element)!.end] : null, connected: element.isConnected, row: element.parentElement?.parentElement ? this.attached.has(element.parentElement.parentElement) : null, loading: element.classList.contains('paged-page-loading') })), ranges: ranges.slice(0, 4), dirty: this.dirty.slice(0, 4), reflowing: this.reflowing.slice(0, 4) }))
    if (ranges.length === 0) return acc
    let merged = acc
    for (const range of ranges) {
      // each run in a task of its own: two runs (or the edit's own block and then its section) in one task made a 109-161 ms
      // frame (run 50658773035), as SwLayAction checks for input between pages
      // after the frame's own rendering: the redraw before wrote the DOM, and the pass's first read paid its layout inside the
      // task (69-76 ms forced layout, run 50686141042); after a frame the layout is clean and the pass reads only (read/write split,
      // VS Code dom.ts scheduleAtNextAnimationFrame: measure runners before render runners, each in its frame)
      await this.afterNextFrame()
      if (this.isDisposed) return merged
      const changed = await this.cleanDirty(range.from, range.end - 1)
      if (changed) merged = merged ? { fromPage: Math.min(merged.fromPage, changed.fromPage), toPage: Math.max(merged.toPage, changed.toPage) } : changed
    }
    if (merged === acc) return acc
    // the scroller mounts the pages of the new layout on its next frame: read the DOM after it, in a task of its own - the next
    // round's passes inside the frame callback made that frame long (run 50657067206: 100-170 ms frames, FrameRequestCallback)
    await this.afterNextFrame()
    return this.cleanShown(merged, round + 1)
  }

  /** The blocks of the pages in the DOM (`inViewOnly`: of those in view) as runs of adjoining pages: [from, end) each, ascending. */
  private shownRanges(inViewOnly = false): { from: number; end: number }[] {
    const spans: { from: number; end: number }[] = []
    const inView = inViewOnly ? new Set(this.visibleEntries().map(entry => this.pageKey(entry))) : null
    for (const [key, element] of this.mounted) {
      if (inView && !inView.has(key)) continue
      const blocks = this.pageBlocks.get(element)
      if (blocks && blocks.end > blocks.from) spans.push({ from: blocks.from, end: blocks.end })
    }
    spans.sort((a, b) => a.from - b.from)
    const runs: { from: number; end: number }[] = []
    for (const span of spans) {
      const last = runs[runs.length - 1]
      if (last && span.from <= last.end) last.end = Math.max(last.end, span.end)
      else runs.push({ ...span })
    }
    return runs
  }

  /** The blocks of the pages in the DOM: [from, end), or null when none is. */
  private shownSpan(): { from: number; end: number } | null {
    let from = Number.MAX_SAFE_INTEGER, end = -1
    for (const element of this.mounted.values()) {
      const blocks = this.pageBlocks.get(element)
      if (blocks) { from = Math.min(from, blocks.from); end = Math.max(end, blocks.end) }
    }
    return end > from ? { from, end } : null
  }

  /** An idle step is asked for (requestIdleCallback of the view's own window), or running. */
  private idleAsked = false
  /** Input came since the idle step was asked: the step waits for the next idle time (SwLayAction::IsInterrupt). */
  private inputSince = false
  private stopInputWatch: (() => void) | null = null
  /** Idle steps run (each lays out one dirty range): for the host's log and the tests. */
  idleSteps = 0
  /** The blocks the next idle step lays out: fitted to IDLE_STEP_BUDGET_MS by the steps before. */
  private idleStepBlocks = IDLE_STEP_FIRST_BLOCKS

  /**
   * Asks for an idle step while blocks are dirty (SwLayIdle: the layout finished when the application is idle). Input in the
   * view's window stops a step from starting (SwLayAction::IsInterrupt via SetInputType(VCL_INPUT_ANY)): it waits for the
   * next idle time, so a key press is never queued behind the layout of pages nobody sees.
   */
  private scheduleIdleLayout(): void {
    if (this.idleAsked || this.isDisposed || this.dirty.length === 0) return
    const view = this.document.defaultView
    if (!view) return
    this.idleAsked = true
    this.watchInput()
    this.inputSince = false
    const step = () => { void this.idleLayoutStep() }
    if (typeof view.requestIdleCallback === 'function') view.requestIdleCallback(step, { timeout: IDLE_STEP_TIMEOUT })
    else view.setTimeout(step, IDLE_STEP_FALLBACK_DELAY)
  }

  /** Input events seen while the watch was on: the background layout's pass under way gives way to them (PagedLayout.inputCount). */
  private inputs = 0

  /**
   * Watches input in the view's window while idle steps are wanted or the background layout runs. Input starts the quiet time
   * as a real edit does: a key that sends an edit to the service (Replace All, undo) is answered while the page is idle, and no
   * idle step or background pass is running when the answer comes (run 50644762009: idle steps of 50-60 ms ran in the service's
   * wait and delayed the answer 65-92 ms in Replace All rounds 2-3). SwLayIdle stops at input the same way (layact.cxx
   * SwLayIdle::SwLayIdle: SetInputType(VCL_INPUT_ANY & ~TIMER); SwLayAction::CheckIdleEnd: Application::AnyInput).
   */
  private watchInput(): void {
    const view = this.document.defaultView
    if (this.stopInputWatch || !view) return
    const onInput = () => { this.inputSince = true; this.inputs++; this.lastInputAt = performance.now() }
    const options = { capture: true, passive: true } as const
    for (const type of ['keydown', 'pointerdown', 'wheel'] as const) view.addEventListener(type, onInput, options)
    this.stopInputWatch = () => { for (const type of ['keydown', 'pointerdown', 'wheel'] as const) view.removeEventListener(type, onInput, options) }
  }

  /** Input the browser holds for this window that its events have not told yet (Chromium's isInputPending; without it the frame budget alone counts). */
  private isInputWaiting(): boolean {
    const { scheduling } = (this.document.defaultView?.navigator ?? {}) as { scheduling?: { isInputPending?(options: { includeContinuous: boolean }): boolean } }
    return scheduling?.isInputPending?.({ includeContinuous: true }) ?? false
  }

  /** Ends the background layout's wait for quiet input at once (the view is disposed). */
  private endPumpWait: (() => void) | null = null

  /**
   * The layout is nobody's wait: no jump waits for pages and every page in view is laid out. Only then does it give way to
   * input - scrolling past the laid-out end (a gap in view) or a jump keeps it going, so the pages scrolled to lay out at once.
   */
  private isBackgroundLayout(): boolean {
    return this.waiters.length === 0 && !this.isGapShown()
  }

  /** A gap (pages not laid out yet) is in view, or nothing is laid out. */
  private isGapShown(): boolean {
    this.rebuildStrip()
    if (this.strip.length === 0) return true
    const [top, bottom] = this.viewRange()
    for (let entry = this.entryAt(top), last = this.entryAt(bottom); entry <= last; entry++) if (this.strip.isGap(entry)) return true
    return false
  }

  /** The watch ends once no idle step is wanted and the background layout is done. */
  private unwatchInputWhenDone(): void {
    if (this.dirty.length > 0 || this.isPumping) return
    this.stopInputWatch?.()
    this.stopInputWatch = null
  }

  /** One idle step: the next dirty range (from the shown pages on, then before them) laid out, then the next step asked. */
  private async idleLayoutStep(): Promise<void> {
    if (this.isDisposed) return
    const quietFor = performance.now() - Math.max(this.lastRealEditAt, this.lastInputAt)
    if (quietFor < IDLE_QUIET_MS) {
      // a real edit just now: the next one (an undo, a redo, the next key) is likely soon and its own layout comes first -
      // the step waits until edits have been quiet that long (measured on GitHub: an idle pass started between Replace All
      // and undo / redo cost them 100+ ms)
      const view = this.document.defaultView
      if (view) { view.setTimeout(() => { this.idleAsked = false; this.scheduleIdleLayout() }, IDLE_QUIET_MS - quietFor); return }
    }
    if (this.inputSince || this.editsPending > 0 || this.shownRuns > 0) {
      // interrupted: asked again (input or an edit in line first; the step waits for the next idle time)
      this.idleAsked = false
      this.scheduleIdleLayout()
      return
    }
    // after a paper change from the first page on, as SwLayIdle's SwLayAction (SetIdle: no shortcut) starts at the first page;
    // otherwise from the shown pages on
    const range = nextIdleRange(this.dirty, this.reflowing.length > 0 ? 0 : this.shownSpan()?.from ?? 0)
    // a paper change: its step yields after every pass (PagedLayout.planBlocksChanged reflows), so it is bounded in blocks, not
    // fitted to one frame's budget - as SwLayIdle formats page after page until input comes (SwLayAction::IsInterrupt)
    const reflows = range !== null && this.reflowing.some(one => one.last >= range.first && one.first <= range.last)
    const last = range ? Math.min(range.last, range.first + (reflows ? IDLE_REFLOW_STEP_BLOCKS : this.idleStepBlocks) - 1) : -1
    const began = performance.now()
    trace('idle step', () => ({ range, last, reflows, quietFor: Math.round(quietFor) }))
    try {
      if (range) {
        this.idleSteps++
        // a bounded step: a long dirty range (a refetch to the document's end) is laid out a part at a time, the rest left dirty
        await this.cleanDirty(range.first, last, 'idle')
      }
    } catch (error) {
      this.lastError = error
      console.error('PagedView: an idle layout step failed', { range, error })
    } finally {
      this.idleAsked = false
      if (range) {
        const took = performance.now() - began
        // the next step sized to the budget by this one's cost per block (a step over few blocks tells little: it only grows)
        const blocks = last - range.first + 1
        if (!reflows) {
        const fitted = Math.floor(blocks * IDLE_STEP_BUDGET_MS / Math.max(took, 1))
        if (blocks >= this.idleStepBlocks || fitted < this.idleStepBlocks)
          this.idleStepBlocks = Math.max(IDLE_STEP_MIN_BLOCKS, Math.min(IDLE_STEP_MAX_BLOCKS, fitted))
        }
        // the live test's frame log: what ran in a long frame (set by the test rig only)
        if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings) {
          performance.measure(`paged idle step ${range.first}-${last}`, { start: began, end: began + took })
          // the live test's log: each step, whether it reflowed, what is left dirty and the layout's regions after it
          console.info('[paged idle]', JSON.stringify({ first: range.first, last, reflows, ms: Math.round(took), dirty: this.dirty.slice(0, 4),
            reflowing: this.reflowing.slice(0, 4), regions: this.regionsTrail().regions.slice(0, 4) }))
        }
      }
    }
    if (this.dirty.length > 0) this.scheduleIdleLayout()
    else this.unwatchInputWhenDone()
  }

  /** The dirty blocks inside [from, to] taken out and measured again (one blocksChanged over their span), or null. */
  private cleanDirty(from: number, to: number, kind: 'dirty' | 'idle' = 'dirty'): Promise<{ fromPage: number; toPage: number } | null> {
    const { span, kept } = takeDirty(this.dirty, from, to)
    if (!span) return Promise.resolve(null)
    this.dirty = kept
    const reflows = this.reflowing.some(range => range.last >= span.first && range.first <= span.last)
    this.reflowing = this.dirty.length === 0 ? [] : takeDirty(this.reflowing, span.first, span.last).kept
    // (taken out of `dirty` before their pages are measured: the page count is not exact until they are, pageInfo)
    this.cleaning++
    const changed = this.layOutBlocks(span.first, span.last, span.last, null, undefined, kind, reflows).finally(() => { this.cleaning-- })
    this.onDirtyMeasured?.(changed)
    return changed
  }

  /** Relayouts of dirty blocks under way (cleanDirty). */
  private cleaning = 0

  /** Told when pages over dirty blocks were measured again on being shown (the host drops their thumbnails). */
  onDirtyMeasured: ((changed: Promise<{ fromPage: number; toPage: number } | null>) => void) | null = null

  /** A page over blocks [from, end) was shown: its dirty blocks are measured again (after this drawing pass). */
  private shownBlocks(from: number, end: number): void {
    // blocks under a paper change are left to the idle steps (they are on the new paper already, PagedLayout.repaper): laying a
    // mounted page out again moved the rows, the scroller mounted the page above, and that one was laid out in turn - a walk up
    // the document a page at a time (run 50604075338: 177 s after Margins). LibreOffice formats only the visible area at once
    // (SwLayAction::IsShortCut); the shown pages were laid out when the change came (layOutInPlace)
    if (!this.dirty.some(range => range.last >= from && range.first < end
      && !this.reflowing.some(one => one.first <= range.first && one.last >= Math.min(range.last, end - 1)))) return
    // the pages drawn in one pass are laid out together: one blocksChanged over their span, not one per page
    const span = this.shownDirtySpan
    this.shownDirtySpan = span ? { from: Math.min(span.from, from), end: Math.max(span.end, end) } : { from, end }
    if (span) return
    queueMicrotask(() => {
      const taken = this.shownDirtySpan
      this.shownDirtySpan = null
      if (taken && !this.isDisposed) void this.cleanDirty(taken.from, taken.end - 1)
    })
  }
  private shownDirtySpan: { from: number; end: number } | null = null

  /** Draws the shown pages again (the host's marks changed: a new search). Nothing is measured again. */
  redraw(): void {
    for (const element of this.mounted.values()) element.remove()
    this.mounted.clear()
    for (const [container, row] of this.attached) this.attachRow(row, container)
  }

  /** The pages in the DOM now (the host looks for what it marked in them). */
  shownPages(): HTMLElement[] { return [...this.mounted.values()] }

  /** The exact reading position: the page start at the top and the distance below it. The host saves it; `jumpToPosition` returns to it. */
  position(): ReadingAnchor | null { return this.captureAnchor() }

  /** Returns to a saved reading position exactly (waits until the pages up to it are laid out). */
  async jumpToPosition(anchor: ReadingAnchor): Promise<void> {
    await this.showAnchor(anchor)
  }

  /** The block at the top of the view (the host saves it as the reading position, and switches views there). */
  topBlock(): number {
    return this.captureAnchor()?.block ?? 0
  }

  /** The layout as it stands (the last pages' starts of each run, the gaps), read without building anything: for the host's log. */
  regionsTrail() {
    return {
      arrangement: this.stripSignature,
      blocks: this.layout.blockCount,
      editRetries: this.layout.editRetries,
      regions: this.layout.regions.map(region => {
        if (region.kind === 'gap') return { gap: [region.gap.first, region.gap.end] }
        const pages = region.run.pages, starts: string[] = []
        for (let i = Math.max(0, pages.length - 4); i < pages.length; i++) starts.push(`${pages.blockAt(i)}:${pages.offsetAt(i)}`)
        return { pages: pages.length, starts, next: region.run.next && `${region.run.next.block}:${region.run.next.offset}` }
      }),
    }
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
      keptBodyHeight: Math.round(this.layout.keptBodyHeight),
      // page starts whose y0 was found without the probe and checked against it (verifyY0), and how many differed
      y0Checks: { checked: this.measurer.y0Checks[0], different: this.measurer.y0Checks[1] },
      // content laid out per page kept (1 = once), by cause: pass, fixpoint, lastLineGap, sectionCut, splitProbe, note; and with
      // every pass's last column counted whole
      measurementsPerPage: (({ total, byKind, columns }) => ({ total: Math.round(total * 1000) / 1000, byKind: byKind.map(v => Math.round(v * 1000) / 1000),
        columns: Math.round(columns * 1000) / 1000 }))(this.layout.measurementsPerPage()),
      mountedPages: this.mounted.size,
      /** Layout passes measured for edits and refetches (planBlocksChanged), not the background layout's own. */
      editPasses: this.layout.editPasses,
      /** Blocks read again and not yet laid out again (blocksRefetched): laid out when a page over them is shown. */
      dirtyBlocks: this.dirty.reduce((sum, range) => sum + range.last - range.first + 1, 0),
      hasLayoutWork: !this.isStalled && this.nextTask() !== null,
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
   * Checks the pages in the DOM show what was measured: on each, the first character of the page and the last one before the next
   * page's start are in its text area, the next page's first character is not. Returns the pages where one is wrong (empty = all
   * consistent). For tests; the lines between them are checked by the harness (demo/randomPages.ts).
   */
  verifyMountedPages(): { block: number; offset: number; problem: string }[] {
    const problems: { block: number; offset: number; problem: string }[] = []
    const range = this.document.createRange()
    /** The box of the nearest character with one from `offset` on, forward or back. */
    const characterAt = (block: HTMLElement, offset: number, step: 1 | -1): DOMRect | null => {
      const runs = textNodes(block)
      let at = runs.findIndex(run => offset >= run.start && offset < run.end)
      for (let seen = 0; at >= 0 && at < runs.length && seen < 64; at += step) {
        const run = runs[at]!, isFirst = offset >= run.start && offset < run.end
        for (let i = isFirst ? offset - run.start : step > 0 ? 0 : run.node.data.length - 1; i >= 0 && i < run.node.data.length && seen < 64; i += step, seen++) {
          if (/[\s\p{M}\p{Cs}]/u.test(run.node.data[i]!)) continue
          range.setStart(run.node, i); range.setEnd(run.node, i + 1)
          const rect = range.getBoundingClientRect()
          if (rect.width > 0 || rect.height > 0) return rect
        }
      }
      return null
    }
    for (let entry = 0; entry < this.strip.length; entry++) {
      const run = this.strip.run(entry)
      if (!run) continue
      const pageIndex = this.strip.pageIndex[entry]!
      const element = this.mounted.get(this.pageKey(entry))
      if (!element || element.classList.contains('paged-page-loading')) continue
      const start = run.pages.startAt(pageIndex), next = pageIndex + 1 < run.pages.length ? run.pages.startAt(pageIndex + 1) : run.next
      const body = element.querySelector<HTMLElement>('.paged-page-body')!, area = body.getBoundingClientRect()
      const isOnPage = (rect: DOMRect) => rect.left + rect.width / 2 < area.right && rect.top < area.bottom - 1 && rect.bottom > area.top + 1
      const blockOf = (index: number) => body.querySelector<HTMLElement>(`.paged-block[data-block="${index}"]`)
      const report = (which: string, block: number, offset: number) => problems.push({ ...start, problem: `${which} (block ${block} offset ${offset})` })
      // (a paragraph whose break comes first begins with no text: its mark's line is on the page after)
      const first = isTextOffset(start.offset) && !(start.offset === 0 && blockOf(start.block)?.matches('.paged-starts-with-break')) ? blockOf(start.block) : null, firstBox = first && characterAt(first, start.offset, 1)
      if (firstBox && !isOnPage(firstBox)) report("the page's first character is not on it", start.block, start.offset)
      if (!next || !isTextOffset(next.offset)) continue            // a place without text: nothing to check
      const block = blockOf(next.block), nextBox = block && characterAt(block, next.offset, 1)
      if (nextBox && isOnPage(nextBox)) report("the next page's first character is shown on this page", next.block, next.offset)
      // the text right before the next page's start (inside a table it can be another cell's)
      const isInside = next.offset > 0
      const last = isInside ? block : blockOf(next.block - 1)
      if (!last || last.querySelector('table')) continue
      const end = isInside ? next.offset : textNodes(last).at(-1)?.end ?? 0
      const lastBox = end > (next.block === start.block ? start.offset : 0) ? characterAt(last, end - 1, -1) : null
      if (lastBox && !isOnPage(lastBox)) report("the page's last character is not on it", isInside ? next.block : next.block - 1, end - 1)
    }
    return problems
  }

  // ── the work loop: the document is laid out whole, page after page from the start, one pass at a time ─────────

  private async pump(): Promise<void> {
    if (this.isPumping || this.isDisposed) return
    this.isPumping = true
    this.watchInput()
    let frameBegan = performance.now()
    try {
      for (;;) {
        // input just now: the next pass waits until input has been quiet IDLE_QUIET_MS, as the idle steps do (SwLayIdle stops at
        // input; a pass under way when it comes is given up once its blocks are read, PagedLayout.measurePass isInterrupted)
        // (a jump waiting for the layout is never held back: it asked for these pages)
        const quietFor = performance.now() - this.lastInputAt
        const view = this.document.defaultView
        if (quietFor < IDLE_QUIET_MS && view && this.isBackgroundLayout()) {
          await new Promise<void>(resolve => {
            const timer = view.setTimeout(() => { this.endPumpWait = null; resolve() }, Math.min(IDLE_QUIET_MS - quietFor, PUMP_INPUT_CHECK_MS))
            this.endPumpWait = () => { view.clearTimeout(timer); this.endPumpWait = null; resolve() }
          })
          if (this.isDisposed) return
          continue
        }
        this.rebuildStrip()
        const task = this.isStalled ? null : this.nextTask()
        this.reportLayout()
        if (this.layout.regions[0]?.kind === 'run') this.resolveReady()
        if (!task) {
          // a stalled layout will not advance on its own: the jumps waiting for it go on with what is laid out
          if (this.isStalled) this.releaseWaiters()
          this.resolveReady()
          if (this.source.isIndexComplete()) break
          // an on-demand index still building: extend it (positions only - nothing is read for display), so the layout
          // and the progress grow to the whole document
          try { await this.source.scan(20000) } catch (error) { this.lastError = error; this.releaseWaiters(); break }
          if (this.isDisposed) return
          this.apply(() => { this.layout.refreshBlockCount(); return true })
          continue
        }
        let change: PagedChange | null = null
        try { change = await task() } catch (error) { this.lastError = error }
        if (this.isDisposed) return
        // a task that changes nothing stalls the loop until a jump asks again (never spin on the same task)
        if (!change || !this.apply(change)) this.isStalled = true
        // the next pass in a task after the frame, never inside its animation callback: there the pass's reads and the frame's own
        // layout of what apply wrote made one frame (46 ms pass in a FrameRequestCallback beside a 45 ms task, 96 ms frame, run
        // 50722509684); a hidden window, which runs no animation callbacks, goes on too (afterNextFrame's fallback)
        // (short passes, one page of a long table each: as many as fit before the frame, in one task - a timer between them would wait 4 ms each time.
        // LibreOffice's SwLayIdle goes on from page to page until input waits, layact.cxx SwLayAction::InternalAction / CheckInput)
        // Input that waits ends the task at once (CheckInput: Application::AnyInput): its event comes, and the quiet time above begins
        if (performance.now() - frameBegan >= PUMP_FRAME_BUDGET_MS || this.isInputWaiting()) { await this.afterNextFrame(); frameBegan = performance.now() }
        if (this.isDisposed) return
      }
    } finally {
      this.isPumping = false
      this.unwatchInputWhenDone()
    }
  }

  /**
   * Applies a measured change in one synchronous step. The pages already laid out never move (only pages after them are
   * added): the rows are published again and the host's scroller keeps the reader where they were.
   */
  private apply(change: PagedChange): boolean {
    const changed = change()
    if (changed) this.layOutOtherKinds()
    if (changed) this.rebuildStrip()
    return changed
  }

  /**
   * Pages whose number changed sides in a section whose odd and even headers (or footers) are not as high: laid out again by the background
   * layout from the first one on (PagedLayout.cutAtWrongKind), the ones shown now (SwLayAction::InternalAction / IsShortCut: the visible area
   * first). Not while blocks wait to be laid out again: their pages are still counted as they were.
   */
  private layOutOtherKinds(): void {
    if (this.dirty.length > 0 || this.reflowing.length > 0 || this.overtaken !== null) return
    const from = this.layout.cutAtWrongKind()
    if (from === null) return
    this.isStalled = false
    const shown = this.shownRanges().filter(range => range.end > from)
    if (shown.length === 0) return
    void this.layOutInPlace(shown.flatMap(range => [Math.max(range.from, from), range.end - 1]), false)
      .catch(error => { this.lastError = error; console.error('PagedView: laying out the pages that changed sides failed', error) })
  }

  /** The next pass of the run that starts at block 0 (the canonical page cuts); null when the layout is done or waits for the index. */
  private nextTask(): ((() => Promise<PagedChange | null>) & { label?: string }) | null {
    const first = this.layout.regions[0]
    if (!first || this.editsPending > 0) return null
    if (first.kind === 'gap') return first.gap.first === 0 ? Object.assign(() => this.layout.planIsland(0), { label: 'start' }) : null
    const run = first.run
    if (run.next === null) return null
    // the index is still growing and the layout caught up with it: wait for more blocks (the loop scans)
    if (run.next.block >= this.layout.blockCount && !this.source.isIndexComplete()) return null
    return Object.assign(() => this.layout.planExtend(run), { label: `layout ${run.next.block}` })
  }

  // ── the strip: entries with their y (zoom 1); rebuilt only when the layout changed ─────────────────────────

  /** Pages per row for the current arrangement (one column: 1). */
  private pagesPerRow(): number {
    const perSpread = this.spread === 'none' ? 1 : 2
    if (this.isSideways()) return 1          // one row: the spread is just the next page along it
    if (this.scrollMode !== 'wrapped') return perSpread
    const room = (this.viewport?.size().width ?? 0) / this.zoom - this.pageGap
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
    this.stripIsRightToLeftRow = this.scrollMode === 'horizontal-rtl'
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
   * height its width (a gap: its estimated pages' widths), so everything that reads positions by y works unchanged
   * (attachRow places the pages, from the right in a right-to-left row). Returns the strip's size.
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

  /**
   * Changes how the pages are arranged (one column / wrapped / snapping / sideways; one page or two side by side): the rows
   * are a new list (PagedViewport.rowsReplaced, from the reading position), and arrangement() tells the host's scroller how
   * to list them.
   */
  setArrangement(scrollMode: PagedScrollMode, spread: PagedSpreadMode): void {
    if (scrollMode === this.scrollMode && spread === this.spread) return
    this.rebuildStrip()                                         // the strip the reader is looking at: the position is read from it
    this.scrollMode = scrollMode
    this.spread = spread
    this.rebuildStrip()
    if (!this.isSideways()) this.centreColumn()
    this.fittedStripWidth = -1
    this.applyFit()
  }

  /** Builds the strip again when the layout or the arrangement changed, and publishes the rows (publishRows). */
  private rebuildStrip(): void {
    const began = performance.now()
    try { this.rebuildStripNow() } finally {
      if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings && performance.now() - began > 2)
        performance.measure('paged rebuildStrip', { start: began, end: performance.now() })
    }
  }

  private rebuildStripNow(): void {
    this.layout.refreshBlockCount()
    const signature = this.arrangementSignature()
    const isNewArrangement = this.stripSignature !== signature
    if (this.stripVersion === this.layout.version && !isNewArrangement) {
      if (this.rowsZoom !== this.zoom) this.publishRows(false, null)     // a zoom: the same rows, other sizes
      return
    }
    // a new arrangement keeps the reading position: read from the rows the reader is looking at, before they change
    const anchor = isNewArrangement && this.rowList.count > 0 ? this.captureAnchor(false) : null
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
            pageNumber = restartedNumber(setup, pageNumber)
            if (needsBlankForSide(setup, pageNumber)) {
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
        number = this.layout.numberAfterGap(number, region.gap)
        width = Math.max(width, geometry.pageWidth)
      }
    }
    this.maxPageWidth = width
    const placed = this.placeEntries(width, y)
    this.stripSignature = this.arrangementSignature()           // with the page width just found (wrapped rows are counted with it)
    this.stripWidth = placed.width
    this.stripHeight = placed.height
    this.publishRows(isNewArrangement, anchor)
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
  /** A bookmark's offset in its block's text (0 = none or at the start), parsed once per block HTML (each page build asks again). */
  private readonly bookmarkOffsets = new Map<string, { html: string; offset: number }>()
  private bookmarkOffset(block: number, name: string, html: string): number {
    const key = `${block}|${name}`
    const known = this.bookmarkOffsets.get(key)
    if (known && known.html === html) return known.offset
    const holder = this.document.createElement('div')
    holder.innerHTML = html
    // ids are "bookmark-" + the name percent-escaped by .NET (Uri.EscapeDataString), compared decoded
    const decoded = (id: string) => { try { return decodeURIComponent(id.slice('bookmark-'.length)) } catch { return null } }
    const marker = [...holder.querySelectorAll<HTMLElement>('span.bookmark[id^="bookmark-"]')].find(span => decoded(span.id) === name)
    // the marker's offset: the text before it, counted as the measurer counts a page's start offset
    const before = marker ? textNodes(holder).filter(run => run.node.compareDocumentPosition(marker) & Node.DOCUMENT_POSITION_FOLLOWING) : []
    const offset = before.length === 0 ? 0 : before[before.length - 1]!.end
    if (this.bookmarkOffsets.size >= 2000) this.bookmarkOffsets.clear()
    this.bookmarkOffsets.set(key, { html, offset })
    return offset
  }

  private numberAtBookmark(block: number, name: string): { number: number; isExact: boolean; section: number } {
    const html = this.cache.peek(block)?.html
    if (!html) return this.numberAtBlock(block)
    const offset = this.bookmarkOffset(block, name, html)
    if (offset === 0) return this.numberAtBlock(block)
    this.rebuildStrip()
    const strip = this.strip
    let low = 0, high = strip.length - 1, found = -1
    while (low <= high) {
      const middle = (low + high) >> 1
      const startBlock = this.entryBlock(middle), startOffset = this.entryOffset(middle)
      const isBefore = startBlock < block || (startBlock === block && startOffset <= offset)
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

  /** The part of the strip in view (strip y, zoom 1): from the host's scroller's first row shown. */
  private viewRange(): [number, number] {
    const size = this.viewport?.size() ?? { width: 0, height: 0 }
    const length = (this.isSideways() ? size.width : size.height) / this.zoom
    const at = this.viewport?.firstVisible() ?? null
    const rows = this.rowList
    if (!at || rows.count === 0) return [0, length]
    const row = Math.min(at.row, rows.count - 1)
    const top = rows.start[row]! + at.offset / this.zoom
    return [top, top + length]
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

  // ── the rows the host's scroller shows: the laid-out strip's leaves ───────────────────────────────────────

  /** How many rows there are (the laid-out pages' rows: they grow as the layout goes). */
  get rowCount(): number { this.rebuildStrip(); return this.rowList.count }

  /** Each row's size along the scrolling axis at the zoom (CSS px, whole pixels; a new array whenever one changes). */
  get rowSizes(): Float64Array { this.rebuildStrip(); return this.rowList.sizes }

  /** A row's size across the scrolling axis at the zoom (CSS px): every row is as wide (as tall, sideways) as the strip. */
  rowCrossSize(): number {
    this.rebuildStrip()
    return Math.ceil((this.stripIsSideways ? this.stripHeight : this.stripWidth) * this.zoom)
  }

  /** How far into a row its pages start (CSS px at the zoom): a page-at-a-time scroller comes to rest there, not at the gap above. */
  rowLead(): number { return Math.round(this.pageGap * this.zoom) }

  /** A row's identity tag: its first entry's kind, and a blank page's place among the blanks before its page. */
  private rowTag(entry: number): number {
    return this.strip.kinds[entry]! + 4 * (this.strip.blankIndex(entry) + 2)
  }

  /**
   * Lists the rows of the strip just built and tells the host: a new list (`isNewArrangement`, at `anchor`), else the one
   * run of rows that changed. Only pages laid out are rows (the estimate of the rest is not shown: the rows grow).
   */
  private publishRows(isNewArrangement: boolean, anchor: ReadingAnchor | null): void {
    const strip = this.strip, rows = this.rowList, gap = this.pageGap, zoom = this.zoom
    const end = strip.firstGap < 0 ? strip.length : strip.firstGap
    rows.reset()
    const add = (first: number) => rows.add(first, strip.y[first]! - gap, this.rowTag(first), this.entryBlock(first), this.entryOffset(first))
    if (this.stripIsSideways || strip.rowCount === 0) for (let i = 0; i < end; i++) add(i)
    else for (let row = 0; row < strip.rowCount && strip.rowStarts[row]! < end; row++) add(strip.rowStarts[row]!)
    const count = rows.count
    const sizes = new Float64Array(count)
    if (count > 0) {
      // the last row ends with its tallest page (and the gap after the strip once the document is laid out whole)
      let lastEnd = 0
      for (let i = rows.first[count - 1]!; i < end; i++) lastEnd = Math.max(lastEnd, strip.y[i]! + this.entryHeight(i))
      if (end === strip.length && this.layout.isComplete) lastEnd += gap
      // sizes from rounded ends: the rows' sum is the strip's length at the zoom, each row where the strip has it
      for (let row = 0; row < count; row++) {
        const rowEnd = row + 1 < count ? rows.start[row + 1]! : lastEnd
        sizes[row] = Math.round(rowEnd * zoom) - Math.round(rows.start[row]! * zoom)
      }
    }
    const change = rows.publish(sizes)
    this.rowsZoom = zoom
    if (!this.viewport) return
    if (isNewArrangement) {
      this.pendingRowChanges = []                              // a new list: the changes before it mean nothing to the new scroller
      this.viewport.rowsReplaced(anchor ? this.rowPositionOf(anchor) : { row: 0, offset: 0 })
    } else if (this.deferRowDrawing) this.pendingRowChanges.push(change)   // told with the redraw (tellRowChanges)
    else this.tellRowChange(change)
  }

  /** Overscan rows a background relayout draws in the task after the rows in view (null: none waiting, no task scheduled). */
  private overscanToDraw: Set<HTMLElement> | null = null

  /**
   * Rows for the overscan task, merged into the rows already waiting (one set, one task draws them all): a second relayout before
   * that task must not drop the first one's rows, which would then keep their old drawing.
   */
  private waitForOverscan(containers: Iterable<HTMLElement>): void {
    const isScheduled = this.overscanToDraw !== null
    const waiting = this.overscanToDraw ??= new Set()
    for (const container of containers) waiting.add(container)
    if (!isScheduled) (this.document.defaultView ?? globalThis).setTimeout(() => this.drawOverscan())
    void this.drawWaitingInView()
  }

  /**
   * The two frames after a background relayout's redraw, in which the scroller extends its window over rows that became shorter. The
   * rows it adds then out of view (as the view is when it adds them: the reader may have scrolled or jumped meanwhile) go to the
   * overscan task too (attachRow): drawn where they were mounted, in the scroller's one update, they made an 80 ms update in a
   * 106 ms frame (portrait to landscape, live run 50954457322).
   */
  private settling: object | null = null

  private settleRows(): void {
    const settling = this.settling = {}
    this.tellDrawingState()
    void this.afterNextFrame().then(() => this.afterNextFrame()).then(() => {
      if (this.settling !== settling) return
      this.settling = null
      this.tellDrawingState()
    })
  }

  /** For the live test only: what a row element just added waits for before it holds a page (it reads it where it finds none). */
  private tellWaiting(container: HTMLElement, reason: 'relayout' | 'settling'): void {
    if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings && (!this.attached.has(container) || container.dataset.pagedWaits === 'settling'))
      container.dataset.pagedWaits = this.attached.has(container) ? 'settling, then relayout' : reason
  }

  /** A background relayout's read phase (the scroller updating for the told rows): no page may be drawn now. */
  private isReadPhase = false

  /**
   * The overscan rows' own tasks: one row a task (each drawn row's pages are laid out in the frame after it; four in one task made
   * a 45 ms task with 30 ms of forced layout in a 96 ms frame, run 50722509684). The rows left wait in the set, held back from
   * attachRow, for the next task.
   */
  private drawOverscan(): void {
    const waiting = this.overscanToDraw
    if (this.isDisposed || !waiting) { this.overscanToDraw = null; return }
    let next: [HTMLElement, number] | null = null
    for (const entry of this.attached) if (waiting.has(entry[0])) { next = entry; break }
    if (!next) { this.overscanToDraw = null; return }
    waiting.delete(next[0])
    if (waiting.size > 0) (this.document.defaultView ?? globalThis).setTimeout(() => this.drawOverscan())
    else this.overscanToDraw = null
    const began = performance.now()
    this.attachRow(next[1], next[0])
    if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings)
      performance.measure('paged overscan row drawn', { start: began, end: performance.now() })
  }

  /**
   * While overscan rows wait for their tasks, every frame draws the ones in view before it is painted: the reader scrolled, a jump
   * landed (its rows are added before the scroll position is set, so out of view then) or the rows moved. Only the frame knows what it
   * shows, so VS Code reads its viewport there and renders it in the same frame (view.ts View._scheduleRender, prepareRenderText:
   * getLinesViewportData). A check in the task after the frame came one painted frame late.
   */
  private async drawWaitingInView(): Promise<void> {
    if (this.isWatchingWaiting) return
    this.isWatchingWaiting = true
    try {
      while ((this.overscanToDraw || this.heldEmpty.size > 0) && !this.isDisposed) {
        await this.afterNextFrame(true)
        if (this.deferRowDrawing) this.drawHeldInView()
        else this.drawOverscanInView()
      }
    } finally {
      this.isWatchingWaiting = false
    }
  }
  private isWatchingWaiting = false

  /**
   * While a relayout holds drawing back, the rows in view that hold no page at all (a jump or a scroll added them) are drawn all the
   * same: VS Code's renderer inserts and fills every line of the viewport in the frame that shows it (viewLayer.ts
   * ViewLayerRenderer.render, _finishRendering). The rows with their old pages wait for the redraw. The scroller may count by the rows
   * before the relayout still (pendingRowChanges), so what is in view is told by its own numbers and sizes.
   */
  private drawHeldInView(): void {
    const at = this.viewport?.firstVisible()
    if (this.isDisposed || !at || this.heldEmpty.size === 0) return
    const size = this.viewport!.size(), isSideways = this.isSideways(), length = isSideways ? size.width : size.height
    const shown = [...this.attached].filter(([, row]) => row >= at.row).sort((a, b) => a[1] - b[1])
    let end = -at.offset
    for (const [container, row] of shown) {
      if (end >= length) break
      end += isSideways ? container.offsetWidth : container.offsetHeight
      if (!this.heldEmpty.delete(container)) continue
      const now = this.pendingRowChanges.reduce(rowAfter, row)
      if (now >= this.rowList.count) continue
      this.drawRow(now, container)
      this.attached.set(container, row)                          // by the scroller's numbers until it is told
    }
  }

  private drawOverscanInView(): void {
    const waiting = this.overscanToDraw
    if (this.isDisposed || !waiting || waiting.size === 0) return
    const inView = this.rowsInView()
    for (const [container, row] of this.attached) {
      if (!waiting.has(container) || !inView.has(row)) continue
      waiting.delete(container)
      this.attachRow(row, container)
    }
  }

  /** The rows in view (by the rows as published), read before the redraw writes anything. */
  private rowsInView(): Set<number> {
    const [top, bottom] = this.viewRange()
    const rows = this.rowList, result = new Set<number>()
    for (let row = Math.max(0, rows.rowAt(top)); row < rows.count && rows.start[row]! <= bottom; row++) result.add(row)
    return result
  }

  /** Row changes published while a background relayout defers its drawing: told to the scroller, in order, by its redraw task. */
  private pendingRowChanges: PagedRowsChange[] = []

  /** Tells the scroller of the row changes held back while drawing was deferred (in order, as published). */
  private tellRowChanges(keepsView = false): void {
    const changes = this.pendingRowChanges
    this.pendingRowChanges = []
    const stable = keepsView ? this.captureStableView(changes) : null
    for (const change of changes) this.tellRowChange(change)
    if (stable) this.showStableView(stable)
  }

  /**
   * What a background relayout keeps at the top of the view when it replaces the row there: the block and how far (CSS px at the zoom)
   * its top lies past the view's. As VS Code's StableViewport (viewModelImpl.ts _captureStableViewport / recoverViewportStart: the model
   * position of the first line in view and its delta, kept when the lines are wrapped again). The scroller alone can hold a kept row
   * only: a step that laid out the 50 pages around the reader again left them up to 50 pages away (notebook-live 51113293107).
   * `offset`: 0 where the block begins, else the text the page starts with inside it (a block running on from the page before).
   */
  private stableView: { block: number; offset: number; y: number; at?: { row: number; offset: number } | null; shown?: Promise<void> } | null = null

  /** The stable view, read from the pages still drawn, when the first row in view is replaced by `changes` or drawn again; null: it stays as it is. */
  private captureStableView(changes: readonly PagedRowsChange[]): { block: number; offset: number; y: number; isRowKept: boolean } | null {
    const at = this.viewport?.firstVisible()
    if (!at || (at.row === 0 && at.offset <= 0) || this.isSideways()) return null        // (the document's top stays the top)
    let row = at.row
    const isReplaced = changes.some(change => {
      if (row >= change.at && row < change.at + change.removed) return true
      row = rowAfter(row, change)
      return false
    })
    const rows = [...this.attached].filter(([, shown]) => shown >= at.row).sort((a, b) => a[1] - b[1])
    if (rows.length === 0 || rows[0]![1] !== at.row) return null
    // (a page to be drawn again lost its key: layOutBlocks; on new paper every page is: repaperShown)
    if (!isReplaced && !this.isRepapering && !rows[0]![0].querySelector('.paged-page:not([data-page-key])')) return null
    const viewLength = this.viewport!.size().height
    const box = rows[0]![0].getBoundingClientRect(), scale = box.height / Math.max(1, rows[0]![0].offsetHeight) || 1
    const viewTop = box.top + at.offset * scale
    let crossing: { block: number; offset: number; y: number; isRowKept: boolean } | null = null
    for (const [container] of rows) {
      for (const page of container.querySelectorAll<HTMLElement>('.paged-page')) {
        for (const element of page.querySelectorAll<HTMLElement>('.paged-page-body .paged-block[data-block]')) {
          const block = Number(element.dataset.block), offset = block === Number(page.dataset.block) ? Number(page.dataset.offset) : 0
          const place = this.placeOnDrawnPage(page, block, offset)
          if (!place || (place.bottom - viewTop) / scale <= 0) continue
          const y = (place.top - viewTop) / scale
          if (y >= viewLength) return crossing
          const found = { block, offset, y, isRowKept: !isReplaced }
          if (y >= 0 && offset === 0) return found                 // the first block that begins in view, else the one running through it
          crossing ??= found
        }
      }
    }
    return crossing
  }

  /**
   * Where a block's beginning (`offset` 0), or the text at `offset` inside it, is drawn on `page`; null: not on this page. A page holds the
   * first blocks of the next one too, cut off past its column or below its body (buildPage, verifyMountedPages): those are not on it.
   */
  private placeOnDrawnPage(page: HTMLElement, block: number, offset: number): DOMRect | null {
    const body = page.querySelector<HTMLElement>('.paged-page-body'), element = body?.querySelector<HTMLElement>(`.paged-block[data-block="${block}"]`)
    if (!body || !element) return null
    const startsHere = Number(page.dataset.block) === block, startOffset = startsHere ? Number(page.dataset.offset) : 0
    if (offset < startOffset) return null                          // on the page before
    let rects: Iterable<DOMRect> = element.getClientRects()
    if (offset > startOffset) {
      if (!isTextOffset(offset)) return null                 // no text offset
      const run = textNodes(element).find(run => offset >= run.start && offset < run.end)
      if (!run) return null
      const range = this.document.createRange()
      range.setStart(run.node, offset - run.start); range.setEnd(run.node, offset - run.start + 1)
      rects = range.getClientRects()
    }
    const box = body.getBoundingClientRect()
    for (const rect of rects) {
      const middle = rect.left + rect.width / 2
      if (rect.height > 0 && middle > box.left && middle < box.right && rect.top < box.bottom - 1 && rect.bottom > box.top) return rect
    }
    return null
  }

  /** Shows the rows where `stable` is now, by the pages' starts and the blocks' weights: exact once they are drawn (recoverStableView). */
  private showStableView(stable: { block: number; offset: number; y: number; isRowKept: boolean }): void {
    if (!this.viewport || this.isDisposed) return
    const kept: NonNullable<typeof this.stableView> = this.stableView = { block: stable.block, offset: stable.offset, y: stable.y, at: null }
    const shown = (isShown: boolean) => {
      if (this.stableView !== kept) return
      if (isShown) kept.at = this.viewport?.firstVisible() ?? null
      else this.stableView = null                                // a jump came meanwhile
    }
    if (stable.isRowKept) { kept.shown = Promise.resolve(this.viewport.rowsSettled?.()).then(() => shown(true)); return }   // the scroller holds the row
    this.rebuildStrip()
    const top = this.anchorY({ block: stable.block, offset: stable.offset, delta: 0 }), entry = this.entryAt(top)
    const first = this.entryBlock(entry), end = entry + 1 < this.strip.length ? this.entryBlock(entry + 1) : this.layout.blockCount
    const part = end > first ? this.layout.weight(first, Math.min(stable.block, end)) / Math.max(1, this.layout.weight(first, end)) : 0
    const { row, offset } = this.rowPositionAt(top + part * this.entryHeight(entry) - stable.y / this.zoom)
    kept.shown = this.viewport.showRow(row, offset).then(shown)
  }

  /** The pages are drawn: the kept block goes back to its very place in the view, before the frame is painted. */
  private recoverStableView(): void {
    const stable = this.stableView
    this.stableView = null
    const at = this.viewport?.firstVisible()
    if (!stable?.at || !at || !this.viewport?.nudge || at.row !== stable.at.row || Math.abs(at.offset - stable.at.offset) > 1) return     // the reader scrolled
    let first: HTMLElement | null = null
    for (const [container, row] of this.attached) if (row === at.row) first = container
    if (!first) return
    const box = first.getBoundingClientRect(), scale = box.height / Math.max(1, first.offsetHeight) || 1
    for (const [container] of [...this.attached].sort((a, b) => a[1] - b[1])) {
      let place: DOMRect | null = null
      for (const page of container.querySelectorAll<HTMLElement>('.paged-page')) if ((place = this.placeOnDrawnPage(page, stable.block, stable.offset))) break
      if (!place) continue
      const move = Math.round((place.top - box.top) / scale - at.offset - stable.y)
      if (move !== 0) { this.viewport.nudge(move); this.drawOverscanInView() }
      return
    }
  }

  private tellRowChange(change: PagedRowsChange): void {
    if (!this.viewport) return
    {
      // the rows each shown element holds follow the change before anything draws them again: kept by their old numbers, a
      // redraw after an edit (layOutBlocks: attachRow for every attached row) drew in them the row now at that number - pages
      // thousands of blocks away stayed mounted beside the shown ones (live trace, run 50662314269: page 27060 among 20160-20340),
      // as VS Code's view layer renumbers its lines on onLinesDeleted / onLinesInserted (viewLayer.ts RenderedLinesCollection)
      if (change && (change.removed > 0 || change.inserted > 0)) {
        this.rowChangesTold++
        for (const [container, row] of this.attached) this.attached.set(container, rowAfter(row, change))
      }
      this.viewport.rowsChanged(change)
    }
  }

  /** Where strip y `y` (zoom 1) is in the rows: the row holding it and the CSS px into it (the strip's top: row 0, 0). */
  private rowPositionAt(y: number): { row: number; offset: number } {
    const rows = this.rowList
    if (rows.count === 0 || y <= this.pageGap) return { row: 0, offset: 0 }
    const row = rows.rowAt(y)
    const offset = Math.round(y * this.zoom) - Math.round(rows.start[row]! * this.zoom)
    return { row, offset: Math.max(0, Math.min(offset, rows.sizes[row]! - 1)) }
  }

  /** The row and the px into it of a reading position (the document's start: the strip's top). */
  private rowPositionOf(anchor: ReadingAnchor): { row: number; offset: number } {
    this.rebuildStrip()
    if (anchor.block === 0 && anchor.offset === 0 && anchor.delta === 0) return { row: 0, offset: 0 }
    return this.rowPositionAt(this.anchorY(anchor))
  }

  /**
   * The scroller counts by the rows as they are now: a relayout that holds its row changes back until its redraw tells them at once, for
   * a row's number is no place to land on otherwise. As VS Code flushes what it holds before it answers about a position (view.ts
   * _flushAccumulatedAndRenderNow, from visibleRangeForPosition and the like).
   */
  private async whenRowsTold(): Promise<void> {
    if (this.pendingRowChanges.length === 0 && !this.isReadPhase) return
    this.tellRowChanges()
    await this.viewport?.rowsSettled?.()
  }

  /** Shows strip y `y` (zoom 1) at the top of the view. */
  private showY(y: number): Promise<void> {
    return this.showPosition(() => this.rowPositionAt(y))
  }

  /** Shows a reading position at the top of the view, once the pages up to it are laid out. */
  private async showAnchor(anchor: ReadingAnchor): Promise<void> {
    await this.showPosition(() => this.rowPositionOf(anchor), () => this.whenLaidOut(anchor.block))
  }

  /** A jump: to where `position` is by the rows as they are when it lands. Rows told while it was under way moved the row it went to: once more. */
  private async showPosition(position: () => { row: number; offset: number }, whenReady?: () => Promise<void>): Promise<void> {
    const jump = this.jump = {}
    await whenReady?.()
    for (let told = -1; told !== this.rowChangesTold;) {
      await this.whenRowsTold()
      if (!this.viewport || this.isDisposed || this.jump !== jump) return
      this.stableView = null                                     // the reader leaves what a relayout keeps in view
      told = this.rowChangesTold
      const { row, offset } = position()
      await this.viewport.showRow(row, offset)
      if (this.isDisposed || this.jump !== jump) return
    }
    this.layOutLandedOn()
  }
  private jump: object | null = null

  /**
   * A jump into pages a paper change has not reached: the pages in view are laid out now, not when the idle steps come to them - until then
   * each holds what the old pages held (text drawn twice, or cut off at its foot). LibreOffice: SwLayAction::InternalAction formats the
   * visible area first wherever it is (layact.cxx, IsShortCut), SwLayIdle the rest. In view only (cleanShown past its first round): laid out
   * with the scroller's overscan pages it walked up the document (shownBlocks).
   */
  private layOutLandedOn(): void {
    if (!this.shownRanges(true).some(shown => this.reflowing.some(range => range.last >= shown.from && range.first < shown.end))) return
    this.shownRuns++
    void this.edits.then(() => this.cleanShown(null, 1)).catch(error => { this.lastError = error; console.error('PagedView: laying out the pages jumped to failed', error) })
      .finally(() => { this.shownRuns-- })
  }
  /** How many row changes that moved rows the scroller was told of. */
  private rowChangesTold = 0

  /**
   * Resolves once there are `end` rows, or the whole document is laid out (the host's scroller asks for rows past the last). While a relayout
   * waits for the scroller (tellRowsThenWaitToWrite) it resolves with the rows there are: rows only that relayout or one after it can lay out would
   * never come, each waiting for the other. As in VS Code, where a view's scroll position is set at once within the height known then and
   * never waits for lines (viewLayout.ts setScrollPosition, scrollable.ts setScrollPositionNow, ScrollState), the scroller lands on the last row then.
   */
  whenRows(end: number): Promise<void> {
    return this.waitUntil(() => { this.rebuildStrip(); return this.rowList.count >= end || this.layout.isComplete || this.isReadPhase })
  }

  // ── pages: only the pages of the rows the host shows are in the DOM ──────────────────────────────────────

  private pageKey(entry: number): string {
    const pages = this.entryPages(entry), pageIndex = this.strip.pageIndex[entry]!
    // mirrored margins: a page whose number changes parity (an estimate made exact) is built again on its other side
    // (and one of a section with different odd and even headers: it takes the other)
    const section = this.layout.sections[this.entrySection(entry)]
    const side = section?.hasMirrorMargins || section?.hasEvenAndOddHeaders ? `:${this.strip.number[entry]! % 2}` : ''
    // where the next page starts: the page is drawn up to there (buildFlow endPageAt), and again when that changes
    const isLast = pageIndex + 1 >= pages.length, end = isLast ? this.strip.run(entry)?.next : null
    const cellsKey = (cells: readonly CutCell[] | undefined) => cells ? `(${cells.map(({ cell, up }) => `${cell}-${Math.round(up)}`).join()})` : ''
    const next = !isLast ? `:to${pages.blockAt(pageIndex + 1)}.${pages.offsetAt(pageIndex + 1)}${cellsKey(pages.cellsAt(pageIndex + 1))}` : end ? `:to${end.block}.${end.offset}${cellsKey(end.cells)}` : ''
    return `page:${pages.blockAt(pageIndex)}:${pages.offsetAt(pageIndex)}${cellsKey(pages.cellsAt(pageIndex))}:${pages.bodyHeightAt(pageIndex) + pages.lastLineGapAt(pageIndex)}:${pages.geometryAt(pageIndex).key}${side}${pages.repeatsHeaderAt(pageIndex) ? ':h' : ''}${pages.breaksAnywhereAt(pageIndex) ? ':any' : ''}${next}`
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

  // ── drawing: the host's scroller shows a few rows; the view draws their pages into them ────────────────────

  /**
   * Draws row `row` into `container`, the element the host's scroller shows it in: sizes it (along the axis: the row's size,
   * across: the strip's) and puts the row's pages in it, drawn at zoom 1 and scaled. Called again for the same element when
   * it shows another row, after rowsChanged, and to retry pages whose blocks could not be read; cheap when nothing changed.
   */
  attachRow(row: number, container: HTMLElement): void {
    if (this.isDisposed) return
    // a background relayout is between its apply and its redraw: the element keeps its old size, transform and pages untouched - the
    // scroller was not told of the new rows yet (pendingRowChanges), so `row` is by the old numbering - and the redraw task writes the
    // new size, place and pages together (VS Code's view layer keeps a line's old DOM until it renders it again, never a blank one)
    // (one that holds no page yet has nothing to keep: drawn in the frame that shows it)
    if (this.deferRowDrawing) {
      this.tellWaiting(container, 'relayout')
      this.attached.set(container, row)
      if (!container.querySelector('.paged-page')) { this.heldEmpty.add(container); void this.drawWaitingInView() }
      return
    }
    // an overscan row waiting for its own task (a background relayout drew the rows in view first): drawn then
    if (this.overscanToDraw?.has(container)) { this.attached.set(container, row); return }
    // a row the scroller adds out of view while it settles after a background relayout (settling)
    if (this.settling && !this.attached.has(container)) {
      // (one that comes into view before the next frame is drawn in it: drawWaitingInView)
      if (!this.rowsInView().has(row)) {
        this.tellWaiting(container, 'settling')
        this.attached.set(container, row)
        this.waitForOverscan([container])
        return
      }
    }
    if (this.isReadPhase) {
      // never reached while the read phase defers drawing (above); counted for the live test, which checks it stays 0
      const rig = globalThis as { __pagedViewTimings?: boolean; __pagedReadPhaseDraws?: number }
      if (rig.__pagedViewTimings) rig.__pagedReadPhaseDraws = (rig.__pagedReadPhaseDraws ?? 0) + 1
    }
    this.drawRow(row, container)
  }

  private drawRow(row: number, container: HTMLElement): void {
    delete container.dataset.pagedWaits
    const drawing = performance.now()
    this.rebuildStrip()
    const rows = this.rowList, strip = this.strip
    if (row < 0 || row >= rows.count) { this.detachRow(container); return }
    this.attached.set(container, row)
    container.classList.add('paged-row')
    const along = `${rows.sizes[row]!}px`, across = `${this.rowCrossSize()}px`
    const sideways = this.stripIsSideways
    container.style.width = sideways ? along : across
    container.style.height = sideways ? across : along
    let layer = container.firstElementChild as HTMLElement | null
    if (!layer?.classList.contains('paged-view-layer')) {
      layer = this.document.createElement('div')
      layer.className = 'paged-view-layer'
      container.replaceChildren(layer)
    }
    layer.style.transform = `scale(${this.zoom})`
    const first = rows.first[row]!, end = row + 1 < rows.count ? rows.first[row + 1]! : (strip.firstGap < 0 ? strip.length : strip.firstGap)
    const rowStart = rows.start[row]!, rowLength = rows.sizes[row]! / this.zoom
    const wanted = new Set<string>()
    // pages of the row whose blocks are still being read (mounted now or by a call before): the pages they replace stay
    // drawn until they are filled
    const loading: Promise<void>[] = [], loadingPages: HTMLElement[] = []
    // pages filled at once from the cache, and pages moved here from another row: the host is told of them below
    const placed: HTMLElement[] = []
    let isMoved = false
    // fields that read other pages (NUMPAGES, SECTIONPAGES, PAGEREF): filled again whenever the layout changed
    const fieldsVersion = `${this.layout.passes}:${this.totalPages()}:${this.layout.isComplete}`
    for (let i = first; i < end; i++) {
      const isBlank = strip.isBlank(i), blankIndex = strip.blankIndex(i)
      const key = isBlank ? `blank:${this.entryBlock(i)}:${this.entryOffset(i)}:${blankIndex !== STRIP_NONE ? blankIndex : 'side'}${this.layout.sections[this.entrySection(i)]?.hasEvenAndOddHeaders ? `:${strip.number[i]! % 2}` : ''}` : this.pageKey(i)
      wanted.add(key)
      let element = this.mounted.get(key)
      if (!element) {
        element = isBlank ? this.mountBlank(i, layer) : this.mountPage(key, i, layer)
        element.dataset.pageKey = key
        this.mounted.set(key, element)
        if (!isBlank) placed.push(element)
      } else if (element.parentElement !== layer) {
        layer.appendChild(element)
        if (!isBlank) { placed.push(element); isMoved = true }
      }
      const filled = (element as HTMLElement & { filled?: Promise<void> }).filled
      if (filled && element.classList.contains('paged-page-loading')) {
        loadingPages.push(element)
        loading.push(filled.catch(() => {}))
      } else element.style.visibility = ''                   // hidden by a call before until it was filled
      // in the row, at zoom 1: down the column, or along a sideways row from its start (the right, right to left)
      const distance = strip.y[i]! - rowStart
      if (!sideways) { element.style.left = `${this.entryX(i)}px`; element.style.top = `${distance}px` }
      else {
        element.style.top = `${this.pageGap}px`
        element.style.left = `${this.stripIsRightToLeftRow ? rowLength - distance - this.entryHeight(i) : distance}px`
      }
      const number = strip.number[i]!, isExact = strip.isExact(i), section = this.entrySection(i)
      if (isBlank && blankIndex === STRIP_NONE) continue        // bare paper: no number, no fields
      if (element.dataset.number !== String(number) + isExact) {
        element.dataset.number = String(number) + isExact
        this.updateNumber(element, number, isExact, section)
        if (!element.classList.contains('paged-page-loading')) this.fillFields(element, number, isExact, section)
        element.dataset.fields = fieldsVersion
      } else if (element.dataset.fields !== fieldsVersion && !element.classList.contains('paged-page-loading')) {
        element.dataset.fields = fieldsVersion
        this.fillFields(element, number, isExact, section)
      }
    }
    // VS Code's view layer never takes a visible line out before its replacement is drawn: an invalid line's new DOM is
    // built first and swapped in with replaceWith in the same step (viewLayer.ts ViewLayerRenderer._finishRenderingInvalidLines).
    // Here a page a relayout replaced stays in the row (its text keeps the caret and the keys typed meanwhile) until the
    // pages mounted for it are filled; then it goes in the same task as they are shown - no frame without the text.
    const retiring: HTMLElement[] = []
    let isRemoved = false
    for (const element of [...layer.children] as HTMLElement[]) {
      const key = element.dataset.pageKey
      // kept by a call before for pages it waited for: those may be replaced themselves by now - it waits for this call's
      if (element.dataset.retiring) {
        if (loading.length > 0) retiring.push(element)
        else { element.remove(); isRemoved = true }
        continue
      }
      if (key && wanted.has(key) && this.mounted.get(key) === element) continue
      if (key && this.mounted.get(key) === element) this.mounted.delete(key)
      if (loading.length > 0 && !element.classList.contains('paged-page-loading')) {
        element.dataset.retiring = '1'
        retiring.push(element)
      } else { element.remove(); isRemoved = true }
    }
    const batch = (this.retireBatches.get(layer) ?? 0) + 1
    this.retireBatches.set(layer, batch)
    this.drawnByEdit?.push(...placed)
    // the live test's frame log (set by the test rig only): which rows a long frame drew, and whether a scroller update drew them
    if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings && performance.now() - drawing > 2)
      performance.measure(`paged row drawn ${row} ${placed.length} pages${this.drawnByEdit ? '' : ' by the host'}`, { start: drawing, end: performance.now() })
    // a page filled from the cache was told of while the page it replaces was still there, holding the caret and the keys
    // typed into it: told again now that one is gone. A moved page: the DOM dropped the caret in it
    if (isRemoved || isMoved) this.tellFilled(placed)
    // the new pages are laid out (the host's decorate measures them) but not seen over the old ones until they are filled
    for (const page of loadingPages) page.style.visibility = retiring.length > 0 ? 'hidden' : ''
    if (retiring.length > 0) {
      void Promise.all(loading).then(() => {
        if (this.retireBatches.get(layer) !== batch) return                        // a later call waits for them now
        for (const element of retiring) element.remove()
        for (const page of loadingPages) page.style.visibility = ''
        // told again now the pages they replaced are gone (a caret in a replaced page is put back in its replacement)
        this.tellFilled([...placed.filter(page => !loadingPages.includes(page)), ...loadingPages])
      })
    }
  }

  /** The host's scroller no longer shows `container`: its pages are taken out. */
  detachRow(container: HTMLElement): void {
    this.attached.delete(container)
    this.heldEmpty.delete(container)
    this.overscanToDraw?.delete(container)                     // a row no longer shown is not drawn by the overscan task
    if (this.drawnByEdit) this.rowsDetached = true
    const layer = container.firstElementChild as HTMLElement | null
    if (!layer?.classList.contains('paged-view-layer')) return
    for (const element of [...layer.children] as HTMLElement[]) {
      const key = element.dataset.pageKey
      if (key && this.mounted.get(key) === element) this.mounted.delete(key)
    }
    layer.replaceChildren()
  }

  /** The pages an edit's drawing put in the rows so far (null: no edit is drawing), and whether it emptied a row. */
  private drawnByEdit: HTMLElement[] | null = null
  private rowsDetached = false

  /** Tells the host of pages whose text is in (again, where what they replace went after they were filled). */
  private tellFilled(pages: HTMLElement[]): void {
    const began = performance.now()
    for (const page of pages) if (page.isConnected && !page.classList.contains('paged-page-loading') && !this.isDisposed) this.onPageFilled(page)
    if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings && performance.now() - began > 2)
      performance.measure(`paged host page hooks ${pages.length} pages`, { start: began, end: performance.now() })
  }

  /** The attachRow calls of each row's layer, by number: the last one takes the replaced pages out. */
  private readonly retireBatches = new WeakMap<HTMLElement, number>()

  private mountPage(key: string, entry: number, layer: HTMLElement): HTMLElement {
    let element: (HTMLElement & { filled?: Promise<void> }) | null = null
    // a page whose blocks are cached fills at once, before it is registered (element still null): wanted then too
    element = this.buildPage(entry, () => !this.isDisposed && (element === null || this.mounted.get(key) === element), () => {
      if (element && this.mounted.get(key) === element) { element.remove(); this.mounted.delete(key) }    // drawn again when the reader stops (viewportMoved)
    }, false, page => { page.dataset.pageKey = key; layer.appendChild(page) })
    this.mounted.set(key, element)
    element.filled?.catch(() => {})                                                 // logged where it failed; viewportMoved retries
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
    const page = { start: run.pages.startAt(pageIndex), geometry: run.pages.geometryAt(pageIndex), bodyHeight: run.pages.bodyHeightAt(pageIndex), lastLineGap: run.pages.lastLineGapAt(pageIndex), notes: run.pages.notesAt(pageIndex) }
    const geometry = this.sideGeometry(page.geometry, sectionIndex, number)
    const section = this.layout.sections[sectionIndex]!
    const element = this.document.createElement('div')
    element.className = 'paged-page paged-page-loading'
    Object.assign(element.style, { left: `${(this.stripWidth - geometry.pageWidth) / 2}px`, width: `${geometry.pageWidth}px`, height: `${geometry.pageHeight}px` })
    const body = this.document.createElement('div')
    body.className = 'paged-page-body'
    Object.assign(body.style, {
      left: `${geometry.bodyLeft}px`, top: `${geometry.bodyTop}px`, width: `${geometry.bodyWidth}px`, height: `${page.bodyHeight + page.lastLineGap}px`,
      // the next page's column sits far off the page (the page box hides it); vertically the body is cut where the page
      // ends, sideways content wider than the text (a wide table) runs into the margin as in Word
      columnWidth: `${geometry.bodyWidth}px`, columnGap: `${Math.ceil(geometry.pageWidth * 2)}px`,
    })
    element.style.setProperty('--paged-body-height', `${geometry.pageHeight / 2}px`)      // its header and footer (storyHeight)
    body.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)
    element.append(body)
    element.dataset.block = String(page.start.block)
    element.dataset.offset = String(page.start.offset)

    // the blocks from the page's start to the next page's start: nothing of the next page is drawn but the rest of a block cut there.
    // Two blocks more are read: a paragraph of inline blocks runs on. (A page inside a section of columns fills them, balanced only when
    // the section's end is on it: buildFlow)
    const next = pageIndex + 1 < run.pages.length ? run.pages.startAt(pageIndex + 1) : run.next
    const count = this.layout.blockCount
    const lastNeeded = next === null ? count : next.offset > 0 ? next.block + 1 : next.block
    const first = page.start.block
    const end = Math.min(count, Math.max(lastNeeded, first + 1) + 2)
    const fill = () => {
      if (!isWanted()) return
      const items = []
      // a thumbnail is drawn once and kept: no search marks (they change with the query)
      let drawnEnd = next === null ? end : Math.max(lastNeeded, first + 1)
      while (drawnEnd < end && isInlineBlock(this.cache.peek(drawnEnd)?.html ?? '')) drawnEnd++
      for (let i = first; i < drawnEnd; i++) items.push({ index: i, html: isThumbnail ? this.cache.peek(i)?.html ?? '' : this.markedHtml(i) })
      buildFlow(body, items, this.layout.sections, page.start, first > 0 ? this.cache.peek(first - 1)?.html : undefined, next,
        page.start.columns ?? this.measurer.columnsUnderHeader(page.start, this.cache.peek(first)?.html ?? '', this.layout.sections, page.geometry))
      if (page.notes.length > 0) element.appendChild(this.notesArea(page.notes, geometry, page.bodyHeight))
      this.numberFootnotesByPage(element, body, run, pageIndex, sectionIndex)
      this.addHeaderFooter(element, sectionIndex, number, isExact, this.layout.isSectionFirst(page.start), page.geometry)
      if (!isThumbnail) this.keepStories(element, sectionIndex, this.layout.isSectionFirst(page.start), page.geometry, false)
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
    this.pageBlocks.set(element, { from, end, notes: noteBlocks, next: next ?? blockStart(count) })
    if (!isThumbnail) this.shownBlocks(from, end)
    const ready = () => this.cache.has(from, end - from) && noteBlocks.every(block => this.cache.has(block, 1)) && (noteBlocks.length === 0 || this.layout.isSeparatorReady())
    const result = element as HTMLElement & { filled?: Promise<void> }
    if (ready()) { fill(); result.filled = Promise.resolve() }
    else {
      result.filled = Promise.all([this.cache.get(from, end - from), ...noteBlocks.map(block => this.cache.get(block, 1)), this.layout.headers.prepare(section), this.layout.prepareSeparator()]).then(fill, error => {
        onFailed()
        // a fetch the host superseded (its document replaced, a later edit's splice): tried again, not an error
        if (isSupersededFetchError(error)) return
        this.lastError = error
        console.error('PagedView: a page\'s blocks could not be read', { page: page.start, error })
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

  /** A blank page (an odd / even section start): paper only; put in `layer` when given. */
  private mountBlank(entry: number, layer?: HTMLElement): HTMLElement {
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
        this.addHeaderFooter(element, sectionIndex, number, isExact, false, geometry, number % 2 === 0)
        this.keepStories(element, sectionIndex, false, geometry, true)
        this.decorate(element)
        this.fillFields(element, number, isExact, sectionIndex)
        delete element.dataset.number          // the next attachRow refreshes the number if it changed while the header loaded
      }, error => console.error('PagedView: an empty page\'s header / footer could not be read', { page: start, error }))
    }
    layer?.appendChild(element)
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
  private addHeaderFooter(element: HTMLElement, sectionIndex: number, number: number, isExact: boolean, isFirst: boolean, paper: PageGeometry,
                          isEven = this.layout.headers.isEvenPage(this.layout.sections[sectionIndex]!, number, paper)): void {
    this.addPageBorder(element, this.layout.sections[sectionIndex]!, this.sideGeometry(paper, sectionIndex, number), isFirst)
    this.addStories(element, sectionIndex, number, isExact, isFirst, paper, isEven)
  }

  private addStories(element: HTMLElement, sectionIndex: number, number: number, isExact: boolean, isFirst: boolean, paper: PageGeometry, isEven: boolean): void {
    const section = this.layout.sections[sectionIndex]!
    const kind: PageKind = isFirst && section.hasTitlePage ? 'first' : isEven && section.hasEvenAndOddHeaders ? 'even' : 'default'
    const stories = this.layout.headers.stories(section, kind)
    const placement = this.layout.headers.placement(section)
    const geometry = this.sideGeometry(paper, sectionIndex, number)
    const body = element.querySelector<HTMLElement>(':scope > .paged-page-body')
    const make = (id: number, className: string, style: Partial<CSSStyleDeclaration>, top: () => number) => {
      const html = this.layout.headers.storyHtml(id)
      if (!html) return
      const story = this.document.createElement('div')
      story.className = `${className} paged-story word-document`
      story.dataset.story = String(id)
      Object.assign(story.style, { left: `${geometry.bodyLeft}px`, width: `${geometry.bodyWidth}px`, ...style })
      story.innerHTML = html
      placeStoryObjects(story, geometry, top(), number % 2 === 0)
      element.insertBefore(story, body)
    }
    make(stories.header, 'paged-page-header', { top: `${placement.headerTop}px` }, () => placement.headerTop)
    make(stories.footer, 'paged-page-footer', { bottom: `${placement.footerBottom}px` },
      () => geometry.pageHeight - placement.footerBottom - this.layout.headers.height(stories.footer, geometry.bodyWidth, geometry.pageHeight))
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
    area.style.setProperty('--paged-body-height', NOTE_SPACE_LIMIT)     // as measured (PagedMeasurer.noteHeight)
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
        clip.style.display = 'flow-root'                             // the note's margin stays inside: it moved the box up with the lines it hides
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
