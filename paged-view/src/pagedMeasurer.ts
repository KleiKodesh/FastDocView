import { shareLinesWithin } from './pagedRowLines'
import type { PagedSection } from './pagedDocumentSource'
import type { BlockHeight } from './pagedKeptHeights'
import type { PageGeometry } from './pagedGeometry'
import { sectionIndexAt } from './pagedGeometry'
import { alignColumns, PagedTableRows, type TableColumns } from './pagedTableRows'
import { shapeOf, type TableShape } from './pagedOwnRows'
import { runPast, textNodes, type TextRun } from './pagedText'
import { takeRowMarks } from './pagedCellFloats'
import { fitFloats, FLOATS, hangsOverFoot, hasFloatDrawing, MEDIA, OUT_OF_FLOW, removeFloatDrawing } from './pagedFloats'
import { BREAKING, buildFlow, endPagesInColumns, blockStart, compareStarts, textBeforeStart, goOnFrom, objectsBefore, isBreakOnly, innerWidth, markBreaksDone, misplacesRows, isPulledOnly, isTextOffset, lastFreeRow, movedRow, placeOffset, repeatHeader, rowKeeps, spanJoints, type DrawnBlock, type FlowItem, type PageOfRows, type PageStart, LETTER } from './pagedFlow'
import { SPLIT_ROW, ownRows, rowsOf, tablesOf, spanningCells, lowerCells, raiseCells, settleCutRow, type CutCell, type CutCells, type InnerCut } from './pagedCutRow'
import { hasMergesAcross, measureRowHeights, type RowHeights } from './pagedRowHeights'
import { stepsPerPixel, styleOf } from './pagedSteps'

/** The object paragraphs go round: its page's column in the pass, and its foot in the window's px. */
interface ObjectBeside { column: number; bottom: number }

/**
 * The room between two pages' columns, px. Half of it belongs to the column on each side (columnsLeft): 22 inches, Word's widest
 * paper and its largest indent, so whatever hangs out of its text to either side - a negative indent, a wide table, an object over
 * the margin - counts to its own page. At 48 px a line that hung 20 px to the left counted to the page before: the page was named
 * by the break before that line, which then broke it again, and the text was on no page. (Chromium's largest length, 2^25 px,
 * holds over 5,000 such columns of the widest paper; a pass aims at 6 pages.)
 */
const COLUMN_GAP = 2 * 22 * 96

/** How many blocks' row heights are kept (PagedMeasurer.withRowHeights): more tables with one merge inside another than a few pages hold. */
const MOST_ROW_HEIGHTS = 64


/** A note's lines, as a page may cut it (PagedMeasurer.noteLines). */
export interface NoteLine { end: number; isAlone: boolean }

/** A footnote reference laid out on a page: its block, which footnote of the block it is, and its line (px below the column top). */
export interface MeasuredNoteReference {
  block: number
  ordinal: number
  lineTop: number
  /** The bottom of the reference's line; in a row that may not be split, the row's. */
  lineBottom: number
  /** It stays where it is, its notes on this page or not (txtftn.cxx SwTextFormatter::NewFootnotePortion: IsInTab). */
  isInTable: boolean
  /** In a later column of its section: how low the section's columns reach on the page (px below its top). */
  columnsBottom?: number
}

export interface MeasuredPass {
  /** Page starts found, in order; the first is the pass's start. */
  starts: PageStart[]
  /** The block the first page starts at that this flow does not decide (kept boxes too near it): `starts` ends before it. Absent: all decided. */
  undecidedAt?: number
  /**
   * The pass's page begins with a table's header rows again and nothing of its row stands under them: the row does not fit there. That page as it is without them, to be laid out instead.
   * LibreOffice leaves the header rows out on the page of such a row (tabfrm.cxx SwTabFrame::Split: RowFitsUnderHeadline, bOmitHeadline); with them, page after page began with the same row.
   */
  withoutHeaderRows?: PageStart
  /** The first page (in `starts`) that ends before the line of a floating object that does not fit there (pagedFloats.ts). 0: it ends so in this flow; a later one: only in a flow that begins with it. */
  floatCut?: number
  /** It ends so at a table's row (keepRowsWhole). */
  isCutByRow: boolean
  /**
   * The first page (in `starts`, which ends with the next one) that ends between two rows tied by a cell over them, and how high it is down to the foot of the last row on it: the cell ends there too, not at the
   * page's foot (LibreOffice tabfrm.cxx SwTabFrame::Split: what is left of the cell goes on in the follow table). To be laid out at that height.
   */
  rowsEnd?: { page: number; height: number }
  /** Footnote references per column (page), in DOM order; columns without any are absent. */
  footnotes: Map<number, MeasuredNoteReference[]>
  /** All of the pass's blocks fitted: every start is a complete page. Otherwise the last start begins the next pass. */
  isComplete: boolean
  /** Empty pages after the last content of a complete pass (a forced break at its end). */
  trailingBlanks: number
  /** Milliseconds spent (layout + reading). */
  milliseconds: number
  /**
   * Content height laid out (px): every column before the last whole, the last one down to its content's bottom, and the
   * cut first block's part above the start (y0, laid out above the box).
   */
  laidOutHeight: number
  /** The same with the last column counted whole: every column holding content, and y0. */
  laidOutColumnsHeight: number
}

/** What PagedMeasurer.measured counts, by cause (indexes into it). */
export const MeasuredKind = { Pass: 0, Fixpoint: 1, LastLineGap: 2, SectionCut: 3, SplitProbe: 4, Note: 5, Count: 6 } as const
export type MeasuredKind = typeof MeasuredKind[keyof typeof MeasuredKind]

/**
 * A space past Word's limits in a footnote (WordParagraphFormatting.SpaceCss) takes no room, measured and drawn alike: one as high as the
 * page left the note no page it fits on, and its text was not shown at all (space-stories.docx, space-contextual.docx).
 */
export const NOTE_SPACE_LIMIT = '0px'

/** The piece of a table that is nothing but its outer border (px): half of a collapsed one. */
export const TABLE_EDGE = 1
/** A table higher than so many pages has only the rows near a drawn page laid out there (pagedOwnRows.ts), which are some three pages'. */
const LONG_TABLE_PAGES = 4
/** A page that ends at a row's foot is so much higher (px): the drawn page's rows stand a hair lower than measured now and then, and the row went on to the next page, which began after it. */
const FOOT_SLACK = 0.5

/**
 * The page measurer: a hidden box one page body high whose CSS columns are one page body wide, so each column is a page and
 * Chromium decides every break (orphans, widows, avoid, row splits). Blocks of a pass are added, laid out once, and the
 * page starts are read from their rects; a block cut by a page gets its text offset by binary search with one Range and
 * its y0 from the same line in a probe laid out whole. docs/paged-view/PAGED-VIEW-DESIGN.md §2.3.
 */
export class PagedMeasurer {
  private readonly box: HTMLElement
  private readonly probe: HTMLElement
  private readonly range: Range
  /**
   * Content height laid out so far (px), by MeasuredKind: the measuring passes (added by the layout, which knows why it measured)
   * and the measurer's own probes. Divided by the body heights of the pages kept, it is the layout's measurements per page.
   */
  readonly measured = new Float64Array(MeasuredKind.Count)
  /** The same with each pass's last column counted whole (a probe counts as in `measured`). */
  readonly measuredColumns = new Float64Array(MeasuredKind.Count)

  /** Lays out what the host draws itself inside rendered HTML (the app's tabs, equations, shapes): run on every flow, note and story. */
  constructor(host: HTMLElement, private readonly decorate: (root: HTMLElement) => void = () => {}) {
    const document = host.ownerDocument                     // the window the view is drawn in, never the global one
    this.range = document.createRange()
    this.box = document.createElement('div')
    this.box.className = 'paged-measure'
    this.box.setAttribute('aria-hidden', 'true')
    Object.assign(this.box.style, {
      position: 'fixed', left: '-100000px', top: '0', visibility: 'hidden', contain: 'strict', columnFill: 'auto',
      columnGap: `${COLUMN_GAP}px`, direction: 'ltr', overflow: 'visible',
    } satisfies Partial<CSSStyleDeclaration>)
    this.probe = document.createElement('div')
    this.probe.className = 'paged-measure-probe'
    this.probe.setAttribute('aria-hidden', 'true')
    Object.assign(this.probe.style, { position: 'fixed', left: '-100000px', top: '0', visibility: 'hidden', contain: 'layout style', direction: 'ltr' } satisfies Partial<CSSStyleDeclaration>)
    host.append(this.box, this.probe)
    document.fonts.addEventListener('loadingdone', this.fontsCame)
  }

  dispose(): void {
    this.box.remove(); this.probe.remove()
    this.box.ownerDocument.fonts.removeEventListener('loadingdone', this.fontsCame)
  }

  /** Fonts that came later draw every height anew. */
  private fontsLoaded = 0
  private readonly fontsCame = () => { this.fontsLoaded++ }
  /** The faces a text may show now: one is used from the moment it is loaded, `loadingdone` is told a task later. */
  private facesLoaded(): string {
    if (this.faces === undefined) {
      let loaded = 0
      this.box.ownerDocument.fonts.forEach(face => { if (face.status === 'loaded') loaded++ })
      this.faces = `${this.fontsLoaded}/${loaded}`
      queueMicrotask(() => { this.faces = undefined })
    }
    return this.faces
  }
  /** What facesLoaded found, for the script that runs now: a face's status changes in a task of its own, never while script runs. */
  private faces: string | undefined

  /** The browser's layout units in a CSS pixel here (pagedSteps.ts). */
  unitsPerPixel(): number {
    this.readZoom(this.box)
    return stepsPerPixel(this.box) * this.cssZoom
  }

  /** What a block's height depends on beside its own text and its neighbours: the page, its section's rules, the zoom, the fonts. */
  heightKey(geometry: PageGeometry, section: PagedSection): string {
    return `${geometry.bodyWidth}|${geometry.bodyHeight}|${section.columnCount}|${section.usesLargerParagraphSpacing}|${section.isRightToLeft}|${this.unitsPerPixel()}|${this.facesLoaded()}`
  }

  /** What the host's decoration of drawn text goes by beside the text (tab stops are set in pixels): its width, the zoom, the fonts. */
  decorationKey(width: number): string { return `${width}|${this.unitsPerPixel()}|${this.facesLoaded()}` }

  /**
   * The CSS zoom the measurer is drawn at (an ancestor's `zoom`, where a host sets one), read when a
   * measurement begins. Client rectangles include it and the lengths a layout is made of (page sizes, y0) do not, so every
   * rectangle is read through rectOf / rectsOf. A Chromium without currentCSSZoom gives rectangles without the zoom: 1.
   */
  private cssZoom = 1
  private readZoom(element: Element): void { this.cssZoom = (element as Element & { currentCSSZoom?: number }).currentCSSZoom || 1 }
  private unzoomed(rect: DOMRect): DOMRect {
    const zoom = this.cssZoom
    return zoom === 1 ? rect : new DOMRect(rect.left / zoom, rect.top / zoom, rect.width / zoom, rect.height / zoom)
  }
  private rectOf(target: Element | Range): DOMRect { return this.unzoomed(target.getBoundingClientRect()) }
  private rectsOf(target: Element | Range): Iterable<DOMRect> & ArrayLike<DOMRect> {
    const rects = target.getClientRects()
    return this.cssZoom === 1 ? rects : Array.from(rects, rect => this.unzoomed(rect))
  }

  /** Where the first page's part of the box begins: half a gap left of its column, so each column has as much room on both sides. */
  private columnsLeft(box: HTMLElement): number { return this.rectOf(box).left - COLUMN_GAP / 2 }
  /**
   * The page's column a piece stands in: by its middle, with half the gap on either side of the column its own (every reading
   * goes through here). A box that reaches over into the next column (a cell cut by the page) is the first one's: no more than half
   * the gap of it counts.
   */
  private columnAt(rect: DOMRect, boxLeft: number, pitch: number): number { return Math.floor((rect.left + Math.min(rect.width, COLUMN_GAP / 2) / 2 - boxLeft) / pitch) }
  /** How many columns of text a page of the block's section has, and which of them a place in the block stands in (0: the first). */
  private textColumns(block: HTMLElement, boxLeft: number, pitch: number): { count: number; of: (rect: DOMRect) => number } {
    const wrapper = block.parentElement!.closest<HTMLElement>('.paged-columns')
    if (!wrapper) return { count: 1, of: () => 0 }
    const count = Number(wrapper.style.columnCount), gap = parseFloat(wrapper.style.columnGap) || 0, pieces = [...this.rectsOf(wrapper)].filter(piece => piece.height > 0)
    return { count, of: rect => {
      const page = this.columnAt(rect, boxLeft, pitch), piece = pieces.find(one => this.columnAt(one, boxLeft, pitch) === page)
      if (!piece) return 0
      const width = (piece.width + gap) / count, across = Math.max(0, Math.min(count - 1, Math.floor((rect.left + Math.min(rect.width / 2, width / 4) - piece.left + gap / 2) / width)))
      return wrapper.dir === 'rtl' ? count - 1 - across : across
    } }
  }

  /** The pass the measuring box holds now (its flow, as laid out): measuring the same again would lay out the same. */
  private shown: MeasuredPass | null = null

  /** True when the box still holds `pass`'s layout (no measure since). */
  isShowing(pass: MeasuredPass): boolean { return this.shown === pass }

  /**
   * The block of the box laid out whole in the probe for splitStart, and its clone there: every page start the pass finds
   * inside that block reads the same laid-out clone (until the probe is used for something else or the box changes).
   */
  private probed: { block: HTMLElement; clone: HTMLElement; texts?: TextRun[]; rows?: HTMLTableRowElement[] } | null = null

  /** The first block of the box, when the next page may begin inside it and find it standing (measure `pages`). */
  private standing: DrawnBlock | null = null
  /** Whether the page that begins at `start`, inside its block, finds that block standing. */
  isStandingAt(start: PageStart): boolean { return start.y0 > 0 && this.standing?.index === start.block }

  /** The rows of the standing table laid out for a page; null: not made yet, or the table is laid out whole every time: its rows alone came out otherwise than in it, or cannot stand alone (`wholeTable`: its html). */
  private tableRows: PagedTableRows | null = null
  private wholeTable: string | null = null

  /** What splitStart reads of a block laid out in this pass, read once for all the pages that begin in it. */
  private split: SplitBlock | null = null

  /** Where the pass being measured begins. */
  private passStart: PageStart | null = null

  /** The paragraphs of the pass that go round an object, their own or one before them (pagedReach.ts), and where that ended up. */
  private readonly beside = new Map<HTMLElement, ObjectBeside>()

  /** The object of a paragraph before it stands on the page the paragraph begins on, whichever pass finds it there: its lines may end by that, and the pages it goes on to begin it again. */
  private beginsBeside(block: HTMLElement, boxLeft: number, pitch: number): boolean {
    const object = this.beside.get(block), first = object && !block.querySelector(FLOATS) ? [...this.rectsOf(block)].find(rect => rect.height > 0) : undefined
    return first !== undefined && Math.max(0, this.columnAt(first, boxLeft, pitch)) === object!.column
  }

  /** The row heights found last, by a block's html, with what they go by beside it. */
  private readonly rowHeights = new Map<string, { key: string; heights: RowHeights }>()
  /**
   * `item` with the heights of its tables' rows where the browser would give them others (pagedRowHeights.ts). Every flow of a page takes its blocks through here, the drawn one too, so that they all have the same.
   * `html`: the block's own, where the item's has search marks. Each block is laid out for it once.
   */
  withRowHeights<Item extends FlowItem>(item: Item, sections: PagedSection[], geometry: PageGeometry, html = item.html): Item {
    if (item.kept || !hasMergesAcross(html)) return item
    const at = sectionIndexAt(sections, item.index), width = innerWidth(sections[at]!, geometry.bodyWidth, at === sections.length - 1), key = this.decorationKey(width)
    let known = this.rowHeights.get(html)
    if (known?.key !== key) {
      const holder = this.box.ownerDocument.createElement('div')
      holder.style.width = `${width}px`
      buildFlow(holder, [{ index: item.index, html }], sections, blockStart(item.index))
      const block = holder.querySelector<HTMLElement>('.paged-block')!
      holder.replaceChildren(block)
      this.probe.append(holder)
      this.decorate(holder)
      known = { key, heights: measureRowHeights(block, this.cssZoom) }
      holder.remove()
    }
    this.rowHeights.delete(html)
    this.rowHeights.set(html, known)
    if (this.rowHeights.size > MOST_ROW_HEIGHTS) this.rowHeights.delete(this.rowHeights.keys().next().value!)
    return { ...item, rowHeights: known.heights }
  }

  /** The probe emptied: what it held is laid out no more. */
  private clearProbe(): void { this.probed = null; this.probe.textContent = '' }

  /**
   * Measures pages from `start` over `items` (consecutive blocks from start.block) at one page geometry. Some may stand as kept boxes: a page start is
   * taken only where the blocks from the one before it to two after it are laid out themselves (undecidedAt). `learn` is told each block's height. `pages`: no more are looked for
   * (pages of different heights, each of which begins a flow of its own); the block such a page begins in, a long table, stays as it stands and is only pulled up.
   */
  measure(geometry: PageGeometry, sections: PagedSection[], start: PageStart, items: readonly FlowItem[], isLastItemTheEnd: boolean,
          bodyHeight = geometry.bodyHeight, previousHtml?: string, learn?: (index: number, height: BlockHeight) => void, pages = Number.MAX_SAFE_INTEGER): MeasuredPass {
    for (this.splitRows.length = 0; ;) {
      const pass = this.measureOnce(geometry, sections, start, items, isLastItemTheEnd, bodyHeight, previousHtml, learn, pages)
      if (pass) return pass
    }
  }

  /** Null: it found a row to split (splitRows), to be laid out again with it. */
  private measureOnce(geometry: PageGeometry, sections: PagedSection[], start: PageStart, items: readonly FlowItem[], isLastItemTheEnd: boolean,
                      bodyHeight: number, previousHtml: string | undefined, learn: ((index: number, height: BlockHeight) => void) | undefined, pages: number): MeasuredPass | null {
    const began = performance.now()
    const box = this.box
    this.passStart = start
    this.readZoom(box)
    const { standing } = this, isShort = pages < Number.MAX_SAFE_INTEGER, isStanding = isShort && standing !== null && standing.index === start.block
    this.standing = null
    this.tableShapes.clear()
    if (!isStanding || this.probed?.block !== standing.element || !this.probed.clone.isConnected) {
      if (isStanding) this.tableRows?.makeWhole()
      this.tableRows = null
      this.clearProbe()
    }
    this.split = null
    box.style.width = `${geometry.bodyWidth}px`
    box.style.height = `${bodyHeight}px`
    box.style.columnWidth = `${geometry.bodyWidth}px`
    for (const part of [box, this.probe]) part.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)
    const drawn = buildFlow(box, items.map(item => this.withRowHeights(item, sections, geometry)), sections, start, previousHtml, isShort ? isStanding ? [standing] : [] : undefined, isShort ? this.decorationKey(geometry.bodyWidth) : '', isShort)
    if ((!isShort || drawn[0]?.index !== start.block) && (start.repeatsHeader || start.cut)) alignColumns(box.querySelector<HTMLElement>('.paged-block')!, () => this.cssZoom)
    if (isStanding && drawn[0] === standing) for (const part of [...box.children].slice(1)) this.decorate(part as HTMLElement)
    else { if (isStanding) this.clearProbe(); this.decorate(box) }
    if (isShort && drawn[0]?.index === start.block && (drawn[0].isPulledOnly ??= isPulledOnly(drawn[0].element, drawn[0].html))) {
      this.standing = drawn[0]
      // nothing in it goes by the page's height: with a value of its own the browser does not style it again for another height
      this.standing.element.style.setProperty('--paged-body-height', NOTE_SPACE_LIMIT)
    }
    if (isStanding) takeRowMarks(box)
    this.showRows(isStanding && this.standing === standing, isShort && drawn[0]?.index === start.block ? drawn[0].element : null, start, sections, geometry, (pages + 2) * bodyHeight)
    const { tableRows } = this
    if (start.cut) settleCutRow(box.querySelector<HTMLElement>('.paged-block')!, start.cut, this.rectOf(box).top * this.cssZoom, this.cssZoom, tableRows?.rows)
    for (const row of box.querySelectorAll(`.${SPLIT_ROW}`)) row.classList.remove(SPLIT_ROW)
    for (const { block, row } of this.splitRows) {
      const element = box.querySelector<HTMLElement>(`.paged-block[data-block="${block}"]`)
      if (element) (tableRows?.block === element ? tableRows.rows : ownRows(element))[row]?.classList.add(SPLIT_ROW)
    }
    return this.readPages(geometry, sections, start, isLastItemTheEnd, bodyHeight, learn, pages, began)
  }

  /** The first page of the flow the box shows (isShowing) and where the next one begins, with a body only `bodyHeight` high: nothing is built again, the browser lays the box out for its new height. */
  measureLower(geometry: PageGeometry, sections: PagedSection[], start: PageStart, isLastItemTheEnd: boolean, bodyHeight: number): MeasuredPass | null {
    const began = performance.now()
    this.split = null
    removeFloatDrawing(this.box)
    this.box.style.height = `${bodyHeight}px`
    return this.readPages(geometry, sections, start, isLastItemTheEnd, bodyHeight, undefined, 1, began)
  }

  /** The pages of the flow that stands in the box (measureOnce); null as there. */
  private readPages(geometry: PageGeometry, sections: PagedSection[], start: PageStart, isLastItemTheEnd: boolean, bodyHeight: number,
                    learn: ((index: number, height: BlockHeight) => void) | undefined, pages: number, began: number): MeasuredPass | null {
    const { box, tableRows } = this, known = this.splitRows.length
    endPagesInColumns(box)

    const boxLeft = this.columnsLeft(box)
    const boxTop = this.rectOf(box).top
    const pitch = geometry.bodyWidth + COLUMN_GAP
    const columnOf = (rect: DOMRect) => Math.max(0, this.columnAt(rect, boxLeft, pitch))
    const columns = { of: (rect: DOMRect) => columnOf(this.unzoomed(rect)), perPixel: this.cssZoom }
    const fit = fitFloats(box, bodyHeight, columns), cut = fit?.page ?? null
    this.beside.clear()
    let object: ObjectBeside | null = null
    for (const block of box.querySelectorAll<HTMLElement>('.paged-block.paged-beside')) {
      const own = [...block.querySelectorAll(FLOATS)].find(one => !one.closest('.paged-cut-hidden'))
      if (own) { const rect = this.rectOf(own); object = { column: columnOf(rect), bottom: rect.bottom } }
      if (object) this.beside.set(block, object)
    }

    // a page that repeats a table's header rows has a layout of its own (pagedLayout.ts ownLayoutAt): none after it is looked for in this one
    // nor after the one that ends in a table's row with an object: the page after it begins a pass of its own, and a long table has many (fitFloats)
    let limit = fit?.byRow ? Math.min(pages, Math.max(1, fit.page) + 1) : pages
    const starts: PageStart[] = [start]
    const startColumns = [0]                                       // the column of each: empty pages stand between (blanksBefore)
    let column = 1
    const flow = [...box.querySelectorAll<HTMLElement>('.paged-block, .paged-kept')]
    const isKept = (at: number) => flow[at]?.classList.contains('paged-kept') ?? false
    const blocks = flow.filter((_, at) => !isKept(at))
    const spans = flow.map(block => {
      let first = Number.MAX_SAFE_INTEGER, last = -1, height = 0, line = -1
      for (const rect of this.rectsOf(block)) {
        if (rect.width === 0 && rect.height === 0) continue
        const c = columnOf(rect)
        // half a table's border alone in a column (its first row did not fit under it, or its last one all but that): no page holds only that
        if (rect.height <= TABLE_EDGE && this.rectsOf(block).length > 1 && block.querySelector(':scope > table')) { height += rect.height; line = c; continue }
        if (c < first) first = c
        if (c > last) last = c
        height += rect.height
      }
      // (beside an object its space after is its own margin, outside its rectangle)
      if (last >= 0 && this.beside.has(block)) height += parseFloat(getComputedStyle(block).marginBottom) || 0
      if (tableRows?.block === block) height += tableRows.leftOutAbove + tableRows.leftOutBelow
      return { first, last, height, line }
    })
    if (learn) this.learnHeights(geometry, sections, start, flow, spans, learn)
    let undecidedAt: number | undefined, movedFrom = Infinity
    let handedOn: HTMLTableRowElement | null = null, rowsEnd: MeasuredPass['rowsEnd']
    /** What stands before block `at` on the page of `column` (movedRow): text, and whether some of it does not keep with the block. */
    const before = (at: number, column: number): BeforeTable => {
      let from = at
      while (from > 0 && spans[from - 1]!.last === column && flow[from - 1]!.classList.contains('paged-keep-next')) from--
      return { isAfterText: at > 0 && spans[at - 1]!.last === column, mayMove: from > 0 && spans[from - 1]!.last === column }
    }
    // what stands behind the document's last text with nothing in it (Word's closing section mark): under an object higher than its page it was a page of its own, empty
    let shown = flow.length
    while (isLastItemTheEnd && shown > 1 && !flow[shown - 1]!.hasChildNodes() && !isKept(shown - 1) && !flow[shown - 1]!.matches('.paged-new-page, .paged-break-before')
      && !sections.some((section, i) => i > 0 && section.firstBlockIndex === Number(flow[shown - 1]!.dataset.block))) shown--
    for (const [at, block] of flow.entries()) {
      if (starts.length > limit) break
      if (at >= shown) break
      const { first, last } = spans[at]!
      if (last < 0) continue                                     // an empty block: it goes with whatever page holds it
      // a paragraph holding only a page or column break starts no page itself: the columns it leaves empty are blank pages,
      // counted on the next block that has content (blanksBefore)
      const index = Number(block.dataset.block)
      if (last >= column && (isKept(at) || isKept(at - 1) || isKept(at + 1) || isKept(at + 2))) { undecidedAt = index; break }
      // ...unless it starts a section or breaks before itself: that page start carries the section's restart and parity
      const breakOnly = isBreakOnly(block)
      // ...nor where its break moves on to the next column of the page: the page begins with it, its first column empty
      const breaksColumn = breakOnly && block.parentElement?.classList.contains('paged-columns') === true && block.querySelector('.column-break') !== null
      if (breakOnly && !breaksColumn && !sections.some((section, i) => i > 0 && section.firstBlockIndex === index)
          && !block.classList.contains('paged-break-before')) continue
      if (first >= column) {
        // columns left empty (two forced breaks in a row) are empty pages, as Word prints them
        let page: PageStart = blockStart(index)
        if (first > column) page.blanksBefore = first - column
        // a table's last row that keeps goes with the text after it (not over a break, nor out of its section)
        else if (!breakOnly && at > 0 && spans[at - 1]!.last === column - 1 && !block.matches('.paged-new-page, .paged-break-before') && !block.firstElementChild?.hasAttribute('data-page-break-before')
          && !sections.some((section, i) => i > 0 && section.firstBlockIndex === index) && lastRowKeeps(flow[at - 1]!)) {
          const table = Number(flow[at - 1]!.dataset.block)
          const rowStart = this.splitStart(flow[at - 1]!, table, column, pitch, boxLeft, boxTop, sections, geometry, bodyHeight, table === start.block ? start.y0 : 0, before(at - 1, column - 1), true)
          if (this.handedOn) { page = rowStart; handedOn = this.handedOn; limit = starts.length }
        }
        starts.push(page)
        startColumns.push(first)
        column = first + 1
      }
      // a kept break-only block starts its first page only; the pages after its break start at the next block with content
      if (breakOnly) { column = Math.max(column, first + 1); continue }
      // (the last row goes on with its half border: a page that begins in the table would put it there too. One alone on its page stays)
      const isLineOver = spans[at]!.line > last && !block.closest('.paged-columns')
      while ((column <= last || (isLineOver && column === last + 1)) && starts.length <= limit) {
        const next = inOrder(block, starts.at(-1)!, this.splitStart(block, index, column, pitch, boxLeft, boxTop, sections, geometry, bodyHeight, index === start.block ? start.y0 : 0, before(at, column - 1)))
        if (column > last && !this.handedOn) break
        if (this.splitRows.length > known) return null
        starts.push(next)
        if (this.handedOn) { handedOn = this.handedOn; limit = starts.length - 1 }
        if (this.rowsFoot !== null) { rowsEnd = { page: starts.length - 2, height: Math.min(bodyHeight, this.rowsFoot + FOOT_SLACK) }; limit = starts.length - 1 }
        startColumns.push(column++)
        // only a table's header rows would stay at the page's foot: the table goes to the next page, with what keeps with it before it (LibreOffice SwTabFrame::Split gives up at the first row that is
        // none of them, and MakeAll moves the table). Where the page begins with the table they stay alone.
        if (this.isFirstRow && first === column - 2) {
          let from = at
          while (from > 0 && spans[from - 1]!.last === first && flow[from - 1]!.classList.contains('paged-keep-next')) from--
          const holdsMore = flow.slice(0, from).some((_, i) => spans[i]!.last === first)
          // (nothing but its title before it: that stays alone)
          const isTitled = !holdsMore && at > 0 && spans[at - 1]!.last === first
          if (holdsMore || isTitled) { starts[starts.length - 1] = blockStart(movedFrom = Number(flow[holdsMore ? from : at]!.dataset.block)); limit = starts.length - 1 }
        }
        // (in columns the browser itself keeps rows together, and not the same rows where the table began above as where the page begins in it: measured as it is drawn)
        if (starts.at(-1)!.repeatsHeader || block.closest('.paged-columns') && block.querySelector(':scope > table [data-keep-next]')) limit = starts.length - 1
      }
    }
    // footnote references, per page of `starts` (by its place in the list: after an empty page it is not its column), with their line
    const footnotes = new Map<number, MeasuredNoteReference[]>()
    for (const block of blocks) {
      const references = block.querySelectorAll<HTMLElement>('.note-reference[data-note-kind="footnote"]:not(.paged-repeated-header *)')
      references.forEach((reference, ordinal) => {
        const rect = this.rectOf(reference)
        if (rect.width === 0 && rect.height === 0) return
        const c = columnOf(rect)
        if (Number(block.dataset.block) >= movedFrom) return
        if ((undecidedAt !== undefined || starts.length > limit) && c >= column) return
        // (the rows handed on to the page found last)
        if (handedOn && c >= startColumns.at(-1)! - 1 && (handedOn.contains(reference) || handedOn.compareDocumentPosition(reference) & Node.DOCUMENT_POSITION_FOLLOWING)) return
        const page = startColumns.filter(column => column <= c).length - 1
        const list = footnotes.get(page) ?? []
        // (in a row that may not be split its line ends where the row does: txtftn.cxx lcl_GetFootnoteLower)
        const row = this.rectOf(reference.closest('tr[data-cant-split]') ?? reference)
        const line = this.lineBox(reference, rect)
        const lineBottom = Math.max(line.bottom, columnOf(row) === columnOf(rect) && row.bottom - boxTop <= bodyHeight + 1 ? row.bottom : 0) - boxTop
        // a line above the page's top: the part of a cut block shown on the page before (its notes were placed or carried there)
        // (nor a reference that itself stands above it: its line's bottom is read from the next line's text, which stands lower
        // than that line's top beside a picture)
        if (c === 0 && start.y0 > 0 && (lineBottom <= 1 || rect.bottom - boxTop <= 1)) return
        const columns = reference.closest<HTMLElement>('.paged-columns'), columnsHere = columns && [...this.rectsOf(columns)].find(part => columnOf(part) === c)
        list.push({ block: Number(block.dataset.block), ordinal: tableRows?.block === block ? tableRows.noteOrdinal(reference) : ordinal, lineTop: line.top - boxTop, lineBottom, isInTable: reference.closest('td, th') !== null,
          ...(columnsHere && this.textColumns(block, boxLeft, pitch).of(rect) > 0 ? { columnsBottom: Math.min(bodyHeight, columnsHere.bottom - boxTop) } : {}) })
        footnotes.set(page, list)
      })
    }
    // a forced break after the last content (a page break before a new-page section, or at the document's end) leaves empty
    // columns behind it: they are empty pages too
    // (the column of the last break, not the box's scroll width: a wide table or picture runs past its column's edge)
    let lastBreakColumn = -1
    for (const mark of box.querySelectorAll<HTMLElement>(BREAKING)) {
      if (mark.closest('td, th')) continue
      const rect = this.rectOf(mark)
      lastBreakColumn = Math.max(lastBreakColumn, columnOf(rect))
    }
    const isComplete = isLastItemTheEnd && undecidedAt === undefined && starts.length <= limit
    const trailingBlanks = isComplete ? Math.max(0, lastBreakColumn + 1 - column) : 0
    // the last column's content: down to the lowest bottom of a block's piece in it (a pass to the end keeps it: whole)
    let lastColumnUsed = isComplete ? bodyHeight : 0
    if (!isComplete) for (const block of flow) for (const rect of this.rectsOf(block))
      if ((rect.width > 0 || rect.height > 0) && columnOf(rect) === column - 1) lastColumnUsed = Math.max(lastColumnUsed, Math.min(bodyHeight, rect.bottom - boxTop))
    // (a page that hands a row on ends there: the row went with the text after the table, and that text's object is on the next page too)
    const isEndedByRow = handedOn !== null && cut === startColumns.at(-2)
    const floatCut = cut !== null && !isEndedByRow && cut < column && startColumns.includes(cut) ? startColumns.indexOf(cut) : undefined
    // (header rows that go over the page's foot too: Chromium 131 tells the row the page goes on in beside them)
    const second = starts[1], isOverFoot = (header: Element) => [...this.rectsOf(header)].some(rect => rect.height > TABLE_EDGE && columnOf(rect) > 0)
    // (in a section of columns, header rows higher than a column: they went on in the next one of the same page, and the rows after them were drawn over them and cut off. LibreOffice repeats none that do not fit,
    // tabfrm.cxx SwTabFrame::Split SetRowsToRepeat(0). A difference: it does so only out of sections, where it counts on the section to grow (tdf#150149); a page's columns do not)
    const isOverColumn = start.repeatsHeader === true && flow[0]!.closest('.paged-columns') !== null && this.isHeaderOverColumn(flow[0]!, bodyHeight)
    const isStuck = isOverColumn || (start.repeatsHeader === true && second !== undefined && (compareStarts(second, start) <= 0 || [...flow[0]!.querySelectorAll('.paged-repeated-header')].some(isOverFoot)))
    const place = isStuck && (isOverColumn || start.y0 <= 0) ? this.rowPlaceAt(start, flow[0]!, sections, geometry) : null
    const withoutHeaderRows = isStuck ? { ...start, y0: start.y0 > 0 ? start.y0 : place!.top } : undefined
    if (withoutHeaderRows) {
      delete withoutHeaderRows.repeatsHeader
      // (the rows above the page's own are not drawn in columns: pagedFlow.ts holdRowsAbove, which goes by the cut)
      if (isOverColumn && !withoutHeaderRows.cut && place!.row >= 0) withoutHeaderRows.cut = { row: place!.row, into: withoutHeaderRows.y0 - place!.top, cells: [] }
    }
    const pass: MeasuredPass = { starts, withoutHeaderRows, floatCut, isCutByRow: floatCut !== undefined && fit!.byRow, rowsEnd, footnotes, isComplete, undecidedAt, trailingBlanks, milliseconds: performance.now() - began,
      laidOutHeight: Math.max(0, column - 1) * bodyHeight + lastColumnUsed + start.y0, laidOutColumnsHeight: column * bodyHeight + start.y0 }
    this.shown = pass
    this.split = null
    return pass
  }

  /**
   * Tells `learn` the height of every block laid out. Exact where the block stands whole on one page with the next one below it: at a page's foot
   * Chromium cuts its space after off, and a block cut by a page, one with a break, several columns, or a picture still to come has no one height.
   */
  private learnHeights(geometry: PageGeometry, sections: PagedSection[], start: PageStart, flow: HTMLElement[], spans: { first: number; last: number; height: number }[],
                       learn: (index: number, height: BlockHeight) => void): void {
    const perPixel = this.unitsPerPixel()
    let section: PagedSection | null = null, key = ''
    for (const [at, block] of flow.entries()) {
      const { first, last, height } = spans[at]!
      if (last < 0 || block.classList.contains('paged-kept') || hasFloatDrawing(block)) continue
      const index = Number(block.dataset.block), own = sections[sectionIndexAt(sections, index)]!, root = block.firstElementChild as HTMLElement | null
      if (own !== section) { section = own; key = this.heightKey(geometry, own) }
      // (pulled up by y0, a cut block is as high as whole; side by side with others in columns it takes its part of the page)
      const isCut = index === start.block && (start.offset > 0 || start.y0 > 0)
      const exact = height * perPixel / Math.max(1, own.columnCount), units = Math.round(exact)
      const turnsPage = block.matches('.paged-new-page, .paged-break-before') || root?.hasAttribute('data-page-break-before') === true || block.querySelector(BREAKING) !== null
      // beside an object, or with its own reaching past it: as high as it is only there (half a pixel more: it is laid out itself then)
      const object = this.beside.get(block), isBeside = object !== undefined && object.column === last && object.bottom > (block.querySelector(FLOATS) ? this.rectOf(block).bottom : this.rectOf(block).top) - 0.5
      const isExact = !isCut && !isBeside && first === last && spans[at + 1]?.first === last && Math.abs(exact - units) < 0.05
        && own.columnCount <= 1 && !turnsPage && !block.classList.contains('paged-inline') && !root?.getAttribute('style')?.includes('calc(')
        && !block.querySelector('.page-break, .column-break, .note-reference[data-note-kind="footnote"]')
        && [...block.querySelectorAll('img')].every(image => image.complete)
      learn(index, { key, units, isExact, isBeside, turnsPage, keepsNext: block.classList.contains('paged-keep-next') || block.querySelector('[data-keep-next]') !== null })
    }
  }

  /**
   * After a measure: the line gap of the next page's first line - its line's height less its text's height - when the line is
   * followed by another line of the same block (else 0). Word puts a multiple-spaced line's gap after the line, so a page's
   * last line needs only its text height (LibreOffice sw/source/core/text/itrform2.cxx ~2490 "Like Microsoft Word, apply the
   * line spacing gap after the line"); CSS splits it above and below the text and needs the whole line.
   */
  nextPageFirstLineGap(geometry: PageGeometry, next: PageStart): number {
    const box = this.box
    const block = box.querySelector<HTMLElement>(`.paged-block[data-block="${next.block}"]`)
    if (!block) return 0
    this.readZoom(box)
    const boxLeft = this.columnsLeft(box)
    const pitch = geometry.bodyWidth + COLUMN_GAP
    const inNext = (r: DOMRect) => this.columnAt(r, boxLeft, pitch) === 1
    const document = box.ownerDocument
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
    const range = document.createRange()
    let first: DOMRect | null = null
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const text = node.textContent ?? ''
      for (let i = 0; i < text.length; i++) {
        if (text[i] === ' ' || text[i] === '\u00a0') continue
        range.setStart(node, i); range.setEnd(node, i + 1)
        const r = this.rectOf(range)
        if (r.height === 0 || !inNext(r)) { if (first) return 0; continue }
        if (!first) { first = r; continue }
        if (r.top < first.bottom - 1) continue                         // the first line still
        return Math.max(0, r.top - first.top - first.height)
      }
    }
    return 0
  }

  /**
   * After a measure: the bottoms of the boxes of the page's first `count` lines, px below the column top (a line's letters with their line height, and the pictures in it). Lines the column is too low
   * for stand in the next ones: read there, one under the other. Empty: no text and no picture is left.
   */
  firstLineBottoms(geometry: PageGeometry, count: number): number[] {
    const box = this.box
    this.readZoom(box)
    const top = this.rectOf(box).top, boxLeft = this.columnsLeft(box), pitch = geometry.bodyWidth + COLUMN_GAP
    const walker = box.ownerDocument.createTreeWalker(box, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT), range = box.ownerDocument.createRange()
    const bottoms: number[] = []
    let letters = 0, column = 0, above = 0
    /** Whether the lines asked for are over. */
    const isPast = (rect: DOMRect, height: number): boolean => {
      if (rect.height === 0 || rect.bottom <= top + 1) return false                       // (above the page: the part of its first block the page before shows)
      const at = this.columnAt(rect, boxLeft, pitch), below = rect.bottom - top
      const isNext = bottoms.length === 0 || at > column || rect.top - top >= letters - 1
      if (isNext && bottoms.length === count) return true
      if (at > column) above = bottoms.at(-1) ?? 0
      if (isNext) { bottoms.push(0); column = at }
      letters = isNext ? below : Math.max(letters, below)
      bottoms.push(Math.ceil(Math.max(bottoms.pop()!, above + below, above + (rect.top + rect.bottom) / 2 - top + height / 2)))
      return false
    }
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (node.nodeType === Node.ELEMENT_NODE) {
        if ((node as Element).matches('img, svg') && isPast(this.rectOf(node as Element), 0)) return bottoms
        continue
      }
      const text = node.textContent ?? '', height = text.trim() === '' ? 0 : parseFloat(getComputedStyle(node.parentElement!).lineHeight) || 0
      for (let i = 0; i < text.length; i++) {
        if (/\s/.test(text[i]!)) continue
        range.setStart(node, i); range.setEnd(node, i + 1)
        if (isPast(this.rectOf(range), height)) return bottoms
      }
    }
    return bottoms
  }

  /** After a measure: the highest line higher than the page (`height`) in a column of the page's text after its first (0: none), px: it begins its column there and goes to no further page. */
  highLineOfLaterColumns(geometry: PageGeometry, height: number): number {
    const box = this.box, boxLeft = this.columnsLeft(box), pitch = geometry.bodyWidth + COLUMN_GAP
    let highest = 0
    for (const wrapper of box.querySelectorAll<HTMLElement>('.paged-columns')) for (const block of wrapper.children) {
      if (!(block instanceof block.ownerDocument.defaultView!.HTMLElement) || ![...this.rectsOf(block)].some(rect => rect.height > 0 && this.columnAt(rect, boxLeft, pitch) === 0)) continue
      const columns = this.textColumns(block, boxLeft, pitch), isLater = (rect: DOMRect | undefined) => rect !== undefined && rect.height > 0 && this.columnAt(rect, boxLeft, pitch) === 0 && columns.of(rect) > 0
      for (const picture of block.querySelectorAll('img, svg, canvas')) {
        if (picture.closest(OUT_OF_FLOW) || picture.parentElement!.closest('svg')) continue
        const pieces = [...this.rectsOf(picture)], whole = pieces.reduce((sum, piece) => sum + piece.height, 0)
        if (whole > Math.max(highest, height + 0.5) && isLater(pieces[0])) highest = whole
      }
      for (const { node } of textNodes(block)) {
        const line = parseFloat(getComputedStyle(node.parentElement!).lineHeight) || 0
        if (line <= Math.max(highest, height + 0.5) || node.data.trim() === '') continue
        const range = node.ownerDocument.createRange()
        range.selectNodeContents(node)
        if ([...this.rectsOf(range)].some(isLater)) highest = line
      }
    }
    return Math.ceil(highest)
  }

  /**
   * After a measure: the bottom of the text of the first column's last line, px below the column top - its last character's
   * top plus that character's box (the font's single line: ascent + descent), not the line box, whose multiple-spacing gap
   * Word puts after the line (nextPageFirstLineGap). Null when the column's last block-level content holds no text.
   */
  firstColumnLastTextBottom(geometry: PageGeometry): number | null {
    const box = this.box
    this.readZoom(box)
    const boxRect = this.rectOf(box)
    const pitch = geometry.bodyWidth + COLUMN_GAP
    const boxLeft = this.columnsLeft(box)
    const inFirst = (r: DOMRect) => this.columnAt(r, boxLeft, pitch) <= 0
    const document = box.ownerDocument
    const range = document.createRange()
    const blocks = [...box.querySelectorAll<HTMLElement>('.paged-block')]
    for (let b = blocks.length - 1; b >= 0; b--) {
      const block = blocks[b]!
      if (![...this.rectsOf(block)].some(inFirst)) continue
      // the last block in the column: its characters there, the last line's (the lowest top's row) lowest box bottom
      const boxes: DOMRect[] = []
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const text = node.textContent ?? ''
        for (let i = 0; i < text.length; i++) {
          if (/\s/.test(text[i]!)) continue
          range.setStart(node, i); range.setEnd(node, i + 1)
          const r = this.rectOf(range)
          if (r.height > 0 && inFirst(r)) boxes.push(r)
        }
      }
      if (boxes.length === 0) return null                           // no text ends the column (a picture, an empty row)
      const lastTop = Math.max(...boxes.map(r => r.top))
      const row = boxes.filter(r => r.bottom > lastTop + 1)        // boxes reaching into the last line's row
      return Math.max(...row.map(r => r.bottom)) - boxRect.top
    }
    return null
  }

  /**
   * The row of a reference: the reference, the run holding it (the paragraph itself is no run: its box is all its lines) and the
   * character beside it - the one before it (a mark holds to its word), at the paragraph's start the one after it. `middle`: a
   * character of the paragraph after the reference whose top is below it is on another line. A raised run stands so high that the
   * line's other text begins below its middle: it was taken for the next line, and the reference of a page's first line, ended
   * above the page, left its note on no page (hon-yosef.doc page 71).
   */
  private rowOf(block: HTMLElement, element: HTMLElement, rect: DOMRect): { top: number; bottom: number; middle: number } {
    let top = rect.top, bottom = rect.bottom
    const run = element.parentElement
    // (a box of the run in the same column: a run cut by a page has a box in each column)
    for (const box of run && run !== block ? this.rectsOf(run) : [])
      if (box.bottom >= rect.bottom - 1 && box.top <= rect.bottom && box.left <= rect.right && box.right >= rect.left) { top = Math.min(top, box.top); bottom = Math.max(bottom, box.bottom); break }
    const beside = this.besideReference(block, element)
    const apart = beside ? Math.max(beside.left - rect.right, rect.left - beside.right) : 0                  // (the end of the line before)
    if (!beside || beside.height === 0 || apart > Math.max(beside.height, rect.height) || beside.top >= bottom - 1 || beside.bottom <= top + 1) return { top, bottom, middle: (top + bottom) / 2 }
    return { top: Math.min(top, beside.top), bottom: Math.max(bottom, beside.bottom), middle: (beside.top + beside.bottom) / 2 }
  }

  /**
   * The box of the line holding a reference. Its letters stand in its middle, with half of what an exact or multiple line has more than they need on each side: its bottom is halfway between them and the
   * next line's (a character below the reference in its block), after a paragraph's last line the bottom of the paragraph's fragment there, less its bottom padding and border; its top is as far above.
   */
  private lineBox(element: HTMLElement, rect: DOMRect): { top: number; bottom: number } {
    const block = element.closest('p, li, td, th, div') as HTMLElement | null
    if (!block) return rect
    const { top: rowTop, bottom: rowBottom, middle } = this.rowOf(block, element, rect)
    const boxTo = (bottom: number) => ({ top: 2 * middle - bottom, bottom })
    // the block's fragment in the reference's column: a character outside it is in the next column
    const fragment = [...this.rectsOf(block)].find(f => f.left <= rect.right && f.right >= rect.left && f.top <= rect.top + 1 && f.bottom >= rect.bottom - 1)
    const document = element.ownerDocument
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
    walker.currentNode = element
    const range = document.createRange()
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const text = node.textContent ?? ''
      for (let i = 0; i < text.length; i++) {
        range.setStart(node, i); range.setEnd(node, i + 1)
        const r = this.rectOf(range)
        if (r.height === 0) continue
        if (r.top < rowTop - 1 || (fragment && (r.left > fragment.right || r.right < fragment.left))) {
          // (it goes on in the next column: its fragment here may reach the column's end, past lines that widow control moved on)
          const height = parseFloat(getComputedStyle(block).lineHeight)
          return boxTo(Math.min(this.fragmentBottom(block, rect), Math.max(rowBottom, Number.isFinite(height) ? middle + height / 2 : 0)))
        }
        if (r.top <= middle) continue                                   // the reference's own row
        return boxTo((rowBottom + r.top) / 2)
      }
    }
    return boxTo(this.fragmentBottom(block, rect))
  }

  /** The box of the character before a reference in its paragraph, or of the one after it when none is before; none over a break, which begins another line. */
  private besideReference(block: HTMLElement, element: HTMLElement): DOMRect | null {
    const document = element.ownerDocument
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
    const range = document.createRange()
    const boxOf = (node: Node, at: number) => { range.setStart(node, at); range.setEnd(node, at + 1); return this.rectOf(range) }
    // only what lies between the two is walked
    let breaks = false
    const isText = (node: Node) => {
      if (node.nodeType === Node.TEXT_NODE) return (node as Text).data !== '' && !element.contains(node)
      if ((node as Element).matches(`br, ${BREAKING}`)) breaks = true
      return false
    }
    walker.currentNode = element
    let node = walker.previousNode()
    while (node && !isText(node)) node = walker.previousNode()
    if (node) return breaks ? null : boxOf(node, (node as Text).data.length - 1)
    breaks = false
    walker.currentNode = element
    do node = walker.nextNode(); while (node && !isText(node))
    return node && !breaks ? boxOf(node, 0) : null
  }

  /** The bottom of `block`'s fragment (column) holding `rect`, less its bottom padding and border. */
  private fragmentBottom(block: HTMLElement, rect: DOMRect): number {
    const style = getComputedStyle(block)
    for (const fragment of this.rectsOf(block))
      if (fragment.top <= rect.top + 1 && fragment.bottom >= rect.bottom - 1 && fragment.left <= rect.right && fragment.right >= rect.left)
        return fragment.bottom - parseFloat(style.paddingBottom) - parseFloat(style.borderBottomWidth)
    return rect.bottom
  }

  /**
   * Where a note may be cut: per line its end from the note's top, and whether it would stand alone there (its paragraph's first line, more of it after it, widow control on).
   * LibreOffice: a note's paragraphs are text frames like the text's own, cut only between lines (widorp.cxx SwTextFrameBreak::IsInside), the orphan rule kept (WidowsAndOrphans::
   * WidowsAndOrphans; its widow rule is off for the paragraph a note goes on with on the next page). As Word: its PDF of test-data/paged-real/hon-yosef.doc page 4
   * leaves note 13, a paragraph of two lines, out whole with room for one; test-data/paged-notes/*-v1.docx (paragraphs of one line) cut a note anywhere.
   */
  noteLines(html: string, width: number): NoteLine[] {
    this.probed = null
    this.probe.style.setProperty('--paged-body-height', NOTE_SPACE_LIMIT)
    this.readZoom(this.probe)
    this.probe.style.width = `${width}px`
    const note = this.probe.ownerDocument.createElement('div')
    note.className = 'paged-note word-document'
    note.innerHTML = html
    this.probe.replaceChildren(note)
    this.decorate(note)
    const { top, height } = this.rectOf(note)
    const rows: { top: number; bottom: number; paragraph: Element | null }[] = []
    const add = (rect: DOMRect, element: Element | null) => {
      if (rect.height === 0) return
      // one line: the middle of one box is inside the other (a raised note mark, a picture beside its text; lines set tighter than their letters overlap, but not that far)
      const middle = (rect.top + rect.bottom) / 2
      const row = rows.find(r => (middle > r.top && middle < r.bottom) || ((r.top + r.bottom) / 2 > rect.top && (r.top + r.bottom) / 2 < rect.bottom))
      if (!row) rows.push({ top: rect.top, bottom: rect.bottom, paragraph: element?.closest('p, h1, h2, h3, h4, h5, h6') ?? null })
      else { row.top = Math.min(row.top, rect.top); row.bottom = Math.max(row.bottom, rect.bottom) }
    }
    const range = this.probe.ownerDocument.createRange()
    const walker = this.probe.ownerDocument.createTreeWalker(note, NodeFilter.SHOW_TEXT)
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!node.textContent?.trim()) continue
      range.selectNodeContents(node)
      for (const rect of this.rectsOf(range)) add(rect, node.parentElement)
    }
    for (const picture of note.querySelectorAll('img, svg')) add(this.rectOf(picture), picture)
    rows.sort((a, b) => a.top - b.top)
    this.measured[MeasuredKind.Note]! += height
    this.measuredColumns[MeasuredKind.Note]! += height
    const lines = rows.map((row, i) => {
      const next = rows[i + 1]
      // (the line's box, as in lineBox)
      const end = next && next.paragraph === row.paragraph ? (row.bottom + next.top) / 2 : row.paragraph ? this.fragmentBottom(row.paragraph as HTMLElement, this.rectOf(row.paragraph)) : row.bottom
      return { end: end - top,
        isAlone: next !== undefined && row.paragraph !== null && row.paragraph === next.paragraph && rows[i - 1]?.paragraph !== row.paragraph && row.paragraph.closest('[data-widow-control="0"]') === null }
    })
    this.probe.textContent = ''
    return lines
  }

  /** The height of a header / footer story laid out at `width`: objects its text runs through take no room (.paged-story). */
  storyHeight(html: string, width: number, pageHeight: number): number {
    const height = this.noteHeight(html, width, 'paged-note paged-story word-document', `${pageHeight / 2}px`)
    // a space past Word's limits (WordParagraphFormatting.SpaceCss): the story is half the page high at most, Word starts the body half a
    // page below the header's distance then (space-stories.docx: 432 pt = 36 + 396)
    return html.includes('--paged-body-height') ? Math.min(height, pageHeight / 2) : height
  }

  /** The height of a note body laid out at `width` (margins included). */
  noteHeight(html: string, width: number, className = 'paged-note word-document', spaceLimit = NOTE_SPACE_LIMIT): number {
    this.probed = null
    this.probe.style.setProperty('--paged-body-height', spaceLimit)
    this.readZoom(this.probe)
    this.probe.style.width = `${width}px`
    const note = this.probe.ownerDocument.createElement('div')
    note.className = className
    note.innerHTML = html
    shareLinesWithin(note)
    this.probe.replaceChildren(note)
    this.decorate(note)
    const height = this.rectOf(note).height
    this.measured[MeasuredKind.Note]! += height
    this.measuredColumns[MeasuredKind.Note]! += height
    this.probe.textContent = ''
    return height
  }

  /** The page that ends before `column`, for movedRow. */
  private pageOfRows(block: HTMLElement, split: SplitBlock, column: number, boxLeft: number, boxTop: number, pitch: number, before: BeforeTable): PageOfRows {
    const { rows } = split, near = this.tableRows?.block === block ? this.tableRows : null, rest = block.querySelector('.paged-cut-rest')
    const top = rest && column === 1 ? this.rectsOf(rest)[0]?.top ?? boxTop : boxTop       // (its first piece)
    const isHere = (rect: DOMRect | null) => rect !== null && rect.height > 0 && this.columnAt(rect, boxLeft, pitch) === column - 1 && (column > 1 || rect.bottom > top + 0.5)
    const holds = (at: number) => [...this.rectsOf(rows[at]!)].some(isHere)
    let headers = 0
    while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
    // (asked only where its row is cut)
    return {
      headers, ...before, count: near?.rows.length ?? rows.length, isJoint: at => split.joints[at] === 1, holds, hasHeader: rest !== null || (headers > 0 && holds(0)),
      isPastFree: row => {
        // (the page's rows follow one another: it has that row too, or only rows after it)
        const free = near ? near.lastFree : split.lastFree ??= lastFreeRow(rows), last = split.placeOf(row)
        if (free >= last) return false
        const own = near ? rows.findIndex((_, i) => split.placeOf(i) === free) : free
        return own < headers || !holds(own)
      },
      isCut: at => {
        // (the first line of a row an earlier page began stands above this one)
        const texts = split.textsOf(at), ranges = [...rows[at]!.cells].map(cell => textRange(texts, cell)).filter(range => range !== null)
        return ranges.length === 0 || ranges.some(([from]) => { const letter = this.characterRect(split.texts, from); return letter !== null && this.columnAt(letter, boxLeft, pitch) < column }) || [...rows[at]!.querySelectorAll(MEDIA)].some(one => [...this.rectsOf(one)].some(isHere))
      },
    }
  }

  /**
   * Whether the header rows made again over the page that begins in `block`, in a section of columns, are higher than a column. In a table of their own (pagedFlow.ts repeatHeaderOverCut) they keep with one another:
   * they stand in two columns only where one does not hold them.
   */
  private isHeaderOverColumn(block: HTMLElement, bodyHeight: number): boolean {
    const header = block.querySelector<HTMLTableElement>('.paged-repeated-header')
    if (header) { const lefts = [...this.rectsOf(header)].filter(rect => rect.height > TABLE_EDGE).map(rect => rect.left); return Math.max(...lefts) - Math.min(...lefts) > 1 }
    const rows = ownRows(block), end = rows.findIndex(row => !row.hasAttribute('data-header-row'))
    return (end < 0 ? rows : rows.slice(0, end)).reduce((sum, row) => [...this.rectsOf(row)].reduce((height, rect) => height + rect.height, sum), 0) > bodyHeight - TABLE_EDGE
  }

  /** How far below the top of its table's block, laid out whole, the row stands that begins at `start`. */
  private rowTopAt(start: PageStart, block: HTMLElement, sections: PagedSection[], geometry: PageGeometry): number { return this.rowPlaceAt(start, block, sections, geometry).top }

  /** That, and which row of the table it is (-1: none). */
  private rowPlaceAt(start: PageStart, block: HTMLElement, sections: PagedSection[], geometry: PageGeometry): { row: number; top: number } {
    let row = -1
    const top = this.probeTop(block, start.block, sections, geometry, whole => {
      const run = runPast(this.probed?.clone === whole ? this.probedTexts() : textNodes(whole), textBeforeStart(start.offset)), rows = ownRows(whole)
      row = run ? rows.findIndex(row => row.contains(run.node)) : -1
      return row >= 0 ? this.rectOf(rows[row]!) : null
    }, 0) ?? 0
    return { row, top }
  }

  /** The page last found by splitStart begins with a whole row, the table's first after its header rows. */
  private isFirstRow = false
  /** splitStart: the row that begins the page found last though a piece of it, or of rows after it, stands on the page before in this flow (movedRow). */
  private handedOn: HTMLTableRowElement | null = null
  /** Set by splitStart: MeasuredPass.rowsEnd's height, of the page before the one it found; null: that page is as high as any. */
  private rowsFoot: number | null = null
  /** The rows of this pass that are split though they may not be: each the last under a cell from a row above, and higher than a page by what is left of that cell alone (its place in the table of `block`). */
  private readonly splitRows: { block: number; row: number }[] = []

  /**
   * The cells of row `at`, which the page of `inColumn` goes on in, and those over it from rows above, each from its own place: CutCells, with the y0 they are told by, that of the row's highest rest, or its own top where the
   * whole row stands on the page; no `cut`: they all go on from there. Null: none is known to go on. `tops`: how far below the block's top, laid out whole, the text of each goes on.
   * `given`: y0 is known, the row goes on there with no text (its set height, or a cell over it).
   */
  private cutCells(block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry, split: SplitBlock, at: number, inColumn: (rect: DOMRect | null) => boolean, tops: ReadonlyMap<Element, number>,
                   boxTop: number, isMovedOn = false, given?: number): { cut?: CutCells; y0: number; isAsHere?: boolean } | null {
    const found = this.cellsGoingOn({ rows: split.rows, joints: split.joints, placeOf: split.placeOf, probedRow: one => this.probedRow(split, one) }, at,
      (find, offset = 0) => this.probeTop(block, index, sections, geometry, find, offset), inColumn, tops, boxTop, isMovedOn, given)
    if (!found) return null
    const { y0, isLevel, cut, isAlone } = found
    // (the row's own cells go on in this flow each from its place, as the page draws them: no layout of its own for that. A cell over the row makes the rows under it higher or lower than here, and one set down stands
    // elsewhere)
    // (in a section of columns the page's row is told all the same: the rows above it are not drawn there, holdRowsAbove)
    // (nor is a row said to be cut under header rows made again that is not: repeatHeaderOverCut)
    // (and the cells over it, level with it here or not: without the rows above, those they begin in are not as high as here)
    if (isLevel && block.closest('.paged-columns')) return { cut: { ...cut, cells: cut.cells.filter(([up]) => up > 0) }, y0, isAsHere: isAlone }
    if (isLevel && cut.into < 0.5 && split.headersBefore(at) > 0) return { cut: { ...cut, cells: [] }, y0, isAsHere: true }
    // (a page that ends in a row split though it may not be is drawn with it split: splitRowGoingOn)
    if (isLevel && this.splitRows.some(one => one.block === index && one.row === cut.row)) return { cut: { ...cut, cells: [] }, y0 }
    return isLevel ? { y0 } : { cut, y0, isAsHere: isAlone && !isSetDown(split.rows[at]!) && !cut.cells.some(([, , , inner]) => inner) }
  }

  /**
   * cutCells, of any table: the block's own, or one in a cell of it (InnerCut), which LibreOffice cuts the same way, each of its cells with a rest of its own (tabfrm.cxx SwTabFrame::MakeAll, Split). `topOf`: how far below the
   * top of the block laid out whole a place in that is. `isLevel`: all go on from one place; `isAlone`: no cell of a row above reaches into the row.
   */
  private cellsGoingOn(table: CutTable, at: number, topOf: (find: () => DOMRect | null, offset?: number) => number | null, inColumn: (rect: DOMRect | null) => boolean, tops: ReadonlyMap<Element, number>,
                       boxTop: number, isMovedOn = false, given?: number): { cut: CutCells; y0: number; isLevel: boolean; isAlone: boolean } | null {
    const row = table.rows[at]!, own = [...row.cells], over = table.joints[at] ? [] : spanningCells(row)
    const isWhole = isMovedOn || [...this.rectsOf(row)].every(rect => rect.height === 0 || inColumn(rect))
    const rowOf = (cell: HTMLTableCellElement) => table.rows.indexOf(cell.parentElement as HTMLTableRowElement)
    const probed = (cell: HTMLTableCellElement) => table.probedRow(rowOf(cell))?.cells[cell.cellIndex] ?? null
    const rowTop = topOf(() => { const whole = table.probedRow(at); return whole ? this.rectOf(whole) : null })
    if (rowTop === null) return null
    /** The table in `cell` the page goes on in, where its cells do not all go on from one place: its cut, and the y0 that is told by. */
    const cutInside = (cell: HTMLTableCellElement): { cut: InnerCut; y0: number } | null => {
      const isHere = (one: Element) => [...this.rectsOf(one)].some(rect => rect.height > 0 && inColumn(rect))
      const tables = tablesOf(cell), which = tables.findIndex(isHere), rows = which < 0 ? [] : rowsOf(tables[which]!), first = this.firstRowHere(rows, inColumn)
      // (one that stands on the page whole is not cut: its first row, all of whose cells go on into the next, has no height and tells no place)
      // (nor cut by the page before, but by this one's own columns: a row that may not be split, higher than a column, at the page's top. It is named, or it was sent on from there)
      const isSplitHere = first >= 0 && rows[first]!.hasAttribute('data-cant-split') && [...this.rectsOf(rows[first]!)].filter(rect => rect.height > 0).length > 1
      const isWholeHere = first >= 0 && [...this.rectsOf(tables[which]!)].every(rect => rect.height === 0 || inColumn(rect))
      if (first < 0 || (isWholeHere && !isSplitHere)) return null
      const whole = probed(cell), drawn = whole && tablesOf(whole)[which], drawnRows = drawn ? rowsOf(drawn) : []
      const found = this.cellsGoingOn({ rows, joints: spanJoints(rows), placeOf: one => one, probedRow: one => drawnRows[one] }, first, topOf, inColumn, tops, boxTop)
      // (the page begins with what stands before the table in its cell then)
      const before = isWholeHere && found ? Math.min(tops.get(cell) ?? found.y0, found.y0) - found.y0 : 0
      // (also where they do, of a row that may not be split: held whole, one higher than the room was sent on again from the page's top. SwTabFrame::Split cuts a row higher than the page, SetForceRowSplitAllowed)
      return found && (!found.isLevel || rows[first]!.hasAttribute('data-cant-split')) ? { cut: { table: which, ...found.cut, into: found.cut.into + before }, y0: found.y0 + before } : null
    }
    // (a cell without a letter on the page: its picture there, or, where it ended before, all of it stands above)
    const goesOn = (cell: HTMLTableCellElement): number | null => {
      const known = tops.get(cell)
      if (known !== undefined) return known
      const media = [...cell.querySelectorAll<HTMLElement>(MEDIA)], first = media.findIndex(one => { const rect = this.rectOf(one); return rect.height > 0 && inColumn(rect) })
      return first < 0 ? null : topOf(() => { const drawn = probed(cell)?.querySelectorAll<HTMLElement>(MEDIA)[first]; return drawn ? this.rectOf(drawn) : null }, this.rectOf(media[first]!).top - boxTop)
    }
    // (how far the text of a cell set in its middle or at its foot is down for that alone: what goes on begins at the page's top. LibreOffice sets the rest of it anew in the rest of the row, SwCellFrame::Format;
    // here it stands at the top of that)
    const alignedBy = (cell: HTMLTableCellElement): number => {
      const whole = probed(cell)
      if (!whole?.firstChild || !isDown(whole)) return 0
      const range = whole.ownerDocument.createRange(), { style } = whole, own = style.verticalAlign
      range.selectNodeContents(whole)
      const { top } = range.getBoundingClientRect()
      style.verticalAlign = 'top'
      const down = top - range.getBoundingClientRect().top
      style.verticalAlign = own
      return down
    }
    const places = [...isWhole ? [] : own, ...over].map(cell => { const inside = cutInside(cell); return { cell, top: inside?.y0 ?? goesOn(cell), inner: inside?.cut } })
    const least = (cells: typeof places) => Math.min(...cells.flatMap(({ top }) => top === null ? [] : [top]))
    // (a row that goes on with its height alone, beside a cell from above it that goes on with text: from where the page before ended it. That text may stand higher than the row in the table laid out whole)
    const shown = [...this.rectsOf(row)].reduce((sum, rect) => inColumn(rect) ? sum : sum + rect.height, 0)
    const inRow = least(places.filter(({ cell }) => cell.parentElement === row)), y0 = given !== undefined ? given : isWhole ? rowTop : Number.isFinite(inRow) ? inRow : Number.isFinite(least(places)) ? rowTop + shown : Infinity
    if (!Number.isFinite(y0)) return null
    const cells: CutCell[] = []
    let isLevel = true
    for (const { cell, top, inner } of places) {
      const up = table.placeOf(at) - table.placeOf(rowOf(cell))
      const end = top ?? topOf(() => { const whole = probed(cell); if (!whole?.firstChild) return null; const range = whole.ownerDocument.createRange(); range.selectNodeContents(whole); const rect = range.getBoundingClientRect(); return rect.height > 0 ? new DOMRect(rect.left, rect.bottom, 0, 0) : null }) ?? 0
      const cellTop = topOf(() => { const whole = probed(cell); return whole ? this.rectOf(whole) : null }) ?? 0
      const isOwn = inner !== undefined || (top === null ? end > y0 + 0.5 : Math.abs(top - y0) > 0.5)
      if (isOwn) isLevel = false
      // (where one is not level, the cells over the row and those set down in it are told all: their places go by the heights of the rows, which change)
      if (up > 0 || isDown(cell) || isOwn) { const shown = Math.max(0, end - cellTop - alignedBy(cell)); cells.push(inner ? [up, cell.cellIndex, shown, inner] : [up, cell.cellIndex, shown]) }
    }
    return { cut: { row: table.placeOf(at), into: y0 - rowTop, cells }, y0, isLevel, isAlone: over.length === 0 }
  }

  /** The first of a table's `rows` that has a piece in the page of `inColumn` or after it; -1: none. The rows follow one another down the pages, so by halves; one without height tells no place. */
  private firstRowHere(rows: readonly HTMLTableRowElement[], inColumn: (rect: DOMRect | null) => boolean): number {
    let found = -1
    for (let low = 0, high = rows.length; low < high;) {
      const middle = (low + high) >> 1
      let at = middle, pieces: DOMRect[] = []
      while (at < high && (pieces = [...this.rectsOf(rows[at]!)].filter(rect => rect.height > 0)).length === 0) at++
      if (pieces.length > 0 && !pieces.some(inColumn)) low = at + 1
      else { if (pieces.length > 0) found = at; high = middle }
    }
    return found
  }

  /** Where block `index`, cut by a page, continues in `column`: the first character (or leaf element) laid out there. */
  private splitStart(block: HTMLElement, index: number, column: number, pitch: number, boxLeft: number, boxTop: number,
                     sections: PagedSection[], geometry: PageGeometry, bodyHeight: number, hiddenAbove = 0, before: BeforeTable = { isAfterText: false, mayMove: false }, isPastTable = false): PageStart {
    let isHandedOn = false, isSentOn = false
    const standsIn = (rect: DOMRect | null) => rect !== null && this.columnAt(rect, boxLeft, pitch) >= column
    const inColumn = (rect: DOMRect | null) => rect !== null && (isHandedOn || standsIn(rect))
    this.handedOn = null
    this.rowsFoot = null
    const near = this.tableRows?.block === block ? this.tableRows : null
    const split = this.split?.block === block ? this.split : (this.split = splitBlock(block, near))
    const { texts, total } = split
    // the smallest offset in [from, to) whose character lies in `column` or later; DOM order follows page order inside a
    // paragraph, a table row that is not split, or one cell
    const search = (from: number, to: number, isIn = inColumn): number => {
      let low = from, high = to
      while (low < high) {
        const middle = (low + high) >> 1
        const rect = this.characterRect(texts, middle) ?? this.characterRectBefore(texts, middle)
        if (rect === null) { low = middle + 1; continue }
        if (isIn(rect) || isCutLine(rect, middle)) high = middle; else low = middle + 1
      }
      return low
    }
    // A line left at the foot of its cell though it does not fit there (hangsOverFoot; in rows a cell over several of them ties together: pagedFlow.ts setRowsApart) begins the next page, which gets a layout of
    // its own (cutsTable); the page before is drawn without it (sendHangingLinesOn)
    const isCutLine = (rect: DOMRect, offset: number) => cutRow !== null && (cutRow.parentElement as HTMLTableSectionElement).rows.length > 1 && misplacesRows(block.ownerDocument)
      && this.columnAt(rect, boxLeft, pitch) === column - 1 && hangsOverFoot(rect.top - boxTop, rect.bottom - boxTop, runPast(texts, offset)?.node.parentElement ?? null, bodyHeight)
    let isBelowSpan = false
    let hasCutLine = false, handedOnTop: number | null = null, movedOn: { row: Element; top: number } | null = null
    const ranges: [from: number, to: number, part?: Element, cell?: Element][] = []
    /** The cells of a cut row, and those over it, that do not all go on from one place. */
    let cut: ReturnType<typeof this.cutCells> = null
    const restTops = new Map<Element, number>()
    /** Cells of tables in a cell (`part`) that begin on the page: how far below the block's top it would begin for them to stand where they do here. */
    const begunInside: [part: Element, y0: number][] = []
    /** The places the page's columns of text after the first one go on from, and that column's (in a section of columns). */
    let asideTop = Infinity, firstColumnTop = Infinity
    let repeatsHeader: HTMLTableRowElement | null = null
    this.isFirstRow = false
    let cutRow: HTMLTableRowElement | null = null
    let isWholeRow = false
    const { rows } = split
    let at = -1                                                     // the row's place in `rows`
    /** The characters of the block before `row`. */
    const textAboveRow = (row: HTMLTableRowElement) => near ? near.textStart(near.placeOf(row)) : texts.filter(run => row.compareDocumentPosition(run.node) & Node.DOCUMENT_POSITION_PRECEDING).at(-1)?.end ?? 0
    if (rows.length > 0) {
      // a table: the first row with a piece in the column; a row cut by the page is searched cell by cell
      // the block's own table: rows of a table nested in a cell are searched as that cell's text. (No row before the one the column before began with reaches this one)
      const from = split.column <= column ? split.at : 0
      at = isPastTable ? rows.length : rows.findIndex((r, i) => i >= from && [...this.rectsOf(r)].some(rect => rect.height > 0 && inColumn(rect)))
      // no row, only the lower half of the line under the last one: LibreOffice takes that line off the room of the rows (tabfrm.cxx SwTabFrame::Format, nLower; Split, nRemainingSpaceForLastRow), so the
      // last row does not fit and goes on with it
      const isLineOnly = at < 0 && !block.closest('.paged-columns')
      if (isLineOnly) at = rows.length - 1
      if (at >= 0 && !block.closest('.paged-columns')) {
        split.column = column
        split.at = Math.min(at, rows.length - 1)
        const page = this.pageOfRows(block, split, column, boxLeft, boxTop, pitch, before), moved = movedRow(rows, at, isLineOnly ? { ...page, isCut: () => false } : page)
        if (moved >= 0 && moved < rows.length && (moved < at || [...this.rectsOf(rows[moved]!)].some(rect => rect.height > 0 && !inColumn(rect)))) { at = moved; isHandedOn = true; this.handedOn = rows[at]! }
        else if (isPastTable) return blockStart(index)
        else if (isLineOnly) at = -1
      }
      // in columns the browser breaks the rows, and where it moved one whole Chromium 131 tells that row, not those after it, in the column before (misplacesRows): the page begins with it
      const told = at > 0 && at < rows.length && block.closest('.paged-columns') && misplacesRows(block.ownerDocument) ? [...this.rectsOf(rows[at - 1]!)] : []
      const gap = told.length === 1 && told[0]!.height > 0.5 && !inColumn(told[0]!) ? [...this.rectsOf(rows[at]!)].find(rect => rect.height > 0 && inColumn(rect)) : undefined
      const isTold = !!gap && Math.abs(gap.top - boxTop - told[0]!.height) < 0.5
      if (isTold) at--
      // (one that may not be split, tied to its neighbours by a cell over them, it tells in pieces, though it moved it whole too, also one higher than a page. Moved only to the page's next column of text, it is taken to begin the next page all the same: the words it shows here stand there again)
      // (not where the next row, not tied to it and so told right, stands right under what is told of it: there the row before keeps with it, and it was cut)
      const isUnderIt = (above: readonly DOMRect[], next: DOMRect | undefined) => !!next && above.length > 0 && Math.abs(next.left - above[above.length - 1]!.left) < 1 && next.top - above[above.length - 1]!.bottom < 0.5
      let isTiedWhole = !isTold && told.length > 0 && !split.joints[at] && rows[at]!.hasAttribute('data-cant-split') && !rows[at]!.matches('.paged-row-goes-on, .paged-row-split, .paged-row-cut')      // (those the page goes on in may be)
        && !(split.joints[at + 1] && isUnderIt([...this.rectsOf(rows[at]!)], [...this.rectsOf(rows[at + 1]!)].find(rect => rect.height > 0)))
        && [...this.rectsOf(rows[at]!)].some(rect => rect.height > 0 && !inColumn(rect) && rect.top - boxTop > 0.5)
      // (and with it the tied rows before it that keep with it; where they reach up to the top of their column the browser has no better place to end it than in this row. Not where a row no cell reaches into is among them: that one is told right, and it stayed. Not in a table that keeps in one piece: its rows' own marks are off)
      if (isTiedWhole && !block.classList.contains('paged-keep-next')) {
        let kept = at
        while (kept > from && kept > 0 && !split.joints[kept] && rowKeeps(rows[kept - 1]!)) kept--
        if (kept < at && !split.joints[kept]) { if ((this.rectsOf(rows[kept]!)[0]?.top ?? boxTop) - boxTop > 0.5) at = kept; else isTiedWhole = false }
      }
      // (columns or not, one tied to its neighbours that all but its last border would fit it moved whole too, and tells no more than that here)
      const isSliver = (pieces: readonly DOMRect[]) => pieces.length === 2 && pieces[1]!.height < TABLE_EDGE && inColumn(pieces[1]!) && this.columnAt(pieces[0]!, boxLeft, pitch) === column - 1
      // (nor does one the browser put below all that is left of a cell over it, on a later page still, with nothing but that cell on this one: it moved it whole for the row it keeps with. LibreOffice goes on with both side by side, tabfrm.cxx lcl_InsertNewFollowFlowLine)
      isBelowSpan = !isHandedOn && at > 0 && at < rows.length && !split.joints[at] && !!block.closest('.paged-columns') && [...this.rectsOf(rows[at]!)].every(rect => rect.height === 0 || this.columnAt(rect, boxLeft, pitch) > column)
      // (and so did one of which not even a first line and its border fit: it tells that line at the foot)
      const isUnderFoot = (one: HTMLTableRowElement) => {
        const foot = [...this.rectsOf(one)].find(rect => rect.height > 0)
        if (!foot || this.columnAt(foot, boxLeft, pitch) !== column - 1 || foot.height > bodyHeight / 2) return false
        const own = split.textsOf(at), firsts = [...one.cells].map(cell => textRange(own, cell)).filter(range => range !== null)
        return firsts.length > 0 && firsts.every(([from]) => {
          const rect = this.characterRect(own, from), parent = runPast(own, from)?.node.parentElement
          return !!rect && !!parent && this.columnAt(rect, boxLeft, pitch) === column - 1 && (rect.top + rect.bottom + Math.max(rect.height, parseFloat(getComputedStyle(parent).lineHeight) || 0)) / 2 - boxTop > bodyHeight - TABLE_EDGE
        })
      }
      const isMovedOn = isTold || isTiedWhole || isBelowSpan || (!isHandedOn && at > 0 && at < rows.length && !split.joints[at] && misplacesRows(block.ownerDocument) && (isSliver([...this.rectsOf(rows[at]!)]) || isUnderFoot(rows[at]!)))
      const row = rows[at]
      if (row) {
        split.column = column
        split.at = at
        // cells of earlier rows whose row span reaches this row and goes on in this column continue on this page too
        // (LibreOffice tabfrm.cxx:1517-1539, GetLayoutRowSpan 6669-6681): the page starts inside them as inside a cut row
        const spanning = (split.joints[at] ? [] : spanningCells(row)).filter(cell => [...this.rectsOf(cell)].some(rect => rect.height > 0 && inColumn(rect)))
        const isWhole = spanning.length === 0 && (isHandedOn || isMovedOn || [...this.rectsOf(row)].every(rect => rect.height === 0 || inColumn(rect)))
        // the row went on whole from under the rows before it, and a cell over both has text beside the room it left
        if (spanning.length > 0 && !block.closest('.paged-columns') && (isHandedOn || isMovedOn || [...this.rectsOf(row)].every(rect => rect.height === 0 || inColumn(rect)))) {
          const above = [...this.rectsOf(rows[at - 1]!)].reverse().find(rect => rect.height > 0 && this.columnAt(rect, boxLeft, pitch) === column - 1), foot = above ? above.bottom - boxTop : bodyHeight
          /** How far below that foot the cell goes on on that page. */
          const below = (cell: HTMLTableCellElement) => {
            if (cell.querySelector(MEDIA)) return bodyHeight - foot
            const range = textRange(texts, cell), last = range && this.characterRectBefore(texts, search(range[0], range[1], standsIn))
            return last && this.columnAt(last, boxLeft, pitch) === column - 1 ? Math.max(0, last.bottom - boxTop - foot) : 0
          }
          const isLeft = foot < bodyHeight - TABLE_EDGE, beside = isLeft ? Math.max(...spanning.map(below)) : 0, place = split.placeOf(at)
          // The cell's last row holds what is left of the cell, and that is more by what goes with it to the next page. Higher than a page by that alone it is split though it says it may not be, and begins here, the cell
          // beside it (SwTabFrame::Split, SetForceRowSplitAllowed). One higher than a page by what its own cells hold begins on the next (Word 16, and LibreOffice mostly: NOTES.md)
          const isHighByCell = () => {
            if (!isLeft || !split.joints[at + 1] || !row.hasAttribute('data-cant-split') || this.splitRows.some(one => one.block === index && one.row === place)) return false
            if ([...this.rectsOf(row)].reduce((sum, rect) => sum + rect.height, beside) <= geometry.bodyHeight + TABLE_EDGE) return false
            this.probeTop(block, index, sections, geometry, () => null, 0)
            const range = block.ownerDocument.createRange()
            return [...this.probedRow(split, at)?.cells ?? []].every(cell => { range.selectNodeContents(cell); return this.rectOf(range).height <= geometry.bodyHeight })
          }
          if (isHighByCell()) this.splitRows.push({ block: index, row: place })
          // (one that tells the row at the place it left tells it there as well as on its own page)
          else if (isLeft && (beside > TABLE_EDGE || misplacesRows(block.ownerDocument))) this.rowsFoot = foot
        }
        for (const part of isWhole ? [row] : [...isMovedOn || isHandedOn ? [row] : row.cells, ...spanning]) for (const range of textRanges(part.parentElement === row || part === row ? split.textsOf(at) : texts, part, part !== row)) ranges.push([range[0], range[1], part, range[2]])
        // a whole row after the table's leading header rows: the page repeats them on top (buildFlow)
        isWholeRow = isWhole
        // (one that had room on the page before went on for the text after the table: that page is drawn without that text, and is told)
        if (isWhole && !isHandedOn && at > 0 && !block.closest('.paged-columns')) {
          const last = [...this.rectsOf(rows[at - 1]!)].reverse().find(rect => rect.height > 0 && this.columnAt(rect, boxLeft, pitch) === column - 1), own = this.rectOf(row).height
          isSentOn = !!last && last.bottom - boxTop + own <= bodyHeight
        }
        if (isWhole && split.headersBefore(at) > 0) repeatsHeader = row
        else if (!isWhole) cutRow = row
        // (nothing of the table is above its first row but half a border: the page begins with the table)
        if (isWhole && split.headersBefore(at) === 0 && split.placeOf(at) === 0) { this.isFirstRow = true; return blockStart(index) }
        if (isMovedOn || (isHandedOn && !split.joints[at])) movedOn = { row, top: this.probeTop(block, index, sections, geometry, () => { const whole = this.probedRow(split, at); return whole ? this.rectOf(whole) : null }, 0) ?? 0 }
        // (a row handed on begins its page at its top, wherever it and its letters stand in this flow)
        if (isHandedOn && split.joints[at] && split.headersBefore(at) === 0) {
          const top = handedOnTop = this.probeTop(block, index, sections, geometry, () => { const whole = this.probedRow(split, at); return whole ? this.rectOf(whole) : null }, 0) ?? 0
          if (ranges.length === 0) return { block: index, offset: placeOffset(textAboveRow(row), top), y0: top, cutsTable: true, handsOnRow: split.placeOf(at) }
        }
      }
    } else if (total > 0) ranges.push([0, total])
    // a table cut by the page before and ending on this page: the page draws the block from y0 on (the part above
    // clipped; its probe laid out whole). Where the flow's piece of it here is not as high as that (Chromium lays a
    // fragmented table out taller, measured 26 px), the blocks after it would not be where the page draws them: the page
    // gets a layout of its own (cutsTable, measurePass). A page the table runs on past is filled by it either way, unless the cut row
    // itself goes on higher or lower in the flow than the page draws it (a row higher than its text, whose line stands on this page
    // whole): the rows under it, and the page's end, stand elsewhere then. (Also where the page starts at a cell without text.)
    const withTableCut = (from: PageStart): PageStart => {
      const start = isSentOn ? { ...from, handsOnRow: split.placeOf(at) } : from
      if (isHandedOn) return { ...start, cutsTable: true, handsOnRow: split.placeOf(at) }
      if (hasCutLine) return { ...start, cutsTable: true }
      // (a row of a table in a cell that moved whole may leave the page's first column of text empty; the page is drawn from that row on, and holds more)
      if (cutRow && asideTop < firstColumnTop - 0.5 && Math.abs(start.y0 - asideTop) < 0.5) return { ...start, cutsTable: true }
      // (the rows of a table in a cell under the one cut stand higher or lower in this flow than the page draws them, though its cells all go on from one place: what is left of that row is not as high here)
      if (begunInside.some(([part, y0]) => Math.abs(y0 - (restTops.get(part) ?? y0)) > 0.5)) return { ...start, cutsTable: true }
      // (a row as high as the page: under the rows above it, which the page draws clipped, the browser may put it on the next one for half its border)
      if (isWholeRow && [...this.rectsOf(rows[at]!)].some(rect => rect.height > bodyHeight - TABLE_EDGE)) return { ...start, cutsTable: true }
      if (rows.length === 0 || start.y0 <= 0 || this.probed?.block !== block) return start
      const partHere = (part: Element) => [...this.rectsOf(part)].reduce((sum, rect) => inColumn(rect) ? sum + rect.height : sum, 0)
      if ([...this.rectsOf(block)].every(rect => rect.height === 0 || this.columnAt(rect, boxLeft, pitch) <= column))
        return Math.abs(partHere(block) - (this.rectOf(this.probed.clone).height - start.y0)) > 0.5 ? { ...start, cutsTable: true } : start
      if (!cutRow || partHere(cutRow) >= geometry.bodyHeight) return start
      const drawnRow = this.probedRow(split, at)
      return drawnRow && Math.abs(partHere(cutRow) - (this.rectOf(drawnRow).bottom - this.rectOf(this.probed.clone).top - start.y0)) > 0.5 ? { ...start, cutsTable: true } : start
    }
    const textColumns = this.textColumns(block, boxLeft, pitch)
    /** The pictures of the column's text before the letter at `offset`. */
    const pictures = (offset: number) => {
      const letter = runPast(texts, offset)?.node
      return !letter ? [] : [...block.querySelectorAll<HTMLElement>(MEDIA)].filter(one => !one.contains(letter) && (one.compareDocumentPosition(letter) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0 && !one.closest(OUT_OF_FLOW)
        && [...this.rectsOf(one)].some(rect => rect.height > 0 && this.columnAt(rect, boxLeft, pitch) === column))
    }
    // Chromium 131 cuts a line higher than its column in pieces, over as many columns as it needs, and its letters stand in a later one than it begins in (147 leaves it whole): by the picture in it, or by its own line height
    const isLineInPieces = (rect: DOMRect, offset: number): boolean => {
      const at = this.columnAt(rect, boxLeft, pitch), inColumnOfText = textColumns.of(rect), letter = runPast(texts, offset)?.node.parentElement
      // (a table in the cell before it stands in no line)
      return pictures(offset).some(one => getComputedStyle(one).display !== 'table' && [...this.rectsOf(one)].some(piece => piece.height > 0 && this.columnAt(piece, boxLeft, pitch) === at && textColumns.of(piece) === inColumnOfText))
        || !!letter && parseFloat(getComputedStyle(letter).lineHeight) > bodyHeight + 0.5
    }
    const stands = (object: HTMLElement) => [...this.rectsOf(object)].some(rect => rect.height > 0 && this.columnAt(rect, boxLeft, pitch) === column)
    const isAnew = (index === this.passStart?.block && this.passStart.beginsAnew === true) || this.beginsBeside(block, boxLeft, pitch)
    /** Whether a letter stands in [from, to): past a cell's last one the search gives the next cell's. */
    const hasLetter = (from: number, to: number) => { for (let run = runPast(texts, from); run && run.start < to; run = runPast(texts, run.end)) if (LETTER.test(run.node.data.slice(Math.max(0, from - run.start), to - run.start))) return true; return false }
    let best: PageStart | null = null, first = Infinity, firstOffset = 0, isFirstLater = false, isOnPage = false
    // an inline block (buildFlow): the page starts its paragraph again at the letter - no y0 (text hidden at the block's start
    // in this flow has no box: the search passes over it)
    if (block.classList.contains('paged-inline')) {
      for (const [from, to] of ranges) {
        let offset = search(from, to)
        // the search lands just past the previous line's last letter (its points / cantillation, a space): the page starts at
        // the next base letter, or the hidden text before it would leave stray marks at the page's top
        const text = texts.map(run => run.node.data).join('')
        while (offset < to && /[\s\p{M}]/u.test(text[offset]!)) offset++
        if (offset < to) return { block: index, offset, y0: 0 }
      }
    }
    for (const [from, to, part, cell] of ranges) {
      let offset = from
      // (a whole row: its first letter with a box. Chromium 131 tells the letters of a turned drawing that reach over the column's top at the foot of the one before)
      if (isWholeRow || (movedOn && part === movedOn.row)) while (offset < to && !this.characterRect(texts, offset)) offset++
      // (a cell over a row handed on goes on from where it stands; what the pass's first page hides of its own block was shown before, and its letters tell the place of the next one seen. Of one pulled up instead all are there, and from the page's first letter on by halves a block in columns was told to go on where it begins)
      else offset = search(rows.length === 0 && index === this.passStart?.block && block.querySelector('.paged-goes-on') ? Math.max(from, textBeforeStart(this.passStart.offset)) : from, to, movedOn ? standsIn : inColumn)
      if (offset >= to) continue
      const fragmentRect = this.characterRect(texts, offset)
      if (!fragmentRect) continue
      const isCut = isCutLine(fragmentRect, offset)
      const later = this.columnAt(fragmentRect, boxLeft, pitch) - column, steps = later * textColumns.count + textColumns.of(fragmentRect), inPieces = steps > 0 && isLineInPieces(fragmentRect, offset)
      // a picture alone in the lines above it: the page begins with that (below)
      if (steps > 0 && !inPieces && cutRow === null && pictures(offset).length > 0) continue
      // objects alone, whose line found no room beside them: the page begins with those, its text on the next
      if (later > 0 && !inPieces && rows.length === 0 && objectsBefore(block, offset).some(stands)) continue
      const lineOffset = isCut ? 0 : fragmentRect.top - boxTop + (inPieces ? steps * bodyHeight : 0)       // the line's place below the column top
      if (isCut) hasCutLine = true
      // a page starting at a whole row after the table's header rows starts at the row: y0 is 0 whatever the probe says
      const rowStart = repeatsHeader ? textRange(split.textsOf(at), repeatsHeader)?.[0] : undefined
      const known = rowStart === offset || isAnew ? 0 : handedOnTop !== null ? handedOnTop : movedOn && part === movedOn.row ? movedOn.top : rows.length === 0 && !hasFloatDrawing(block) ? this.paragraphY0(block, column, pitch, boxLeft, fragmentRect, lineOffset) : null
      const y0 = known !== null && (!this.verifyY0 || handedOnTop !== null || movedOn) ? known
        : this.probeTop(block, index, sections, geometry, () => this.characterRect(this.probedTexts(), offset), lineOffset)
      if (known !== null && this.verifyY0 && handedOnTop === null && !movedOn) { this.y0Checks[0]!++; if (y0 === null || (rowStart !== offset && Math.abs(y0 - known) > 1e-6)) this.y0Checks[1]!++ }
      // the highest cell places the page; the smallest offset any cell goes on from names it: it only grows from page to page, whichever is the highest
      if (y0 === null) continue
      // a cell that goes on with a picture, its next text on a page after this one: that text names that page
      const isLater = cutRow !== null && later > 0 && !inPieces && !(isBelowSpan && part === movedOn?.row)
      if (!isLater) {
        isOnPage = true
        if (textColumns.count > 1 && !inPieces) { if (textColumns.of(fragmentRect) > 0) asideTop = Math.min(asideTop, y0); else firstColumnTop = Math.min(firstColumnTop, y0) }
        if (cell && part && offset === from && lineOffset > 0.5) begunInside.push([part, y0])
        // (of a table in a cell each cell from its own place, and the cells around it from the highest of those)
        if (part && hasLetter(offset, to)) for (let one: Element | null | undefined = cell ?? part; one; one = one === part ? null : one.parentElement!.closest('td, th')) restTops.set(one, Math.min(y0, restTops.get(one) ?? y0))
      }
      if (offset < first) { first = offset; isFirstLater = isLater; firstOffset = lineOffset }
      best = { block: index, offset: first, y0: Math.min(y0, (best as PageStart | null)?.y0 ?? y0) }
    }
    // (a whole row too, where a cell over it ended on the page before or its own text does not stand at its top, and in columns, where the rows above it are not drawn: holdRowsAbove; under header rows the rows before it are not on the page at all)
    if (best && (cutRow || (isWholeRow && !repeatsHeader && (!split.joints[at] || isSetDown(rows[at]!) || block.closest('.paged-columns')))) && (!isHandedOn || movedOn) && (cut = this.cutCells(block, index, sections, geometry, split, at, standsIn, restTops, boxTop, movedOn !== null))) best = { ...(best as PageStart), y0: cut.y0, ...(cut.cut ? { cut: cut.cut, ...(cut.isAsHere ? {} : { cutsTable: true }) } : {}) }
    // (in columns the rows above are taken out by the cut, holdRowsAbove: a row that goes on without a letter tells one too)
    const inColumnsCut = (start: PageStart): PageStart => {
      if (!cutRow || start.cut || start.y0 <= 0 || !block.closest('.paged-columns')) return start
      const told = this.cutCells(block, index, sections, geometry, split, at, standsIn, restTops, boxTop, movedOn !== null, start.y0)
      return told?.cut ? { ...start, cut: told.cut, ...(told.isAsHere ? {} : { cutsTable: true }) } : start
    }
    if (best) best = inColumnsCut(best)
    if (best && isFirstLater) best = isOnPage ? { ...(best as PageStart), offset: placeOffset(first, (best as PageStart).y0) } : null      // (no text of the row on this page at all: a place before that text, below)
    // a page starting inside a cut row (or a merged cell running on) after the table's header rows: they are repeated on top
    // of it too (LibreOffice tabfrm.cxx:1470); buildFlow clips the block's part above y0 under them
    if (best && !repeatsHeader && cutRow && split.headersBefore(at) > 0 && best.y0 > 0) return { ...best, offset: insideOffset(best.offset, best.y0), repeatsHeader: true, ...(isHandedOn ? { handsOnRow: split.placeOf(at) } : {}) }
    if (repeatsHeader) {
      this.isFirstRow = split.placeOf(at) === split.headersBefore(at)
      const range = textRange(split.textsOf(at), repeatsHeader)
      const handedOn = isHandedOn || isSentOn ? { handsOnRow: split.placeOf(at) } : {}
      if (best && range && best.offset === range[0]) return { block: index, offset: insideOffset(best.offset, 0), y0: 0, repeatsHeader: true, ...handedOn }
      // no letter in the row (pictures, or nothing) names the page: its place does, the header rows over it all the same (LibreOffice's Split makes them for every follow table)
      // (asked only here: it lays the whole table out)
      const top = best ? 0 : this.probeTop(block, index, sections, geometry, () => { const whole = this.probedRow(split, at); return whole ? this.rectOf(whole) : null }, 0) ?? 0
      if (top > 0) return { block: index, offset: placeOffset(textAboveRow(repeatsHeader), top), y0: top, repeatsHeader: true, ...handedOn }
    }
    if (best && rows.length === 0) {
      const from = insideOffset(best.offset, best.y0)
      const objects = objectsBefore(block, best.offset), leavesObjects = objects.length > 0 && !objects.some(stands)
      // objects on this page with their line: whole and pulled up the paragraph may have them elsewhere (two that fit beside the letter here, not beside the words before it), then the page begins it again
      const own = objects.find(stands), place = own ? [...block.querySelectorAll('*')].filter(isDocument).indexOf(own) : -1, at = own ? this.rectOf(own).top - boxTop : 0
      const ownIn = (probe: HTMLElement) => { const drawn = [...probe.querySelectorAll('*')].filter(isDocument)[place]; return drawn ? this.rectOf(drawn) : null }
      const top = own && !isAnew ? this.probeTop(block, index, sections, geometry, ownIn, 0) : null, isMovedAside = top !== null && Math.abs(top - best.y0 - at) > 1, isBegun = isAnew || isMovedAside
      const byLetter = () => this.goOnTop(block, index, sections, geometry, from, probe => this.characterRect(textNodes(probe), best!.offset), firstOffset, isBegun, leavesObjects)
      // (then by the object: the letter may stand beside it here and under it there; not so far down that the letter's line stands over the page's top)
      const byObject = isMovedAside ? this.goOnTop(block, index, sections, geometry, from, ownIn, at, isBegun, leavesObjects) : null
      const y0 = byObject === null ? byLetter() : Math.min(byObject, Math.max(0, byLetter() ?? byObject))
      return { ...best, offset: from, y0: y0 ?? best.y0, ...(isBegun && y0 !== null ? { beginsAnew: true } : {}), ...(leavesObjects && y0 !== null ? { leavesObjects } : {}) }
    }
    if (best) return withTableCut({ ...best, offset: insideOffset(best.offset, best.y0) })
    // the characters above a cut row's place without text: those before the text its cells go on with on a later page; or every cell's (each ended
    // before it), and those of the rows before
    const row = cutRow, textAbove = row && (isFirstLater ? first : Math.max(textAboveRow(row), ...ranges.map(([, to]) => to)))
    // (a row that goes on without a letter has the header rows over it too)
    const underHeaders = (start: PageStart): PageStart => row && split.headersBefore(at) > 0 && start.y0 > 0 ? { ...inColumnsCut(start), repeatsHeader: true } : withTableCut(inColumnsCut(start))
    // no text there (a picture, an empty cell): the first leaf element laid out in the column
    // (a row all of whose cells begin above it has nothing in it either, and is none: its height goes on, below)
    const leavesOf = (part: HTMLElement) => [...part.querySelectorAll<HTMLElement>('*')].filter(element => element.childElementCount === 0 && element.tagName !== 'TR' && !element.closest('col, .paged-repeated-header, .paged-column-passed, .paged-line-moves, .paged-strip'))
    const leaves = leavesOf(block)
    for (let leaf = 0; leaf < leaves.length; leaf++) {
      const rect = this.rectOf(leaves[leaf]!)
      if (rect.height === 0 || !inColumn(rect)) continue
      const y0 = this.probeTop(block, index, sections, geometry, probe => {
        // (in a table by its row: this flow may have some of them only)
        const own = rows.findIndex(one => one.contains(leaves[leaf]!)), part = own < 0 ? probe : this.probedRow(split, own)
        const drawn = part && leavesOf(part)[own < 0 ? leaf : leavesOf(rows[own]!).indexOf(leaves[leaf]!)]
        return drawn ? this.rectOf(drawn) : null
      }, rect.top - boxTop)
      const above = textAbove ?? Math.max(near ? near.textStart(near.placeOf(leaves[leaf]!)) : 0, texts.filter(run => leaves[leaf]!.compareDocumentPosition(run.node) & Node.DOCUMENT_POSITION_PRECEDING).at(-1)?.end ?? 0)
      const offset = placeOffset(above, y0 ?? 0), at = [...block.querySelectorAll('*')].filter(isDocument).indexOf(leaves[leaf]!)
      // (an object's page begins the paragraph again behind the letter before it: pulled up whole, its line would be on both pages)
      const isBegun = isAnew || (rows.length === 0 && above > 0 && leaves[leaf]!.closest('[style*="float:"]') !== null)
      const goOn = rows.length === 0 ? this.goOnTop(block, index, sections, geometry, offset, probe => { const own = [...probe.querySelectorAll('*')].filter(isDocument)[at]; return own ? this.rectOf(own) : null }, rect.top - boxTop, isBegun) : null
      return underHeaders({ block: index, offset, y0: goOn ?? y0 ?? 0, ...(isBegun && goOn !== null ? { beginsAnew: true } : {}) })
    }
    // no text and no leaf there (an empty paragraph's height is its min-height, which Chromium splits anywhere): the heights
    // of the block's pieces in the columns before, each piece in its column by the same rule as the pass's columns (its
    // middle; by its left edge a piece starting left of its column counted as shown before, and the page lost that part of
    // the block - the next pass then laid the page out higher than the pass that went on through it). The offset names the
    // page's place in the block by its distance below the block's top (the part shown on pages before this pass, hiddenAbove,
    // counted too) - never by the pass's columns, so the same page gets the same start whichever pass measures it, and later
    // pages of the block get larger offsets (compareStarts orders them)
    // (in a row whose cells all end on the page before, its height alone goes on: at its place in the block laid out whole, as the page draws it)
    if (row) {
      const shown = [...this.rectsOf(row)].reduce((sum, rect) => inColumn(rect) ? sum : sum + rect.height, 0)
      const y0 = this.probeTop(block, index, sections, geometry, () => {
        const whole = this.probedRow(split, at)
        return whole ? this.rectOf(whole) : null
      }, -shown)
      if (y0 !== null) return underHeaders({ block: index, offset: placeOffset(textAbove ?? total, y0), y0 })
    }
    let y0 = this.tableRows?.block === block ? this.tableRows.leftOutAbove : 0
    const rest: DOMRect[] = []
    for (const rect of this.rectsOf(block)) if (!inColumn(rect)) y0 += rect.height; else if (rect.height > 0) rest.push(rect)
    // the empty line after a paragraph's last break: Chromium stretches the piece above it to the page's foot, past its last line, so the line's place is the whole paragraph's height less it
    if (total > 0 && rest.length === 1) y0 = this.probeTop(block, index, sections, geometry, probe => {
      const whole = this.rectOf(probe)
      return new DOMRect(whole.left, whole.bottom - rest[0]!.height, whole.width, rest[0]!.height)
    }, rest[0]!.top - boxTop) ?? y0
    return { block: index, offset: placeOffset(textAbove ?? total, hiddenAbove + y0), y0 }
  }

  /**
   * Checks every y0 found without the probe against the probe (the probe's y0 is used): [found without it, different].
   * For the corpus check (the demo's ?verifyY0); never on in the app.
   */
  verifyY0 = false
  readonly y0Checks = new Float64Array(2)

  /**
   * y0 of a page starting at a line of a paragraph cut by the page, from the box's own layout - no probe - when every line
   * box of the paragraph is provably as high as the others: one paragraph element alone in its block, only inline text
   * elements in it (no picture, break, inline block, float, positioned or raised / lowered box, no generated content), the
   * same font and a fixed line height everywhere (a line box is then that height whatever the text: CSS 2 §10.8.1, and
   * Chromium places a fixed-height inline box by its primary font only). The lines stack from the paragraph's content top,
   * so the line k lines down sits at margin + border + padding + k x the line pitch, exactly as when the block is laid out
   * whole (the probe); a fragment's box is stretched to the column's foot, which is why the box's own heights are not y0.
   * The pitch is read between two lines of one column, and every pair must agree. Null: not provable - probe.
   */
  private paragraphY0(block: HTMLElement, column: number, pitch: number, boxLeft: number, charRect: DOMRect, lineOffset: number): number | null {
    if (block.childElementCount !== 1 || block.parentElement?.classList.contains('paged-columns')) return null
    const paragraph = block.firstElementChild as HTMLElement
    if (!/^(P|H[1-6])$/.test(paragraph.tagName)) return null
    for (const node of block.childNodes) if (node !== paragraph && !(node.nodeType === Node.TEXT_NODE && !node.textContent?.trim())) return null
    const view = block.ownerDocument.defaultView!
    const style = view.getComputedStyle(paragraph)
    if (!style.lineHeight.endsWith('px') || style.display !== 'block' || style.float !== 'none' || style.position !== 'static') return null
    if (view.getComputedStyle(paragraph, '::before').content !== 'none' || view.getComputedStyle(paragraph, '::after').content !== 'none') return null
    const font = (s: CSSStyleDeclaration) => `${s.fontFamily}|${s.fontSize}|${s.fontWeight}|${s.fontStyle}|${s.fontStretch}|${s.lineHeight}`
    const paragraphFont = font(style)
    for (const element of paragraph.querySelectorAll<HTMLElement>('*')) {
      if (!INLINE_TEXT_TAGS.has(element.tagName)) return null
      const s = view.getComputedStyle(element)
      if (s.display !== 'inline' || s.float !== 'none' || (s.position !== 'static' && s.position !== 'relative') || s.verticalAlign !== 'baseline'
          || font(s) !== paragraphFont || view.getComputedStyle(element, '::before').content !== 'none' || view.getComputedStyle(element, '::after').content !== 'none') return null
      if (s.position === 'relative' && (parseFloat(s.top) || parseFloat(s.bottom))) return null
    }
    // computed styles are serialized rounded (a line height of 15.3125 px reads 15.3281 once in layout units): a value is used
    // only where it is exact in layout units (1/64 px); the line pitch itself is read from the line boxes below
    const exact = (value: string) => { const v = parseFloat(value); return Number.isInteger(v * 64) ? v : Number.NaN }
    // (its space before is its block's where paragraphs go round an object: pagedFlow.ts keepSpaceOnBlock)
    const above = exact(style.marginTop) + exact(style.borderTopWidth) + exact(style.paddingTop) + (block.classList.contains('paged-beside') ? exact(view.getComputedStyle(block).paddingTop) : 0)
    const lineHeight = parseFloat(style.lineHeight)
    if (!(lineHeight > 0) || Number.isNaN(above)) return null
    // the cut line is the column's first: its line box starts at the column top (a fragment's padding is not repeated)
    if (lineOffset < 0 || lineOffset >= lineHeight) return null
    // the lines: the text's boxes grouped by their middles, column by column - a line's boxes (a fallback font's too) sit
    // within half a line of each other, lines a line apart
    const range = block.ownerDocument.createRange()
    range.selectNodeContents(paragraph)
    const boxes: { column: number; middle: number; top: number; height: number }[] = []
    for (const rect of this.rectsOf(range)) {
      if (rect.height === 0 || rect.width === 0) continue
      boxes.push({ column: this.columnAt(rect, boxLeft, pitch), middle: rect.top + rect.height / 2, top: rect.top, height: rect.height })
    }
    boxes.sort((a, b) => a.column - b.column || a.middle - b.middle)
    let lines = 0, split = -1, lineMiddle = Number.NaN, lineColumn = -1
    // the pitch: the step between boxes of the same height on neighbouring lines of a column (exact layout units); every such
    // step must agree
    let linePitch = Number.NaN, lineBoxes: typeof boxes = [], previousBoxes: typeof boxes = []
    const stepFrom = () => {
      for (const box of lineBoxes) for (const before of previousBoxes) if (before.height === box.height) {
        const step = box.top - before.top
        if (Number.isNaN(linePitch)) linePitch = step
        else if (step !== linePitch) linePitch = Number.POSITIVE_INFINITY
      }
    }
    for (const box of boxes) {
      if (box.column !== lineColumn || box.middle - lineMiddle > lineHeight / 2) {
        stepFrom()
        previousBoxes = box.column === lineColumn ? lineBoxes : []
        lineBoxes = []
        if (box.column === column && split < 0) split = lines
        lines++; lineMiddle = box.middle; lineColumn = box.column
      }
      lineBoxes.push(box)
    }
    stepFrom()
    if (!(linePitch > 0 && Number.isFinite(linePitch)) || Math.abs(linePitch - lineHeight) > 1 / 32) return null
    const charMiddle = charRect.top + charRect.height / 2
    const splitMiddle = boxes.find(box => box.column === column)?.middle
    if (split <= 0 || splitMiddle === undefined || Math.abs(charMiddle - splitMiddle) > lineHeight / 2) return null
    // the probe's y0: the cut line's top in the whole block - the k-th line box below the paragraph's content top
    return Math.max(0, above + split * linePitch)
  }

  /**
   * The block laid out whole at its text width; y0 = (the probe's rect top - lineOffset) - the block's top. A block cut by
   * several pages of the pass (or searched cell by cell in a cut row) is laid out once: the later reads use the same clone.
   */
  private probeTop(block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry,
                   find: (probe: HTMLElement) => DOMRect | null, lineOffset: number): number | null {
    const clone = this.probed?.block === block ? this.probed.clone : this.probeBlock(block, index, sections, geometry)
    const rect = find(clone)
    const top = this.rectOf(clone).top
    return rect === null ? null : Math.max(0, rect.top - lineOffset - top)
  }

  /** The start of a page after all of the document, whose last block is `item`: a place past its text and height. `before`: the start of the page before, which may be such a page itself. */
  startAfter(item: FlowItem, sections: PagedSection[], geometry: PageGeometry, before: PageStart): PageStart {
    const holder = this.box.ownerDocument.createElement('div')
    buildFlow(holder, [this.withRowHeights(item, sections, geometry)], sections, blockStart(item.index))
    const clone = this.probeBlock(holder.querySelector<HTMLElement>('.paged-block')!, item.index, sections, geometry)
    const text = textNodes(clone).at(-1)?.end ?? 0, height = this.rectOf(clone).height
    this.clearProbe()
    const y0 = before.block === item.index && before.y0 >= height ? before.y0 + 1 : height
    return { block: item.index, offset: placeOffset(text, y0), y0 }
  }

  /**
   * For a page that begins at `start` in `item` and took nothing (pagedLayout.ts measureOn): `start` without the header rows over it, its place by its height in the block; and `next`, the place a page of
   * `height` ends at below that. Null: the block ends before it.
   */
  startBelow(item: FlowItem, sections: PagedSection[], geometry: PageGeometry, start: PageStart, height: number): { start: PageStart; next: PageStart | null } {
    const holder = this.box.ownerDocument.createElement('div')
    buildFlow(holder, [this.withRowHeights(item, sections, geometry)], sections, blockStart(item.index))
    const block = holder.querySelector<HTMLElement>('.paged-block')!, own = { ...start, y0: start.y0 > 0 || start.offset === 0 ? start.y0 : this.rowTopAt(start, block, sections, geometry) }
    delete own.repeatsHeader
    const clone = this.probeBlock(block, item.index, sections, geometry), texts = textNodes(clone), top = this.rectOf(clone).top, y0 = own.y0 + Math.max(1, height)
    if (this.rectOf(clone).height <= y0 + 0.5) { this.clearProbe(); return { start: own, next: null } }
    // the first letter below that place; past the page's own first one, so that the page ends after it begins
    let low = 0, high = texts.at(-1)?.end ?? 0
    while (low < high) {
      const middle = (low + high) >> 1, rect = this.characterRect(texts, middle) ?? this.characterRectBefore(texts, middle)
      if (rect && rect.bottom - top > y0 + 0.5) high = middle; else low = middle + 1
    }
    // (nothing begins below it, only a picture's rest: the next block goes on)
    const isLast = low >= (texts.at(-1)?.end ?? 0) && ![...clone.querySelectorAll<HTMLElement>(MEDIA)].some(one => this.rectOf(one).top - top > y0)
    this.clearProbe()
    if (isLast) return { start: own, next: null }
    return { start: own, next: { block: item.index, offset: placeOffset(Math.max(low, textBeforeStart(start.offset) + 1), y0), y0 } }
  }

  /** `block` laid out whole in the probe, or as the page that begins at `from` in it goes on with it (null: that page draws it whole, pulled up by y0). */
  private probeBlock(block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry): HTMLElement
  private probeBlock(block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry, from: number, isAnew: boolean, leavesObjects: boolean): HTMLElement | null
  private probeBlock(block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry, from?: number, isAnew = false, leavesObjects = false): HTMLElement | null {
    const sectionIndex = sectionIndexAt(sections, index)
    this.probe.style.width = `${innerWidth(sections[sectionIndex]!, geometry.bodyWidth, sectionIndex === sections.length - 1)}px`
    const clone = block.cloneNode(true) as HTMLElement
    clone.style.marginTop = ''
    // a block that repeats header rows over a cut row: probed as the plain block (its own content, unshifted)
    const rest = clone.querySelector(':scope > .paged-cut-rest')
    if (rest) clone.replaceChildren(...(rest.firstElementChild?.childNodes ?? []))
    removeFloatDrawing(clone)                                 // as the next page draws the block: no line of it moved, no object lifted
    clone.classList.remove('paged-new-page', 'paged-break-before', 'paged-reach-ends')
    if (clone.classList.contains('paged-beside')) { clone.classList.remove('paged-beside'); clone.style.paddingTop = clone.style.marginBottom = '' }     // (its space after inside it again)
    if (block.parentElement?.classList.contains('paged-columns')) clone.dir = block.parentElement.dir
    // (whole: with what this pass's own first page hides of it)
    if (from === undefined && clone.querySelector('.paged-goes-on')) for (const name of ['paged-goes-on', 'paged-cut-hidden']) for (const part of clone.querySelectorAll(`.${name}`)) part.classList.remove(name)
    // (and the rows a pass that begins at a whole row hides, buildFlow: the pages after it stood too high by them, and showed what was shown before)
    if (from === undefined) lowerCells(clone)
    if (from === undefined) for (const row of clone.querySelectorAll('.paged-row-shown-before')) row.classList.remove('paged-row-shown-before')
    if (from !== undefined) { markBreaksDone(clone, from); if (!goOnFrom(clone, from, isAnew, leavesObjects)) return null }
    this.probe.replaceChildren(clone)
    this.probed = from === undefined ? { block, clone } : null
    const height = this.rectOf(clone).height
    this.measured[MeasuredKind.SplitProbe]! += height
    this.measuredColumns[MeasuredKind.SplitProbe]! += height
    const least = LONG_TABLE_PAGES * geometry.bodyHeight * sections[sectionIndex]!.columnCount, shape = from === undefined && height > least ? shapeOf(clone, element => this.rectOf(element), this.cssZoom, this.columnsKey(geometry.bodyWidth, sections[sectionIndex]!), least) : null
    if (shape) this.tableShapes.set(index, shape)
    return clone
  }

  /**
   * y0 of the page that begins at `from`, whose block it begins again there (pagedFlow.ts goOnFrom): the place of the page's first line in what is left of it, 0 unless something without
   * a letter stands above that line (a line break). Null: the page draws the block whole.
   */
  private goOnTop(block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry, from: number, find: (probe: HTMLElement) => DOMRect | null, lineOffset: number, isAnew: boolean, leavesObjects = false): number | null {
    const clone = isAnew || block.querySelector(FLOATS) ? this.probeBlock(block, index, sections, geometry, from, isAnew, leavesObjects) : null
    const rect = clone && find(clone)
    return rect ? Math.max(0, rect.top - lineOffset - this.rectOf(clone!).top) : null
  }

  /** The long tables the last pass laid out whole in the probe, by their block. */
  readonly tableShapes = new Map<number, TableShape>()

  /** That of `item` alone, laid out for it: a page drawn after its table went out of the cache and came back. */
  shapeOf(item: FlowItem, sections: PagedSection[], geometry: PageGeometry): TableShape | null {
    this.readZoom(this.box)
    this.probe.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)
    const holder = this.box.ownerDocument.createElement('div')
    buildFlow(holder, [this.withRowHeights(item, sections, geometry)], sections, blockStart(item.index))
    const block = holder.querySelector<HTMLElement>('.paged-block')!
    this.probe.style.width = `${innerWidth(sections[sectionIndexAt(sections, item.index)]!, geometry.bodyWidth, sectionIndexAt(sections, item.index) === sections.length - 1)}px`
    this.probe.replaceChildren(holder)
    this.decorate(holder)
    this.tableShapes.delete(item.index)
    this.probeBlock(block, item.index, sections, geometry)
    this.clearProbe()
    return this.tableShapes.get(item.index) ?? null
  }

  /** The columns of the table the last pass began in, where only its rows near the page were laid out. */
  get tableColumns(): TableColumns | null { return this.tableRows?.columns ?? null }

  /** What the columns of a table go by beside its text. */
  columnsKey(bodyWidth: number, section: PagedSection): string { return `${this.decorationKey(bodyWidth)}|${section.columnCount}` }

  /** The text of the block in the probe. */
  private probedTexts(): TextRun[] { return this.probed!.texts ??= textNodes(this.probed!.clone) }

  /** Row `at` of what splitStart reads, in the block laid out whole in the probe. */
  private probedRow(split: SplitBlock, at: number): HTMLTableRowElement | undefined {
    const rows = this.probed!.rows ??= ownRows(this.probed!.clone)
    return rows[split.placeOf(at)]
  }

  /**
   * The table the pass begins in (`block`) as that page has it. A table that stood in the box, and one whose header rows the page repeats, has only the rows near the page: as LibreOffice's follow
   * table (tabfrm.cxx SwTabFrame::Split). Else it is whole: its header rows repeated by pagedFlow.ts repeatHeader, or pulled up already (buildFlow).
   */
  private showRows(isAgain: boolean, block: HTMLElement | null, start: PageStart, sections: PagedSection[], geometry: PageGeometry, reach: number): void {
    const { standing } = this, rectOf = (element: Element) => this.rectOf(element), repeatsHeader = start.repeatsHeader === true
    if (!isAgain) this.tableRows = null
    if (standing && this.wholeTable !== standing.html) {
      if (!this.tableRows && (repeatsHeader || start.handsOnRow !== undefined || (isAgain && this.probed?.block === standing.element))) {
        // (the box stays out of the layout the probe takes: it has the whole table too, whose far rows leave before it is laid out)
        const { display } = this.box.style
        this.box.style.display = 'none'
        const whole = this.probed?.block === standing.element ? this.probed.clone : this.probeBlock(standing.element, start.block, sections, geometry)
        this.tableRows = PagedTableRows.of(standing.element, whole, rectOf, this.cssZoom, this.columnsKey(geometry.bodyWidth, sections[sectionIndexAt(sections, start.block)]!))
        this.box.style.display = display
        // (not again on its next page, unless its pictures were still to come)
        if (!this.tableRows && [...standing.element.querySelectorAll('img')].every(image => image.complete)) this.wholeTable = standing.html
      }
      if (this.tableRows && !this.tableRows.show(start, reach, rectOf)) { this.tableRows = null; this.wholeTable = standing.html }
    }
    if (this.tableRows || !block) return
    raiseCells(block, start.cut)
    if (repeatsHeader) {
      this.standing = null
      if (this.probed?.block === block) this.clearProbe()           // (the block it is of is drawn otherwise now)
      repeatHeader(block, start)
      alignColumns(block, () => this.cssZoom)
    } else if (standing && start.y0 > 0) block.style.marginTop = styleOf(-start.y0, this.unitsPerPixel())
  }

  /** The nearest character with a box before `offset` (up to 16 back), for a search that landed on spaces. */
  private characterRectBefore(texts: readonly TextRun[], offset: number): DOMRect | null {
    for (let back = 1; back <= 16 && offset - back >= 0; back++) {
      const run = runPast(texts, offset - back)
      if (!run || offset - back < run.start) continue
      const i = offset - back - run.start
      if (/[\s\p{M}]/u.test(run.node.data[i]!)) continue
      this.range.setStart(run.node, i)
      this.range.setEnd(run.node, i + 1)
      const rect = this.rectOf(this.range)
      if (rect.width > 0 || rect.height > 0) return rect
    }
    return null
  }

  private characterRect(texts: readonly TextRun[], offset: number): DOMRect | null {
    // the run holding `offset` (binary search), then the first character from there with a box
    let low = 0, high = texts.length - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if (texts[middle]!.start <= offset) low = middle; else high = middle - 1
    }
    for (let runIndex = low; runIndex < texts.length; runIndex++) {
      const run = texts[runIndex]!
      const data = run.node.data
      for (let i = Math.max(0, offset - run.start); i < data.length && i < Math.max(0, offset - run.start) + 16; i++) {
        const code = data.charCodeAt(i)
        if (code >= 0xdc00 && code <= 0xdfff) continue          // a surrogate pair's second half
        if (/[\s\p{M}]/u.test(data[i]!)) continue                 // spaces and combining marks (nikud) have no box of their own
        this.range.setStart(run.node, i)
        this.range.setEnd(run.node, Math.min(data.length, i + (code >= 0xd800 && code <= 0xdbff ? 2 : 1)))
        // the first letter after a line cut inside a word has two boxes in Chromium, the first of them the hyphen at the line's
        // end: the letter's own is the last (read as one box it named the page a letter late, or gave the line before's place)
        const boxes = this.rectsOf(this.range)
        const rect = boxes.length > 1 ? boxes[boxes.length - 1]! : this.rectOf(this.range)
        if (rect.width > 0 || rect.height > 0) return rect
      }
      if (runIndex > low + 2) break
    }
    return null
  }
}

/** What stands before a table on its page (pagedFlow.ts PageOfRows). */
type BeforeTable = Pick<PageOfRows, 'isAfterText' | 'mayMove'>

/** A table whose last row keeps with what follows, not all of them (then the table does: buildFlow). */
function lastRowKeeps(block: HTMLElement): boolean {
  const rows = block.firstElementChild?.tagName === 'TABLE' && !block.closest('.paged-columns') ? ownRows(block) : [], last = rows.at(-1)
  return last !== undefined && !last.hasAttribute('data-header-row') && rowKeeps(last) && lastFreeRow(rows) >= 0
}

/** A table a page goes on in, as cellsGoingOn reads it: SplitBlock's rows, joints and placeOf; row `at` in the block laid out whole. */
interface CutTable extends Pick<SplitBlock, 'rows' | 'joints' | 'placeOf'> { probedRow: (at: number) => HTMLTableRowElement | undefined }

/** A block cut by a page, as splitStart reads it. */
interface SplitBlock {
  block: HTMLElement
  texts: readonly TextRun[]
  total: number
  /** The own rows laid out, and 1 where no cell of a row before reaches into it. */
  rows: readonly HTMLTableRowElement[]
  joints: Uint8Array
  /** The row the page of `column`, the last asked for, begins with. */
  column: number
  at: number
  /** The text of row `at`; its place in the whole table; how many leading header rows (data-header-row, PAGINATION-CONTRACT.md §3) stand before it: 0 for one of them. */
  textsOf: (at: number) => readonly TextRun[]
  placeOf: (at: number) => number
  headersBefore: (at: number) => number
  /** lastFreeRow, once asked for (of a table whose rows are taken out: PagedTableRows.lastFree). */
  lastFree?: number
}
function splitBlock(block: HTMLElement, near: PagedTableRows | null): SplitBlock {
  const { rows, texts } = near?.shown() ?? { rows: ownRows(block), texts: textNodes(block) }
  let headers = near?.headers ?? 0
  if (!near) while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
  const placeOf = (at: number) => near ? near.placeOf(rows[at]!) : at
  let spans: [number, number][] | null = null
  const spanOf = (at: number): [number, number] => {
    if (!spans) {
      spans = rows.map(() => [0, 0])
      let run = 0
      rows.forEach((row, i) => {
        while (run < texts.length && !row.contains(texts[run]!.node) && row.compareDocumentPosition(texts[run]!.node) & Node.DOCUMENT_POSITION_PRECEDING) run++
        const from = run
        while (run < texts.length && row.contains(texts[run]!.node)) run++
        spans![i] = [from, run]
      })
    }
    return spans[at]!
  }
  return { block, texts, total: near?.textLength ?? texts.at(-1)?.end ?? 0, rows, joints: spanJoints(rows), column: 0, at: 0, placeOf,
    textsOf: at => texts.slice(...spanOf(at)), headersBefore: at => placeOf(at) >= headers ? headers : 0 }
}

/** Inline elements that hold only text (no replaced content, no line break): their lines stack evenly when styled alike. */
const INLINE_TEXT_TAGS = new Set(['SPAN', 'A', 'B', 'I', 'U', 'S', 'EM', 'STRONG', 'BDI', 'BDO', 'MARK', 'Q', 'CITE', 'DFN', 'ABBR', 'TIME', 'DATA', 'FONT', 'INS', 'DEL', 'SMALL', 'CODE', 'KBD', 'SAMP', 'VAR'])

/** An element of the block's own, not a box a page put around text it hides (pagedFlow.ts hideNodesBefore). */
// (nor what a page put in for its objects and lines: the copy laid out whole has none of it)
const isDocument = (element: Element) => (element.className !== 'paged-cut-hidden' || element.tagName !== 'SPAN') && !element.closest('.paged-line-moves, .paged-line-on, .paged-line-full, .paged-strip')

/** The offset of a page start inside a block: 0 is the block's own start, so its first text further down is a place. */
/**
 * The page after `before`, further on than it. Inside a row with objects the words wrap otherwise on the page than on the one before (it is the whole table pulled up), so a page that stands lower in the table may go on with a letter that
 * stands before the one its page is named by: counted by that it was no page at all, and all it showed was on none, the rows after it too. It is named by its place there
 * (behind that letter, for a place comes before the letter it is counted from).
 * Only there: the same letter is right (another cell of the row goes on from it, isSamePage), and a whole row that goes back, or is handed on, tells that the header rows leave it no room (isStuck).
 */
const inOrder = (block: HTMLElement, before: PageStart, next: PageStart): PageStart =>
  next.block === before.block && next.offset < before.offset && next.y0 > before.y0 + 0.5 && next.handsOnRow === undefined && block.querySelector(FLOATS) !== null
    ? { ...next, offset: placeOffset(textBeforeStart(before.offset) + (isTextOffset(before.offset) ? 1 : 0), next.y0) } : next
const insideOffset = (offset: number, y0: number) => offset > 0 ? offset : placeOffset(0, y0)

/** The text offsets [from, to) of an element inside a block whose text runs are `texts`. */
function textRange(texts: readonly TextRun[], element: Element): [number, number] | null {
  let from = -1, to = -1
  for (const run of texts) if (element.contains(run.node)) { if (from < 0) from = run.start; to = run.end }
  return from < 0 ? null : [from, to]
}

/**
 * The same in parts, where `byCell`: a cell that holds a table has its text in the order of its pages only within each innermost cell, which stand beside one another (LibreOffice cuts such a table as it does
 * the outer one, tabfrm.cxx SwTabFrame::Split, each cell with a rest of its own).
 */
function textRanges(texts: readonly TextRun[], element: Element, byCell: boolean): [from: number, to: number, cell?: Element][] {
  if (!byCell || !element.querySelector('table')) { const range = textRange(texts, element); return range ? [range] : [] }
  const ranges: [number, number, Element][] = []
  let last: Element | null = null
  for (const run of texts) if (element.contains(run.node)) {
    const cell = run.node.parentElement!.closest('td, th')!
    if (cell === last) ranges[ranges.length - 1]![1] = run.end; else ranges.push([run.start, run.end, cell])
    last = cell
  }
  return ranges
}

/** Whether a cell of `row` has its text in the middle or at the foot, or may have: one raised for this page is drawn from its top whatever it says (pagedFlow.ts .paged-cell-raised). */
function isSetDown(row: HTMLTableRowElement): boolean { return [...row.cells].some(isDown) }
function isDown(cell: Element): boolean { return cell.classList.contains('paged-cell-raised') || /middle|bottom/.test(getComputedStyle(cell).verticalAlign) }
