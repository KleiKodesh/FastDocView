import type { PagedSection } from './pagedDocumentSource'
import type { BlockHeight } from './pagedKeptHeights'
import type { PageGeometry } from './pagedGeometry'
import { sectionIndexAt, startsNewPage } from './pagedGeometry'
import { columnsOf, FOOTNOTE_REFERENCE, NO_COLUMNS, sliceOf, tableSource, textLength, windowOf, type KnownTables, type TableColumns, type TableSource, type TableWindow } from './tableWindow'
import { breakLine, fitFloats, hasFloatDrawing, removeFloatDrawing } from './pagedFloats'
import { AT_FIRST_LETTER, BREAKING, endPagesInColumns, blockCells, breaksAround, cellNumbers, rowTextStarts, buildFlow, cutsRowsAnywhere, blockStart, keepsWithNext, endsWithBreak, markRowKeeps, maySplit, tablesApartFromTitles, innerWidth, placeOffset, compareStarts, type CutCell, type FlowItem, type PageStart } from './pagedFlow'

/** Html (characters) from which a table is taken to be longer than the pages of a pass: laid out whole first, then row by row (tableWindow.ts). */
const LONG_TABLE = 2 ** 16

/**
 * The room between two pages' columns, px. Half of it belongs to the column on each side (columnsLeft): 22 inches, Word's widest
 * paper and its largest indent, so whatever hangs out of its text to either side - a negative indent, a wide table, an object over
 * the margin - counts to its own page. At 48 px a line that hung 20 px to the left counted to the page before: the page was named
 * by the break before that line, which then broke it again, and the text was on no page. (Chromium's largest length, 2^25 px,
 * holds over 5,000 such columns of the widest paper; a pass aims at 6 pages.)
 */
const COLUMN_GAP = 2 * 22 * 96


/** A footnote reference laid out on a page: its block, which footnote of the block it is, and its line (px below the column top). */
export interface MeasuredNoteReference {
  block: number
  ordinal: number
  lineTop: number
  /** The bottom of the reference's line (its run's box). */
  lineBottom: number
  /** In a table: its line stays on the page wherever its note goes (PagedLayout.footnoteFixpoint). */
  isInTable: boolean
  /** Where the page may end for the line to go and the lines above it to stay; asked while the pass is laid out. */
  lineStart: () => number
}

export interface MeasuredPass {
  /** Page starts found, in order; the first is the pass's start. */
  starts: PageStart[]
  /** The block the first page starts at that this flow does not decide (kept boxes too near it): `starts` ends before it. Absent: all decided. */
  undecidedAt?: number
  /** The first page (in `starts`) that ends before the line of a floating object that does not fit there (pagedFloats.ts). 0: it ends so in this flow; a later one: only in a flow that begins with it. */
  floatCut?: number
  /** Footnote references per column (page), in DOM order; columns without any are absent. */
  footnotes: Map<number, MeasuredNoteReference[]>
  /** All of the pass's blocks fitted: every start is a complete page. Otherwise the last start begins the next pass. */
  isComplete: boolean
  /** Empty pages after the last content of a complete pass (a forced break at its end). */
  trailingBlanks: number
  /** The height the pages were laid out at: the page body's or the given one - more for a page of repeated header rows and one row that pass its bottom margin (only the first page is valid then). */
  bodyHeight: number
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

/** Whether an inline box stands in the block's fragment `fragment`: a superscript can reach out of an exact line, above its paragraph's top. */
const holdsPart = (fragment: DOMRect, rect: DOMRect) => fragment.left <= rect.right && fragment.right >= rect.left && fragment.top < rect.bottom && fragment.bottom > rect.top

/** A line of a note: px below the note's top, and its paragraph (null in a table: a row that may split has no widow and orphan control). */
interface NoteLine { top: number; bottom: number; paragraph: HTMLElement | null }

/**
 * Whether a note may be cut above line `at`: between two paragraphs, or inside one that leaves two lines above (one where its widow control is off)
 * and does not keep its lines (LibreOffice widorp.cxx IsBreakNowWidAndOrp; the paragraph's own orphans, 2 in Word's formats). Its rest may
 * be one line: the part that goes on stands away from the reference, where the WidowsAndOrphans constructor turns the rules off
 * (bResetFlags). soffice 24.2: note-cut-control-v1.docx.
 */
function mayCut(lines: NoteLine[], at: number): boolean {
  const paragraph = lines[at]!.paragraph
  if (!paragraph || lines[at - 1]!.paragraph !== paragraph) return true
  if (paragraph.matches('[data-keep-lines], [data-keep-next]')) return false
  return paragraph.dataset.widowControl === '0' || lines[at - 2]?.paragraph === paragraph
}

/**
 * The page measurer: a hidden box one page body high whose CSS columns are one page body wide, so each column is a page and
 * Chromium decides every break (orphans, widows, avoid, row splits). Blocks of a pass are added, laid out once, and the
 * page starts are read from their rects; a block cut by a page gets its text offset by binary search with one Range and
 * its y0 from the same line in a probe laid out whole. docs/paged-view/PAGED-VIEW-DESIGN.md §2.3.
 */
export class PagedMeasurer {
  private readonly box: HTMLElement
  private readonly probe: HTMLElement
  /** Holds `table`. */
  private readonly tableProbe: HTMLElement
  /** The window the measurer is drawn in (its timers): never the global one. */
  get view(): Window & typeof globalThis { return (this.probe.ownerDocument.defaultView ?? globalThis) as Window & typeof globalThis }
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
    this.tableProbe = this.probe.cloneNode() as HTMLElement
    host.append(this.box, this.probe, this.tableProbe)
    document.fonts.addEventListener('loadingdone', this.fontsCame)
  }

  dispose(): void {
    this.box.remove(); this.probe.remove(); this.tableProbe.remove()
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

  /** The browser's layout units in a CSS pixel here: 1/64 of a device pixel (Chromium LayoutUnit), the zooms included. */
  unitsPerPixel(): number {
    this.readZoom(this.box)
    return 64 * (this.box.ownerDocument.defaultView?.devicePixelRatio || 1) * this.cssZoom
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

  /** The pass the measuring box holds now (its flow, as laid out): measuring the same again would lay out the same. */
  private shown: MeasuredPass | null = null

  /** True when the box still holds `pass`'s layout (no measure since). */
  isShowing(pass: MeasuredPass): boolean { return this.shown === pass }

  /**
   * The block of the box laid out whole in the probe for splitStart, and its clone there: every page start the pass finds
   * inside that block reads the same laid-out clone (until the probe is used for something else or the box changes).
   */
  private probed: { block: HTMLElement; clone: HTMLElement } | null = null

  /** The probe emptied: what it held is laid out no more. */
  private clearProbe(): void { this.probed = null; this.probe.textContent = '' }

  /**
   * The table the last pass was in, laid out whole: the passes over its next pages ask the same places of it, and lay out only the rows they
   * hold (tableWindow.ts). One table, until a pass starts elsewhere or its text, width or zoom is another. `block`: the box's block it was made for.
   */
  private table: WholeTable | null = null
  /** The blocks of the pass. */
  private items: readonly FlowItem[] = []
  /** What was laid out whole is not asked again (the document or its styles are others). */
  forgetTable(): void { this.table = null; this.tableProbe.textContent = '' }

  /** `block` laid out whole, when it is. */
  private wholeOf(block: HTMLElement): HTMLElement | null { return this.probed?.block === block ? this.probed.clone : this.table?.block === block ? this.table.clone : null }

  /**
   * The columns of the table a page from `start` goes on with under repeated header rows, as in the whole table (buildFlow `columns`): the pass and the
   * page drawn from it ask the same. Null: another start; NO_COLUMNS: they do not depend on the rows, or are no plain grid.
   */
  columnsUnderHeader(start: PageStart, html: string, sections: PagedSection[], geometry: PageGeometry): TableColumns | null {
    if (!start.repeatsHeader || !/<table[\s>]/.test(html)) return null
    this.readZoom(this.probe)
    const at = sectionIndexAt(sections, start.block), width = `${innerWidth(sections[at]!, geometry.bodyWidth)}px`
    if (this.isTableOf(start.block, html, width)) {
      const table = this.table!.clone.querySelector('table')
      return table && (columnsOf(table, this.cssZoom, this.table!.tables) ?? NO_COLUMNS)
    }
    this.clearProbe()
    this.probe.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)
    const table = this.wholeIn(this.probe, start.block, html, width, sections).querySelector('table'), columns = table && (columnsOf(table, this.cssZoom) ?? NO_COLUMNS)
    this.clearProbe()
    return columns
  }

  private isTableOf(index: number, html: string, width: string): boolean {
    const known = this.table
    return known !== null && known.index === index && known.html === html && known.width === width && known.zoom === this.cssZoom
  }

  /** Block `index` laid out whole in `probe`, as the host draws it. */
  private wholeIn(probe: HTMLElement, index: number, html: string, width: string, sections: PagedSection[]): HTMLElement {
    probe.style.width = width
    buildFlow(probe, [{ index, html }], sections, blockStart(index))
    // (in a section of columns buildFlow puts it into the section's own box, whose columns would divide this width again: probeOf)
    const block = probe.querySelector<HTMLElement>('.paged-block')!
    if (block.parentElement?.classList.contains('paged-columns')) block.dir = block.parentElement.dir
    block.classList.remove('paged-new-page', 'paged-break-before')
    probe.replaceChildren(block)
    this.decorate(probe)
    return block
  }

  /** `table`: block `index`, laid out whole for every pass that starts in it. */
  private knowTable(index: number, html: string, width: string, sections: PagedSection[]): void {
    this.table = null
    const clone = this.wholeIn(this.tableProbe, index, html, width, sections), height = this.rectOf(clone).height
    this.measured[MeasuredKind.SplitProbe]! += height
    this.measuredColumns[MeasuredKind.SplitProbe]! += height
    this.table = new WholeTable(index, html, width, this.cssZoom, null, clone)
  }

  /** The text of `whole`, a block laid out whole. */
  private textsOf(whole: HTMLElement): TextRun[] { return this.table?.clone === whole ? this.table.texts : textNodes(whole) }

  /** The row of `block`, laid out whole, that `row` of the pass's block is. */
  private wholeRowOf(block: HTMLElement, clone: HTMLElement, row: HTMLTableRowElement): HTMLTableRowElement | undefined {
    const number = this.table?.clone === clone ? this.table.numbers.get(row) : undefined
    return number !== undefined ? this.table!.allRows[number] : wholeRow(block, clone, row)
  }

  /** The element of the block laid out whole that `element` of the pass's block is: at the same place in the same row (or in the block). */
  private twinOf(block: HTMLElement, clone: HTMLElement, element: Element): Element | undefined {
    // (without what a window of rows puts in or changes, and the header rows' copy: tableWindow.ts sliceOf, pagedFlow.ts repeatHeaderOverCut)
    const own = (parent: Element) => [...parent.children].filter(one => !one.matches('.paged-rows-outside, colgroup, col, .paged-repeated-header, .paged-line-moves'))
    const path: number[] = []
    let at: Element = element, twin: Element | undefined = clone
    for (; at !== block; at = at.parentElement!) {
      if (at.tagName === 'TR') { twin = this.wholeRowOf(block, clone, at as HTMLTableRowElement); break }
      path.push(own(at.parentElement!).indexOf(at))
    }
    for (const place of path.reverse()) twin = twin && own(twin)[place]
    return twin
  }

  /**
   * The rows of the table laid out whole (`table`) that a pass from `start` over about `pages` pages lays out: a page more, for what keeps together
   * at its end (a chain of rows that is longer than a page is cut wherever it ends). Null: all of them. Reads the clone alone, so it is asked before the flow is built or after it is laid out.
   */
  private windowFrom(start: PageStart, bodyHeight: number, pages: number): TableWindow | null {
    const whole = this.table!, { clone, tables } = whole, table = clone.querySelector('table')
    if (!table || !whole.source) return null
    const box = clone.getBoundingClientRect(), top = box.top, zoom = this.cssZoom
    let from = start.y0, firstRow = 0
    const isUnderHeader = start.repeatsHeader === true && start.y0 === 0
    if (isUnderHeader) {
      // (header rows repeated over a whole row: buildFlow leaves the rows between them and it out)
      const at = whole.bodyRowAt(start.offset < 0.5 ? 0 : start.offset)
      if (at === undefined) return null
      firstRow = at
      from = (whole.rows[at]!.getBoundingClientRect().top - top) / zoom
    }
    const shown = new Set((start.cells ?? []).flatMap(({ cell }) => whole.cells[cell] ? [whole.cells[cell]!.parentElement as HTMLTableRowElement] : []))
    const to = from + (pages + 1) * bodyHeight + Math.max(0, ...(start.cells ?? []).map(({ up }) => up))
    if (from < bodyHeight && box.height / zoom <= to) return null                                 // nothing much to leave out
    if (pages === 1 && !isUnderHeader && !start.cells) {
      // rows that all keep, for more than a page: nothing after it is asked, there is no better place to end it
      const chain = windowOf(table, tables, top, zoom, from, from + bodyHeight, shown)
      if (chain && chain.inner.length === 0 && chain.end < whole.rows.length && whole.keptUpTo[chain.first]! >= chain.end) return { ...chain, isChain: true }
    }
    return windowOf(table, tables, top, zoom, isUnderHeader ? null : from, to, shown, firstRow)
  }

  /**
   * Measures pages from `start` over `items` (consecutive blocks from start.block) at one page geometry. `beginsItsPass`: whether a page is laid
   * out from its own start - the pass ends at the first such one: the places after it are not looked for (in a table each asks for every row).
   * `pages`: about how many pages are asked for: a pass that starts in a long table lays out the rows of these only (the whole flow without it).
   * Some items may stand as kept boxes: a page start is taken only where the blocks from the one before it to two after it are laid out themselves
   * (undecidedAt). `learn` is told each block's height.
   */
  measure(geometry: PageGeometry, sections: PagedSection[], start: PageStart, items: readonly FlowItem[], isLastItemTheEnd: boolean,
          givenHeight?: number, previousHtml?: string, beginsItsPass?: (start: PageStart) => boolean, pages?: number, learn?: (index: number, height: BlockHeight) => void): MeasuredPass {
    const began = performance.now()
    const box = this.box
    const bodyHeight = givenHeight ?? geometry.bodyHeight
    this.readZoom(box)
    this.clearProbe()
    box.style.width = `${geometry.bodyWidth}px`
    box.style.height = `${bodyHeight}px`
    box.style.columnWidth = `${geometry.bodyWidth}px`
    for (const part of [box, this.probe, this.tableProbe]) part.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)
    this.items = items
    const first = items[0], section = first && sections[sectionIndexAt(sections, first.index)]!, isInTable = first?.index === start.block && !first.kept && (start.offset > 0 || first.html.length > LONG_TABLE) && /^\s*<table[\s>]/.test(first.html)
    const width = first ? `${innerWidth(section!, geometry.bodyWidth)}px` : ''
    if (!isInTable || !this.isTableOf(first.index, first.html, width)) this.forgetTable()
    if (isInTable && !this.table) this.knowTable(first.index, first.html, width, sections)
    const window = isInTable && pages !== undefined && section!.columnCount <= 1 ? this.windowFrom(start, bodyHeight, pages) : null
    let shownItems: readonly FlowItem[] = items, hasRowsBelow = false
    if (window) {
      const { source, numbers, around } = this.table!, slice = sliceOf(source!, window, start.repeatsHeader === true && start.y0 === 0, numbers)
      hasRowsBelow = slice.querySelector('.paged-row-below') !== null
      const item = { ...first!, slice: { table: slice, keepsNext: this.table!.keepsNext, ...around } }
      // (what follows rows left out below is no part of this flow)
      shownItems = hasRowsBelow ? [item] : [item, ...items.slice(1)]
    }
    // (with the start from here on: the page is drawn with them)
    const { columns: _, ...asked } = start, columns = this.columnsUnderHeader(start, first?.index === start.block ? first.html : '', sections, geometry)
    start = columns ? { ...asked, columns } : asked
    this.readZoom(box)
    buildFlow(box, shownItems, sections, start, previousHtml, null, window ? null : columns)
    if (this.table) this.table.block = box.querySelector<HTMLElement>(`.paged-block[data-block="${start.block}"]`)
    const below = hasRowsBelow ? [...box.querySelectorAll('.paged-row-below')] : []
    this.decorate(box)
    endPagesInColumns(box)
    const boxLeft = this.columnsLeft(box)
    const boxTop = this.rectOf(box).top
    const pitch = geometry.bodyWidth + COLUMN_GAP
    const columnOf = (rect: DOMRect) => Math.max(0, this.columnAt(rect, boxLeft, pitch))
    const flowColumns = { of: (rect: DOMRect) => columnOf(this.unzoomed(rect)), perPixel: this.cssZoom }
    const cut = fitFloats(box, bodyHeight, flowColumns)
    if (cut?.line) breakLine(box, cut.line, bodyHeight, flowColumns)

    // a table that does not fit on a page with its title starts the page after it: each is decided on the
    // layout with the ones before it in place, by the blocks and the page's height alone, so any pass holding them decides the same
    const ownPages = new Set<HTMLElement>()
    /** `element` begins a page: as here, or where a break put it at the top already it stays there (a second break would leave an empty page). */
    const beginsPage = (element: HTMLElement, isAtTop: boolean) => {
      const block = element.closest<HTMLElement>('.paged-block')!, before = block.previousElementSibling as HTMLElement | null
      if (element === block && (!before || (isAtTop && (block.matches('.paged-new-page, .paged-break-before') || endsWithBreak(before.firstElementChild))) || block.querySelector(BREAKING))) return false
      element.classList.add('paged-own-page')
      return true
    }
    for (const { first, above, table, lastRow, isWhole } of tablesApartFromTitles(box)) {
      const shown = (element: HTMLElement) => [...this.rectsOf(element)].filter(rect => rect.width > 0 || rect.height > 0)
      const title = shown(first).at(-1), end = shown(lastRow).at(isWhole ? -1 : 0)
      if (!title || !end || columnOf(title) === columnOf(end)) continue
      // the title too: with its table gone it would go back under the text before it. The rows above that keep with it went on with it before that
      const top = above && shown(above)[0]
      if (beginsPage(first, title.top - boxTop <= 1) && top) beginsPage(above, top.top - boxTop <= 1)
      table.classList.add('paged-own-page')
      ownPages.add(table)
    }

    // the pages that end above the rows left out below, and a page more: what keeps together there is seen whole or longer than a page
    // (in rows that all keep the first page alone, whose next one begins above them)
    const rowsBelow = Math.min(...below.flatMap(row => [...this.rectsOf(row)].map(rect => columnOf(rect)))), bound = window?.isChain ? Math.min(1, rowsBelow) : rowsBelow - 1
    if (bound < 1) return this.measure(geometry, sections, start, items, isLastItemTheEnd, givenHeight, previousHtml, beginsItsPass, pages! * 2 + 2, learn)
    if (below.length > 0) isLastItemTheEnd = false
    const starts: PageStart[] = [start], breaksAnywhere = start.breaksAnywhere === true
    const startColumns = [0]                                       // the column of each: empty pages stand between (blanksBefore)
    let column = 1
    /** The last start was put before what the flow laid out there: the layout from this element on is not used, the next pass begins there. */
    let endsEarly: Element | null = null
    let isOver = false                                               // the last start begins a pass of its own
    const flow = [...box.querySelectorAll<HTMLElement>('.paged-block, .paged-kept')]
    const isKept = (at: number) => flow[at]?.classList.contains('paged-kept') ?? false
    const blocks = flow.filter((_, at) => !isKept(at))
    const spans = flow.map(block => {
      let first = Number.MAX_SAFE_INTEGER, last = -1, height = 0
      // a paragraph that ends at its break: the piece without height after the break is no content of that page, what follows it starts it
      const endsAtBreak = block.classList.contains('paged-ends-at-break')
      for (const rect of this.rectsOf(block)) {
        if (rect.height === 0 && (rect.width === 0 || endsAtBreak)) continue
        const c = columnOf(rect)
        if (c < first) first = c
        if (c > last) last = c
        height += rect.height
      }
      return { first, last, height }
    })
    if (learn) this.learnHeights(geometry, sections, start, window !== null, flow, spans, learn)
    let undecidedAt: number | undefined
    /** The blocks whose block before had its break taken (PageStart.isBreakTaken): said by every page that begins in one, for the mark such a break leaves out is a character of its text. */
    const afterTaken = new Set(flow.filter(block => block.classList.contains('paged-break-taken')).map(block => Number(block.dataset.block) + 1))
    if (start.isBreakTaken) afterTaken.add(start.block)
    const named = (page: PageStart): PageStart => afterTaken.has(page.block) ? { ...page, isBreakTaken: true } : page
    for (const [at, block] of flow.entries()) {
      const { first, last } = spans[at]!
      if (last < 0) continue                                     // an empty block: it goes with whatever page holds it
      // a paragraph holding only a page or column break starts no page itself: the columns it leaves empty are blank pages,
      // counted on the next block that has content (blanksBefore)
      const index = Number(block.dataset.block)
      if (last >= column && (isKept(at) || isKept(at - 1) || isKept(at + 1) || isKept(at + 2))) { undecidedAt = index; break }
      // ...unless it starts a section or breaks before itself: that page start carries the section's restart and parity
      const breakOnly = block.classList.contains('paged-break-only')
      // ...nor where its break moves on to the next column of the page: the page begins with it, its first column empty
      const breaksColumn = breakOnly && block.parentElement?.classList.contains('paged-columns') === true && block.querySelector('.column-break') !== null
      if (breakOnly && !breaksColumn && !sections.some((section, i) => i > 0 && section.firstBlockIndex === index)
          && !block.classList.contains('paged-break-before')) continue
      if (first >= column) {
        const row = first === column && !breaksAnywhere ? this.rowsKeptWith(block, column, columnOf) : null
        const kept = row && this.rowStart(row, row.closest<HTMLElement>('.paged-block')!, Number(row.closest<HTMLElement>('.paged-block')!.dataset.block), sections, geometry)
        if (kept && compareStarts(kept, starts[starts.length - 1]!) > 0) { starts.push(named({ ...kept, endsPageBefore: true })); startColumns.push(column++); endsEarly = row; break }
        // columns left empty (two forced breaks in a row) are empty pages, as Word prints them
        const start: PageStart = named(blockStart(index))
        const blanks = first > column ? this.blankColumns(box, block, column, first, columnOf) : 0
        if (blanks > 0) start.blanksBefore = blanks
        if (ownPages.has(block)) start.endsPageBefore = true
        starts.push(start)
        startColumns.push(first)
        column = first + 1
        if (starts.length > bound || beginsItsPass?.(start)) { isOver = true; break }
      }
      // a kept break-only block starts its first page only; the pages after its break start at the next block with content
      if (breakOnly) { column = Math.max(column, first + 1); continue }
      while (column <= last) {
        const row = breaksAnywhere ? null : this.rowToMoveWhole(block, column, columnOf, geometry)
        const from = row && this.chainAbove(row, block, column, columnOf, boxTop, geometry)
        const next = from && (from.matches('tr') ? this.rowStart(from as HTMLTableRowElement, block, index, sections, geometry) : blockStart(Number(from.dataset.block)))
        if (next && compareStarts(next, starts[starts.length - 1]!) > 0) { starts.push(named({ ...next, endsPageBefore: true })); startColumns.push(column++); endsEarly = from; break }
        starts.push(named(this.splitStart(block, index, column, pitch, boxLeft, boxTop, sections, geometry, bodyHeight, index === start.block ? start.y0 : 0)))
        startColumns.push(column++)
        if (starts.length > bound || beginsItsPass?.(starts[starts.length - 1]!)) { isOver = true; break }
      }
      if (endsEarly || isOver) break
    }
    const isCutShort = endsEarly !== null || isOver || undecidedAt !== undefined
    // footnote references, per page of `starts` (by its place in the list: after an empty page it is not its column), with their line
    const footnotes = new Map<number, MeasuredNoteReference[]>()
    for (const block of blocks) {
      const references = block.querySelectorAll<HTMLElement>(`${FOOTNOTE_REFERENCE}:not(.paged-repeated-header *), .paged-rows-outside`)
      let next = 0
      references.forEach(reference => {
        if (reference.dataset.outsideNotes !== undefined) { next += Number(reference.dataset.outsideNotes); return }
        const ordinal = next++
        if (endsEarly && (endsEarly.contains(reference) || (endsEarly.compareDocumentPosition(reference) & Node.DOCUMENT_POSITION_FOLLOWING))) return
        const rect = this.rectOf(reference)
        if (rect.width === 0 && rect.height === 0) return
        const c = columnOf(rect)
        if (isCutShort && c >= column) return
        const page = startColumns.filter(column => column <= c).length - 1
        const list = footnotes.get(page) ?? []
        const lineBottom = this.lineBottom(reference, rect) - boxTop
        // a line above the page's top: the part of a cut block shown on the page before (its notes were placed or carried there)
        // (under header rows repeated over a cut row the page's own part begins below them)
        const rest = c === 0 ? reference.closest('.paged-cut-rest') : null, top = rest ? rest.getClientRects()[0] : undefined
        // (nor a reference that itself stands above it: its line's bottom is read from the next line's text, which stands lower than that line's
        // top beside a picture or in a high line)
        if (c === 0 && (start.y0 > 0 || start.cells) && Math.min(lineBottom, rect.bottom - boxTop) <= (top ? this.unzoomed(top).top - boxTop : 0) + 1) return
        list.push({ block: Number(block.dataset.block), ordinal, lineTop: this.lineTop(reference, rect) - boxTop, lineBottom, isInTable: reference.closest('td, th') !== null, lineStart: () => this.lineStart(reference, rect) - boxTop })
        footnotes.set(page, list)
      })
    }
    // a forced break after the last content (a page break before a new-page section, or at the document's end) leaves empty
    // columns behind it: they are empty pages too
    // (the column of the last break, not the box's scroll width: a wide table or picture runs past its column's edge)
    // (not the page after a paragraph that ended at its break, where a section starts: that section begins on it - pagedFlow.ts buildFlow)
    const lastBlock = blocks[blocks.length - 1], sectionBreak = lastBlock?.matches('.paged-ends-at-break, .paged-break-only')
      && sections.some(section => section.firstBlockIndex === Number(lastBlock.dataset.block) + 1 && startsNewPage(section))
      ? [...lastBlock.querySelectorAll('.page-break')].pop() : undefined
    let lastBreakColumn = -1
    for (const mark of box.querySelectorAll<HTMLElement>(BREAKING)) {
      if (mark.closest('td, th') || mark === sectionBreak) continue
      const rect = this.rectOf(mark)
      lastBreakColumn = Math.max(lastBreakColumn, columnOf(rect))
    }
    const isComplete = isLastItemTheEnd && !isCutShort
    const trailingBlanks = isComplete ? Math.max(0, lastBreakColumn + 1 - column) : 0
    // the last column's content: down to the lowest bottom of a block's piece in it (a pass to the end keeps it: whole)
    let lastColumnUsed = isComplete ? bodyHeight : 0
    if (!isComplete) for (const block of flow) for (const rect of this.rectsOf(block))
      if ((rect.width > 0 || rect.height > 0) && columnOf(rect) === column - 1) lastColumnUsed = Math.max(lastColumnUsed, Math.min(bodyHeight, rect.bottom - boxTop))
    const floatCut = cut && cut.column < column && startColumns.includes(cut.column) ? startColumns.indexOf(cut.column) : undefined
    const pass: MeasuredPass = { starts, floatCut, footnotes, bodyHeight, isComplete, undecidedAt, trailingBlanks, milliseconds: performance.now() - began,
      laidOutHeight: Math.max(0, column - 1) * bodyHeight + lastColumnUsed + start.y0, laidOutColumnsHeight: column * bodyHeight + start.y0 }
    this.shown = pass
    return pass
  }

  /**
   * Tells `learn` the height of every block laid out. Exact where the block stands whole on one page with the next one below it: at a page's foot
   * Chromium cuts its space after off, and a block cut by a page, one with a break, several columns, or a picture still to come has no one height.
   */
  private learnHeights(geometry: PageGeometry, sections: PagedSection[], start: PageStart, isSliced: boolean, flow: HTMLElement[], spans: { first: number; last: number; height: number }[],
                       learn: (index: number, height: BlockHeight) => void): void {
    const perPixel = this.unitsPerPixel()
    let section: PagedSection | null = null, key = ''
    for (const [at, block] of flow.entries()) {
      const { first, last, height } = spans[at]!
      if (last < 0 || block.classList.contains('paged-kept') || hasFloatDrawing(block)) continue
      // (the rows of its first pages alone: tableWindow.ts)
      if (isSliced && Number(block.dataset.block) === start.block) continue
      const index = Number(block.dataset.block), own = sections[sectionIndexAt(sections, index)]!, root = block.firstElementChild as HTMLElement | null
      if (own !== section) { section = own; key = this.heightKey(geometry, own) }
      // (pulled up by y0, a cut block is as high as whole; side by side with others in columns it takes its part of the page)
      const isCut = index === start.block && (start.offset > 0 || start.y0 > 0)
      const exact = height * perPixel / Math.max(1, own.columnCount), units = Math.round(exact)
      const turnsPage = block.matches('.paged-new-page, .paged-break-before, .paged-break-follows') || root?.hasAttribute('data-page-break-before') === true || block.querySelector(BREAKING) !== null
      const isExact = !isCut && first === last && spans[at + 1]?.first === last && Math.abs(exact - units) < 0.05
        && own.columnCount <= 1 && !turnsPage && !block.classList.contains('paged-inline') && !root?.getAttribute('style')?.includes('calc(')
        && !block.querySelector('.page-break, .column-break, .note-reference[data-note-kind="footnote"]')
        && [...block.querySelectorAll('img')].every(image => image.complete)
      learn(index, { key, units, isExact, turnsPage, keepsNext: block.classList.contains('paged-keep-next') || block.querySelector('[data-keep-next], .paged-row-keep') !== null })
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

  /** The top of the line holding a reference: its row's top, at most the reference's own (a superscript sits above the line's text). */
  private lineTop(element: HTMLElement, rect: DOMRect): number {
    const block = element.closest('p, li, td, th, div') as HTMLElement | null
    return block ? this.rowOf(block, element, rect).top : rect.top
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
   * Below the lines above an inline element's line: the top of the line's text, below the text of the line above it in its block, else
   * below the top of the block's fragment. A line higher than an exact line height reaches out of it at the top, a superscript more.
   */
  private lineStart(element: HTMLElement, rect: DOMRect): number {
    const block = element.closest('p, li, td, th, div') as HTMLElement | null, top = this.lineTop(element, rect)
    const fragment = block && [...this.rectsOf(block)].find(f => holdsPart(f, rect))
    if (!fragment) return top
    const walker = element.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT), range = element.ownerDocument.createRange()
    // (the lowest of the line above's text: a reference at its end is a superscript, ending above the line's own text)
    let above: DOMRect | null = null, bottom = 0
    walker.currentNode = element
    for (let node = walker.previousNode(); node; node = walker.previousNode()) {
      const text = node.textContent ?? ''
      for (let i = text.length - 1; i >= 0; i--) {
        range.setStart(node, i); range.setEnd(node, i + 1)
        const r = this.rectOf(range)
        if (r.height === 0) continue
        const isInFragment = r.left <= fragment.right && r.right >= fragment.left
        if (above ? !isInFragment || r.bottom <= above.top : !isInFragment) return Math.max(top, above ? bottom : fragment.top)
        if (!above && (r.top + r.bottom) / 2 >= top) continue
        above ??= r
        bottom = Math.max(bottom, r.bottom)
      }
    }
    if (above) return Math.max(top, bottom)
    return Math.max(top, fragment.top)
  }

  /**
   * The bottom of the line box holding an inline element: the next line's text top in its block (a character below the element),
   * else the bottom of the block's fragment holding it, less its bottom padding and border. A run's own box is shorter than an
   * exact or multiple line.
   */
  private lineBottom(element: HTMLElement, rect: DOMRect): number {
    const block = element.closest('p, li, td, th, div') as HTMLElement | null
    if (!block) return rect.bottom
    const { top: rowTop, bottom: rowBottom, middle } = this.rowOf(block, element, rect)
    // the block's fragment in the reference's column: a character outside it is in the next column
    const fragment = [...this.rectsOf(block)].find(f => holdsPart(f, rect))
    const document = element.ownerDocument
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
    walker.currentNode = element
    const range = document.createRange()
    /** The last line of the block's part in the column, the text after it (`after`) in the next one. Before a break Chromium makes that part as high as the column: the line's own bottom then. */
    const endOfPart = (after: Node | null) => {
      const bottom = this.fragmentBottom(block, rect), isAhead = (one: Node, other: Node) => (one.compareDocumentPosition(other) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
      if (![...block.querySelectorAll(BREAKING)].some(mark => isAhead(element, mark) && (!after || isAhead(mark, after)))) return bottom
      const lineHeight = parseFloat(getComputedStyle(element.parentElement!).lineHeight)
      return Math.min(bottom, rowBottom + Math.max(0, (lineHeight || 0) - (rowBottom - rowTop)) / 2)
    }
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const text = node.textContent ?? ''
      for (let i = 0; i < text.length; i++) {
        range.setStart(node, i); range.setEnd(node, i + 1)
        const r = this.rectOf(range)
        if (r.height === 0) continue
        if (r.top < rowTop - 1 || (fragment && (r.left > fragment.right || r.right < fragment.left))) return endOfPart(node)
        if (r.top <= middle) continue                                   // the reference's own row
        // the next line's text top: a body ending there holds the reference's line box (its text no taller than its line) and
        // not the next line's
        return r.top
      }
    }
    return endOfPart(null)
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
      if (holdsPart(fragment, rect))
        return fragment.bottom - parseFloat(style.paddingBottom) - parseFloat(style.borderBottomWidth)
    return rect.bottom
  }

  /**
   * The height from a note's top to the first place it may be cut at (mayCut), all of it when there is none: the least of a note a page
   * takes. Word's PDF of test-data/paged-real/hon-yosef.doc page 4 leaves note 13 out whole with room for one of its 10 pt lines
   * (19 pt) and puts another body line instead; test-data/paged-notes/*-v1.docx (one-line note paragraphs) cut a note anywhere.
   */
  noteFirstPieceHeight(html: string, width: number): number {
    const { note, lines } = this.noteLines(html, width), height = this.rectOf(note).height
    this.measured[MeasuredKind.Note]! += height
    this.measuredColumns[MeasuredKind.Note]! += height
    this.probe.textContent = ''
    const next = lines.findIndex((_, at) => at > 0 && mayCut(lines, at))
    return next > 0 ? lines[next - 1]!.bottom : height
  }

  /** A note's body laid out at `width` in the probe, and its lines of text, top to bottom, px below its top. */
  private noteLines(html: string, width: number): { note: HTMLElement; lines: NoteLine[]; characters: (find: (rect: DOMRect) => boolean) => { node: Text; at: number } | null } {
    this.probed = null
    this.probe.style.setProperty('--paged-body-height', NOTE_SPACE_LIMIT)
    this.readZoom(this.probe)
    this.probe.style.width = `${width}px`
    const note = this.probe.ownerDocument.createElement('div')
    note.className = 'paged-note word-document'
    note.innerHTML = html
    this.probe.replaceChildren(note)
    this.decorate(note)
    const top = this.rectOf(note).top, lines: NoteLine[] = [], range = this.probe.ownerDocument.createRange(), texts = textNodes(note)
    for (const { node } of texts) {
      if (!node.data.trim()) continue
      range.selectNodeContents(node)
      for (const rect of this.rectsOf(range)) {
        if (rect.height === 0) continue
        // one line: boxes overlapping by more than 2 px (a superscript note mark rides its line; lines' boxes barely touch)
        const line = lines.find(one => Math.min(one.bottom, rect.bottom - top) - Math.max(one.top, rect.top - top) > 2)
        if (!line) {
          const paragraph = node.parentElement!.closest<HTMLElement>('td, th, p, h1, h2, h3, h4, h5, h6')
          lines.push({ top: rect.top - top, bottom: rect.bottom - top, paragraph: paragraph && note.contains(paragraph) && !paragraph.matches('td *, th *, td, th') ? paragraph : null })
        }
        else { line.top = Math.min(line.top, rect.top - top); line.bottom = Math.max(line.bottom, rect.bottom - top) }
      }
    }
    lines.sort((a, b) => a.top - b.top)
    const characters = (find: (rect: DOMRect) => boolean) => {
      for (const { node } of texts) for (let i = 0; i < node.data.length; i++) {
        if (/[\s\p{M}]/u.test(node.data[i]!)) continue
        range.setStart(node, i); range.setEnd(node, i + 1)
        const rect = this.rectOf(range)
        if (rect.height > 0 && find(rect)) return { node, at: i }
      }
      return null
    }
    return { note, lines, characters }
  }

  /**
   * Where a note shown from `from` down to at most `limit` px is cut: between two of its lines (LibreOffice splits a note's text frame between lines
   * too, SwTextFrame::SplitFrame), where its paragraphs' widow and orphan control and keep lines let it (mayCut). `goesOn`: the note began on
   * a page before and is the first here; the paragraph at `from` is cut at any line then (widorp.cxx, the WidowsAndOrphans constructor: bResetFlags
   * in a footnote away from its reference). `limit` itself in a note without text; `from` when nothing may stay.
   */
  noteCut(html: string, width: number, limit: number, from = 0, goesOn = false): number {
    const { lines } = this.noteLines(html, width)
    this.probe.textContent = ''
    const free = goesOn ? lines.find(line => line.bottom > from + 0.5)?.paragraph : undefined
    let next = lines.findIndex(line => line.bottom > limit + 0.5)
    if (next < 0) return limit
    while (next > 0 && lines[next - 1]!.bottom > from + 0.5 && lines[next]!.paragraph !== free && !mayCut(lines, next)) next--
    if (next === 0 || lines[next - 1]!.bottom <= from + 0.5) return from
    return Math.min(limit, Math.max(lines[next - 1]!.bottom, lines[next]!.top))
  }

  /** The place in a note laid out at `width` of the line that begins `shown` px below its top at `otherWidth`: a note goes on on a page of another width. */
  notePlaceAt(html: string, otherWidth: number, shown: number, width: number): number {
    const before = this.noteLines(html, otherWidth), top = this.rectOf(before.note).top
    const character = before.characters(rect => (rect.top + rect.bottom) / 2 - top > shown)
    const index = character === null ? -1 : textNodes(before.note).findIndex(run => run.node === character.node), at = character?.at ?? 0
    const after = this.noteLines(html, width)
    let place = shown
    if (index >= 0) {
      const { node } = textNodes(after.note)[index]!, range = this.probe.ownerDocument.createRange()
      range.setStart(node, at); range.setEnd(node, at + 1)
      const rect = this.rectOf(range), noteTop = this.rectOf(after.note).top, middle = (rect.top + rect.bottom) / 2 - noteTop
      place = after.lines.find(line => line.top <= middle && line.bottom >= middle)?.top ?? rect.top - noteTop
    }
    this.probe.textContent = ''
    return place
  }

  /** The characters and the height of block `index` of the flow measured last. */
  endOfBlock(index: number, sections: PagedSection[], geometry: PageGeometry): { text: number; height: number } {
    const block = this.box.querySelector<HTMLElement>(`.paged-block[data-block="${index}"]`)
    return { text: block ? textNodes(block).at(-1)?.end ?? 0 : 0, height: this.blockHeight(index, sections, geometry) }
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
    this.probe.replaceChildren(note)
    this.decorate(note)
    const height = this.rectOf(note).height
    this.measured[MeasuredKind.Note]! += height
    this.measuredColumns[MeasuredKind.Note]! += height
    this.probe.textContent = ''
    return height
  }

  /**
   * The empty pages among the columns [column, first) before `block`, which starts in `first`. A break's mark stands at the
   * top of the column it begins: the content after the last one belongs there, the columns before it are empty pages (breaks in a row). A column past it is none: Chromium leaves it when paragraphs that keep together for more than a page
   * follow a page break - the end of the break's paragraph, without height, stands above them, so they are moved on once more.
   */
  private blankColumns(box: HTMLElement, block: HTMLElement, column: number, first: number, columnOf: (rect: DOMRect) => number): number {
    if (block.classList.contains('paged-break-before') || !block.classList.contains('paged-keep-next')) return first - column
    let last = column
    for (const mark of box.querySelectorAll<HTMLElement>(BREAKING)) {
      if (!(mark.compareDocumentPosition(block) & Node.DOCUMENT_POSITION_FOLLOWING)) break
      if (!mark.closest('td, th')) last = Math.max(last, columnOf(this.rectOf(mark)))
    }
    return Math.min(first - column, last - column)
  }

  /** Where block `index`, cut by a page, continues in `column`: the first character (or leaf element) laid out there. */
  private splitStart(block: HTMLElement, index: number, column: number, pitch: number, boxLeft: number, boxTop: number,
                     sections: PagedSection[], geometry: PageGeometry, bodyHeight: number, hiddenAbove = 0): PageStart {
    const inColumn = (rect: DOMRect | null) => rect !== null && this.columnAt(rect, boxLeft, pitch) >= column
    const texts = textNodes(block)
    const total = texts.length === 0 ? 0 : texts[texts.length - 1]!.end
    // the smallest offset in [from, to) whose character lies in `column` or later; DOM order follows page order inside a
    // paragraph, a table row that is not split, or one cell
    const hasRowsBelow = block.querySelector('.paged-row-below') !== null
    const search = (from: number, to: number): number => {
      let low = from, high = to
      while (low < high) {
        const middle = (low + high) >> 1
        // (in a row left out below: on a later page. One left out above has no box either, and stands before)
        if (hasRowsBelow && runAt(texts, middle)?.node.parentElement?.closest('.paged-row-below')) { high = middle; continue }
        const rect = this.characterRect(texts, middle) ?? this.characterRectBefore(texts, middle)
        if (rect === null) { low = middle + 1; continue }
        if (inColumn(rect) || isCutLine(rect, middle)) high = middle; else low = middle + 1
      }
      return low
    }
    // A browser that cuts rows anywhere (pagedFlow.ts cutsRowsAnywhere) now and then leaves a line that does not fit at the foot of its cell all the same, its paragraph
    // in two pieces (Chromium 131: where a row before it was cut within its padding), and moves that line when it draws the page alone: it was on neither page. It begins the
    // next page, which gets a layout of its own (beginsPass). A line's box, not its letters: those of an exact line may reach over its end
    let hasCutLine = false
    const isCutLine = (rect: DOMRect, offset: number) => {
      if (cutRow === null || !cutsRowsAnywhere(block.ownerDocument) || rect.bottom - boxTop <= bodyHeight + 1 || this.columnAt(rect, boxLeft, pitch) !== column - 1) return false
      const element = texts.find(run => run.end > offset)?.node.parentElement
      const lineHeight = element ? Math.min(rect.height, parseFloat(getComputedStyle(element).lineHeight) || Number.POSITIVE_INFINITY) : rect.height
      const isCut = (rect.top + rect.bottom + lineHeight) / 2 - boxTop > bodyHeight + 1
      hasCutLine ||= isCut
      return isCut
    }
    const ranges: [number, number][] = []
    let repeatsHeader: HTMLTableRowElement | null = null
    let cutRow: HTMLTableRowElement | null = null
    let keptRun: HTMLTableRowElement | null = null
    /** The text above a place without text in a cut row: all of the row's (none of it goes on, or the page would start at it). */
    let textAbove: number | null = null
    let best: PageStart | null = null
    /** There the rest of a table, or of its cut row, can go on higher or lower in this pass than the page draws it (a row higher than its text, whose line stands on this page whole):
     * what follows, and the page's end, stood elsewhere after an edit than in a fresh layout. Such a page is laid out from its own start. */
    const isCutElsewhere = (y0: number) => {
      if (y0 <= 0 || rows.length === 0 || !cutsRowsAnywhere(block.ownerDocument)) return false
      const heightHere = (part: Element) => [...this.rectsOf(part)].reduce((sum, rect) => inColumn(rect) ? sum + rect.height : sum, 0)
      const endsHere = !block.querySelector('.paged-rows-outside') && [...this.rectsOf(block)].every(rect => rect.height === 0 || this.columnAt(rect, boxLeft, pitch) <= column)
      if (!endsHere && (!cutRow || heightHere(cutRow) >= geometry.bodyHeight)) return false
      const whole = this.wholeOf(block) ?? this.probeOf(block, index, sections, geometry), top = this.rectOf(whole).top
      if (endsHere) return Math.abs(heightHere(block) - (this.rectOf(whole).bottom - top - y0)) > 0.5
      const row = this.wholeRowOf(block, whole, cutRow!)
      return row !== undefined && Math.abs(heightHere(cutRow!) - (this.rectOf(row).bottom - top - y0)) > 0.5
    }
    const ownPass = (y0: number) => (hasCutLine || isCutElsewhere(y0) ? { beginsPass: true } : {})
    let cells: CutCell[] = [], isPassOfItsOwn = false, cellsAt: ((y0: number) => CutCell[]) | null = null
    const rows = [...block.querySelectorAll<HTMLTableRowElement>('tr')].filter(row => !row.closest('.paged-repeated-header'))
    if (rows.length > 0) {
      // a table: the first row with a piece in the column; a row cut by the page is searched cell by cell
      // the block's own table: rows of a table nested in a cell are searched as that cell's text
      const table = block.querySelector('table:not(.paged-repeated-header, .paged-repeated-header *)')
      const row = [...rows].find(r => r.closest('table') === table && [...this.rectsOf(r)].some(rect => rect.height > 0 && inColumn(rect)))
      if (row) {
        // cells of earlier rows whose row span reaches this row continue on this page too (LibreOffice tabfrm.cxx:1517-1539,
        // GetLayoutRowSpan 6669-6681): the page starts inside them as inside a cut row - one whose lines all stand on the page before
        // too, past the end of the rows there (they are not to be shown again)
        const pastRows = cellsPastTheirRows(row, cell => this.contentPieces(cell).some(inColumn))
        const spanning = [...spanningCells(row), ...pastRows], isRowBelow = [...this.rectsOf(row)].every(rect => rect.height === 0 || inColumn(rect))
        const isWhole = spanning.length === 0 && isRowBelow
        if (!isWhole) {
          cutRow = row
          const cut = this.cutRowStart(block, index, row, [...row.cells, ...spanning], texts, search, isCutLine, rect => this.columnAt(rect, boxLeft, pitch) - column, boxTop, sections, geometry)
          textAbove = cut.textAbove
          cells = cut.cells
          if (cut.y0 === null) cellsAt = cut.cellsAt
          // a merged cell's lines moved down by the page's end do not lengthen its rows in this pass (they run on over the rows below); from
          // the page's own start they are laid out anew
          isPassOfItsOwn = cut.hasMergedCells
          if (cut.y0 !== null) best = { block: index, offset: cut.offset ?? placeOffset(cut.textAbove, cut.y0), y0: cut.y0 }
        } else { const range = textRange(texts, row); if (range) ranges.push(range) }
        // the first row of a run that keeps: what it keeps with may be the text after the table, which the page before does not hold
        // when it is drawn, so the start itself says that page ends here (an edit of that text lays the page before out again too)
        if (isRowBelow && row.classList.contains('paged-row-keep') && !row.previousElementSibling?.classList.contains('paged-row-keep')) keptRun = row
        // a whole row after the table's leading header rows: the page repeats them on top (buildFlow), unless they leave no room for it
        if (isWhole && headerRowCount(row) > 0) { if (this.keepsHeader(row, null, geometry)) repeatsHeader = row }
      }
    } else if (total > 0) ranges.push([0, total])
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
    for (const [from, to] of ranges) {
      const offset = search(from, to)
      if (offset >= to) continue
      const fragmentRect = this.characterRect(texts, offset)
      if (!fragmentRect) continue
      const isCut = isCutLine(fragmentRect, offset)
      const lineOffset = isCut ? 0 : fragmentRect.top - boxTop       // the line's place below the column top
      // a page starting at a whole row after the table's header rows starts at the row: y0 is 0 whatever the probe says
      const rowStart = repeatsHeader ? textRange(texts, repeatsHeader)?.[0] : undefined
      const known = rowStart === offset ? 0 : rows.length === 0 && !hasFloatDrawing(block) ? this.paragraphY0(block, column, pitch, boxLeft, fragmentRect, lineOffset) : null
      const y0 = known !== null && !this.verifyY0 ? known
        : this.probeTop(block, index, sections, geometry, probe => this.characterRect(this.textsOf(probe), offset), lineOffset)
      if (known !== null && this.verifyY0) { this.y0Checks[0]!++; if (y0 === null || (rowStart !== offset && Math.abs(y0 - known) > 1e-6)) this.y0Checks[1]!++ }
      if (y0 !== null) best = { block: index, offset, y0 }
    }
    // a page starting inside a cut row (or a merged cell running on) after the table's header rows: they are repeated on top
    // of it too (LibreOffice tabfrm.cxx:1470); buildFlow clips the block's part above y0 under them
    if (best && !repeatsHeader && cutRow && headerRowCount(cutRow) > 0 && best.y0 > 0 && this.keepsHeader(cutRow, this.rowRest(block, cutRow, best.y0), geometry)) return { ...best, offset: insideOffset(best.offset, best.y0), repeatsHeader: true, ...(keptRun ? { endsPageBefore: true } : {}), ...withCells(cells), ...ownPass(best.y0) }
    if (best && repeatsHeader) {
      const range = textRange(texts, repeatsHeader)
      if (range && best.offset === range[0]) return { block: index, offset: insideOffset(best.offset, 0), y0: 0, repeatsHeader: true, ...(keptRun ? { endsPageBefore: true } : {}) }
    }
    // (text that begins the block's text but not the block: after a picture, or the line of a paragraph mark after its break)
    if (best && keptRun && (cutRow || best.offset === ranges[0]?.[0])) best = { ...best, endsPageBefore: true }
    if (best) best = { ...best, offset: insideOffset(best.offset, rows.length > 0 ? best.y0 : null) }
    if (best) return { ...best, ...withCells(cells), ...(isPassOfItsOwn ? { beginsPass: true } : ownPass(best.y0)) }
    // no text there (a picture, an empty cell): the first leaf element laid out in the column
    const leaves = [...block.querySelectorAll<HTMLElement>('*')].filter(element => element.childElementCount === 0 && !element.closest('.paged-repeated-header, .paged-rows-outside, .paged-column-passed, .paged-line-moves, colgroup'))
    // (the break the page begins after has no height: it is the start where nothing with a height stands after it. A line of no height, a blank alone in a paragraph
    // without a strut, has no box in Chromium up to 137, and the block's piece before the break is as high as its column there: the page began that much too low)
    const mark = leaves.findIndex(leaf => leaf.matches(BREAKING) && inColumn(this.rectOf(leaf)))
    const begins = leaves.findIndex(leaf => { const rect = this.rectOf(leaf); return rect.height > 0 && inColumn(rect) })
    for (const leaf of [begins >= 0 ? begins : mark]) {
      if (leaf < 0) continue
      const rect = this.rectOf(leaves[leaf]!)
      const y0 = this.probeTop(block, index, sections, geometry, probe => { const twin = this.twinOf(block, probe, leaves[leaf]!); return twin ? this.rectOf(twin) : null }, rect.top - boxTop)
      const above = textAbove ?? texts.filter(run => leaves[leaf]!.compareDocumentPosition(run.node) & Node.DOCUMENT_POSITION_PRECEDING).at(-1)?.end ?? 0
      // (blanks alone after a break begin the page as text does: a place beside the text before would be one before that break, which then broke the page again)
      const blanks = cutRow ? null : leaves[leaf]!.matches(BREAKING) ? (above < total ? above : null) : textRange(texts, leaves[leaf]!)?.[0] ?? null
      return { block: index, offset: blanks !== null ? insideOffset(blanks, rows.length > 0 ? y0 ?? 0 : null) : placeOffset(above, y0 ?? 0), y0: y0 ?? 0, ...withCells(cellsAt?.(y0 ?? 0) ?? cells), ...ownPass(y0 ?? 0) }
    }
    // no text and no leaf there (an empty paragraph's height is its min-height, which Chromium splits anywhere): the heights
    // of the block's pieces in the columns before, each piece in its column by the same rule as the pass's columns (its
    // middle; by its left edge a piece starting left of its column counted as shown before, and the page lost that part of
    // the block - the next pass then laid the page out higher than the pass that went on through it). The offset names the
    // page's place in the block by its distance below the block's top (the part shown on pages before this pass, hiddenAbove,
    // counted too) - never by the pass's columns, so the same page gets the same start whichever pass measures it, and later
    // pages of the block get larger offsets (compareStarts orders them)
    // (in a row whose cells all end on the page before, its height alone goes on: at its place in the block laid out whole, as a nested
    // table's row in cutRowStart. This page may stand under repeated header rows, and the rows between are not in its layout)
    const row = cutRow
    if (row) {
      const shown = [...this.rectsOf(row)].reduce((sum, rect) => inColumn(rect) ? sum : sum + rect.height, 0)
      const y0 = this.probeTop(block, index, sections, geometry, probe => { const whole = this.wholeRowOf(block, probe, row); return whole ? this.rectOf(whole) : null }, -shown)
      if (y0 !== null) return { block: index, offset: placeOffset(textAbove ?? total, y0), y0, ...withCells(cellsAt?.(y0) ?? cells), ...ownPass(y0) }
    }
    let y0 = 0
    for (const rect of this.rectsOf(block)) if (!inColumn(rect)) y0 += rect.height
    return { block: index, offset: placeOffset(textAbove ?? total, hiddenAbove + y0), y0, ...withCells(cells), ...ownPass(hiddenAbove + y0) }
  }

  /**
   * Where a page begins in a row cut by the page before it, cell by cell: `cells` are the row's own and the merged ones of rows above that
   * run on in it, `isCutLine` a line at the foot of the page before that begins this one, `columnsOn` how many columns after the page's first one a box lies (below 0: on a page before). `y0`: the highest place
   * a cell goes on from, in the block laid out whole (null: none does); `offset`: the smallest text offset one goes on from, which grows from
   * page to page whichever cell is the highest (compareStarts); `cells`: how much further up each other cell's content goes, a cell with
   * nothing left all of the way (PageStart.cells), `cellsAt` the same for a place where only the row's height goes on; `hasMergedCells`: one of them is a merged cell. A table in a cell is cut the same way, row and cells.
   */
  private cutRowStart(block: HTMLElement, index: number, cutRow: HTMLTableRowElement, cells: HTMLTableCellElement[], texts: TextRun[], search: (from: number, to: number) => number,
                      isCutLine: (rect: DOMRect, offset: number) => boolean, columnsOn: (rect: DOMRect) => number, boxTop: number, sections: PagedSection[], geometry: PageGeometry): { y0: number | null; offset: number | null; textAbove: number; cells: CutCell[]; hasMergedCells: boolean; cellsAt: (y0: number) => CutCell[] } {
    /** What a cell goes on with (null: nothing), read from the pass's own layout. */
    interface Rest { cell: HTMLTableCellElement; row?: HTMLTableRowElement; inner?: Rest[]; /** no text begins it: the characters before it */ textBefore?: number; element?: Element; text?: number; shownHeight?: number; lineOffset: number }
    const heights = (element: Element) => [...this.rectsOf(element)].filter(rect => rect.height > 0)
    let offset: number | null = null
    /** The text a cell goes on with: `element`'s, or without any in it the characters before it, where the cell has text after it. */
    const goesOnAt = (element: Element, cell: Element): Pick<Rest, 'textBefore'> => {
      const range = textRange(texts, element)
      if (range) { offset = Math.min(offset ?? Infinity, range[0]); return {} }
      const after = texts.find(run => cell.contains(run.node) && (element.compareDocumentPosition(run.node) & Node.DOCUMENT_POSITION_FOLLOWING))
      return after ? { textBefore: after.start } : {}
    }
    /** Its place below the page's top (0 where it lies on a later page still). */
    const lineOffsetOf = (rect: DOMRect) => columnsOn(rect) === 0 ? rect.top - boxTop : 0
    const goesOn = (rest: Rest): boolean => rest.element !== undefined || rest.text !== undefined || (rest.inner?.some(goesOn) ?? false)
    const restOf = (cell: HTMLTableCellElement, parent: Element = cell): Rest => {
      const isText = [...parent.childNodes].some(node => node.nodeType === Node.TEXT_NODE ? (node as Text).data.trim() !== '' : node instanceof (block.ownerDocument.defaultView ?? globalThis).HTMLElement && /^(SPAN|A|B|I|U|S|EM|STRONG|IMG|BR|SUP|SUB)$/.test(node.tagName))
      if (!isText) for (const child of parent.children) {
        const rects = heights(child)
        if (rects.length === 0 || columnsOn(rects[rects.length - 1]!) < 0) continue
        if (columnsOn(rects[0]!) >= 0) return { cell, element: child, lineOffset: lineOffsetOf(rects[0]!), ...goesOnAt(child, cell) }
        if (child instanceof (block.ownerDocument.defaultView ?? globalThis).HTMLTableElement) {
          const row = [...child.rows].find(one => heights(one).some(rect => columnsOn(rect) >= 0))
          if (!row) continue
          const rowRects = heights(row), spanning = [...spanningCells(row), ...cellsPastTheirRows(row, one => this.contentPieces(one).some(rect => columnsOn(rect) >= 0))]
          if (spanning.length === 0 && columnsOn(rowRects[0]!) >= 0) return { cell, element: row, lineOffset: lineOffsetOf(rowRects[0]!), ...goesOnAt(row, cell) }
          const inner = [...row.cells, ...spanning].map(one => restOf(one))
          const textBefore = textRange(texts, row)?.[1] ?? texts.filter(run => row.compareDocumentPosition(run.node) & Node.DOCUMENT_POSITION_PRECEDING).at(-1)?.end ?? 0
          if (inner.some(goesOn)) {
            // (a cell going on with an empty paragraph and no text after it: after this row's text, not after all the text of the row around the table)
            for (const one of inner) if (one.element) one.textBefore ??= textBefore
            return { cell, row, inner, lineOffset: 0 }
          }
          // all its cells hold stands on the page before, but not all of its height (w:trHeight): the page starts with what is left of it, after its text
          return { cell, element: row, shownHeight: rowRects.reduce((sum, rect) => columnsOn(rect) < 0 ? sum + rect.height : sum, 0), textBefore, lineOffset: 0 }
        }
        const inside = restOf(cell, child)
        if (inside.element || inside.text !== undefined || inside.inner || inside.shownHeight !== undefined) return inside
      }
      if (isText || !parent.childElementCount) {
        const range = textRange(texts, parent), from = range ? search(...range) : 0
        const rect = range && from < range[1] ? this.characterRect(texts, from) : null
        const picture = [...parent.querySelectorAll('img, svg, canvas, object')].find(one => { const box = this.rectOf(one); return box.height > 0 && columnsOn(box) >= 0 })
        if (rect && (columnsOn(rect) >= 0 || isCutLine(rect, from))) {
          // (a picture on a line of its own above that text, or on a page before it: the cell goes on with the picture)
          const above = picture && this.rectOf(picture)
          if (!above || columnsOn(above) > columnsOn(rect) || (columnsOn(above) === columnsOn(rect) && above.bottom > rect.top + 1)) { offset = Math.min(offset ?? Infinity, from); return { cell, text: from, lineOffset: lineOffsetOf(rect) } }
        }
        if (picture) return { cell, element: picture, lineOffset: lineOffsetOf(this.rectOf(picture)), ...goesOnAt(picture, cell) }
        // no text and no picture there: an element's height, which Chromium splits anywhere
        const pieces = parent === cell ? [] : heights(parent)
        if (pieces.some(rect => columnsOn(rect) >= 0)) return { cell, element: parent, shownHeight: pieces.reduce((sum, rect) => columnsOn(rect) < 0 ? sum + rect.height : sum, 0), lineOffset: 0, ...goesOnAt(parent, cell) }
      }
      return { cell, lineOffset: 0 }
    }
    const rests = cells.map(cell => restOf(cell))
    // the same places in the block laid out whole, the cells' contents at their tops
    const whole = this.probeOf(block, index, sections, geometry), wholeTop = this.rectOf(whole).top, wholeTexts = this.textsOf(whole)
    const numbers = cellNumbers(block), wholeCells = this.table?.clone === whole ? this.table.cells : blockCells(whole)
    // (they stay so while the next pages are cut in them too: another place each time would lay the table out again for every page)
    const asked = new Set<HTMLElement>()
    const view = block.ownerDocument.defaultView!
    const toTop = (list: Rest[]) => {
      for (const { cell, inner } of list) {
        const one = wholeCells[numbers.get(cell)!]!
        asked.add(one)
        if (view.getComputedStyle(one).verticalAlign !== 'top') { this.aligned.set(one, one.style.verticalAlign); one.style.verticalAlign = 'top' }
        if (inner) toTop(inner)
      }
    }
    toTop(rests)
    this.unalign(asked)
    /** Where a cell goes on, px below the whole block's top; null: nowhere. */
    const placeOf = (rest: Rest): number | null => {
      if (rest.inner) { const places = rest.inner.map(placeOf).filter(place => place !== null); return places.length > 0 ? Math.min(...places) : null }
      const rect = rest.text !== undefined ? this.characterRect(wholeTexts, rest.text) : rest.element ? this.rectOf(this.twinOf(block, whole, rest.element)!) : null
      const place = rect && rect.top - wholeTop - rest.lineOffset + (rest.shownHeight ?? 0)
      if (place !== null && rest.textBefore !== undefined) offset = Math.min(offset ?? Infinity, placeOffset(rest.textBefore, place))
      return place
    }
    const found: CutCell[] = []
    let hasMergedCells = false
    const hold = (cell: HTMLTableCellElement, rowHeight: number) => {
      const number = numbers.get(cell), known = found.find(one => one.cell === number)
      if (number === undefined) return
      if (known) known.rowHeight = rowHeight; else found.push({ cell: number, up: 0, rowHeight })
    }
    /**
     * The rows above `row` of a merged cell cut in it keep their heights in the whole block: a cell's content moved up asks less of them, and
     * what the page shows would stand higher than y0 says. `row` itself is named too (buildFlow rowsBegunWith), with the height it has there, but no more than
     * what is left of the merged cells asks of it beside the rows below. All of them or none: Chromium gives what a merged cell needs first to the rows without a height.
     */
    const holdRows = (row: HTMLTableRowElement, list: Rest[], y0: number) => {
      const above = [...spanningCells(row), ...cellsPastTheirRows(row, cell => this.contentPieces(cell).some(rect => columnsOn(rect) >= 0))].filter(cell => cell.rowSpan > 1)
      hasMergedCells ||= above.length > 0 || [...row.cells].some(cell => cell.rowSpan > 1)
      const [first] = row.cells
      if (above.length === 0 || !first || !numbers.has(first)) return
      if (found.length === 0 && heights(row).some(rect => columnsOn(rect) < 0)) return   // (nothing moved up, the row cut where the whole block has it)
      const wholeOf = (cell: HTMLTableCellElement) => wholeCells[numbers.get(cell)!]!, rowOf = (cell: HTMLTableCellElement) => this.rectOf(wholeOf(cell).parentElement!)
      const rows = [...row.closest('table')!.rows], indexOf = (cell: HTMLTableCellElement) => rows.indexOf(cell.parentElement as HTMLTableRowElement), at = rows.indexOf(row)
      for (const { cells: [first] } of rows.slice(Math.min(...above.map(indexOf)), at)) if (first && numbers.has(first)) hold(first, rowOf(first).height)
      const wholeRows = [...wholeOf(first).closest('table')!.rows], { top, bottom, height } = rowOf(first)
      const asked = Math.max(...above.map(cell => {
        const { lastElementChild } = wholeOf(cell), place = placeOf(list.find(rest => rest.cell === cell)!)
        const below = Math.max(0, this.rectOf(wholeRows[Math.min(indexOf(cell) + cell.rowSpan, rows.length) - 1]!).bottom - bottom)
        return place === null || !lastElementChild ? 0 : this.rectOf(lastElementChild).bottom - wholeTop - place - below
      }))
      // (nor less than the height the row itself has: tabfrm.cxx lcl_CalcMinRowHeight)
      const own = wholeOf(first).parentElement!.computedStyleMap().get('height')
      hold(first, Math.min(height, Math.max(own instanceof CSSUnitValue && own.unit === 'px' ? own.value : 0, y0 + asked - (top - wholeTop))))
    }
    /** The cells' contents that go further up than `y0`, those of a nested table's cells further than their own cell's. */
    const collect = (list: Rest[], y0: number) => {
      for (const rest of list) {
        const cell = wholeCells[numbers.get(rest.cell)!]!, last = cell.lastElementChild
        const place = placeOf(rest) ?? (last ? this.rectOf(last) : this.rectOf(cell)).bottom - wholeTop
        if (place - y0 > 0.25) found.push({ cell: numbers.get(rest.cell)!, up: place - y0 })
        if (rest.inner) { collect(rest.inner, Math.max(place, y0)); holdRows(rest.row!, rest.inner, Math.max(place, y0)) }
      }
    }
    const places = rests.map(placeOf).filter(place => place !== null)
    const y0 = places.length > 0 ? Math.max(0, Math.min(...places)) : null
    const cellsAt = (y0: number) => {
      collect(rests, y0)
      holdRows(cutRow, rests, y0)
      if (found.length === 0) found.push({ cell: numbers.get(cells[0]!)!, up: 0 })
      const [first] = cutRow.cells
      if (first && heights(cutRow).some(rect => columnsOn(rect) < 0)) {
        const number = numbers.get(first)!, known = found.find(({ cell }) => cell === number)
        if (known) known.isCut = true; else found.push({ cell: number, up: 0, isCut: true })
      }
      return found.sort((a, b) => a.cell - b.cell)
    }
    if (y0 !== null) cellsAt(y0)
    // (a row without text: the text above the row, or the start would stand before the rows above it)
    const textAbove = Math.max(texts.filter(run => cutRow.compareDocumentPosition(run.node) & Node.DOCUMENT_POSITION_PRECEDING).at(-1)?.end ?? 0, ...cells.map(cell => textRange(texts, cell)?.[1] ?? 0))
    return { y0, offset, textAbove, cells: found, hasMergedCells, cellsAt }
  }

  /** The cells of the block laid out whole whose contents stand at their tops for cutRowStart, and their own alignment. */
  private readonly aligned = new Map<HTMLElement, string>()
  /** ...as they were again, but for `kept`. */
  private unalign(kept?: Set<HTMLElement>): void {
    for (const [cell, value] of this.aligned) if (!kept?.has(cell)) { cell.style.verticalAlign = value; this.aligned.delete(cell) }
  }

  /** A row that is not split while it fits on a page: one that may not be, a repeated header row, one that keeps with the next (pagedFlow.ts CSS). */
  private staysWhole(row: HTMLTableRowElement): boolean {
    return !maySplit(row) || row.classList.contains('paged-row-whole')
  }

  /**
   * The row cut at the top of `column` that starts the next page whole instead: one that stays whole, or whose cut leaves a cell without a
   * line above it or nothing below it (isCutInVain), and fits on a page, below another row of its table on the page before or as the table's first. Chromium takes the last of the breaks a chain of keeping rows leaves it, inside such a row too;
   * Word breaks the chain above it (cases HeaderWhole, HeadersKeep, KeptRowInChain of word-pages.txt). A merged cell running into the
   * row: left to Chromium (not read from Word).
   */
  private rowToMoveWhole(block: HTMLElement, column: number, columnOf: (rect: DOMRect) => number, geometry: PageGeometry): HTMLTableRowElement | null {
    const table = block.querySelector<HTMLTableElement>('table:not(.paged-repeated-header, .paged-repeated-header *)')
    if (!table || block.parentElement?.classList.contains('paged-columns')) return null
    const pieces = (row: HTMLTableRowElement) => [...this.rectsOf(row)].filter(rect => rect.height > 0)
    let hasRowAbove = false
    for (const row of table.rows) {
      const rects = pieces(row)
      if (rects.length === 0) continue
      const first = columnOf(rects[0]!), last = columnOf(rects[rects.length - 1]!)
      if (last < column) { hasRowAbove = last === column - 1; continue }
      if (first !== column - 1 || (!hasRowAbove && row !== table.rows[0]) || spanningCells(row).length > 0 || !(this.staysWhole(row) || this.isCutInVain(row, column, columnOf))) return null
      return rects.reduce((sum, rect) => sum + rect.height, 0) <= geometry.bodyHeight + 0.5 ? row : null
    }
    return null
  }

  /**
   * What goes to the next page with `row` (rowToMoveWhole): the rows above that keep with it (tabfrm.cxx SwTabFrame::Split moves the cut back over
   * them); where no row stays above, the whole table, and the paragraphs that keep with it (Split leaves no table without a row, :1408-1417, and
   * MakeAll moves it on; flowfrm.cxx SwFlowFrame::CheckKeep). Pages: row-cut-in-vain-v1.fodt in libreoffice-pages.txt. As much of it as stands below the
   * page's top and fits on a page; `row` alone where that leaves nothing. Null: `row` is what the page begins with.
   */
  private chainAbove(row: HTMLTableRowElement, block: HTMLElement, column: number, columnOf: (rect: DOMRect) => number, boxTop: number, geometry: PageGeometry): HTMLElement | null {
    const rows = [...row.closest('table')!.rows], index = rows.indexOf(row), pieces = (one: Element) => [...this.rectsOf(one)].filter(rect => rect.height > 0)
    const isOnPage = (one: Element) => { const rects = pieces(one); return rects.length > 0 && columnOf(rects[0]!) === column - 1 }
    const isAtTop = (one: Element) => pieces(one)[0]!.top - boxTop <= 1
    let at = index, height = this.heightOf(row)
    while (at > 0 && rows[at - 1]!.classList.contains('paged-row-keep') && isOnPage(rows[at - 1]!)) height += this.heightOf(rows[--at]!)
    const alone = index > 0 ? row : null
    if (height > geometry.bodyHeight + 0.5) return alone
    if (at > 0) return isOnPage(rows[at - 1]!) ? rows[at]! : alone
    if (isAtTop(block)) return alone
    let first = block
    for (let before = first.previousElementSibling as HTMLElement | null; before?.matches('.paged-block.paged-keep-next') && before.firstElementChild?.tagName !== 'TABLE' && isOnPage(before) && !isAtTop(before);
         before = first.previousElementSibling as HTMLElement | null) {
      height += this.heightOf(before)
      if (height > geometry.bodyHeight + 0.5) return block
      first = before
    }
    // (a title at the page's top, or with a page break in it, stays there: tablesApartFromTitles)
    const before = first.previousElementSibling as HTMLElement | null
    return first.querySelector(BREAKING) || before?.matches('.paged-block.paged-keep-next') && before.firstElementChild?.tagName !== 'TABLE' ? block : first
  }

  /**
   * Whether the cut of `row` at the top of `column` leaves a cell with none of its content above it, or no cell with any below it (a row of a
   * least height higher than its text): LibreOffice's split of the row fails then (tabfrm.cxx lcl_RecalcSplitLine, checks 2 to 4) and its second
   * try splits no row (SwTabFrame::MakeAll bTryToSplit = false). Not asked where a cell's content does not stand at its top.
   */
  private isCutInVain(row: HTMLTableRowElement, column: number, columnOf: (rect: DOMRect) => number): boolean {
    const view = row.ownerDocument.defaultView!, columns = (one: Element) => [...this.rectsOf(one)].filter(rect => rect.height > 0).map(columnOf)
    let hasBelow = false, isLeftBare = false
    for (const cell of row.cells) {
      if (!cell.firstElementChild) continue
      if (!['top', 'baseline'].includes(view.getComputedStyle(cell).verticalAlign)) return false
      const first = columns(cell.firstElementChild), last = columns(cell.lastElementChild!)
      if (first.length > 0 && first[0]! >= column) isLeftBare = true
      if (last.length > 0 && last.at(-1)! >= column) hasBelow = true
    }
    return isLeftBare || !hasBelow
  }

  /**
   * The first of the rows at the end of a table that keep with `block`, the text after it, when that starts at the top of `column` and
   * left them on the page before, below another row: they go with it (case LastKeeps of word-pages.txt). Chromium moves them so in a table
   * that starts on that page, and leaves them behind in one that goes on from an earlier page.
   */
  private rowsKeptWith(block: HTMLElement, column: number, columnOf: (rect: DOMRect) => number): HTMLTableRowElement | null {
    const before = block.previousElementSibling as HTMLElement | null
    if (!before?.dataset.block || block.parentElement?.classList.contains('paged-columns')) return null
    const table = before.querySelector<HTMLTableElement>('table:not(.paged-repeated-header, .paged-repeated-header *)')
    if (!table || table.parentElement?.closest('table') || block.matches('.paged-new-page, .paged-break-before, .paged-own-page') || block.firstElementChild?.hasAttribute('data-page-break-before')) return null
    const rows = [...table.rows], onPage = (row: HTMLTableRowElement | undefined) => row !== undefined && [...this.rectsOf(row)].some(rect => rect.height > 0 && columnOf(rect) === column - 1)
    let at = rows.length
    while (at > 0 && rows[at - 1]!.classList.contains('paged-row-keep')) at--
    const first = rows[at]
    // only rows wholly on that page, a row that does not keep above them on it
    if (!first || !onPage(first) || !onPage(rows[at - 1]) || columnOf([...this.rectsOf(first)].find(rect => rect.height > 0)!) !== column - 1) return null
    return spanningCells(first).length === 0 ? first : null
  }

  /** The page start at the top of `row`: under the table's repeated header rows, or at its place in the block where they are left out. */
  private rowStart(row: HTMLTableRowElement, block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry): PageStart | null {
    const range = textRange(textNodes(block), row)
    if (!range) return null
    if (headerRowCount(row) > 0 && this.keepsHeader(row, null, geometry)) return { block: index, offset: insideOffset(range[0], 0), y0: 0, repeatsHeader: true }
    const y0 = this.rowPlace(block, index, range[0], sections, geometry)
    return y0 === null ? null : { block: index, offset: insideOffset(range[0], y0), y0 }
  }

  /** The place in the whole block of the row whose text starts at `offset`. */
  private rowPlace(block: HTMLElement, index: number, offset: number, sections: PagedSection[], geometry: PageGeometry): number | null {
    return this.probeTop(block, index, sections, geometry, probe => {
      if (this.table?.clone === probe) { const row = this.table.rowAt(offset); return row ? this.rectOf(row) : null }
      const texts = textNodes(probe)
      const row = [...probe.querySelectorAll<HTMLTableRowElement>('tr')].find(one => textRange(texts, one)?.[0] === offset)
      return row ? this.rectOf(row) : null
    }, 0)
  }

  /** The height left of `row` below `y0` of the whole block (its probe laid out; as in the pass otherwise). */
  private rowRest(block: HTMLElement, row: HTMLTableRowElement, y0: number): number {
    const clone = this.wholeOf(block), whole = clone && this.wholeRowOf(block, clone, row)
    return whole ? this.rectOf(whole).bottom - this.rectOf(clone).top - y0 : this.heightOf(row)
  }

  /** The boxes of a cell's last paragraph or table (the cell's own box ends with its rows). */
  private contentPieces(cell: HTMLTableCellElement): DOMRect[] {
    return cell.lastElementChild ? [...this.rectsOf(cell.lastElementChild)].filter(rect => rect.height > 0) : []
  }

  /** The height of a row, one that is not in the layout (tableWindow.ts) too. */
  private wholeHeightOf(row: HTMLTableRowElement): number {
    const block = row.classList.contains('paged-row-outside') ? row.closest<HTMLElement>('.paged-block') : null, clone = block && this.wholeOf(block)
    const whole = clone && this.wholeRowOf(block, clone, row)
    return whole ? this.rectOf(whole).height : this.heightOf(row)
  }

  private heightOf(element: Element): number { return [...this.rectsOf(element)].reduce((sum, rect) => sum + rect.height, 0) }

  /**
   * The height of the header rows of `row`'s table and of the least of `row` that stands under them: all of a row that stays whole
   * (`rest`: what the page before left of it), the first line of another. Read from the pass's own layout.
   */
  private heightUnderHeader(row: HTMLTableRowElement, rest: number | null): number {
    const table = row.closest('table')!
    const headers = [...table.rows].filter(one => one.closest('table') === table).slice(0, headerRowCount(row)).reduce((sum, one) => sum + this.wholeHeightOf(one), 0)
    const whole = rest ?? this.heightOf(row)
    if (!maySplit(row)) return headers + whole
    const texts = textNodes(row)
    // (a first line in a nested table's row that is left out has no box in the pass: tableWindow.ts)
    const isOutside = texts[0]?.node.parentElement?.closest('.paged-row-outside, .paged-rows-outside') != null, block = isOutside ? row.closest<HTMLElement>('.paged-block') : null
    const clone = block && this.wholeOf(block), twin = clone && this.wholeRowOf(block, clone, row)
    const shown = twin ? textNodes(twin) : texts, first = shown.length > 0 ? this.characterRect(shown, 0) : null
    if (!first) return headers + whole
    const lineHeight = parseFloat(row.ownerDocument.defaultView!.getComputedStyle(shown[0]!.node.parentElement!).lineHeight) || first.height
    return headers + Math.min(whole, Math.max(lineHeight, first.height))
  }

  /**
   * Whether a page that starts at `row` (inside it, `rest` of it left) repeats the table's header rows. LibreOffice leaves them out on a
   * page where a row that may not split does not fit under them (SwTabFrame::Split bFollowOmitsHeadline, tabfrm.cxx:1433-1435, and
   * RowFitsUnderHeadline, :6864-6875: every row that may split keeps them, one that keeps with the next too, whatever its height), and
   * where they leave no room for a line of a row that may: Split then fails, its second try splits no row and sets bOmitHeadline
   * (:1315-1316) - so the page always goes on. (24.2 has none of it: it gives up the header rows for good, or cuts the row off.)
   */
  private keepsHeader(row: HTMLTableRowElement, rest: number | null, geometry: PageGeometry): boolean {
    return this.heightUnderHeader(row, rest) <= geometry.bodyHeight + 0.5
  }

  /**
   * `start`, a page that repeats header rows, without them (PagedLayout.measurePass, when the page made no progress with them): at its
   * row's place in the whole block. The box holds the block, laid out from `start`.
   */
  withoutHeader(start: PageStart, sections: PagedSection[], geometry: PageGeometry): PageStart {
    const { repeatsHeader: _, ...plain } = start
    if (start.y0 > 0) return plain
    const block = this.box.querySelector<HTMLElement>(`.paged-block[data-block="${start.block}"]`)
    const y0 = block && this.rowPlace(block, start.block, start.offset < 0.5 ? 0 : start.offset, sections, geometry)
    return { ...plain, y0: y0 ?? 0 }
  }

  /** The height of block `index` of the box laid out whole. */
  blockHeight(index: number, sections: PagedSection[], geometry: PageGeometry): number {
    const block = this.box.querySelector<HTMLElement>(`.paged-block[data-block="${index}"]`)
    if (!block) return 0
    this.probeTop(block, index, sections, geometry, probe => this.rectOf(probe), 0)
    return this.rectOf(this.wholeOf(block)!).height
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
    const above = exact(style.marginTop) + exact(style.borderTopWidth) + exact(style.paddingTop)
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
    this.unalign()
    const clone = this.probeOf(block, index, sections, geometry), rect = find(clone), top = this.rectOf(clone).top
    return rect === null ? null : Math.max(0, rect.top - lineOffset - top)
  }

  /** `block` laid out whole in the probe (probeTop). */
  private probeOf(block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry): HTMLElement {
    let clone = this.wholeOf(block)
    const width = `${innerWidth(sections[sectionIndexAt(sections, index)]!, geometry.bodyWidth)}px`
    const item = !clone && block.querySelector(':scope > table, :scope > .paged-cut-rest > div > table') && this.items.find(one => !one.kept && one.index === index)
    if (item) {
      // a table: the next pass starts in it
      if (!this.isTableOf(index, item.html, width)) this.knowTable(index, item.html, width, sections)
      this.table!.block = block
      clone = this.table!.clone
    }
    if (!clone) {
      const probe = this.probe
      probe.style.width = width
      probe.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)     // (a note measured in it had another limit)
      clone = block.cloneNode(true) as HTMLElement
      clone.style.marginTop = ''
      // a block that repeats header rows over a cut row: probed as the plain block (its own content, unshifted)
      const rest = clone.querySelector(':scope > .paged-cut-rest')
      if (rest) clone.replaceChildren(...(rest.firstElementChild?.childNodes ?? []))
      // the rows before the page's own, hidden under repeated header rows (repeatHeaderRows): y0 is a place in the whole block
      for (const row of clone.querySelectorAll('.paged-row-shown-before')) row.classList.remove('paged-row-shown-before')
      // (nor the part of its cells shown on the page before)
      for (const part of clone.querySelectorAll('.paged-cut-cell, .paged-row-held, .paged-cell-over')) part.classList.remove('paged-cut-cell', 'paged-row-held', 'paged-cell-over')
      removeFloatDrawing(clone)                                 // as the next page draws the block: no line of it moved, no object lifted
      clone.classList.remove('paged-new-page', 'paged-break-before')
      if (block.parentElement?.classList.contains('paged-columns')) clone.dir = block.parentElement.dir
      probe.replaceChildren(clone)
      this.probed = { block, clone }
      const height = this.rectOf(clone).height
      this.measured[MeasuredKind.SplitProbe]! += height
      this.measuredColumns[MeasuredKind.SplitProbe]! += height
    }
    return clone
  }

  /** The nearest character with a box before `offset` (up to 16 back), for a search that landed on spaces. */
  private characterRectBefore(texts: TextRun[], offset: number): DOMRect | null {
    for (let back = 1; back <= 16 && offset - back >= 0; back++) {
      const run = texts.find(r => offset - back >= r.start && offset - back < r.end)
      if (!run) continue
      const i = offset - back - run.start
      if (/[\s\p{M}]/u.test(run.node.data[i]!)) continue
      this.range.setStart(run.node, i)
      this.range.setEnd(run.node, i + 1)
      const rect = this.rectOf(this.range)
      if (rect.width > 0 || rect.height > 0) return rect
    }
    return null
  }

  private characterRect(texts: TextRun[], offset: number): DOMRect | null {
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

/** A table laid out whole, and what the passes that start in it ask of it, each read once: a pass costs what its own rows do. */
class WholeTable {
  constructor(readonly index: number, readonly html: string, readonly width: string, readonly zoom: number, /** The box's block it stands for now. */ public block: HTMLElement | null, readonly clone: HTMLElement) {}
  readonly tables: KnownTables = new Map()
  /** The number (allRows) of the rows of the slices. */
  readonly numbers = new WeakMap<HTMLTableRowElement, number>()
  private readonly read = new Map<string, unknown>()
  private once<T>(name: string, make: () => T): T { if (!this.read.has(name)) this.read.set(name, make()); return this.read.get(name) as T }
  /** Every row of the block, those of tables in its cells too; `rows`: of its own table. */
  get allRows(): HTMLTableRowElement[] { return this.once('allRows', () => [...this.clone.querySelectorAll('tr')]) }
  get rows(): HTMLTableRowElement[] { return this.once('rows', () => [...this.clone.querySelector('table')!.rows]) }
  /** For each row, the first one from it on that does not keep with the next. */
  get keptUpTo(): Int32Array {
    return this.once('keptUpTo', () => {
      const { rows } = this, ends = new Int32Array(rows.length)
      for (let i = rows.length - 1; i >= 0; i--) ends[i] = !rows[i]!.hasAttribute('data-row-keep') ? i : i + 1 < rows.length ? ends[i + 1]! : rows.length
      return ends
    })
  }
  get cells(): HTMLTableCellElement[] { return this.once('cells', () => blockCells(this.clone)) }
  get texts(): TextRun[] { return this.once('texts', () => textNodes(this.clone)) }
  private get starts() { return this.once('starts', () => rowTextStarts(this.clone)) }
  /** The first row whose text starts at `offset`. */
  rowAt(offset: number): HTMLTableRowElement | undefined {
    return this.once('rowAt', () => { const rows = new Map<number, HTMLTableRowElement>(); for (const row of this.allRows) { const at = this.starts.get(row); if (at !== undefined && !rows.has(at)) rows.set(at, row) } return rows }).get(offset)
  }
  /** The place in `rows` of the first one after the header rows whose text starts at `offset`. */
  bodyRowAt(offset: number): number | undefined {
    return this.once('bodyRowAt', () => {
      const rows = new Map<number, number>()
      let isHeader = true
      this.rows.forEach((row, i) => { isHeader &&= row.hasAttribute('data-header-row'); const at = this.starts.get(row); if (!isHeader && at !== undefined && !rows.has(at)) rows.set(at, i) })
      return rows
    }).get(offset)
  }
  private get parts() { return this.once('parts', () => breaksAround(this.html)) }
  get around() { return { before: this.parts.before, after: this.parts.after } }
  get keepsNext(): boolean { return this.once('keepsNext', () => keepsWithNext(this.parts.html)) }
  get source(): TableSource | null { return this.once('source', () => { const block = this.clone.ownerDocument.createElement('div'); block.innerHTML = this.parts.html
    if (block.firstElementChild?.tagName === 'TABLE') markRowKeeps(block.firstElementChild as HTMLTableElement)         // by all of its rows: a slice holds some of them
    return tableSource(block)
  }) }
}

/** The row of the block laid out whole that `row` of the pass's block is. */
function wholeRow(block: HTMLElement, clone: HTMLElement, row: HTMLTableRowElement): HTMLTableRowElement | undefined {
  const rows = (root: HTMLElement) => [...root.querySelectorAll('tr')].filter(one => !one.closest('.paged-repeated-header, .paged-rows-outside'))
  return rows(clone)[rows(block).indexOf(row)]
}

export interface TextRun { node: Text; start: number; end: number }

/**
 * How many leading header rows (data-header-row, PAGINATION-CONTRACT.md §3) the table of `row` has before `row`; 0 when
 * `row` is itself one of them or the table has none.
 */
export function headerRowCount(row: HTMLTableRowElement): number {
  const table = row.closest('table')
  if (!table) return 0
  const rows = [...table.rows].filter(r => r.closest('table') === table)
  let count = 0
  while (count < rows.length && rows[count]!.hasAttribute('data-header-row')) count++
  return rows.indexOf(row) >= count ? count : 0
}

/**
 * The merged cells of rows before `row` that end above it and yet go on (`goesOn`) on the page `row` is on: the lines a page's end moved down
 * run on past the cell's last row, where Chromium draws them over the rows below it. With the other cells of the rows from the first of them on:
 * a page that starts at those lines has them beside it.
 */
export function cellsPastTheirRows(row: HTMLTableRowElement, goesOn: (cell: HTMLTableCellElement) => boolean): HTMLTableCellElement[] {
  const rows = [...row.closest('table')!.rows], at = rows.indexOf(row)
  const first = rows.findIndex((one, i) => i < at && [...one.cells].some(cell => cell.rowSpan > 1 && i + cell.rowSpan <= at && goesOn(cell)))
  if (first < 0) return []
  const spanning = new Set(spanningCells(row))
  return rows.slice(first, at).flatMap(one => [...one.cells]).filter(cell => !spanning.has(cell))
}

/** The cells of rows before `row`, in its own row group, whose row span reaches `row` (a vertically merged cell crossing into it). */
export function spanningCells(row: HTMLTableRowElement): HTMLTableCellElement[] {
  // a row span stays inside its own row group (thead / tbody / tfoot; rowspan 0: to the group's end)
  const section = row.parentElement as HTMLTableSectionElement | null
  if (!section || !('rows' in section)) return []
  const rows = [...section.rows]
  const index = rows.indexOf(row)
  const cells: HTMLTableCellElement[] = []
  for (let r = 0; r < index; r++) for (const cell of rows[r]!.cells) if (cell.rowSpan === 0 || r + cell.rowSpan > index) cells.push(cell)
  return cells
}

/** Inline elements that hold only text (no replaced content, no line break): their lines stack evenly when styled alike. */
const INLINE_TEXT_TAGS = new Set(['SPAN', 'A', 'B', 'I', 'U', 'S', 'EM', 'STRONG', 'BDI', 'BDO', 'MARK', 'Q', 'CITE', 'DFN', 'ABBR', 'TIME', 'DATA', 'FONT', 'INS', 'DEL', 'SMALL', 'CODE', 'KBD', 'SAMP', 'VAR'])

/** The offset of a page start at the text at `offset`: text that begins the block's text but not the block (after a picture or empty rows, or the
 * line of a paragraph mark after its break) starts after those, never at the block's start. `y0`: how far down, in a table: several of its pages can begin with rows without text,
 * all before its first letter. */
const insideOffset = (offset: number, y0: number | null) => offset > 0 ? offset : y0 === null ? AT_FIRST_LETTER : placeOffset(0, y0)

/** The text run that holds `offset` (the last one past the end). */
function runAt(texts: TextRun[], offset: number): TextRun | undefined {
  let low = 0, high = texts.length - 1
  while (low < high) { const middle = (low + high + 1) >> 1; if (texts[middle]!.start <= offset) low = middle; else high = middle - 1 }
  return texts[low]
}

/** The text offsets [from, to) of an element inside a block whose text runs are `texts`. */
function textRange(texts: TextRun[], element: Element): [number, number] | null {
  let from = -1, to = -1
  for (const run of texts) if (element.contains(run.node)) { if (from < 0) from = run.start; to = run.end }
  return from < 0 ? null : [from, to]
}

const withCells = (cells: CutCell[]) => cells.length > 0 ? { cells } : {}

/** The block's text nodes with their offsets (UTF-16, DOM order). */
export function textNodes(root: HTMLElement): TextRun[] {
  const runs: TextRun[] = [], hasCopies = root.querySelector('.paged-repeated-header') !== null
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  let offset = 0
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    const parent = node.parentElement
    if (parent && (parent.tagName === 'STYLE' || parent.tagName === 'SCRIPT')) continue
    if (hasCopies && parent?.closest('.paged-repeated-header')) continue          // header rows repeated over a cut row: not the block's text
    const length = textLength(node)
    runs.push({ node, start: offset, end: offset + length })
    offset += length
  }
  return runs
}

