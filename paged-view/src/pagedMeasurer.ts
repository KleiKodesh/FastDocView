import type { PagedSection } from './pagedDocumentSource'
import type { PageGeometry } from './pagedGeometry'
import { sectionIndexAt } from './pagedGeometry'
import { buildFlow, blockStart, isBreakOnly, innerWidth, leafElements, LEAF_OFFSET_BASE, SPLIT_OFFSET_BASE, type PageStart } from './pagedFlow'

/**
 * The gap between the measurer's columns (a page is one column): as wide as a drawn page's (pagedView), so what runs past its
 * column's edge - a word that cannot break, a wide table - stays nearer to its own column than to the next one. In a 48 px gap
 * a line's last letters counted as the next page's (ofz21385-1.doc block 452: the page started again at a letter it had shown).
 */
const columnGapOf = (geometry: PageGeometry) => Math.ceil(geometry.pageWidth * 2)

/**
 * How far from the box's left edge Chromium places anything (device px): its layout units are 1/64 px in 32 bits, so a column further
 * right is reported at 2^25 px, on top of the last one it can place (playwright/columnsCheck.mjs measures it).
 */
const COORDINATE_LIMIT = 2 ** 25

/** The column of the measuring box a rectangle is in: the one its middle is nearest to (it can run past either edge). */
const columnFinder = (geometry: PageGeometry, boxLeft: number) => {
  const gap = columnGapOf(geometry), pitch = geometry.bodyWidth + gap
  return (rect: DOMRect) => Math.max(0, Math.floor((rect.left + Math.min(rect.width, pitch) / 2 - boxLeft + gap / 2) / pitch))
}

/** A footnote reference laid out on a page: its block, which footnote of the block it is, and its line (px below the column top). */
export interface MeasuredNoteReference {
  block: number
  ordinal: number
  lineTop: number
  /** The bottom of the reference's line (its run's box). */
  lineBottom: number
}

export interface MeasuredPass {
  /** Page starts found, in order; the first is the pass's start. */
  starts: PageStart[]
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
      direction: 'ltr', overflow: 'visible',
    } satisfies Partial<CSSStyleDeclaration>)
    this.probe = document.createElement('div')
    this.probe.className = 'paged-measure-probe'
    this.probe.setAttribute('aria-hidden', 'true')
    Object.assign(this.probe.style, { position: 'fixed', left: '-100000px', top: '0', visibility: 'hidden', contain: 'layout style', direction: 'ltr' } satisfies Partial<CSSStyleDeclaration>)
    host.append(this.box, this.probe)
  }

  dispose(): void { this.box.remove(); this.probe.remove() }

  /** COORDINATE_LIMIT, or a lower one (columnsCheck.mjs: a pass past it without tens of thousands of pages). */
  coordinateLimit = COORDINATE_LIMIT

  /** The columns whose places the browser reports, a page's width (what may run past an edge) short of the limit. */
  private readableColumns(geometry: PageGeometry): number {
    const pitch = geometry.bodyWidth + columnGapOf(geometry)
    return Math.max(2, Math.floor((this.coordinateLimit / Math.max(1, this.cssZoom) - 2 * geometry.pageWidth) / pitch))
  }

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

  /** Measures pages from `start` over `items` (consecutive blocks from start.block) at one page geometry. */
  measure(geometry: PageGeometry, sections: PagedSection[], start: PageStart, items: { index: number; html: string }[], isLastItemTheEnd: boolean,
          bodyHeight = geometry.bodyHeight, previousHtml?: string): MeasuredPass {
    const began = performance.now()
    const box = this.box
    this.readZoom(box)
    this.clearProbe()
    box.style.width = `${geometry.bodyWidth}px`
    box.style.height = `${bodyHeight}px`
    box.style.columnWidth = `${geometry.bodyWidth}px`
    for (const part of [box, this.probe]) part.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)
    box.style.columnGap = `${columnGapOf(geometry)}px`
    buildFlow(box, items, sections, start, previousHtml)
    this.decorate(box)

    const boxLeft = this.rectOf(box).left
    const boxTop = this.rectOf(box).top
    const columnOf = columnFinder(geometry, boxLeft)

    const starts: PageStart[] = [start]
    let column = 1
    // the pages past the last readable column are the next pass's: this one ends where that column's page starts
    const lastReadable = this.readableColumns(geometry) - 1
    let isCut = false
    const blocks = box.querySelectorAll<HTMLElement>('.paged-block')
    for (const block of blocks) {
      let first = Number.MAX_SAFE_INTEGER, last = -1
      for (const rect of this.rectsOf(block)) {
        if (rect.width === 0 && rect.height === 0) continue
        // a piece without height after another one: only the block's end is there, past a break that is its last content
        // (a page break after the paragraph, tdf136929_framesOfParagraph.odt block 1) - the page starts at the next block
        if (rect.height === 0 && last >= 0) continue
        const c = columnOf(rect)
        if (c < first) first = c
        if (c > last) last = c
      }
      if (last < 0) continue                                     // an empty block: it goes with whatever page holds it
      if (first > lastReadable) { isCut = true; break }
      if (last > lastReadable) { isCut = true; last = lastReadable }
      // a paragraph holding only a page or column break starts no page itself: the columns it leaves empty are blank pages,
      // counted on the next block that has content (blanksBefore)
      const index = Number(block.dataset.block)
      // ...unless it starts a section or breaks before itself: that page start carries the section's restart and parity
      const breakOnly = isBreakOnly(block)
      if (breakOnly && !sections.some((section, i) => i > 0 && section.firstBlockIndex === index)
          && !block.classList.contains('paged-break-before')) continue
      if (first >= column) {
        // columns left empty (two forced breaks in a row) are empty pages, as Word prints them
        const start: PageStart = blockStart(index)
        if (first > column) start.blanksBefore = first - column
        starts.push(start)
        column = first + 1
      }
      // a kept break-only block starts its first page only; the pages after its break start at the next block with content
      if (breakOnly) { column = Math.max(column, first + 1); continue }
      let previous: PageStart | null = null
      for (; column <= last; column++) {
        const next = this.splitStart(block, index, column, columnOf, boxLeft, boxTop, sections, geometry, index === start.block ? start.y0 : 0)
        // a column with nothing of the block in it (two breaks in a row inside its paragraph: each start found is the first
        // letter in the column or later, the same letter twice): an empty page before the letter's page, as between two blocks
        if (previous && next.offset === previous.offset && next.y0 === previous.y0) previous.blanksBefore = (previous.blanksBefore ?? 0) + 1
        else starts.push(previous = next)
      }
      if (isCut) break
    }
    // (a cut pass gives at least its first page whole, or the next one would start where this one did)
    const isWhole = isLastItemTheEnd && !(isCut && starts.length > 1)
    // footnote references, per page, with their line
    const footnotes = new Map<number, MeasuredNoteReference[]>()
    for (const block of blocks) {
      const references = block.querySelectorAll<HTMLElement>('.note-reference[data-note-kind="footnote"]:not(.paged-repeated-header *)')
      references.forEach((reference, ordinal) => {
        const rect = this.rectOf(reference)
        if (rect.width === 0 && rect.height === 0) return
        const c = columnOf(rect)
        const list = footnotes.get(c) ?? []
        const lineBottom = this.lineBottom(reference, rect) - boxTop
        // a line above the page's top: the part of a cut block shown on the page before (its notes were placed or carried there)
        if (c === 0 && lineBottom <= 1) return
        list.push({ block: Number(block.dataset.block), ordinal, lineTop: this.lineTop(reference, rect) - boxTop, lineBottom })
        footnotes.set(c, list)
      })
    }
    // a forced break after the last content (a page break before a new-page section, or at the document's end) leaves empty
    // columns behind it: they are empty pages too
    // (the column of the last break, not the box's scroll width: a wide table or picture runs past its column's edge)
    let lastBreakColumn = -1
    for (const mark of box.querySelectorAll<HTMLElement>('.page-break, .column-break')) {
      if (mark.closest('td, th')) continue
      const rect = this.rectOf(mark)
      lastBreakColumn = Math.max(lastBreakColumn, columnOf(rect))
    }
    const trailingBlanks = isWhole ? Math.max(0, lastBreakColumn + 1 - column) : 0
    // the last column's content: down to the lowest bottom of a block's piece in it (a pass to the end keeps it: whole)
    let lastColumnUsed = isWhole ? bodyHeight : 0
    if (!isWhole) for (const block of blocks) for (const rect of this.rectsOf(block))
      if ((rect.width > 0 || rect.height > 0) && columnOf(rect) === column - 1) lastColumnUsed = Math.max(lastColumnUsed, Math.min(bodyHeight, rect.bottom - boxTop))
    const pass = { starts, footnotes, isComplete: isWhole, trailingBlanks, milliseconds: performance.now() - began,
      laidOutHeight: Math.max(0, column - 1) * bodyHeight + lastColumnUsed + start.y0, laidOutColumnsHeight: column * bodyHeight + start.y0 }
    this.shown = pass
    return pass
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
    const boxLeft = this.rectOf(box).left
    const columnOf = columnFinder(geometry, boxLeft)
    const inNext = (r: DOMRect) => columnOf(r) === 1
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
    const columnOf = columnFinder(geometry, boxRect.left)
    const inFirst = (r: DOMRect) => columnOf(r) === 0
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

  /** The top of the line holding an inline element: its enclosing block-level box's line - the highest inline box on that row. */
  private lineTop(element: HTMLElement, rect: DOMRect): number {
    // a superscript sits above the line's text: the line's top is at most the reference's top, use the parent run's box when lower
    const parent = element.parentElement
    if (!parent) return rect.top
    // (a box of the run in the same column: a run cut by a page has a box in each column)
    for (const parentRect of this.rectsOf(parent))
      if (parentRect.bottom >= rect.bottom - 1 && parentRect.top <= rect.bottom && parentRect.left <= rect.right && parentRect.right >= rect.left) return Math.min(rect.top, parentRect.top)
    return rect.top
  }

  /**
   * The bottom of the line box holding an inline element: the next line's text top in its block (a character below the element),
   * else the bottom of the block's fragment holding it, less its bottom padding and border. A run's own box is shorter than an
   * exact or multiple line.
   */
  private lineBottom(element: HTMLElement, rect: DOMRect): number {
    const block = element.closest('p, li, td, th, div') as HTMLElement | null
    if (!block) return rect.bottom
    // the reference's row: the run holding it (a superscript sits above the run's middle)
    let rowTop = rect.top, rowBottom = rect.bottom
    for (const parentRect of element.parentElement ? this.rectsOf(element.parentElement) : [])
      if (parentRect.bottom >= rect.bottom - 1 && parentRect.top <= rect.bottom && parentRect.left <= rect.right && parentRect.right >= rect.left) { rowTop = Math.min(rowTop, parentRect.top); rowBottom = Math.max(rowBottom, parentRect.bottom) }
    const middle = (rowTop + rowBottom) / 2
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
        if (r.top < rowTop - 1 || (fragment && (r.left > fragment.right || r.right < fragment.left))) return this.fragmentBottom(block, rect)
        if (r.top <= middle) continue                                   // the reference's own row
        // the next line's text top: a body ending there holds the reference's line box (its text no taller than its line) and
        // not the next line's
        return r.top
      }
    }
    return this.fragmentBottom(block, rect)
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
   * The height from a note's top to the bottom of its `lines`-th line (all of it when it has fewer): the least of a note a page
   * takes. Word's PDF of test-data/paged-real/hon-yosef.doc page 4 leaves note 13 out whole with room for one of its 10 pt lines
   * (19 pt) and puts another body line instead; test-data/paged-notes/*-v1.docx (one-line note paragraphs) cut a note anywhere.
   */
  noteFirstLinesHeight(html: string, width: number, lines: number): number {
    this.probed = null
    this.readZoom(this.probe)
    this.probe.style.width = `${width}px`
    const note = this.probe.ownerDocument.createElement('div')
    note.className = 'paged-note word-document'
    note.innerHTML = html
    this.probe.replaceChildren(note)
    this.decorate(note)
    const top = this.rectOf(note).top
    let height = this.rectOf(note).height
    const rows: { top: number; bottom: number }[] = []
    const range = this.probe.ownerDocument.createRange()
    const walker = this.probe.ownerDocument.createTreeWalker(note, NodeFilter.SHOW_TEXT)
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!node.textContent?.trim()) continue
      range.selectNodeContents(node)
      for (const rect of this.rectsOf(range)) {
        if (rect.height === 0) continue
        // one row: boxes overlapping by more than 2 px (a superscript note mark rides its line; lines' boxes barely touch)
        const row = rows.find(r => Math.min(r.bottom, rect.bottom) - Math.max(r.top, rect.top) > 2)
        if (!row) rows.push({ top: rect.top, bottom: rect.bottom })
        else { row.top = Math.min(row.top, rect.top); row.bottom = Math.max(row.bottom, rect.bottom) }
      }
    }
    rows.sort((a, b) => a.top - b.top)
    this.measured[MeasuredKind.Note]! += height
    this.measuredColumns[MeasuredKind.Note]! += height
    if (rows.length > lines) height = rows[lines - 1]!.bottom - top
    this.probe.textContent = ''
    return height
  }

  /** The height of a header / footer story laid out at `width`: objects its text runs through take no room (.paged-story). */
  storyHeight(html: string, width: number, pageHeight: number): number {
    this.probe.style.setProperty('--paged-body-height', `${pageHeight / 2}px`)
    const height = this.noteHeight(html, width, 'paged-note paged-story word-document')
    // a space past Word's limits (WordParagraphFormatting.SpaceCss): the story is half the page high at most, Word starts the body half a
    // page below the header's distance then (space-stories.docx: 432 pt = 36 + 396)
    return html.includes('--paged-body-height') ? Math.min(height, pageHeight / 2) : height
  }

  /** The height of a note body laid out at `width` (margins included). */
  noteHeight(html: string, width: number, className = 'paged-note word-document'): number {
    this.probed = null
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

  /** Where block `index`, cut by a page, continues in `column`: the first character (or leaf element) laid out there. */
  private splitStart(block: HTMLElement, index: number, column: number, columnOf: (rect: DOMRect) => number, boxLeft: number, boxTop: number,
                     sections: PagedSection[], geometry: PageGeometry, hiddenAbove = 0): PageStart {
    const inColumn = (rect: DOMRect | null) => rect !== null && columnOf(rect) >= column
    const texts = textNodes(block)
    const total = texts.length === 0 ? 0 : texts[texts.length - 1]!.end
    // the smallest offset in [from, to) whose character lies in `column` or later; DOM order follows page order inside a
    // paragraph, a table row that is not split, or one cell
    const search = (from: number, to: number): number => {
      let low = from, high = to
      while (low < high) {
        const middle = (low + high) >> 1
        const rect = this.characterRect(texts, middle) ?? this.characterRectBefore(texts, middle)
        if (rect === null) { low = middle + 1; continue }
        if (inColumn(rect)) high = middle; else low = middle + 1
      }
      return low
    }
    const ranges: [number, number][] = []
    let repeatsHeader: HTMLTableRowElement | null = null
    let cutRow: HTMLTableRowElement | null = null, lastCutRow: HTMLTableRowElement | null = null
    const rows = [...block.querySelectorAll<HTMLTableRowElement>('tr')].filter(row => !row.closest('.paged-repeated-header'))
    if (rows.length > 0) {
      // a table: the first row with a piece in the column; a row cut by the page is searched cell by cell
      // the block's own table: rows of a table nested in a cell are searched as that cell's text
      const table = block.querySelector('table:not(.paged-repeated-header)')
      const row = [...rows].find(r => r.closest('table') === table && [...this.rectsOf(r)].some(rect => rect.height > 0 && inColumn(rect)))
      if (row) {
        // cells of earlier rows whose row span reaches this row and goes on in this column continue on this page too
        // (LibreOffice tabfrm.cxx:1517-1539, GetLayoutRowSpan 6669-6681): the page starts inside them as inside a cut row
        const spanning = spanningCells(row).filter(cell => [...this.rectsOf(cell)].some(rect => rect.height > 0 && inColumn(rect)))
        const isWhole = spanning.length === 0 && [...this.rectsOf(row)].every(rect => rect.height === 0 || inColumn(rect))
        for (const part of isWhole ? [row] : [...row.cells, ...spanning]) { const range = textRange(texts, part); if (range) ranges.push(range) }
        // a whole row after the table's leading header rows: the page repeats them on top (buildFlow)
        if (isWhole && this.headerRowsRepeat(row, block, index, sections, geometry)) repeatsHeader = row
        else if (!isWhole) {
          cutRow = row
          // the last row one of those cells reaches
          const group = [...(row.parentElement as HTMLTableSectionElement).rows]
          const reach = (cell: HTMLTableCellElement) => cell.rowSpan === 0 ? group.length - 1 : group.indexOf(cell.parentElement as HTMLTableRowElement) + cell.rowSpan - 1
          lastCutRow = group[Math.min(group.length - 1, Math.max(...[...row.cells, ...spanning].map(reach)))] ?? null
        }
      }
    } else if (total > 0) ranges.push([0, total])
    let best: PageStart | null = null
    let bestColumn = column, bestRect: DOMRect | null = null, highestY0 = -1
    let isParagraphEnding = false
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
      const lineOffset = fragmentRect.top - boxTop                 // the line's place below the column top
      if (geometry.bodyHeight < 4 * fragmentRect.height) isParagraphEnding ||= this.paragraphEnd(texts, offset, block, columnOf) === column + 1
      // a page starting at a whole row after the table's header rows starts at the row: y0 is 0 whatever the probe says
      const rowStart = repeatsHeader ? textRange(texts, repeatsHeader)?.[0] : undefined
      const known = rowStart === offset ? 0 : rows.length === 0 ? this.paragraphY0(block, column, geometry, boxLeft, fragmentRect, lineOffset) : null
      const y0 = known !== null && !this.verifyY0 ? known
        : this.probeTop(block, index, sections, geometry, probe => this.characterRect(textNodes(probe), offset), lineOffset)
      if (known !== null && this.verifyY0) { this.y0Checks[0]!++; if (y0 === null || (rowStart !== offset && Math.abs(y0 - known) > 1e-6)) this.y0Checks[1]!++ }
      if (y0 !== null && columnOf(fragmentRect) === column) highestY0 = Math.max(highestY0, y0)
      if (y0 !== null && (best === null || y0 < best.y0)) { best = { block: index, offset, y0 }; bestColumn = columnOf(fragmentRect); bestRect = fragmentRect }
    }
    // the first letter is on a later page, and something without text before it (a picture filling a page before the
    // letter's, tdf160049_anchorMargin.doc: the picture's page was lost and the letter's shown twice): the page starts there.
    // Nothing there: an empty page (measure)
    if (best && bestColumn > column && !repeatsHeader) best = this.leafStart(block, index, column, columnOf, boxTop, sections, geometry, bestColumn) ?? best
    // the block's first letter, below something on the page before (a picture, a tall space before): not the block's start,
    // which offset 0 names - the two pages had one name, and the view drew one of them (tdf160049_anchorMargin.doc: page 1
    // blank, its part on page 3). Named by its place in the block, as a page without text is
    if (best && best.offset === 0 && best.y0 > 0) best = { ...best, offset: SPLIT_OFFSET_BASE + Math.round(best.y0) }
    // a page starting inside a cut row (or a merged cell running on) after the table's header rows: they are repeated on top
    // of it too (LibreOffice tabfrm.cxx:1470); buildFlow clips the block's part above y0 under them
    if (best && !repeatsHeader && cutRow && best.y0 > 0 && this.headerRowsRepeat(cutRow, block, index, sections, geometry)) return { ...best, repeatsHeader: true }
    if (best && repeatsHeader) {
      const range = textRange(texts, repeatsHeader)
      if (range && best.offset === range[0]) return { block: index, offset: best.offset, y0: 0, repeatsHeader: true }
    }
    // a block cut by the page before and ending on this page: the page draws it from y0 on (the part above clipped; its
    // probe laid out whole). Where the flow's piece of it here is not as high as that (Chromium lays a fragmented table out
    // taller, measured 26 px; it cuts a picture taller than the room left, and the page draws the picture whole,
    // Bug50936_3.doc block 1399), the blocks after it would not be where the page draws them: the page gets a layout of its
    // own (measurePass). A page the block runs on past is filled by it either way - a long table is not laid out again for
    // every page. (No probe: y0 found from even lines, which the page draws just as high.)
    // A page of fewer lines than a paragraph keeps together at its two ends (orphans and widows): the paragraph's last page's
    // lines depend on whether the page before may give one up, and Chromium keeps two there in a flow, but one on a page of its
    // own (the lines above it are in the same piece): the page before the paragraph's last is laid out on its own, as drawn
    // And cells of a cut row that go on here from places a line or more apart (each cell's column of lines was cut where it
    // fitted): the page draws the row from the least of them, all cells alike, so its lines end elsewhere than in the flow.
    // (Less than half a letter apart: the tops of letters of different sizes on lines cut alike.) Not when the last row
    // these cells reach (a merged one spans several) ends on this page where the page draws it: so does what comes after it.
    const rowEndsAsDrawn = (y0: number): boolean => {
      if (!lastCutRow || this.probed?.block !== block) return false
      let flowed = 0
      for (const rect of [lastCutRow, ...lastCutRow.cells].flatMap(part => [...this.rectsOf(part)])) if (rect.height > 0 && columnOf(rect) > column) return false
      for (const rect of this.rectsOf(lastCutRow)) if (inColumn(rect)) flowed = Math.max(flowed, rect.bottom - boxTop)
      const drawn = [...this.probed.clone.querySelectorAll<HTMLTableRowElement>('tr')].filter(row => !row.closest('.paged-repeated-header'))[rows.indexOf(lastCutRow)]
      return drawn !== undefined && Math.abs(this.rectOf(drawn).bottom - this.rectOf(this.probed.clone).top - y0 - flowed) <= 1 / 32
    }
    const linesOwn = (start: PageStart, letter: DOMRect | null): PageStart =>
      letter !== null && (isParagraphEnding || (highestY0 - start.y0 > letter.height / 2 && !rowEndsAsDrawn(start.y0))) ? { ...start, needsOwnLayout: true } : start
    const placed = (start: PageStart): PageStart => {
      if (this.probed?.block !== block) return start
      let flowed = 0
      for (const rect of this.rectsOf(block)) {
        if (rect.height > 0 && columnOf(rect) > column) return start
        if (inColumn(rect)) flowed += rect.height
      }
      const drawn = this.rectOf(this.probed.clone).height - start.y0
      return Math.abs(flowed - drawn) > 1 / 32 ? { ...start, needsOwnLayout: true } : start
    }
    if (best) return linesOwn(placed(best), bestRect)
    // no text there (a picture, an empty cell): the first leaf element laid out in the column
    const leaf = this.leafStart(block, index, column, columnOf, boxTop, sections, geometry)
    if (leaf) return placed(leaf)
    // no text and no leaf there (an empty paragraph's height is its min-height, which Chromium splits anywhere): the page goes
    // on where what is left of the block starts - its whole height (the probe's) less its piece here, when it ends on this
    // page. When it goes on past it: the heights of its pieces in the columns before, each piece in its column by the same
    // rule as the pass's columns (its middle; by its left edge a piece starting left of its column counted as shown before,
    // and the page lost that part of the block) - a piece can be stretched to its column's foot, so only then. The offset
    // names the page's place in the block by its distance below the block's top - never by the pass's columns, so the same
    // page gets the same start whichever pass measures it, and later pages of the block get larger offsets (compareStarts)
    this.probeTop(block, index, sections, geometry, () => null, 0)                 // the block laid out whole
    const whole = this.probed ? this.rectOf(this.probed.clone).height : 0
    let above = 0, here = 0, isLast = true
    for (const rect of this.rectsOf(block)) {
      if (!inColumn(rect)) above += rect.height
      else { here += rect.height; if (rect.height > 0 && columnOf(rect) > column) isLast = false }
    }
    // a page that repeats header rows over a cut row holds only the rest of the block, from hiddenAbove on, below them
    const repeated = block.querySelector(':scope > .paged-repeated-header')
    if (repeated) above += hiddenAbove - this.rectOf(repeated).height
    const y0 = isLast && whole > here ? whole - here : above
    return placed({ block: index, offset: SPLIT_OFFSET_BASE + Math.round(y0), y0 })
  }

  /**
   * A page start at the first leaf element (a picture, an empty cell's paragraph) laid out in `column` or later. With
   * `before` (the column of the block's next letter): the leaf with the first piece in the columns from `column` to it, from
   * that piece on - the pieces before it are on the pages before.
   */
  private leafStart(block: HTMLElement, index: number, column: number, columnOf: (rect: DOMRect) => number, boxTop: number,
                    sections: PagedSection[], geometry: PageGeometry, before?: number): PageStart | null {
    let found = -1, foundColumn = before ?? 0, lineOffset = 0
    const leaves = leafElements(block)
    for (let leaf = 0; leaf < leaves.length && foundColumn !== column; leaf++) {
      if (before === undefined) {
        const rect = this.rectOf(leaves[leaf]!)
        if (rect.height === 0 || columnOf(rect) < column) continue
        // an empty paragraph or cell cut by the page before: the rest of its height is no content, the page starts at what
        // comes after it (its own top is on the page before; a picture cut there is drawn whole again)
        if (!leaves[leaf]!.matches('img, canvas, object, video, iframe, svg, svg *')
            && Array.from(this.rectsOf(leaves[leaf]!)).some(piece => piece.height > 0 && columnOf(piece) < column)) continue
        found = leaf; lineOffset = rect.top - boxTop
        break
      }
      let shownBefore = 0
      for (const piece of this.rectsOf(leaves[leaf]!)) {
        if (piece.height === 0) continue
        const c = columnOf(piece)
        if (c < column) { shownBefore += piece.height; continue }
        if (c < foundColumn) { found = leaf; foundColumn = c; lineOffset = piece.top - boxTop - shownBefore }
        break
      }
    }
    if (found < 0) return null
    const y0 = this.probeTop(block, index, sections, geometry, probe => {
      const probed = leafElements(probe)[found]
      return probed ? this.rectOf(probed) : null
    }, lineOffset)
    return { block: index, offset: LEAF_OFFSET_BASE + found, y0: y0 ?? 0 }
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
  private paragraphY0(block: HTMLElement, column: number, geometry: PageGeometry, boxLeft: number, charRect: DOMRect, lineOffset: number): number | null {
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
    // (a box whose middle is outside every column's text - a sliver at a line's end, in the gap - is left out: its line has
    // other boxes)
    const range = block.ownerDocument.createRange()
    range.selectNodeContents(paragraph)
    const pitch = geometry.bodyWidth + columnGapOf(geometry)
    const boxes: { column: number; middle: number; top: number; height: number }[] = []
    for (const rect of this.rectsOf(range)) {
      if (rect.height === 0 || rect.width === 0) continue
      const x = rect.left + rect.width / 2 - boxLeft
      const c = Math.floor(x / pitch)
      if (c < 0 || x - c * pitch > geometry.bodyWidth) continue
      boxes.push({ column: c, middle: rect.top + rect.height / 2, top: rect.top, height: rect.height })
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
    let clone = this.probed?.block === block ? this.probed.clone : null
    if (!clone) {
      const sectionIndex = sectionIndexAt(sections, index)
      this.probe.style.width = `${innerWidth(sections[sectionIndex]!, geometry.bodyWidth, sectionIndex === sections.length - 1)}px`
      clone = block.cloneNode(true) as HTMLElement
      clone.style.marginTop = ''
      // a block that repeats header rows over a cut row: probed as the plain block (its own content, unshifted)
      const rest = clone.querySelector(':scope > .paged-cut-rest')
      if (rest) clone.replaceChildren(...(rest.firstElementChild?.childNodes ?? []))
      // rows this page leaves out under its repeated header rows (repeatHeaderRows) are there: y0 counts the whole block
      for (const row of clone.querySelectorAll('.paged-row-shown-before')) row.classList.remove('paged-row-shown-before')
      clone.classList.remove('paged-new-page', 'paged-break-before')
      if (block.parentElement?.classList.contains('paged-columns')) clone.dir = block.parentElement.dir
      this.probe.replaceChildren(clone)
      this.probed = { block, clone }
      const height = this.rectOf(clone).height
      this.measured[MeasuredKind.SplitProbe]! += height
      this.measuredColumns[MeasuredKind.SplitProbe]! += height
    }
    const rect = find(clone)
    const top = this.rectOf(clone).top
    return rect === null ? null : Math.max(0, rect.top - lineOffset - top)
  }

  /**
   * Whether a page starting at or inside `row` repeats the header rows above it: not when they are as high as a page or higher - nothing
   * else would fit under them. Word: test-data/paged-tables/tall-headers-v1.docx, tables A and B (word-pdf run 51181237650); LibreOffice
   * SwTabFrame::Split, tabfrm.cxx "One of the repeated headline does not fit to the page anymore" (tdf#88496: SetRowsToRepeat(0)).
   */
  private headerRowsRepeat(row: HTMLTableRowElement, block: HTMLElement, index: number, sections: PagedSection[], geometry: PageGeometry): boolean {
    const count = headerRowCount(row)
    if (count === 0) return false
    const own = (within: HTMLElement) => { const table = within.querySelector('table:not(.paged-repeated-header)'); return [...within.querySelectorAll('tr')].filter(r => r.closest('table') === table) }
    // the pieces of rows cut by pages are together no lower than the rows whole: lower than a page, they fit
    let height = 0
    for (const header of own(block).slice(0, count)) for (const rect of this.rectsOf(header)) height += rect.height
    if (height < geometry.bodyHeight) return true
    // where the first row below them starts in the block laid out whole
    const below = this.probeTop(block, index, sections, geometry, probe => { const first = own(probe)[count]; return first ? this.rectOf(first) : null }, 0)
    return below === null || below < geometry.bodyHeight
  }

  /** The column where the paragraph holding character `offset` of a block ends. */
  private paragraphEnd(texts: TextRun[], offset: number, block: HTMLElement, columnOf: (rect: DOMRect) => number): number {
    const run = texts.find(r => offset >= r.start && offset < r.end)
    const paragraph = run?.node.parentElement?.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, td, th')
    let end = -1
    for (const rect of this.rectsOf(paragraph && block.contains(paragraph) ? paragraph : block)) if (rect.height > 0) end = Math.max(end, columnOf(rect))
    return end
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
      const rect = this.letterRect()
      if (rect.width > 0 || rect.height > 0) return rect
    }
    return null
  }

  /**
   * The box of the letter `range` holds. The first letter after a hyphenated line end has two boxes, the hyphen's on the line
   * before and its own: the box around both starts on the line before, so a page starting there got the y0 of the line above
   * and showed that line again (ob_is.doc block 89). Its own box is the last one.
   */
  private letterRect(): DOMRect {
    const rects = this.rectsOf(this.range)
    for (let i = rects.length - 1; i > 0; i--) if (rects[i]!.width > 0 || rects[i]!.height > 0) return rects[i]!
    return this.rectOf(this.range)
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
        const rect = this.letterRect()
        if (rect.width > 0 || rect.height > 0) return rect
      }
      if (runIndex > low + 2) break
    }
    return null
  }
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

/** The text offsets [from, to) of an element inside a block whose text runs are `texts`. */
function textRange(texts: TextRun[], element: Element): [number, number] | null {
  let from = -1, to = -1
  for (const run of texts) if (element.contains(run.node)) { if (from < 0) from = run.start; to = run.end }
  return from < 0 ? null : [from, to]
}

/** The block's text nodes with their offsets (UTF-16, DOM order). */
export function textNodes(root: HTMLElement): TextRun[] {
  const runs: TextRun[] = []
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT)
  let offset = 0
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    const parent = node.parentElement
    if (parent && (parent.tagName === 'STYLE' || parent.tagName === 'SCRIPT')) continue
    if (parent?.closest('.paged-repeated-header')) continue          // header rows repeated over a cut row: not the block's text
    runs.push({ node, start: offset, end: offset + node.data.length })
    offset += node.data.length
  }
  return runs
}

