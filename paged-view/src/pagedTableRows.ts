import { HELD_COLUMNS, HELD_STYLE, lastFreeRow, releaseColumns, repeatedHeader, spanJoints, textBeforeStart, type PageStart } from './pagedFlow'
import { lowerCells, raiseCells } from './pagedCutRow'
import { textNodes, type TextRun } from './pagedText'

/** How far (px) a width or height laid out again may be read off the first one: the browser's own unit, 1/64 (one row of a column was read so, its other rows the same). */
export const SAME = 0.016

/** `value` px in whole units of the browser's. */
const inUnits = (value: number) => Math.round(value * 64) / 64

type RectOf = (element: Element) => DOMRect

/** The widths of a table's columns and its own, px, and what they go by beside its text (PagedMeasurer.columnsKey). */
export interface TableColumns { key: string; widths: readonly number[]; width: number }
const FOOTNOTES = '.note-reference[data-note-kind="footnote"]'

/** The width of every column of the grid, from the sides of the cells of `rows`; a side no cell shows lies evenly between those beside it. Null: they tell none. */
export function columnWidths(rows: Iterable<HTMLTableRowElement>, isRightToLeft: boolean, perPixel: number): number[] | null {
  const sides: number[] = [], taken: number[] = []
  // (its first piece: a row cut by a column of the flow stands in both)
  const pieceOf = (element: Element) => { const rects = [...element.getClientRects()]; return rects.find(rect => rect.height > 0) ?? rects[0] }
  for (const row of rows) {
    let own: DOMRect | undefined
    let column = 0
    for (const cell of row.cells) {
      while ((taken[column] ?? 0) > 0) column++
      const isKnown = sides[column] !== undefined && sides[column + cell.colSpan] !== undefined
      const rect = isKnown ? undefined : pieceOf(cell), whole = rect && (own ??= pieceOf(row)), from = !rect || !whole ? undefined : (isRightToLeft ? whole.right - rect.right : rect.left - whole.left) / perPixel
      for (let k = 0; k < cell.colSpan; k++) taken[column + k] = cell.rowSpan === 0 ? Infinity : cell.rowSpan
      if (from !== undefined) sides[column] ??= from
      column += cell.colSpan
      if (from !== undefined) sides[column] ??= from + rect!.width / perPixel
    }
    for (let k = 0; k < taken.length; k++) if (taken[k]! > 0) taken[k]!--
  }
  if (sides[0] === undefined) return null
  for (let k = 1, known = 0; k < sides.length; k++) {
    if (sides[k] === undefined) continue
    for (let between = known + 1; between < k; between++) sides[between] = sides[known]! + (sides[k]! - sides[known]!) * (between - known) / (k - known)
    known = k
  }
  // (in the browser's own unit: it cuts the rest off each width)
  for (let k = 0; k < sides.length; k++) sides[k] = inUnits(sides[k]!)
  const widths = sides.slice(1).map((side, k) => side - sides[k]!)
  return widths.every(width => width >= 0) ? widths : null
}

export const isColumnsHeld = (table: HTMLTableElement): boolean => table.hasAttribute(HELD_STYLE)
/** Whether a table's columns alone hold it when rows are left out: no spaces between its cells, no height of its own, its pictures all here. `laidOut`: it, or a copy, laid out. */
export function canHoldColumns(laidOut: HTMLTableElement, block: HTMLElement): boolean {
  const style = getComputedStyle(laidOut)
  return !laidOut.style.height && (style.borderCollapse === 'collapse' || parseFloat(style.borderSpacing) === 0) && [...block.querySelectorAll('img')].every(image => image.complete)
}

/**
 * `table` has these column widths, whatever rows it shows, until pagedFlow.ts releaseColumns. By `<col>` alone: its cells say nothing of their width then (PAGED_FLOW_CSS). Not by `table-layout: fixed`: there a cell over
 * several columns in the first row shown shares its width among them once more, rounded up, and a table of 63 columns came out half a pixel wider.
 */
export function holdColumns(table: HTMLTableElement, columns: readonly number[], width: number): void {
  const group = table.ownerDocument.createElement('colgroup')
  group.className = HELD_COLUMNS
  for (const wide of columns) { const column = group.appendChild(group.ownerDocument.createElement('col')); column.style.width = `${wide}px` }
  table.caption ? table.caption.after(group) : table.prepend(group)
  table.setAttribute(HELD_STYLE, table.getAttribute('style') ?? '')
  table.style.tableLayout = 'auto'
  table.style.width = `${width}px`
}

/**
 * The table a page begins in after its header rows (pagedFlow.ts repeatHeader) has the columns the whole table has, and so do the header rows over a cut row: LibreOffice's follow table and its
 * headlines are frames of the one SwTable (tabfrm.cxx SwTabFrame::Split). By the rows of the page alone a column was 17 px wide on one page and 177 on the next.
 * `known`: the columns, already measured; without them the whole table is laid out here once more, and they are returned.
 */
export function alignColumns(block: HTMLElement, perPixel: () => number, known?: Omit<TableColumns, 'key'>): Omit<TableColumns, 'key'> | null {
  const header = block.querySelector<HTMLTableElement>(':scope > .paged-repeated-header')
  const table = block.querySelector<HTMLTableElement>(header ? ':scope > .paged-cut-rest table' : 'table')
  if (!table || (header ?? table).hasAttribute(HELD_STYLE)) return null
  // (over a cut row the table has its own rows, and with them its columns: but not where some are taken out, pagedFlow.ts holdRowsAbove)
  const hidden = [...table.querySelectorAll('.paged-row-shown-before')], held = !header ? [table] : hidden.length > 0 ? [header, table] : [header]
  if (!header && hidden.length === 0) return null                   // (all its rows are there)
  if (known) { for (const one of held) holdColumns(one, known.widths, known.width); return null }
  const style = getComputedStyle(table)
  const scale = perPixel()
  if (style.tableLayout === 'fixed' || !(scale > 0)) return null
  for (const row of hidden) row.classList.remove('paged-row-shown-before')
  const rows = header && hidden.length === 0 ? [...table.rows].slice(0, header.rows.length) : table.rows, width = inUnits((table.getClientRects()[0]?.width ?? 0) / scale)
  const columns = width > 0 ? columnWidths(rows, style.direction === 'rtl', scale) : null
  for (const row of hidden) row.classList.add('paged-row-shown-before')
  if (!columns) return null
  for (const one of held) holdColumns(one, columns, width)
  return { widths: columns, width }
}

/**
 * The rows of a long table near one page, the others taken out of it, so that a page of it costs what the page holds and not what the table does. As LibreOffice, whose table goes on
 * in a part of its own on each page, its header rows made again on top (tabfrm.cxx SwTabFrame::Split), and lays out the rows that one holds.
 * The table keeps the column widths all its rows gave it. The rows laid out are compared with the whole table's; one that differs, and every row is laid out again from then on.
 */
export class PagedTableRows {
  /** The table's own rows, those taken out too, and what each stands in. */
  readonly rows: HTMLTableRowElement[]
  private readonly parents: ParentNode[]
  private readonly places = new Map<Element, number>()
  /** Of the whole table laid out: each row's top below the block's and its height, and the widths of its cells. */
  private readonly tops: Float64Array
  private readonly heights: Float64Array
  private readonly cells: number[][]
  /** The rows that came out as in the whole table: with the columns held they do on the table's next page too. */
  private readonly isCompared: Uint8Array
  /** Where each row's text begins in the block's, and how many characters the block has. */
  private readonly texts: Float64Array
  readonly textLength: number
  /** How many footnote references stand before each row; null until one is asked for. */
  private notes: Float64Array | null = null
  /** The rows a part may begin at: no cell of a row before reaches into them. */
  private readonly isJoint: Uint8Array
  /** The leading header rows (data-header-row). */
  readonly headers: number
  private readonly table: HTMLTableElement
  /** The rows in the table: `first` to `end`, and before them the leading `top` header rows. */
  private first = 0
  private end: number
  private top = 0
  /** Over a cut row: the header rows drawn on top, and the boxes the table then stands in. */
  private over: { header: HTMLElement; rest: HTMLElement; shifted: HTMLElement } | null = null
  private isOver = false
  private goesOn: HTMLTableRowElement | null = null
  private free: number | undefined
  /** The height above and below what is laid out of the block. */
  leftOutAbove = 0
  leftOutBelow = 0

  /** Null: a table that is not held by its column widths alone (spaces between its cells, a height of its own), or whose pictures are still to come. `whole`: `block` laid out whole, `rectOf` its rectangles. */
  static of(block: HTMLElement, whole: HTMLElement, rectOf: RectOf, perPixel: number, key: string): PagedTableRows | null {
    const table = block.firstElementChild as HTMLTableElement, laidOut = whole.firstElementChild as HTMLTableElement, style = getComputedStyle(laidOut)
    if (!canHoldColumns(laidOut, block)) return null
    const texts = rowTexts(block, table), columns = texts && columnWidths(laidOut.rows, style.direction === 'rtl', perPixel)
    if (!columns) return null
    const rows = new PagedTableRows(block, table, laidOut, texts, rectOf, perPixel, { key, widths: columns, width: rectOf(laidOut).width })
    holdColumns(table, columns, rows.columns.width)
    return rows
  }

  private constructor(readonly block: HTMLElement, table: HTMLTableElement, laidOut: HTMLTableElement, texts: { starts: Float64Array; length: number }, rectOf: RectOf, private readonly perPixel: number, readonly columns: TableColumns) {
    this.table = table
    this.rows = [...table.rows]
    this.parents = this.rows.map(row => row.parentNode!)
    this.rows.forEach((row, i) => this.places.set(row, i))
    this.end = this.rows.length
    this.texts = texts.starts
    this.textLength = texts.length
    const top = rectOf(laidOut.parentElement!).top, places = Array.from(laidOut.rows, row => rectOf(row))
    this.tops = Float64Array.from(places, rect => rect.top - top)
    this.heights = Float64Array.from(places, rect => rect.height)
    this.cells = Array.from(laidOut.rows, row => Array.from(row.cells, cell => rectOf(cell).width))
    this.isJoint = spanJoints(this.rows)
    this.isCompared = new Uint8Array(this.rows.length)
    let headers = 0
    while (headers < this.rows.length && this.rows[headers]!.hasAttribute('data-header-row')) headers++
    this.headers = headers
  }

  /** The table's own row that holds `element`, by its number in the whole table; -1: none. */
  placeOf(element: Element): number {
    for (let at: Element | null = element; at && at !== this.block; at = at.parentElement) { const place = this.places.get(at); if (place !== undefined) return place }
    return -1
  }

  /** pagedFlow.ts lastFreeRow, asked once for the table. */
  get lastFree(): number { return this.free ??= lastFreeRow(this.rows) }

  /** Where the text of row `place` begins in the block's. */
  textStart(place: number): number { return this.texts[place]! }

  /** The rows in the table now, with their text; its offsets are the block's. */
  shown(): { rows: HTMLTableRowElement[]; texts: TextRun[] } {
    const rows = [...this.rows.slice(0, this.top), ...this.rows.slice(Math.max(this.top, this.first), this.end)]
    return { rows, texts: rows.flatMap(row => { const from = this.texts[this.places.get(row)!]!; return textNodes(row).map(run => ({ node: run.node, start: run.start + from, end: run.end + from })) }) }
  }

  /** Which of the block's footnote references `reference` is. */
  noteOrdinal(reference: Element): number {
    if (!this.notes) {
      this.notes = new Float64Array(this.rows.length)
      for (let i = 0, count = 0; i < this.rows.length; i++) { this.notes[i] = count; count += this.rows[i]!.querySelectorAll(FOOTNOTES).length }
    }
    const place = this.placeOf(reference)
    return this.notes[place]! + [...this.rows[place]!.querySelectorAll(FOOTNOTES)].indexOf(reference)
  }

  /** The block as it was: every row in it again. */
  makeWhole(): void {
    lowerCells(this.table)
    this.goesOn?.classList.remove('paged-row-goes-on')
    this.put(0, 0, this.rows.length)
    this.standOver(false)
    releaseColumns(this.table)
    this.block.style.marginTop = ''
    this.leftOutAbove = this.leftOutBelow = 0
  }

  /** In the table: its first `top` rows and those from `first` to `end`. Only rows that come or go are touched. */
  private put(top: number, first: number, end: number): void {
    const isIn = (i: number, top: number, first: number, end: number) => i < top || (i >= first && i < end)
    const spans = [[0, Math.max(top, this.top)], [this.first, this.end], [first, end]] as const
    for (const [from, to] of spans) for (let i = from; i < to; i++) if (!isIn(i, top, first, end)) this.rows[i]!.remove()
    let next: HTMLTableRowElement | null = null
    const add = (i: number) => {
      const row = this.rows[i]!, parent = this.parents[i]!
      if (row.parentNode !== parent) parent.insertBefore(row, next?.parentNode === parent ? next : null)
      next = row
    }
    for (let i = end - 1; i >= Math.max(first, top); i--) add(i)
    for (let i = top - 1; i >= 0; i--) add(i)
    this.top = top
    this.first = first
    this.end = end
  }

  /** The table stands below its header rows made again (pagedFlow.ts repeatHeaderOverCut), or in the block itself. */
  private standOver(isOver: boolean): void {
    if (isOver === this.isOver) return
    this.isOver = isOver
    if (!isOver) { this.over!.shifted.before(...this.over!.shifted.childNodes); this.block.replaceChildren(...[...this.over!.rest.childNodes].filter(node => node !== this.over!.shifted)); return }
    if (!this.over) {
      const document = this.block.ownerDocument, rest = document.createElement('div'), shifted = document.createElement('div')
      rest.className = 'paged-cut-rest'
      this.over = { header: repeatedHeader(this.table, this.rows.slice(0, this.headers), row => this.parents[this.places.get(row)!]!), rest, shifted }
    }
    const { header, rest, shifted } = this.over
    shifted.append(...this.block.childNodes)
    rest.replaceChildren(shifted)
    this.block.replaceChildren(header, rest)
    this.block.style.marginTop = ''
  }

  /** Leaves in the rows from the page that begins at `start` to `reach` further, and draws them as that page does. False: they are not as in the whole table, which stands whole again. */
  show(start: PageStart, reach: number, rectOf: RectOf): boolean {
    const count = this.rows.length, before = (row: number) => { while (row > 0 && !this.isJoint[row]) row--; return row }
    const isRow = start.repeatsHeader === true && start.y0 === 0, isOver = start.repeatsHeader === true && !isRow
    let from = 0, first = 0, y0 = start.y0
    if (isRow) {
      const text = textBeforeStart(start.offset)
      for (let high = count; from < high;) { const middle = (from + high) >> 1; if (this.texts[middle]! < text) from = middle + 1; else high = middle }
      // (rows without text share the place of the one after them)
      while (from < count - 1 && this.texts[from + 1] === text) from++
      from = first = Math.max(from, this.headers)
      if (first >= count || this.texts[first] !== text || !this.isJoint[first]) { this.makeWhole(); return false }
      y0 = this.tops[first]!
    } else {
      // (the row a page goes on in is named by its cut. By height it is a later one where a cell over it held it higher there than it is in the whole table: settleCutRow)
      if (start.cut) from = start.cut.row + 1
      else for (let high = count; from < high;) { const middle = (from + high) >> 1; if (this.tops[middle]! <= y0) from = middle + 1; else high = middle }
      // (a row more: the first one laid out has the table's own border above it)
      first = before(Math.max(0, before(Math.max(0, from - 1)) - 1))
    }
    let end = from
    while (end < count && (this.tops[end]! <= y0 + reach || !this.isJoint[end])) end++
    // (first: standOver copies the header rows as they are, and a cell raised for the page before made them higher)
    lowerCells(this.table)
    this.standOver(isOver)
    // the row a page goes on in is one that splits (pagedFlow.ts repeatHeaderOverCut); not one that begins at the page's top, where only a cell over it goes on
    this.goesOn?.classList.remove('paged-row-goes-on')
    this.goesOn = isOver && this.tops[Math.max(0, from - 1)]! < y0 - SAME ? this.rows[Math.max(0, from - 1)]! : null
    this.goesOn?.classList.add('paged-row-goes-on')
    this.put(isRow ? this.headers : 0, first, end)
    const holder = isOver ? this.over!.shifted : this.block, known = Math.min(first + 1, count - 1)
    let above = first === 0 ? 0 : this.tops[first]! - this.tops[0]!
    if (isRow) { holder.style.marginTop = ''; this.leftOutAbove = y0 - (this.tops[this.headers]! - this.tops[0]!) }
    else {
      holder.style.marginTop = `${above - y0}px`
      // (of its first piece: the pieces in the next columns begin at their top)
      const topOf = (element: Element) => element.getClientRects()[0]!.top / this.perPixel
      const off = first > 0 ? this.tops[known]! - above - (topOf(this.rows[known]!) - topOf(holder)) : 0
      if (off !== 0) holder.style.marginTop = `${(above += off) - y0}px`
      this.leftOutAbove = isOver ? y0 - rectOf(this.over!.header).height : above
    }
    raiseCells(this.table, start.cut, this.rows)
    this.leftOutBelow = end === count ? 0 : this.tops[count - 1]! + this.heights[count - 1]! - this.tops[end]!
    // (from the row a page goes on in, where its cells do not go on level, to the end of the cells over it, rows are lower than in the whole table)
    const cutFrom = start.cut ? start.cut.row - Math.max(0, ...start.cut.cells.map(([up]) => up)) : count
    let cutEnd = start.cut ? start.cut.row + 1 : count
    while (cutEnd < count && !this.isJoint[cutEnd]) cutEnd++
    for (let i = known; i < end - 1; i++) {
      if (this.isCompared[i] || (i >= cutFrom && i < cutEnd)) continue
      const row = this.rows[i]!, isOne = (part: Element) => part.getClientRects().length === 1
      let isWhole = isOne(row)
      if ((!isWhole || Math.abs(rectOf(row).height - this.heights[i]!) < SAME)
        && [...row.cells].every((cell, k) => { const isWholeCell = isOne(cell); isWhole &&= isWholeCell; return !isWholeCell || Math.abs(rectOf(cell).width - this.cells[i]![k]!) < SAME })) {
        if (isWhole) this.isCompared[i] = 1
        continue
      }
      this.makeWhole()
      return false
    }
    return true
  }
}

/** Where the text of each of the table's rows begins in the block's. Null: the rows do not stand in the text in their order. */
function rowTexts(block: HTMLElement, table: HTMLTableElement): { starts: Float64Array; length: number } | null {
  const { rows } = table, own = [...rows], starts = new Float64Array(own.length), lengthOf = (element: HTMLElement) => textNodes(element).at(-1)?.end ?? 0
  let next = 0, length = 0
  const walk = (parent: Element) => {
    for (const node of parent.childNodes) {
      if (node === own[next]) { starts[next++] = length; length += lengthOf(node as HTMLElement) }
      else if (node.nodeType === Node.TEXT_NODE) length += (node as Text).data.length
      else if (node === table || (parent === table && /^T(BODY|HEAD|FOOT)$/.test((node as Element).tagName))) walk(node as Element)
      else if (node.nodeType === Node.ELEMENT_NODE) length += lengthOf(node as HTMLElement)
    }
  }
  walk(block)
  return next === own.length ? { starts, length } : null
}
