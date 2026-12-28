/** A row out of the layout: its page is another one (PagedTableRows). */
export const ROW_LEFT_OUT = 'paged-row-left-out'
/** How far (px) a width or height laid out again may be read off the first one: the browser's own unit, 1/64 (one row of a column was read so, its other rows the same). */
const SAME = 0.016

/**
 * The rows of a long table near one page, the others left out of the layout, so that a page of it costs what the page holds and not what the table does. As LibreOffice, whose table goes on
 * in a part of its own on each page (tabfrm.cxx SwTabFrame::Split) and lays out the rows that one holds.
 * The table keeps the column widths all its rows gave it. The rows laid out are compared with the whole table's; one that differs, and every row is laid out again from then on.
 */
export class PagedTableRows {
  private readonly rows: HTMLTableRowElement[]
  /** Of the whole table laid out: each row's top below the block's and its height, and the widths of its cells. */
  private readonly tops: Float64Array
  private readonly heights: Float64Array
  private readonly cells: number[][]
  /** The rows a part may begin at: no cell of a row before reaches into them. */
  private readonly isJoint: Uint8Array
  private readonly table: HTMLTableElement
  private readonly own: { style: string | null; columns: Element[] }
  private first = 0
  private end: number
  /** The height of the rows left out above and below. */
  leftOutAbove = 0
  leftOutBelow = 0

  /** Null: a table that is not held by its column widths alone (spaces between its cells, a height of its own), or whose pictures are still to come. `whole`: `block` laid out whole, `rectOf` its rectangles. */
  static of(block: HTMLElement, whole: HTMLElement, rectOf: (element: Element) => DOMRect): PagedTableRows | null {
    const table = block.firstElementChild as HTMLTableElement, laidOut = whole.firstElementChild as HTMLTableElement, style = getComputedStyle(laidOut)
    if (table.style.height || (style.borderCollapse !== 'collapse' && parseFloat(style.borderSpacing) !== 0) || [...block.querySelectorAll('img')].some(image => !image.complete)) return null
    const rows = new PagedTableRows(block, table, laidOut, rectOf), columns = rows.columnWidths(laidOut, style.direction === 'rtl', rectOf)
    return columns === null ? null : (rows.hold(columns, rectOf(laidOut).width), rows)
  }

  private constructor(readonly block: HTMLElement, table: HTMLTableElement, laidOut: HTMLTableElement, rectOf: (element: Element) => DOMRect) {
    this.table = table
    this.rows = [...table.rows]
    this.end = this.rows.length
    this.own = { style: table.getAttribute('style'), columns: [...table.children].filter(child => child.matches('colgroup, col')) }
    const top = rectOf(laidOut.parentElement!).top, places = Array.from(laidOut.rows, row => rectOf(row))
    this.tops = Float64Array.from(places, rect => rect.top - top)
    this.heights = Float64Array.from(places, rect => rect.height)
    this.cells = Array.from(laidOut.rows, row => Array.from(row.cells, cell => rectOf(cell).width))
    this.isJoint = new Uint8Array(this.end + 1).fill(1)
    // (rowspan 0: to the end of its rows)
    let reach = 0
    this.rows.forEach((row, i) => { if (reach > i) this.isJoint[i] = 0; for (const cell of row.cells) reach = Math.max(reach, cell.rowSpan === 0 ? this.end : i + cell.rowSpan) })
  }

  /** The width of every column of the grid, from the sides of the cells; a side no cell shows lies evenly between those beside it. */
  private columnWidths(laidOut: HTMLTableElement, isRightToLeft: boolean, rectOf: (element: Element) => DOMRect): number[] | null {
    const sides: number[] = [], taken: number[] = [], along = (x: number) => isRightToLeft ? -x : x
    for (const row of laidOut.rows) {
      let column = 0
      for (const cell of row.cells) {
        while ((taken[column] ?? 0) > 0) column++
        const rect = rectOf(cell), from = along(isRightToLeft ? rect.right : rect.left)
        for (let k = 0; k < cell.colSpan; k++) taken[column + k] = cell.rowSpan === 0 ? Infinity : cell.rowSpan
        sides[column] ??= from
        sides[column += cell.colSpan] ??= from + rect.width
      }
      for (let k = 0; k < taken.length; k++) if (taken[k]! > 0) taken[k]!--
    }
    if (sides[0] === undefined) return null
    for (let k = 1, known = 0; k < sides.length; k++) {
      if (sides[k] === undefined) continue
      for (let between = known + 1; between < k; between++) sides[between] = sides[known]! + (sides[k]! - sides[known]!) * (between - known) / (k - known)
      known = k
    }
    const widths = sides.slice(1).map((side, k) => side - sides[k]!)
    return widths.every(width => width >= 0) ? widths : null
  }

  private hold(columns: readonly number[], width: number): void {
    for (const one of this.own.columns) one.remove()
    const group = this.table.ownerDocument.createElement('colgroup')
    for (const wide of columns) { const column = group.appendChild(group.ownerDocument.createElement('col')); column.style.width = `${wide}px` }
    this.table.caption ? this.table.caption.after(group) : this.table.prepend(group)
    this.table.style.tableLayout = 'fixed'
    this.table.style.width = `${width}px`
  }

  /** A copy of the block (or itself) with every row in it again. */
  makeWhole(block: HTMLElement): void {
    const table = block.firstElementChild as HTMLTableElement
    for (const row of table.querySelectorAll(`:scope > * > .${ROW_LEFT_OUT}`)) row.classList.remove(ROW_LEFT_OUT)
    for (const group of [...table.children].filter(child => child.matches('colgroup'))) group.remove()
    const columns = this.own.columns.map(one => one.cloneNode(true))
    table.caption ? table.caption.after(...columns) : table.prepend(...columns)
    if (this.own.style === null) table.removeAttribute('style'); else table.setAttribute('style', this.own.style)
  }

  /** Leaves in the rows from the page that begins `y0` below the block's top to `reach` further, and pulls the block up to it. False: they are not as in the whole table, which is laid out whole again. */
  show(y0: number, reach: number, rectOf: (element: Element) => DOMRect): boolean {
    const count = this.rows.length, before = (row: number) => { while (row > 0 && !this.isJoint[row]) row--; return row }
    let from = 0, high = count
    while (from < high) { const middle = (from + high) >> 1; if (this.tops[middle]! <= y0) from = middle + 1; else high = middle }
    let end = from
    while (end < count && (this.tops[end]! <= y0 + reach || !this.isJoint[end])) end++
    // (a row more: the first one laid out has the table's own border above it)
    const first = before(Math.max(0, before(Math.max(0, from - 1)) - 1))
    for (let i = Math.min(first, this.first); i < Math.max(end, this.end); i++) {
      const isOut = i < first || i >= end
      if (isOut !== (i < this.first || i >= this.end)) this.rows[i]!.classList.toggle(ROW_LEFT_OUT, isOut)
    }
    this.first = first
    this.end = end
    const topOf = (row: number) => rectOf(this.rows[row]!).top - rectOf(this.block).top, known = Math.min(first + 1, count - 1)
    this.leftOutAbove = first === 0 ? 0 : this.tops[first]! - this.tops[0]!
    this.block.style.marginTop = `${this.leftOutAbove - y0}px`
    const off = this.tops[known]! - this.leftOutAbove - topOf(known)
    if (first > 0 && off !== 0) this.block.style.marginTop = `${(this.leftOutAbove += off) - y0}px`
    this.leftOutBelow = end === count ? 0 : this.tops[count - 1]! + this.heights[count - 1]! - this.tops[end]!
    for (let i = known; i < end - 1; i++) {
      const row = this.rows[i]!
      if ([...row.cells].every((cell, k) => cell.getClientRects().length !== 1 || Math.abs(rectOf(cell).width - this.cells[i]![k]!) < SAME)
        && (row.getClientRects().length !== 1 || Math.abs(rectOf(row).height - this.heights[i]!) < SAME)) continue
      this.makeWhole(this.block)
      this.block.style.marginTop = `${-y0}px`
      this.leftOutAbove = this.leftOutBelow = 0
      return false
    }
    return true
  }
}
