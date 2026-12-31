import { HELD_STYLE, spanJoints, type PageStart } from './pagedFlow'
import { ownTable, rowsOf } from './pagedCutRow'
import { canHoldColumns, columnWidths, holdColumns, isColumnsHeld, SAME, type TableColumns } from './pagedTableRows'

// A drawn page lays out only its own rows of a long table (NOTES.md, "Tables laid out page by page"). LibreOffice's page has a table frame with those rows alone (tabfrm.cxx SwTabFrame::Split). Here the others stay in
// the block, for its text and its rows are read by everything that finds a place in it, and are not laid out: as the rows between a page's header rows and its first one (pagedFlow.ts repeatHeaderRows).

/** A table laid out whole, as its pages need it: its columns, each row's top below the block's, last the end of the last one, and the rows a part may begin at (spanJoints). `left`, `right`: how far its cells begin and end from the table's own sides. `isFixed`: its first row alone makes its columns (table-layout: fixed). `isRefused`: its rows alone came out otherwise. */
export interface TableShape extends TableColumns { tops: Float64Array; joints: Uint8Array; left: number; right: number; isFixed: boolean; isRefused?: boolean }

/** Of `whole`, a block laid out whole, if it is a table higher than `least`; its columns held it comes out the same with some rows left out. */
export function shapeOf(whole: HTMLElement, rectOf: (element: Element) => DOMRect, perPixel: number, key: string, least: number): TableShape | null {
  const table = whole.firstElementChild
  if (table?.tagName !== 'TABLE' || whole.childElementCount > 1 || rectOf(table).height <= least || !canHoldColumns(table as HTMLTableElement, whole)) return null
  const style = getComputedStyle(table), isFixed = style.tableLayout === 'fixed', rows = rowsOf(table), widths = columnWidths(rows, style.direction === 'rtl', perPixel)
  const own = table.getClientRects()[0], sides = own && cellSides(own, rows.slice(0, 1))
  if (!widths || !own || !sides) return null
  const { width } = rectOf(table), cells = widths.reduce((sum, wide) => sum + wide, 0)
  // (of the side its first row begins at: that row need not reach the other)
  const left = style.direction === 'rtl' ? width - (own.right - sides.right) / perPixel - cells : (sides.left - own.left) / perPixel
  const top = rectOf(whole).top, tops = new Float64Array(rows.length + 1)
  rows.forEach((row, i) => { const rect = rectOf(row); tops[i] = rect.top - top; tops[i + 1] = rect.bottom - top })
  return { key, widths, width, tops, joints: spanJoints(rows), left, right: width - left - cells, isFixed }
}

/** Between what sides the cells of `rows` stand, in the first piece of their table, `own`. */
function cellSides(own: DOMRect, rows: readonly HTMLTableRowElement[]): { left: number; right: number } | null {
  let left = Infinity, right = -Infinity
  for (const row of rows) for (const cell of [row.cells[0], row.cells[row.cells.length - 1]]) {
    const rect = cell?.getClientRects()[0]
    if (rect && rect.width > 0 && rect.left < own.right && rect.right > own.left) { left = Math.min(left, rect.left); right = Math.max(right, rect.right) }
  }
  return left < right ? { left, right } : null
}

/**
 * The cells of `table` stand between the sides they have in the whole one. Where borders are shared, half of the thickest at a side stands outside every row's cells: without its row the columns were half a pixel off.
 * What the table loses in width there, its margin takes.
 */
function keepSides(table: HTMLTableElement, rows: readonly HTMLTableRowElement[], shape: TableShape, perPixel: number): void {
  const before = ownSides.get(table)
  if (before) { Object.assign(table.style, before); ownSides.delete(table) }
  const own = table.getClientRects()[0], sides = own && cellSides(own, rows)
  if (!own || !sides) return
  const left = shape.left - (sides.left - own.left) / perPixel, right = shape.right - (own.right - sides.right) / perPixel
  if (Math.abs(left) < SAME_ON_SCREEN && Math.abs(right) < SAME_ON_SCREEN) return
  const { marginLeft, marginRight } = getComputedStyle(table)
  ownSides.set(table, { marginLeft: table.style.marginLeft, marginRight: table.style.marginRight, width: table.style.width })
  Object.assign(table.style, { marginLeft: `${parseFloat(marginLeft) + left}px`, marginRight: `${parseFloat(marginRight) + right}px`, width: `${shape.width - left - right}px` })
}
/** What a table's own style said before keepSides. */
const ownSides = new WeakMap<HTMLTableElement, { marginLeft: string; marginRight: string; width: string }>()

/** Rows enough for a table of some pages: what a drawn page asks before it has one laid out for its shape. */
export const isLongTable = (html: string): boolean => { let rows = 0; for (let at = html.indexOf('<tr'); at >= 0 && rows <= 64; at = html.indexOf('<tr', at + 3)) rows++; return rows > 64 }

const ELSEWHERE = 'paged-row-elsewhere', FOR_WIDTHS = 'paged-row-for-widths', SHOWN_BEFORE = 'paged-row-shown-before'
/** The rows a block has laid out: [first, end) of its table's own; those not in here all are. */
const laidOut = new WeakMap<HTMLElement, { first: number; end: number }>()

/** Rows [first, end) of `block` are laid out, no others. Those laid out only now come back. */
function layOut(block: HTMLElement, rows: readonly HTMLTableRowElement[], first: number, end: number): HTMLTableRowElement[] {
  const was = laidOut.get(block) ?? { first: 0, end: rows.length }, come: HTMLTableRowElement[] = []
  for (let i = was.first; i < was.end; i++) if (i < first || i >= end) rows[i]!.classList.add(ELSEWHERE)
  for (let i = first; i < end; i++) if (i < was.first || i >= was.end) { const row = rows[i]!; row.classList.remove(ELSEWHERE); if (row.className === '') row.removeAttribute('class'); come.push(row) }
  if (first === 0 && end === rows.length) laidOut.delete(block); else laidOut.set(block, { first, end })
  return come
}

/**
 * `block`, a table on a page that begins at `start` (null: before the table), lays out the rows from there to `reach` further (of a column of text), with the columns of the whole table. Before anything of it is measured. `isAnew`: rows
 * laid out only now, to be decorated; `settle`: once the page is, puts them where they stand in the whole table (`perPixel`: of the screen for one of the page).
 */
export function layOutOwnRows(block: HTMLElement, shape: TableShape, start: PageStart | null, reach: number, perPixel: () => number): { isAnew: readonly HTMLTableRowElement[]; settle: (perPixel: number) => void } | null {
  const table = ownTable(block), rows = table ? rowsOf(table) : [], count = shape.tops.length - 1, { tops, joints } = shape
  if (!table || rows.length !== count || shape.isRefused) return null
  const before = (row: number) => { while (row > 0 && !joints[row]) row--; return row }
  // (a page that begins at a whole row under the header rows made again: those between are not laid out already)
  const isRow = start?.repeatsHeader === true && start.y0 === 0, columns = block.closest<HTMLElement>('.paged-columns')
  let from = 0, y0 = start?.y0 ?? 0
  if (isRow) { for (let i = 0; i < count && (from === 0 || rows[i]!.classList.contains(SHOWN_BEFORE)); i++) if (rows[i]!.classList.contains(SHOWN_BEFORE)) from = i + 1; y0 = tops[from]! }
  else if (start?.cut) from = start.cut.row + 1
  else if (y0 > 0) for (let high = count; from < high;) { const middle = (from + high) >> 1; if (tops[middle]! <= y0) from = middle + 1; else high = middle }
  // (a row more above: the first one laid out has the table's own border over it. In columns those above the page's are taken out already: pagedCutRow.ts holdRowsAbove)
  const first = isRow || columns ? 0 : before(Math.max(0, before(Math.max(0, from - 1)) - 1))
  const far = y0 + reach * (Number(columns?.style.columnCount) || 1)
  let end = Math.max(from, first + 1)
  while (end < count && (tops[end]! <= far || !joints[end])) end++
  if (first === 0 && end === count && !laidOut.has(block)) return null
  // (a table whose first row makes its columns keeps it, without height: the widths told, held again, came out up to 0.7 px off where a cell takes many columns)
  if (!isColumnsHeld(table)) {
    if (shape.isFixed) table.setAttribute(HELD_STYLE, table.getAttribute('style') ?? '')
    else holdColumns(table, shape.widths, shape.width)
  }
  if (shape.isFixed) rows[0]!.classList.toggle(FOR_WIDTHS, first > 0)
  const isAnew = layOut(block, rows, first, end)
  keepSides(table, rows.slice(first, end), shape, perPixel())
  const holder = block.querySelector<HTMLElement>(':scope > .paged-cut-rest > *') ?? block, above = first === 0 ? 0 : tops[first]! - tops[0]!
  if (first > 0) holder.style.marginTop = `${above - y0}px`
  return { isAnew, settle: perPixel => {
    const topOf = (element: Element) => element.getClientRects()[0]?.top, known = first + 1
    if (first > 0) {
      const at = topOf(rows[known]!), top = topOf(holder)
      const off = at === undefined || top === undefined ? 0 : tops[known]! - above - (at - top) / perPixel
      if (Math.abs(off) > 0.001) holder.style.marginTop = `${above + off - y0}px`
    }
    // (from the row a page goes on in, where its cells do not go on level, to the end of the cells over it, rows are lower than in the whole table)
    const cutFrom = start?.cut ? start.cut.row - Math.max(0, ...start.cut.cells.map(([up]) => up)) : count
    let cutEnd = start?.cut ? start.cut.row + 1 : count
    while (cutEnd < count && !joints[cutEnd]) cutEnd++
    for (let i = Math.max(from, known); i < end - 1; i++) {
      if (i >= cutFrom && i < cutEnd) continue
      const pieces = rows[i]!.getClientRects()
      if (pieces.length !== 1 || Math.abs(pieces[0]!.height / perPixel - (tops[i + 1]! - tops[i]!)) < SAME_ON_SCREEN) continue
      // its rows alone are other than in the whole table: that is laid out, here and on its other pages
      shape.isRefused = true
      rows[0]!.classList.remove(FOR_WIDTHS)
      layOut(block, rows, 0, count)
      const sides = ownSides.get(table)
      if (sides) { Object.assign(table.style, sides); ownSides.delete(table) }
      if (first > 0) holder.style.marginTop = `${-y0}px`
      return
    }
  } }
}

/** How far a height read on the screen may be from the measured one: a page drawn small tells it coarser. */
const SAME_ON_SCREEN = Math.max(SAME, 0.05)

/**
 * Every long table on a drawn page (layOutOwnRows). `shapeOf`: of block `index`, if it is one. `anew`: rows laid out only now in blocks that stood here before; `settle` once the page is decorated.
 */
export function layOutLongTables(body: HTMLElement, start: PageStart, reach: number, shapeOf: (index: number) => TableShape | undefined): { isAny: boolean; anew: HTMLTableRowElement[]; settle: (perPixel: number) => void } {
  // (as pagedView.ts has it for the rows)
  let scale = 0
  const perPixel = () => scale ||= body.getBoundingClientRect().height / parseFloat(getComputedStyle(body).height)
  const anew: HTMLTableRowElement[] = [], settled: ((perPixel: number) => void)[] = []
  for (const block of body.querySelectorAll<HTMLElement>('.paged-block')) {
    const index = Number(block.dataset.block), shape = shapeOf(index), own = shape && layOutOwnRows(block, shape, index === start.block ? start : null, reach, perPixel)
    if (own) { anew.push(...own.isAnew); settled.push(own.settle) }
  }
  return { isAny: settled.length > 0, anew, settle: perPixel => { for (const one of settled) one(perPixel) } }
}
