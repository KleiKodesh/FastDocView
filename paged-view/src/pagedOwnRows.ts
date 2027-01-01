import { HELD_COLUMNS, lastFreeRow, spanJoints, type PageStart } from './pagedFlow'
import { ownTable, rowsOf } from './pagedCutRow'
import { canHoldColumns, columnWidths, holdColumns, rowTexts, isColumnsHeld, type TableColumns } from './pagedTableRows'
import { stepsPerPixel, styleOf } from './pagedSteps'

// A drawn page lays out only its own rows of a long table (NOTES.md, "Tables laid out page by page"). LibreOffice's page has a table frame with those rows alone (tabfrm.cxx SwTabFrame::Split). Here the others stay in
// the block, for its text and its rows are read by everything that finds a place in it, and are not laid out: as the rows between a page's header rows and its first one (pagedFlow.ts repeatHeaderRows).

/** A table laid out whole, as its pages need it: its columns, each row's top below the block's, last the end of the last one, and the rows a part may begin at (spanJoints). `left`, `right`: how far its cells begin and end from the table's own sides. `headers`: its leading header rows. `lastFree`: pagedFlow.ts lastFreeRow. `texts`: how many characters stand before each row, last the block's. `isRefused`: its rows alone came out otherwise. */
export interface TableShape extends TableColumns { tops: Float64Array; joints: Uint8Array; left: number; right: number; headers: number; lastFree: number; texts: Float64Array; isRefused?: boolean }

/** Of `whole`, a block laid out whole, if it is a table higher than `least`; its columns held it comes out the same with some rows left out. */
export function shapeOf(whole: HTMLElement, rectOf: (element: Element) => DOMRect, perPixel: number, key: string, least: number): TableShape | null {
  const table = whole.firstElementChild
  if (table?.tagName !== 'TABLE' || whole.childElementCount > 1 || rectOf(table).height <= least || !canHoldColumns(table as HTMLTableElement, whole)) return null
  const style = getComputedStyle(table), rows = rowsOf(table), widths = columnWidths(rows, style.direction === 'rtl', perPixel)
  const sides = cellSides(table as HTMLTableElement, rows[0]!, perPixel)
  const texts = rowTexts(whole, table as HTMLTableElement)
  if (!widths || !sides || !texts || rows.length <= FEW_ROWS) return null
  let headers = 0
  while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
  // (that row need not reach the other side)
  const { width } = rectOf(table), cells = widths.reduce((sum, wide) => sum + wide, 0), left = style.direction === 'rtl' ? width - sides.right - cells : sides.left
  const top = rectOf(whole).top, tops = new Float64Array(rows.length + 1)
  rows.forEach((row, i) => { const rect = rectOf(row); tops[i] = rect.top - top; tops[i + 1] = rect.bottom - top })
  return { key, widths, width, tops, joints: spanJoints(rows), left, right: width - left - cells, headers, lastFree: lastFreeRow(rows), texts }
}

/** How far from its table's own sides the cells of `row` begin and end, in the first piece of both. */
function cellSides(table: HTMLTableElement, row: HTMLTableRowElement, perPixel: number): { left: number; right: number } | null {
  const own = table.getClientRects()[0], rects = [row.cells[0], row.cells[row.cells.length - 1]].map(cell => cell?.getClientRects()[0])
  if (!own || !rects[0] || !rects[1]) return null
  return { left: (Math.min(rects[0].left, rects[1].left) - own.left) / perPixel, right: (own.right - Math.max(rects[0].right, rects[1].right)) / perPixel }
}

/** As cellSides, of a table whose columns are held: where its first column begins and its last one ends, which no row need have a cell in. */
export function heldSides(table: HTMLTableElement, perPixel: number): { left: number; right: number } | null {
  const own = table.getClientRects()[0], columns = table.querySelectorAll(`:scope > .${HELD_COLUMNS} > col`), rects = [columns[0], columns[columns.length - 1]].map(column => column?.getClientRects()[0])
  if (!own || !rects[0] || !rects[1]) return null
  return { left: (Math.min(rects[0].left, rects[1].left) - own.left) / perPixel, right: (own.right - Math.max(rects[0].right, rects[1].right)) / perPixel }
}

/**
 * The cells of `table` stand between the sides they have in the whole one. Where borders are shared, half of the thickest at a side stands outside every row's cells: without its row the columns were half a pixel off.
 * What the table loses in width there, its margin takes.
 */
function keepSides(table: HTMLTableElement, shape: TableShape, perPixel: number): void {
  const before = ownSides.get(table)
  if (before) { Object.assign(table.style, before); ownSides.delete(table) }
  const sides = heldSides(table, perPixel)
  if (!sides) return
  const left = shape.left - sides.left, right = shape.right - sides.right
  if (Math.abs(left) < SAME_ON_SCREEN && Math.abs(right) < SAME_ON_SCREEN) return
  const { marginLeft, marginRight } = getComputedStyle(table), steps = stepsPerPixel(table)
  ownSides.set(table, { marginLeft: table.style.marginLeft, marginRight: table.style.marginRight, width: table.style.width })
  Object.assign(table.style, { marginLeft: styleOf(parseFloat(marginLeft) + left, steps), marginRight: styleOf(parseFloat(marginRight) + right, steps), width: styleOf(shape.width - left - right, steps) })
}
/** What a table's own style said before keepSides. */
const ownSides = new WeakMap<HTMLTableElement, { marginLeft: string; marginRight: string; width: string }>()

/** Kept for a table whose pages always have all of it: not so high, with a height of its own, or spaces between its cells. */
export const refusedShape = (key: string): TableShape => ({ key, widths: [], width: 0, tops: new Float64Array(1), joints: new Uint8Array(1), left: 0, right: 0, headers: 0, lastFree: 0, texts: new Float64Array(1), isRefused: true })

/** A table of no more rows is always laid out whole. */
const FEW_ROWS = 64
/** Rows enough for a table of some pages: what a drawn page asks before it has one laid out for its shape. (Those of a table in a cell count here, and not in shapeOf.) */
export const isLongTable = (html: string): boolean => { let rows = 0; for (let at = html.indexOf('<tr'); at >= 0 && rows <= FEW_ROWS; at = html.indexOf('<tr', at + 3)) rows++; return rows > FEW_ROWS }

const ELSEWHERE = 'paged-row-elsewhere', SHOWN_BEFORE = 'paged-row-shown-before'
/** The rows a block had when some were last left out, and which were laid out: [first, end). A block not in here has all of them. */
const laidOut = new WeakMap<HTMLElement, { rows: readonly HTMLTableRowElement[]; first: number; end: number }>()

/** Rows [first, end) of `block` are laid out, no others. Those laid out only now come back. */
function layOut(block: HTMLElement, rows: readonly HTMLTableRowElement[], first: number, end: number): HTMLTableRowElement[] {
  const before = laidOut.get(block), come: HTMLTableRowElement[] = []
  // (an edit may have put rows in or taken some out of a block that stays: then each is looked at)
  const was = !before ? { first: 0, end: rows.length } : before.rows.length === rows.length && before.rows.every((row, i) => row === rows[i]) ? before : null
  const show = (row: HTMLTableRowElement) => { row.classList.remove(ELSEWHERE); if (row.className === '') row.removeAttribute('class'); come.push(row) }
  if (!was) rows.forEach((row, i) => { const isOut = row.classList.contains(ELSEWHERE); if (i < first || i >= end) { if (!isOut) row.classList.add(ELSEWHERE) } else if (isOut) show(row) })
  else {
    for (let i = was.first; i < was.end; i++) if (i < first || i >= end) rows[i]!.classList.add(ELSEWHERE)
    for (let i = first; i < end; i++) if (i < was.first || i >= was.end) show(rows[i]!)
  }
  if (first === 0 && end === rows.length) laidOut.delete(block); else laidOut.set(block, { rows, first, end })
  return come
}

/** The end of the rows `block` has laid out, of its table's `count`. */
export const laidOutEnd = (block: HTMLElement, count: number): number => laidOut.get(block)?.end ?? count

/** What a table stands in on its page: under header rows made again, or the block itself. */
const holderOf = (block: HTMLElement) => block.querySelector<HTMLElement>(':scope > .paged-cut-rest > *') ?? block

/** `block` has all its rows again, as a page draws a table whose shape is not known. `y0`: where in it the page begins. */
function layOutAll(block: HTMLElement, y0: number): HTMLTableRowElement[] {
  const table = ownTable(block), was = laidOut.get(block)
  if (!table || !was) return []
  if (was.first > 0) holderOf(block).style.marginTop = styleOf(-y0, stepsPerPixel(block))
  const sides = ownSides.get(table), rows = rowsOf(table)
  if (sides) { Object.assign(table.style, sides); ownSides.delete(table) }
  return layOut(block, rows, 0, rows.length)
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
  else if (y0 > 0) {
    // (of the row it goes on in and the one at its top the first: a cell may have held the first lower here than in the whole table, and lines over it may stand here still)
    for (let high = count; from < high;) { const middle = (from + high) >> 1; if (tops[middle]! <= y0) from = middle + 1; else high = middle }
    if (start?.cut) from = Math.min(from, start.cut.row + 1)
  }
  // (a row more above: the first one laid out has the table's own border over it. In columns those above the page's are taken out already: pagedCutRow.ts holdRowsAbove)
  const first = isRow || columns ? 0 : before(Math.max(0, before(Math.max(0, from - 1)) - 1))
  const far = y0 + reach * (Number(columns?.style.columnCount) || 1)
  let end = Math.max(from, first + 1)
  while (end < count && (tops[end]! <= far || !joints[end])) end++
  if (first === 0 && end === count && !laidOut.has(block)) return null
  if (!isColumnsHeld(table)) holdColumns(table, shape.widths, shape.width)
  const isAnew = layOut(block, rows, first, end)
  keepSides(table, shape, perPixel())
  const holder = holderOf(block), steps = stepsPerPixel(block), above = first === 0 ? 0 : tops[first]! - tops[0]!
  if (first > 0) holder.style.marginTop = styleOf(above - y0, steps)
  return { isAnew, settle: perPixel => {
    const topOf = (element: Element) => element.getClientRects()[0]?.top, known = first + 1
    if (first > 0) {
      const at = topOf(rows[known]!), top = topOf(holder)
      const off = at === undefined || top === undefined ? 0 : tops[known]! - above - (at - top) / perPixel
      if (Math.abs(off) * steps > 0.5) holder.style.marginTop = styleOf(above + off - y0, steps)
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
      layOutAll(block, y0)
      return
    }
  } }
}

/**
 * How many px of the screen one of the page `body` is. By the height the browser gave it, rounded as its rectangle is: by the page's own height it is off by some 1/60,000, and a row far down its table stood 0.14 px lower
 * than measured, a column came out 1/64 px narrower, and a line that just fits went to two.
 */
export const scaleOf = (body: HTMLElement): number => body.getBoundingClientRect().height / parseFloat(getComputedStyle(body).height)

/** How far a height read on the screen may be from the measured one: a page drawn small tells it coarser. */
export const SAME_ON_SCREEN = 0.05

/**
 * Every long table on a drawn page (layOutOwnRows). `shapeOf`: of block `index`, if it is one. `anew`: rows laid out only now in blocks that stood here before; `settle` once the page is decorated.
 */
export function layOutLongTables(body: HTMLElement, start: PageStart, reach: number, shapeOf: (index: number) => TableShape | undefined): { isAny: boolean; anew: HTMLTableRowElement[]; settle: (perPixel: number) => void } {
  let scale = 0
  const perPixel = () => scale ||= scaleOf(body)
  const anew: HTMLTableRowElement[] = [], settled: ((perPixel: number) => void)[] = []
  for (const block of body.querySelectorAll<HTMLElement>('.paged-block')) {
    const index = Number(block.dataset.block), shape = shapeOf(index), own = shape && layOutOwnRows(block, shape, index === start.block ? start : null, reach, perPixel)
    if (own) { anew.push(...own.isAnew); settled.push(own.settle) } else anew.push(...layOutAll(block, index === start.block ? start.y0 : 0))
  }
  return { isAny: settled.length > 0, anew, settle: perPixel => { for (const one of settled) one(perPixel) } }
}
