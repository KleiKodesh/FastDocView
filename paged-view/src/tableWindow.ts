/**
 * The rows of a long table that a page can hold, laid out without the others (PagedMeasurer.measure).
 *
 * LibreOffice lays a table out page by page: SwTabFrame::Split (tabfrm.cxx:1171) moves the rows from the cut on to the follow table on the next
 * page, which has the same width, and lcl_InnerCalcLayout (:1996) formats rows down to the page's bottom only. Chromium lays out what
 * is in the flow, so the rows outside are not in it (display: none): one empty row as high as they are stands for the ones above, so
 * every place stays where it is in the whole table; their text stays in the document, so every offset and cell number does too. Heights and column
 * widths are the ones of the table laid out whole, once, in the probe - for all the pages in it, not for each.
 */
export const TABLE_WINDOW_CSS = `
.paged-block tr.paged-row-outside { display: none; }
.paged-block tr.paged-rows-outside, .paged-block tr.paged-rows-outside > td { padding: 0; border: 0; }
`

/** Where the columns of `table` begin and the last one ends, px from its reading start; null when it is no plain grid (sections of its own, a caption). */
function columnEdges(table: HTMLTableElement): number[] | null {
  if (table.tBodies.length !== 1 || table.tHead || table.tFoot || table.caption) return null
  const box = table.getBoundingClientRect(), isRightToLeft = table.ownerDocument.defaultView!.getComputedStyle(table).direction === 'rtl'
  const edges: (number | undefined)[] = [], heldBelow: number[] = []                       // rows a merged cell still takes in each column
  for (const row of table.rows) {
    let column = 0
    for (const cell of row.cells) {
      if (cell.rowSpan === 0) return null
      while ((heldBelow[column] ?? 0) > 0) column++
      const rect = cell.getBoundingClientRect(), start = isRightToLeft ? box.right - rect.right : rect.left - box.left
      edges[column] ??= start
      for (let i = 0; i < cell.colSpan; i++) heldBelow[column + i] = Math.max(heldBelow[column + i] ?? 0, cell.rowSpan)
      column += cell.colSpan
      edges[column] ??= start + rect.width
    }
    for (let i = 0; i < heldBelow.length; i++) heldBelow[i] = Math.max(0, (heldBelow[i] ?? 0) - 1)
  }
  if (edges.length < 2) return null
  // (a column no cell begins or ends at: anywhere between its neighbours)
  for (let i = 0; i < edges.length; i++) if (edges[i] === undefined) {
    let after = i
    while (edges[after] === undefined) after++
    edges[i] = edges[i - 1]! + (edges[after]! - edges[i - 1]!) / (after - i + 1)
  }
  return edges as number[]
}

/** The columns of the tables of a block laid out whole, read once each. */
export type ColumnsOf = Map<HTMLTableElement, number[] | null>

/** The widths (px) of a table's columns and its own. */
export interface TableColumns { columns: number[]; width: number }

/** Which rows of a table stay in the layout, [first, end), and what stands for the others; the same for tables in its cells. */
export interface TableWindow {
  first: number
  end: number
  /** The height (px) of the rows left out above and below. */
  above: number
  below: number
  /**
   * The columns' widths and the table's (px), as in the whole table: set on every table with rows left out, in it or in a table in its cells - the
   * text left out no longer asks for its width, neither of its own table nor of the ones around it.
   */
  columns: number[]
  width: number
  inner: { row: number; cell: number; table: number; window: TableWindow }[]
}

const tablesIn = (cell: HTMLTableCellElement) => [...cell.querySelectorAll('table')].filter(table => table.parentElement!.closest('td, th') === cell)

/**
 * The window of `table`, laid out whole in a block that begins at `blockTop`: the rows between `from` and `to` (px below the block's top) and one more
 * on either side - whether it keeps with its neighbour is asked. `from` null: none is left out above. `shown`: rows that stay. Reads the
 * layout only: nothing may be changed between these reads, or each would lay out again. Null: nothing to leave out.
 */
export function windowOf(table: HTMLTableElement, columns: ColumnsOf, blockTop: number, zoom: number, from: number | null, to: number, shown: Set<HTMLTableRowElement>): TableWindow | null {
  const rows = [...table.rows]
  if (rows.length === 0) return null
  const topOf = (i: number) => (rows[i]!.getBoundingClientRect().top - blockTop) / zoom, bottomOf = (i: number) => (rows[i]!.getBoundingClientRect().bottom - blockTop) / zoom
  /** The first row for which `isPast` holds (rows lie one below the other). */
  const search = (isPast: (i: number) => boolean) => {
    let low = 0, high = rows.length
    while (low < high) { const middle = (low + high) >> 1; if (isPast(middle)) high = middle; else low = middle + 1 }
    return low
  }
  let first = from === null ? 0 : Math.max(0, search(i => bottomOf(i) > from) - 1), end = Math.min(rows.length, search(i => topOf(i) >= to) + 1)
  if (shown.size > 0) rows.forEach((row, i) => { if (shown.has(row)) first = Math.min(first, i) })
  // a merged cell stands whole or not at all
  if (table.querySelector('[rowspan]')) {
    const spans = rows.flatMap((row, i) => { const last = Math.max(1, ...[...row.cells].map(cell => cell.rowSpan)); return last > 1 ? [[i, i + last] as const] : [] })
    for (let isChanged = true; isChanged;) {
      isChanged = false
      for (const [start, past] of spans) {
        if (start < first && past > first) { first = start; isChanged = true }
        if (start < end && end < rows.length && past > end) { end = Math.min(rows.length, past); isChanged = true }
      }
    }
  }
  let headers = 0
  while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
  if (first <= headers) first = 0                                                        // (the header rows are counted from the table's first row on)
  if (!columns.has(table)) columns.set(table, columnEdges(table))
  const edges = columns.get(table)
  if (!edges) return null
  // the tables in the cells of a row that reaches past the window
  const inner: TableWindow['inner'] = []
  for (let i = first; i < end; i++) {
    if ((from === null || topOf(i) >= from) && bottomOf(i) <= to) continue
    for (const [c, cell] of [...rows[i]!.cells].entries()) for (const [n, nested] of tablesIn(cell).entries()) {
      const window = windowOf(nested, columns, blockTop, zoom, from, to, shown)
      if (window) inner.push({ row: i, cell: c, table: n, window })
    }
  }
  if (first === 0 && end === rows.length && inner.length === 0) return null
  return { first, end, inner, above: first > 0 ? bottomOf(first - 1) - topOf(0) : 0, below: end < rows.length ? bottomOf(rows.length - 1) - topOf(end) : 0,
    columns: edges.slice(1).map((edge, i) => (edge - edges[i]!) / zoom), width: table.getBoundingClientRect().width / zoom }
}

/** Leaves the rows outside `window` out of the layout of `table`, the same table in a flow. Returns the rows that stand for rows below: the layout is the table's down to the highest of them. */
export function applyWindow(table: HTMLTableElement, { first, end, inner, above, below: heightBelow, columns, width }: TableWindow): Element[] {
  const rows = [...table.rows], document = table.ownerDocument
  const below: Element[] = []
  for (const { row, cell, table: n, window } of inner) {
    const nested = tablesIn(rows[row]!.cells[cell]!)[n]
    if (nested) below.push(...applyWindow(nested, window))
  }
  /** One row as high as the rows `start` to `past`. */
  const stand = (start: number, past: number, height: number, ...classes: string[]) => {
    const row = document.createElement('tr'), cell = document.createElement('td')
    row.className = 'paged-rows-outside'
    // (it keeps with the row under it as the last of them does: a break above the page's own rows would leave the page empty, pagedFlow keepRowsShownBefore)
    if (rows[past - 1]!.classList.contains('paged-row-keep')) row.classList.add('paged-row-keep')
    cell.colSpan = columns.length
    row.style.height = `${height}px`
    row.append(cell)
    for (let i = start; i < past; i++) rows[i]!.classList.add('paged-row-outside', ...classes)
    return row
  }
  if (end < rows.length) { const row = stand(end, rows.length, heightBelow, 'paged-row-below'); rows[end - 1]!.after(row); below.push(row) }
  if (first > 0) rows[first]!.before(stand(0, first, above))
  setColumns(table, { columns, width })
  return below
}

/** Lays `table` out with these columns, whatever its cells ask for. */
export function setColumns(table: HTMLTableElement, { columns, width }: TableColumns): void {
  const document = table.ownerDocument
  for (const group of table.querySelectorAll(':scope > colgroup, :scope > col')) group.remove()
  const group = document.createElement('colgroup')
  for (const columnWidth of columns) { const column = document.createElement('col'); column.style.width = `${columnWidth}px`; group.append(column) }
  table.prepend(group)
  table.classList.add('paged-columns-set')
  table.style.tableLayout = 'fixed'
  table.style.width = `${width}px`
}

/** The columns `table` has laid out whole; null: they are no plain grid, or do not depend on the rows (table-layout: fixed). */
export function columnsOf(table: HTMLTableElement, zoom: number, known: ColumnsOf = new Map()): TableColumns | null {
  const style = table.ownerDocument.defaultView!.getComputedStyle(table)
  if (style.tableLayout === 'fixed' && !table.classList.contains('paged-columns-set')) return null
  if (!known.has(table)) known.set(table, columnEdges(table))
  const edges = known.get(table)
  return edges ? { columns: edges.slice(1).map((edge, i) => (edge - edges[i]!) / zoom), width: table.getBoundingClientRect().width / zoom } : null
}
