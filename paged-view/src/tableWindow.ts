import { markRowKeeps } from './pagedFlow'

/**
 * The rows of a long table that a page can hold, laid out without the others (PagedMeasurer.measure).
 *
 * LibreOffice lays a table out page by page: SwTabFrame::Split (tabfrm.cxx:1171) moves the rows from the cut on to the follow table on the next
 * page, which has the same width, and lcl_InnerCalcLayout (:1996) formats rows down to the page's bottom only. So here: a pass is given a
 * table made of its own rows (sliceOf), and nothing it does depends on how many the table has. One empty row as high as the rows left out above
 * stands for them, one for those below: every place stays where it is in the whole table, and it says how much text, how many cells and footnotes
 * they hold, so every offset and number does too (textLength, numberedCells). Heights and column widths are the ones of the table laid out
 * whole, once, in the probe - for all the pages in it, not for each.
 */
export const TABLE_WINDOW_CSS = `
/* (the header rows, which every slice holds: how many there are is asked of the table) */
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

/** A table laid out whole: what every pass over it asks, read once. */
export interface KnownTable {
  rows: HTMLTableRowElement[]
  columns: number[] | null
  /** How many header rows it begins with. */
  headers: number
  /** The rows [first, end) each merged cell takes. */
  spans: (readonly [number, number])[]
}
export type KnownTables = Map<HTMLTableElement, KnownTable>

function known(table: HTMLTableElement, tables: KnownTables): KnownTable {
  let one = tables.get(table)
  if (!one) {
    const rows = [...table.rows]
    let headers = 0
    while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
    const spans = !table.querySelector('[rowspan]') ? []
      : rows.flatMap((row, i) => { const last = Math.max(1, ...[...row.cells].map(cell => cell.rowSpan)); return last > 1 ? [[i, i + last] as const] : [] })
    tables.set(table, one = { rows, columns: columnEdges(table), headers, spans })
  }
  return one
}

/** The widths (px) of a table's columns and its own. */
export interface TableColumns { columns: number[]; width: number }

/** For a table whose columns do not depend on its rows, or are no plain grid (columnsOf gives null). */
export const NO_COLUMNS: TableColumns = { columns: [], width: 0 }

export const sameColumns = (a?: TableColumns, b?: TableColumns) => a === b || (a !== undefined && b !== undefined && a.width === b.width && a.columns.length === b.columns.length && a.columns.every((width, i) => width === b.columns[i]))

/** Which rows of a table a pass is given, [first, end), and what stands for the others; the same for tables in its cells. */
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
  /** Every row in it keeps with the next: a page ends where it is full, whatever follows. */
  isChain?: true
}

const tablesIn = (cell: HTMLTableCellElement) => [...cell.querySelectorAll('table')].filter(table => table.parentElement!.closest('td, th') === cell)

/**
 * The window of `table`, laid out whole in a block that begins at `blockTop`: the rows between `from` and `to` (px below the block's top) and one more
 * on either side - whether it keeps with its neighbour is asked. `from` null: none is left out above; `firstRow`: the ones before this row are (header rows
 * stand over it). `shown`: rows that stay. Reads the layout only: nothing may be changed between these reads, or each would lay out again. Null: nothing to leave out.
 */
export function windowOf(table: HTMLTableElement, tables: KnownTables, blockTop: number, zoom: number, from: number | null, to: number, shown: Set<HTMLTableRowElement>, firstRow = 0): TableWindow | null {
  const { rows, columns: edges, spans, headers } = known(table, tables)
  if (rows.length === 0 || !edges) return null
  const topOf = (i: number) => (rows[i]!.getBoundingClientRect().top - blockTop) / zoom, bottomOf = (i: number) => (rows[i]!.getBoundingClientRect().bottom - blockTop) / zoom
  /** The first row for which `isPast` holds (rows lie one below the other). */
  const search = (isPast: (i: number) => boolean) => {
    let low = 0, high = rows.length
    while (low < high) { const middle = (low + high) >> 1; if (isPast(middle)) high = middle; else low = middle + 1 }
    return low
  }
  let first = from === null ? firstRow : Math.max(0, search(i => bottomOf(i) > from) - 1), end = Math.min(rows.length, search(i => topOf(i) >= to) + 1)
  for (const row of shown) if (row.closest('table') === table) while (first > 0 && !(rows[first]!.compareDocumentPosition(row) & Node.DOCUMENT_POSITION_FOLLOWING) && rows[first] !== row) first--
  // a merged cell stands whole or not at all
  for (let isChanged = spans.length > 0; isChanged;) {
    isChanged = false
    // (the spans are in the order of their first rows)
    let low = 0, high = spans.length
    while (low < high) { const middle = (low + high) >> 1; if (spans[middle]![0] < end) low = middle + 1; else high = middle }
    for (let i = low - 1; i >= 0; i--) {
      const [start, past] = spans[i]!
      if (start < first && past > first) { first = start; isChanged = true }
      if (start < end && end < rows.length && past > end) { end = Math.min(rows.length, past); isChanged = true }
    }
  }
  if (first <= headers) first = 0
  // the tables in the cells of a row that reaches past the window
  const inner: TableWindow['inner'] = []
  for (let i = first; i < end; i++) {
    if ((from === null || topOf(i) >= from) && bottomOf(i) <= to) continue
    for (const [c, cell] of [...rows[i]!.cells].entries()) for (const [n, nested] of tablesIn(cell).entries()) {
      const window = windowOf(nested, tables, blockTop, zoom, from, to, shown)
      if (window) inner.push({ row: i, cell: c, table: n, window })
    }
  }
  if (first === 0 && end === rows.length && inner.length === 0) return null
  return { first, end, inner, above: first > 0 ? bottomOf(first - 1) - topOf(0) : 0, below: end < rows.length ? bottomOf(rows.length - 1) - topOf(end) : 0,
    columns: edges.slice(1).map((edge, i) => (edge - edges[i]!) / zoom), width: table.getBoundingClientRect().width / zoom }
}

/** What stands before a row and after it in its block: [before, after] of each. */
interface Counts { text: [number, number]; cells: [number, number]; notes: [number, number] }

/** A block that is one table, as its html gives it (in no document): what the slices are cut from. */
export interface TableSource { table: HTMLTableElement; counts: Map<HTMLTableRowElement, Counts>; rowNumbers: Map<HTMLTableRowElement, number>; rows: Map<HTMLTableElement, HTMLTableRowElement[]> }

export const FOOTNOTE_REFERENCE = '.note-reference[data-note-kind="footnote"]'

/** `block`'s one table as a source of slices; null: there is more in the block. */
export function tableSource(block: HTMLElement): TableSource | null {
  const table = block.firstElementChild
  if (block.childElementCount !== 1 || table?.tagName !== 'TABLE' || (block.textContent !== table.textContent)) return null
  const counts = new Map<HTMLTableRowElement, Counts>(), rowNumbers = new Map<HTMLTableRowElement, number>()
  let text = 0, cells = 0, notes = 0
  const walk = (parent: Element) => {
    for (let node = parent.firstChild; node; node = node.nextSibling) {
      if (node.nodeType === Node.TEXT_NODE) { text += (node as Text).data.length; continue }
      if (node.nodeType !== Node.ELEMENT_NODE) continue
      const element = node as HTMLElement
      if (element.tagName === 'STYLE' || element.tagName === 'SCRIPT') continue
      if (element.tagName === 'TD' || element.tagName === 'TH') cells++
      else if (element.matches(FOOTNOTE_REFERENCE)) notes++
      if (element.tagName !== 'TR') { walk(element); continue }
      const before = [text, cells, notes] as const
      rowNumbers.set(element as HTMLTableRowElement, rowNumbers.size)
      walk(element)
      counts.set(element as HTMLTableRowElement, { text: [before[0], text], cells: [before[1], cells], notes: [before[2], notes] })
    }
  }
  walk(block)
  markRowKeeps(table as HTMLTableElement)                           // by all of its rows: a slice holds some of them
  return { table: table as HTMLTableElement, counts, rowNumbers, rows: new Map() }
}

/**
 * The table of `source` with the rows of `window` alone. `isUnderHeader`: its header rows are shown over them. `numbers` takes the number, among all rows of
 * the block, of every row in it.
 */
export function sliceOf(source: TableSource, window: TableWindow, isUnderHeader: boolean, numbers: WeakMap<HTMLTableRowElement, number>): HTMLTableElement {
  const document = source.table.ownerDocument
  const numbered = (from: HTMLTableRowElement, copy: HTMLTableRowElement) => { numbers.set(copy, source.rowNumbers.get(from)!); return copy }
  const whole = (from: HTMLElement) => {
    const copy = from.cloneNode(true) as HTMLElement
    if (from.tagName === 'TR') numbered(from as HTMLTableRowElement, copy as HTMLTableRowElement)
    const rows = from.getElementsByTagName('tr'), copies = copy.getElementsByTagName('tr')
    for (let i = 0; i < rows.length; i++) numbered(rows[i]!, copies[i]!)
    return copy
  }
  const cut = (table: HTMLTableElement, { first, end, inner, above, below, columns, width }: TableWindow, isTop: boolean): HTMLTableElement => {
    let rows = source.rows.get(table)
    if (!rows) source.rows.set(table, rows = [...table.rows])
    const copy = table.cloneNode(false) as HTMLTableElement, body = table.tBodies[0]!.cloneNode(false) as HTMLElement
    const cuts = new Map(inner.map(({ row, cell, table: n, window }) => [tablesIn(rows[row]!.cells[cell]!)[n]!, window]))
    const partly = new Set<Element>()
    for (const nested of cuts.keys()) for (let at: Element | null = nested; at && at !== table; at = at.parentElement) partly.add(at)
    const copyOf = (node: Node): Node => {
      const cutTo = cuts.get(node as HTMLTableElement)
      if (cutTo) return cut(node as HTMLTableElement, cutTo, false)
      if (node.nodeType !== Node.ELEMENT_NODE) return node.cloneNode(true)
      if (!partly.has(node as Element)) return whole(node as HTMLElement)
      const part = node.cloneNode(false) as HTMLElement
      if (part.tagName === 'TR') numbered(node as HTMLTableRowElement, part as HTMLTableRowElement)
      for (const child of node.childNodes) part.append(copyOf(child))
      return part
    }
    /** One row as high as the rows `from` to `past`, which says what they hold. */
    const stand = (from: number, past: number, height: number) => {
      const row = document.createElement('tr'), cell = document.createElement('td'), start = source.counts.get(rows[from]!)!, last = source.counts.get(rows[past - 1]!)!
      row.className = 'paged-rows-outside'
      // (it keeps with the row under it as the last of them does: a break above the page's own rows would leave the page empty, pagedFlow keepRowsShownBefore)
      if (isTop && rows[past - 1]!.classList.contains('paged-row-keep')) row.classList.add('paged-row-keep')
      row.dataset.outsideText = String(last.text[1] - start.text[0])
      row.dataset.outsideCells = String(last.cells[1] - start.cells[0])
      row.dataset.outsideNotes = String(last.notes[1] - start.notes[0])
      cell.colSpan = columns.length
      cell.append(document.createTextNode(''))                                    // (its length: textLength)
      row.style.height = `${height}px`
      row.append(cell)
      return row
    }
    let headers = 0
    if (first > 0) {
      for (; rows[headers]!.hasAttribute('data-header-row'); headers++) {
        const header = whole(rows[headers]!)
        if (!isTop || !isUnderHeader) header.classList.add('paged-row-outside')
        body.append(header)
      }
      body.append(stand(headers, first, above))
    }
    for (let i = first; i < end; i++) body.append(copyOf(rows[i]!))
    if (end < rows.length) { const row = stand(end, rows.length, below); row.classList.add('paged-row-below'); body.append(row) }
    copy.append(body)
    setColumns(copy, { columns, width })
    return copy
  }
  return cut(source.table, window, true)
}

/** The length of a text node, the one in a row that stands for others: of all their text. */
export const textLength = (node: Text) => node.data.length || Number(node.parentElement?.parentElement?.dataset.outsideText ?? 0)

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
export function columnsOf(table: HTMLTableElement, zoom: number, tables: KnownTables = new Map()): TableColumns | null {
  const style = table.ownerDocument.defaultView!.getComputedStyle(table)
  if (style.tableLayout === 'fixed' && !table.classList.contains('paged-columns-set')) return null
  const edges = known(table, tables).columns
  return edges ? { columns: edges.slice(1).map((edge, i) => (edge - edges[i]!) / zoom), width: table.getBoundingClientRect().width / zoom } : null
}
