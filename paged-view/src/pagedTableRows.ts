import { HELD_COLUMNS, HELD_STYLE } from './pagedFlow'
import { textNodes } from './pagedText'

/** How far (px) a width or height laid out again may be read off the first one: the browser's own unit, 1/64 (one row of a column was read so, its other rows the same). */
export const SAME = 0.016

/** `value` px in whole units of the browser's. */
const inUnits = (value: number) => Math.round(value * 64) / 64

/**
 * `value` px, whole units of the browser's, as a style's text. The browser writes a style out again with six digits (180.203125px is 180.203px) and cuts a width down to its units: read from html it was one less. So rounded up,
 * by less than a unit, to what is written out as it stands.
 */
export const pxOf = (value: number): string => {
  const digits = Math.max(0, 5 - Math.floor(Math.log10(Math.max(1, Math.abs(value))))), by = 10 ** digits
  return `${(Math.ceil(value * by - 1e-6) / by).toFixed(digits)}px`
}

/** The widths of a table's columns and its own, px, and what they go by beside its text (PagedMeasurer.columnsKey). */
export interface TableColumns { key: string; widths: readonly number[]; width: number }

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
  for (const wide of columns) { const column = group.appendChild(group.ownerDocument.createElement('col')); column.style.width = pxOf(wide) }
  table.caption ? table.caption.after(group) : table.prepend(group)
  table.setAttribute(HELD_STYLE, table.getAttribute('style') ?? '')
  table.style.tableLayout = 'auto'
  table.style.width = pxOf(width)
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

/** Where the text of each of the table's rows begins in the block's, last its length. Null: the rows do not stand in the text in their order. */
export function rowTexts(block: HTMLElement, table: HTMLTableElement): Float64Array | null {
  const { rows } = table, own = [...rows], starts = new Float64Array(own.length + 1), lengthOf = (element: HTMLElement) => textNodes(element).at(-1)?.end ?? 0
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
  starts[own.length] = length
  return next === own.length ? starts : null
}
