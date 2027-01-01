import { ownRows } from './pagedCutRow'
import { firstRect, isIn, letterRect, OUT_OF_FLOW, OWN_STYLE, SHOWN, takeDown, textOf, type FlowColumns } from './pagedFloats'
import { misplacesRows } from './pagedFlow'

// Floating objects in the cells of a table's rows, where a page ends in such a row (pagedFloats.ts fitFloats: those among the paragraphs).

/** A row that goes to the next page whole, for an object in one of its cells has no room (PAGED_FLOW_CSS). */
const ROW_WHOLE = 'paged-row-whole'
/** A paragraph in a cell that goes on to the next page with its object. */
const CELL_GOES_ON = 'paged-cell-goes-on'

/**
 * The rows the pages' ends cut, where an object in one and the object's own line stand on two pages. The browser leaves the text of the row on this page and puts it beside the object on the next one as well. The object's
 * paragraph goes there with it (LibreOffice SwObjectFormatterTextFrame::CheckMovedFwdCondition), and where nothing stays in its cell then, the whole row (tabfrm.cxx lcl_RecalcSplitLine: a row whose objects do not fit in the
 * part that stays, DoesObjsFit, or one of whose cells keeps nothing there, is not split; SwTabFrame::Split parts the table between its rows instead).
 * On the first page. Another row may stand at its end after that, so it is asked again. Returns the first page after it that ends in such a row: it gets a layout that begins with it, so that a page goes by its start alone. Null: none.
 */
export function keepRowsWhole(container: HTMLElement, height: number, columns: FlowColumns): number | null {
  takeRowMarks(container)
  let first: number | null = null
  for (const block of container.querySelectorAll<HTMLElement>(':scope > .paged-block')) {
    if (!block.querySelector(IN_CELL)) continue
    const rows = ownRows(block), done = new Set<HTMLElement>()
    for (let page = 0; first === null || page < first;) {
      const row = rowCutAt(rows, page, columns)
      if (row === null) break                                                        // (none goes on past this page)
      const parted = row === undefined ? undefined : [...row.querySelectorAll<HTMLElement>('[style*="float:"]')].find(float => !done.has(float) && partsAt(float, columns) !== null)
      if (!parted) { page++; continue }
      if (page > 0) { first = page; break }
      done.add(parted)
      if (!pinUnderLine(parted, container, height, columns)) sendOn(parted, partsAt(parted, columns)!, columns)
    }
  }
  return first
}
const IN_CELL = ':is(td, th) [style*="float:"]'

/** What keepRowsWhole did to the rows for the page laid out last. Before rows are taken out of a table that stands from page to page (pagedTableRows.ts): they come back as they went. */
export function takeRowMarks(container: HTMLElement): void {
  for (const name of [ROW_WHOLE, CELL_GOES_ON]) for (const one of container.querySelectorAll(`.${name}`)) one.classList.remove(name)
  for (const float of container.querySelectorAll<HTMLElement>(`:is(td, th) [${OWN_STYLE}]`)) if (float.closest('.paged-block')!.parentElement === container) takeDown(float)
}

/** The row `page` ends in; undefined: it ends between two; null: none goes on after it. They follow one another down the pages, so by halves; one without height tells no place. */
function rowCutAt(rows: readonly HTMLTableRowElement[], page: number, columns: FlowColumns): HTMLTableRowElement | undefined | null {
  let found: DOMRect[] | null = null, at = -1
  for (let low = 0, high = rows.length; low < high;) {
    const middle = (low + high) >> 1
    let row = middle, pieces: DOMRect[] = []
    while (row < high && (pieces = [...rows[row]!.getClientRects()].filter(rect => rect.height > 0)).length === 0) row++
    if (pieces.length > 0 && !pieces.some(rect => columns.of(rect) > page)) low = row + 1
    else { if (pieces.length > 0) { found = pieces; at = row } high = middle }
  }
  return found === null ? null : found.some(rect => columns.of(rect) <= page) ? rows[at] : undefined
}

/** The page an object in a cell and its own line are parted after; null: they stand on one page, or it is not asked of this one. */
function partsAt(float: HTMLElement, columns: FlowColumns): number | null {
  const cell = float.closest<HTMLTableCellElement>('td, th')!, row = cell.parentElement!
  // (a cell over several rows is cut with them; in columns the page's end is not theirs; the rest of a row the page before cut goes on where it is)
  if (cell.rowSpan !== 1 || float.closest('.paged-cut-hidden, .paged-columns, .paged-repeated-header') || float.parentElement!.closest('.text-box, .word-shape, [style*="float:"]') || row.matches('.paged-row-cut, .paged-row-goes-on')) return null
  const place = firstRect(float), line = ownLine(float, float.closest('p, h1, h2, h3, h4, h5, h6') ?? cell)
  return !place || !line || columns.of(place) === columns.of(line) ? null : Math.min(columns.of(place), columns.of(line))
}

/** The first letter after the object in its paragraph; the paragraph, where none is. */
function ownLine(float: HTMLElement, paragraph: Element): DOMRect | null {
  const after = [...textOf(paragraph)].find(({ node }) => SHOWN.test(node.data) && !isIn(node.parentElement, paragraph, OUT_OF_FLOW) && (float.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0)?.node
  return after ? letterRect(after, after.data.search(SHOWN)) : firstRect(paragraph)
}

/** The object's paragraph goes on to the page after `at` with it, or its whole row. */
function sendOn(float: HTMLElement, at: number, columns: FlowColumns): void {
  const cell = float.closest<HTMLTableCellElement>('td, th')!, paragraph = float.closest('p, h1, h2, h3, h4, h5, h6') ?? cell
  const before = cell.contains(paragraph) && paragraph !== cell ? [...textOf(cell)].filter(({ node }) => (paragraph.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_PRECEDING) !== 0
    && SHOWN.test(node.data) && !isIn(node.parentElement, cell, OUT_OF_FLOW)).at(-1)?.node : undefined
  const last = before && letterRect(before, before.data.length - 1 - [...before.data].reverse().findIndex(letter => SHOWN.test(letter)))
  if (last && columns.of(last) === at) { paragraph.classList.add(CELL_GOES_ON); return }
  // (a paragraph of the row sent on before is a break inside it, which would win)
  const row = cell.parentElement as HTMLTableRowElement
  for (const one of row.querySelectorAll(`.${CELL_GOES_ON}`)) one.classList.remove(CELL_GOES_ON)
  // (rows a cell over several of them ties together, where the browser tells rows at a wrong place: one that moved whole is told where it was. What its cells hold goes on, its empty top stays: pagedFlow.ts setRowsApart)
  if ((row.parentElement as HTMLTableSectionElement).rows.length > 1 && misplacesRows(row.ownerDocument)) {
    for (const one of row.cells) if (one.rowSpan === 1) one.firstElementChild?.classList.add(CELL_GOES_ON)
  } else row.classList.add(ROW_WHOLE)
}

/**
 * An object below its line that fits there, though the browser took it to the next page: Chromium 147 counts the space above a picture twice when it asks for room. It stays, that space told in another way. False: it does not fit.
 */
function pinUnderLine(float: HTMLElement, container: HTMLElement, height: number, columns: FlowColumns): boolean {
  const style = float.ownerDocument.defaultView!.getComputedStyle(float), above = parseFloat(style.marginTop) || 0, below = parseFloat(style.marginBottom) || 0
  if (!(above > 0)) return false
  const own = float.getAttribute('style') ?? '', bottom = container.getBoundingClientRect().top + height * columns.perPixel
  float.setAttribute(OWN_STYLE, own)
  Object.assign(float.style, { position: 'relative', top: `${above}px`, marginTop: '0', marginBottom: '0' })
  const rect = firstRect(float), room = rect ? (bottom - rect.bottom) / columns.perPixel : -1
  if (rect && columns.of(rect) === 0 && room >= -1 / 64) {
    // (its space ends with the page)
    float.style.marginBottom = `${above + Math.max(0, Math.min(below, room))}px`
    if (partsAt(float, columns) === null) return true
  }
  takeDown(float)
  return false
}
