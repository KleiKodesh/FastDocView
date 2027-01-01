import { ownRows } from './pagedCutRow'
import { firstRect, isIn, letterRect, OUT_OF_FLOW, OWN_STYLE, SHOWN, takeDown, textOf, type FlowColumns } from './pagedFloats'
import { misplacesRows } from './pagedFlow'
import { stepsPerPixel } from './pagedSteps'

// Floating objects in the cells of a table's rows, where a page ends in such a row (pagedFloats.ts fitFloats: those among the paragraphs).

/** A row that goes to the next page whole, for an object in one of its cells has no room (PAGED_FLOW_CSS). */
const ROW_WHOLE = 'paged-row-whole'
/** The first paragraph of each cell of such a row, where the row itself cannot be told to (sendOn). */
const CELL_GOES_ON = 'paged-cell-goes-on'

/**
 * The rows the pages' ends cut, where an object in one and the object's own line stand on two pages. The browser leaves the text of the row on this page and puts it beside the object on the next one as well. The row goes
 * there whole (LibreOffice tabfrm.cxx lcl_RecalcSplitLine: a row whose objects do not fit in the part that stays, DoesObjsFit, is not split; SwTabFrame::Split parts the table between its rows instead). One higher than a
 * page, or begun on the page before, is cut where it stands. No paragraph is sent on inside a row: the page after it is the whole table pulled up by where its words stand, the objects shown before still in it, and they pushed its own down and off it;
 * it ended where it began, page after page.
 * On the first page. Another row may stand at its end after that, so it is asked again. Returns the first page after it that ends in such a row: it gets a layout that begins with it, so that a page goes by its start alone. Null: none.
 */
export function keepRowsWhole(container: HTMLElement, height: number, columns: FlowColumns): number | null {
  takeRowMarks(container)
  const top = container.getBoundingClientRect().top
  let first: number | null = null
  for (const block of container.querySelectorAll<HTMLElement>(':scope > .paged-block')) {
    if (!block.querySelector(IN_CELL)) continue
    const rows = ownRows(block), done = new Set<HTMLElement>(), higher = new Set<HTMLTableRowElement>()
    for (let page = 0; first === null || page < first;) {
      const row = rowCutAt(rows, page, columns)
      if (row === null) break                                                        // (none goes on past this page)
      const parted = row === undefined || higher.has(row) ? undefined : [...row.querySelectorAll<HTMLElement>('[style*="float:"]')].find(float => !done.has(float) && partsAt(float, columns) !== null)
      if (!parted) { page++; continue }
      if (page > 0) { first = page; break }
      done.add(parted)
      if (row!.getClientRects()[0]!.top < top - 0.5 || isHigherThanPage(row!, rows, height, columns)) higher.add(row!)
      else if (!pinUnderLine(parted, container, height, columns)) sendOn(row!)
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

/**
 * Whether the row is higher than a page, the table's header rows over it (tabfrm.cxx SwTabFrame::RowFitsUnderHeadline): it is cut where it stands, its objects wherever the browser has them. Asked of it whole: cut, it is higher by
 * what its pieces leave empty.
 */
function isHigherThanPage(row: HTMLTableRowElement, rows: readonly HTMLTableRowElement[], height: number, columns: FlowColumns): boolean {
  const heightOf = (one: Element) => [...one.getClientRects()].reduce((sum, rect) => sum + rect.height, 0)
  row.classList.add(ROW_WHOLE)
  let high = heightOf(row)
  row.classList.remove(ROW_WHOLE)
  for (const one of rows) { if (one === row || !one.hasAttribute('data-header-row')) break; high += heightOf(one) }
  return high > (height + 0.01) * columns.perPixel
}

/** The row goes to the next page whole. */
function sendOn(row: HTMLTableRowElement): void {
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
  if (rect && columns.of(rect) === 0 && room * stepsPerPixel(float) >= -1.03) {
    // (its space ends with the page)
    float.style.marginBottom = `${above + Math.max(0, Math.min(below, room))}px`
    if (partsAt(float, columns) === null) return true
  }
  takeDown(float)
  return false
}
