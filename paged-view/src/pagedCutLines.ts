import { ownRows, ownTable, spanningCells } from './pagedCutRow'
import { MEDIA } from './pagedFloats'
import type { PageStart } from './pagedFlow'
import { laidOutEnd } from './pagedOwnRows'
import { stepsPerPixel } from './pagedSteps'

// The lines that close a table where a page's end cuts it (NOTES.md, "The lines of a table a page's end cuts"). The browser draws a cell's own lines at its own ends alone.

/** The layer of a page that holds them, over its text. */
export const CUT_LINES = 'paged-cut-lines'

/** A page's text area on the screen; `right`: what is left of it is in no later column. */
interface Page { top: number; right: number; bottom: number }
const pageOf = ({ top, right, width, bottom }: DOMRect): Page => ({ top, right: right + width / 2, bottom })

/** A table's rows, and the end of those the page lays out. */
interface Rows { rows: readonly HTMLTableRowElement[]; laidOut: number }
/** A row a page begins with, and whether the page before shows a part of it. */
interface FirstRow { row: number; isCut: boolean }

/** The row `start` names; null: one the table no longer has (the page is drawn with an edit's text before that edit is laid out, and is drawn again with its lines after it). undefined: it names none. */
const namedRow = ({ cut, handsOnRow }: PageStart, rows: readonly HTMLTableRowElement[]): FirstRow | null | undefined => {
  const row = cut?.row ?? handsOnRow
  return row === undefined ? undefined : row < rows.length ? { row, isCut: cut !== undefined && cut.into >= 0.5 } : null
}

/** The last of the rows before `end`, which stand one after the other, that `isBefore` is true of; -1: none. Rows out of the page's drawing are before all others: those after them are from `end` on (pagedOwnRows.ts). */
function lastRow(rows: readonly HTMLTableRowElement[], end: number, isBefore: (rect: DOMRect) => boolean): number {
  let low = 0
  for (let high = end; low < high;) { const middle = (low + high) >> 1, rect = rows[middle]!.getClientRects()[0]; if (!rect || isBefore(rect)) low = middle + 1; else high = middle }
  return low - 1
}

/**
 * The row this page begins with, by its place and not by the text the page begins with: that of a cell over several rows comes before the text of the rows beside it, and a row whose first cell is empty is cut with nothing of its
 * text before.
 */
function rowAtHead({ rows, laidOut }: Rows, page: Page, perPixel: number): FirstRow | null {
  const row = lastRow(rows, laidOut, rect => rect.left < page.right && rect.top < page.top - perPixel), isCut = [...rows[row]?.getClientRects() ?? []].some(rect => rect.left < page.right && rect.bottom > page.top + perPixel)
  return isCut ? { row, isCut } : row + 1 < rows.length ? { row: row + 1, isCut } : null
}

/** The row the next page begins with, as rowAtHead: after the last one with text here, or that one where it goes on. */
function rowAtFoot({ rows, laidOut }: Rows, page: Page, perPixel: number): FirstRow | null {
  const isHere = (rect: DOMRect) => rect.left < page.right && rect.top < page.bottom - perPixel
  let row = lastRow(rows, laidOut, isHere)
  if (row >= 0 && ![...rows[row]!.cells].some(cell => footOf(cell, page, perPixel) > (cell.getClientRects()[0]?.top ?? Infinity))) row--
  if (row < 0) return null
  if ([...rows[row]!.getClientRects()].some(rect => !isHere(rect))) return { row, isCut: true }
  return row + 1 < rows.length ? { row: row + 1, isCut: false } : null
}

const rowsIn = (block: HTMLElement): Rows => { const rows = ownRows(block); return { rows, laidOut: laidOutEnd(block, rows.length) } }

/** A cell's line as it is written, colours of both themes with it; null: none. */
const lineOf = (cell: HTMLElement | undefined, side: 'borderTop' | 'borderBottom') => { const line = cell?.style[side] ?? ''; return line === '' || /\bnone\b/.test(line) ? null : line }
/** A line's width, px. */
const widthOf = (line: string) => (parseFloat(line) || 0) * (/^[\d.]+px/.test(line) ? 1 : 4 / 3)
/** The cell of `row` in the place `cell` has in its own; where that one has fewer, its last (paintfrm.cxx: "Reference row has merged cells, work with the last possible one"). */
const cellLike = (cell: HTMLTableCellElement, row: HTMLTableRowElement | undefined) => row?.cells[Math.min(cell.cellIndex, row.cells.length - 1)]

/**
 * How far down the page (on the screen) the text of a cell that goes on reaches: its last line there, with the cell's margin. Of a cell with a table in it: to the page's end. The browser gives the line's room over its letters in
 * whole px (Blink FontHeight::AddLeading), the rest below them.
 */
function footOf(cell: HTMLTableCellElement, page: Page, perPixel: number): number {
  if (cell.querySelector('table')) return page.bottom
  const isHere = (rect: DOMRect | undefined) => rect !== undefined && rect.left < page.right && rect.top < page.bottom - 1
  const range = cell.ownerDocument.createRange(), isEmpty = (rect: DOMRect | undefined) => !rect || (rect.width === 0 && rect.height === 0)
  // (Chromium 131 tells a paragraph without width, in a cell no wider than its margins, as a point at the window's corner: there by its text, which stands out of it, and one without text not at all)
  const placeOf = (one: HTMLElement) => { const rect = one.getClientRects()[0]; if (!isEmpty(rect)) return rect; range.selectNodeContents(one); return [...range.getClientRects()].find(line => !isEmpty(line)) }
  const paragraphs = [...cell.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, .word-paragraph-block')], margin = parseFloat(getComputedStyle(cell).paddingBottom) * perPixel
  /** The last one up to `at`, from `first` on, that has a place (a hidden one has none either). */
  const placed = (at: number, first: number) => { while (at >= first && !placeOf(paragraphs[at]!)) at--; return at }
  let low = 0
  for (let high = paragraphs.length; low < high;) {
    const middle = (low + high) >> 1, at = placed(middle, low)
    if (at < low || isHere(placeOf(paragraphs[at]!))) low = middle + 1; else high = at
  }
  // (a cell of bare text, as another program's page has it, is one paragraph)
  const last = paragraphs.length === 0 ? cell : paragraphs[placed(low - 1, 0)]
  if (!last) return -Infinity
  let foot = -Infinity
  const texts = cell.ownerDocument.createTreeWalker(last, NodeFilter.SHOW_TEXT)
  for (let node = texts.nextNode(); node; node = texts.nextNode()) {
    range.selectNodeContents(node)
    const rect = [...range.getClientRects()].filter(one => one.height > 0 && isHere(one)).at(-1)
    if (!rect) continue
    const room = Math.max(0, (parseFloat(getComputedStyle(node.parentElement!).lineHeight) || 0) - rect.height / perPixel)
    foot = Math.max(foot, rect.bottom + (room - Math.floor(room / 2)) * perPixel)
  }
  for (const picture of last.querySelectorAll(MEDIA)) { const rect = picture.getClientRects()[0]; if (isHere(rect)) foot = Math.max(foot, rect!.bottom) }
  if (foot === -Infinity && paragraphs.length > 0) foot = placeOf(last)!.bottom
  return foot + margin
}

/**
 * A drawn page, when all is read of it, that ends in a row where a line and half the cell's own line under it reach below the page's foot, by less than that half: Chromium 131 paints the row on the next page whole, though it tells
 * it here, where it was measured (pagedFlow.ts misplacesRows). With that much more, and no more (another cell's next line would fit), it stays. `height`: the body's.
 */
export function holdCutRow(body: HTMLElement, next: PageStart, height: number): void {
  if (!next.cut || next.cut.into < 0.5) return
  const block = body.querySelector<HTMLElement>(`.paged-block[data-block="${next.block}"]`), row = block && ownRows(block)[next.cut.row], area = body.getBoundingClientRect(), perPixel = area.height / height
  if (!row || !(perPixel > 0)) return
  const page = pageOf(area)
  let more = 0
  for (const cell of row.cells) {
    if (cell.querySelector('table')) continue
    const line = parseFloat(getComputedStyle(cell).borderBottomWidth) / 2 || 0, over = (footOf(cell, page, perPixel) - page.bottom) / perPixel + line
    if (over > 0 && over <= line + 0.1) more = Math.max(more, over)
  }
  if (more > 0) body.style.height = `${height + Math.ceil(more * stepsPerPixel(body) + 1) / stepsPerPixel(body)}px`
}

/**
 * The lines at the head and the foot of page `element` where it begins and ends within a table, as LibreOffice draws them: each part of a table on a page is a frame with cells of its own, closed by the cells' own lines
 * (paintfrm.cxx SwTabFramePainter::Insert), and where a cell has none above and below, by the table's first or last one (InsertMasterBottomBorder, InsertFollowTopBorder). The foot is that of the last line of text in the row cut, and
 * the cells' sides end there. `height`: the body's. Not in a section of columns of text, and not of a table in a cell.
 */
export function drawCutLines(element: HTMLElement, body: HTMLElement, height: number, start: PageStart, next: PageStart | null): void {
  // (its own children alone: a selector of them would look through the whole page)
  for (const layer of [...element.children]) if (layer.classList.contains(CUT_LINES)) layer.remove()
  body.style.clipPath = ''
  /** `over`: how much of the line stands over `top`; `covers`: it stands on the half the browser drew of it. */
  const lines: [line: string, cell: HTMLElement, piece: DOMRect, top: number, over: number, covers?: true][] = [], area = body.getBoundingClientRect(), perPixel = area.height / height
  if (!(perPixel > 0)) return
  const page = pageOf(area), tableOf = (at: PageStart) => {
    const block = body.querySelector<HTMLElement>(`:scope > .paged-block[data-block="${at.block}"]`), table = block && ownTable(block)
    return table && table.parentElement!.closest('td, th') === null && block.querySelector(':scope > table, :scope > .paged-cut-rest table') ? { table, ...rowsIn(block) } : null
  }
  const isHere = (rect: DOMRect | undefined): rect is DOMRect => rect !== undefined && rect.height > 0 && rect.left < page.right && rect.right > area.left - area.width
  /** A cell's piece on this page. */
  const pieceOf = (cell: Element) => [...cell.getClientRects()].find(isHere)
  const isBare = (cell: HTMLElement) => lineOf(cell, 'borderTop') === null && lineOf(cell, 'borderBottom') === null && !cell.classList.contains('grid-gap')

  // A whole row's own line stands half out of it (collapsed): at a page's head and foot the browser draws the half in the row alone. A hairline it draws whole.
  const ownLine = (cell: HTMLElement, side: 'borderTop' | 'borderBottom', beside: HTMLElement | undefined) => {
    const line = [lineOf(cell, side), lineOf(beside, side === 'borderTop' ? 'borderBottom' : 'borderTop')].reduce((one, other) => other !== null && (one === null || widthOf(other) > widthOf(one)) ? other : one)
    return line !== null && widthOf(line) > 1.5 ? line : null
  }
  const cellsOver = (row: HTMLTableRowElement, table: HTMLElement) => table.querySelector('[rowspan]') ? spanningCells(row) : []
  const head = start.offset > 0 || start.y0 > 0 ? tableOf(start) : null, named = head && namedRow(start, head.rows), first = head && !start.repeatsHeader && (named === undefined ? rowAtHead(head, page, perPixel) : named)
  if (head && first) {
    const row = head.rows[first.row]!, last = head.rows[head.rows.length - 1]!
    for (const cell of [...row.cells, ...cellsOver(row, head.table)]) {
      const piece = pieceOf(cell), goesOn = first.isCut || cell.parentElement !== row
      if (!piece) continue
      if (!goesOn && !isBare(cell)) { const own = ownLine(cell, 'borderTop', cellLike(cell, head.rows[first.row - 1])); if (own) lines.push([own, cell, piece, area.top, 0.5, true]); continue }
      const line = lineOf(cell, 'borderTop') ?? (isBare(cell) ? lineOf(cellLike(cell, last), 'borderBottom') : null)
      // (over the text, which begins at the page's very top: LibreOffice puts the text below the line)
      if (line) lines.push([line, cell, piece, area.top, 1])
    }
  }
  const foot = next && (next.offset > 0 || next.y0 > 0) ? head && next.block === start.block ? head : tableOf(next) : null, ends = foot && namedRow(next!, foot.rows), end = foot && (ends === undefined ? rowAtFoot(foot, page, perPixel) : ends)
  if (foot && end && (end.isCut || end.row > 0)) {
    const row = foot.rows[end.row]!, over = cellsOver(row, foot.table), cells = end.isCut ? [...row.cells] : [...foot.rows[end.row - 1]!.cells].filter(cell => !over.includes(cell))
    const here = end.isCut ? [...cells, ...over] : cells
    let bottom = Math.max(...end.isCut ? here.map(cell => footOf(cell, page, perPixel)) : here.map(cell => [...cell.getClientRects()].filter(isHere).at(-1)?.bottom ?? -Infinity))
    if (bottom > area.top + 1) {
      bottom = Math.min(bottom, area.bottom)
      let widest = 0, areOpen = false
      for (const cell of new Set([...cells, ...over])) {
        const piece = pieceOf(cell), goesOn = end.isCut || over.includes(cell)
        if (!piece) continue
        if (!goesOn && !isBare(cell)) { const own = ownLine(cell, 'borderBottom', cellLike(cell, row)); if (own) { lines.push([own, cell, piece, bottom, 0.5, true]); widest = Math.max(widest, widthOf(own)) } continue }
        const line = lineOf(cell, 'borderBottom') ?? (isBare(cell) ? lineOf(cellLike(cell, foot.rows[0]), 'borderTop') : null)
        if (line) { lines.push([line, cell, piece, bottom, goesOn && !end.isCut ? 0.5 : 0]); areOpen = true; widest = Math.max(widest, widthOf(line)) }
      }
      // (the sides of the cells go on to the page's end)
      let under = (area.bottom - bottom) / perPixel - widest
      // (but never above a line of text or an object of any cell there)
      const lowest = () => Math.max(...[...foot.rows[end.row - 1]?.cells ?? [], ...row.cells, ...over].flatMap(cell => [footOf(cell, page, perPixel), ...[...cell.querySelectorAll(`${MEDIA}, .word-picture`)].map(media => [...media.getClientRects()].filter(isHere).at(-1)?.bottom ?? -Infinity)]))
      if (areOpen && under > 0.5) under = Math.min(under, (area.bottom - lowest()) / perPixel)
      if (areOpen && under > 0.5) body.style.clipPath = `inset(-1000vmax -1000vmax ${under}px -1000vmax)`
    }
  }
  if (lines.length === 0) return
  const layer = element.ownerDocument.createElement('div'), paper = element.getBoundingClientRect()
  layer.className = CUT_LINES
  layer.setAttribute('aria-hidden', 'true')
  for (const [line, cell, piece, top, over, covers] of lines) {
    // (the lines of collapsed cells stand half on either side of their edge, one under a cut line of text below it)
    const sides = getComputedStyle(cell), before = parseFloat(sides.borderLeftWidth) / 2 || 0, after = parseFloat(sides.borderRightWidth) / 2 || 0
    const one = layer.appendChild(element.ownerDocument.createElement('div'))
    one.style.borderTop = line
    if (covers) one.style.background = cell.style.backgroundColor || 'var(--paged-page-background, #fff)'
    Object.assign(one.style, { left: `${(piece.left - paper.left) / perPixel - before}px`, width: `${piece.width / perPixel + before + after}px`, top: `${(top - paper.top) / perPixel - widthOf(line) * over}px` })
  }
  element.append(layer)
}
