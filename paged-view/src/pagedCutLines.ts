import { ownRows, ownTable, rowsOf, spanningCells, tablesOf } from './pagedCutRow'
import { MEDIA } from './pagedFloats'
import type { PageStart } from './pagedFlow'
import { stepsPerPixel } from './pagedSteps'

// The lines that close a table where a page's end cuts it (NOTES.md, "The lines of a table a page's end cuts"). The browser draws a cell's own lines at its own ends alone.

/** The layer of a page that holds them, over its text. */
export const CUT_LINES = 'paged-cut-lines'

/** A page's text area on the screen; `right`: what is left of it is in no later column. */
interface Page { top: number; left: number; right: number; bottom: number }
const pageOf = ({ top, left, right, width, bottom }: DOMRect): Page => ({ top, left: left - width, right: right + width / 2, bottom })

/** A row a page begins with, and whether the page before shows a part of it. */
interface FirstRow { row: number; isCut: boolean }

/** The row `start` names; null: one the table no longer has (the page is drawn with an edit's text before that edit is laid out, and is drawn again with its lines after it). undefined: it names none. */
const namedRow = ({ cut, handsOnRow }: PageStart, rows: readonly HTMLTableRowElement[]): FirstRow | null | undefined => {
  const row = cut?.row ?? handsOnRow
  return row === undefined ? undefined : row < rows.length ? { row, isCut: cut !== undefined && cut.into >= 0.5 } : null
}

/** The last of the rows, which stand one after the other, that `isBefore` is true of; -1: none. Rows out of the page's drawing are before all others. */
function lastRow(rows: readonly HTMLTableRowElement[], isBefore: (rect: DOMRect) => boolean): number {
  let low = 0
  for (let high = rows.length; low < high;) { const middle = (low + high) >> 1, rect = rows[middle]!.getClientRects()[0]; if (!rect || isBefore(rect)) low = middle + 1; else high = middle }
  return low - 1
}

/**
 * The row this page begins with, by its place and not by the text the page begins with: that of a cell over several rows comes before the text of the rows beside it, and a row whose first cell is empty is cut with nothing of its
 * text before.
 */
function rowAtHead(rows: readonly HTMLTableRowElement[], page: Page, perPixel: number): FirstRow | null {
  const row = lastRow(rows, rect => rect.left < page.right && rect.top < page.top - perPixel), isCut = [...rows[row]?.getClientRects() ?? []].some(rect => rect.left < page.right && rect.bottom > page.top + perPixel)
  return isCut ? { row, isCut } : row + 1 < rows.length ? { row: row + 1, isCut } : null
}

/** Whether text of the row stands on the page. */
const hasTextHere = (row: HTMLTableRowElement, page: Page, perPixel: number) => [...row.cells].some(cell => footOf(cell, page, perPixel) > (cell.getClientRects()[0]?.top ?? Infinity))

/** The row the next page begins with, as rowAtHead: after the last one with text here, or that one where it goes on. */
function rowAtFoot(rows: readonly HTMLTableRowElement[], page: Page, perPixel: number): FirstRow | null {
  const isHere = (rect: DOMRect) => rect.left < page.right && rect.top < page.bottom - perPixel
  let row = lastRow(rows, isHere)
  if (row >= 0 && !hasTextHere(rows[row]!, page, perPixel)) row--
  if (row < 0) return null
  if ([...rows[row]!.getClientRects()].some(rect => !isHere(rect))) return { row, isCut: true }
  return row + 1 < rows.length ? { row: row + 1, isCut: false } : null
}

/** A cell's line as it is written, colours of both themes with it; null: none. */
const lineOf = (cell: HTMLElement | undefined, side: 'borderTop' | 'borderBottom') => { const line = cell?.style[side] ?? ''; return line === '' || /\bnone\b/.test(line) ? null : line }
/** A line's width, px. */
const widthOf = (line: string) => (parseFloat(line) || 0) * (/^[\d.]+px/.test(line) ? 1 : 4 / 3)
/** The cell of `row` in the place `cell` has in its own; where that one has fewer, its last (paintfrm.cxx: "Reference row has merged cells, work with the last possible one"). */
const cellLike = (cell: HTMLTableCellElement, row: HTMLTableRowElement | undefined) => row?.cells[Math.min(cell.cellIndex, row.cells.length - 1)]

/** A cell without a line above and below: it is closed by the table's first or last one. */
const isBare = (cell: HTMLElement) => lineOf(cell, 'borderTop') === null && lineOf(cell, 'borderBottom') === null && !cell.classList.contains('grid-gap')
const cellsOver = (row: HTMLTableRowElement, table: HTMLElement) => table.querySelector('[rowspan]') ? spanningCells(row) : []
/** The line between a cell and the one `beside` it, above or below: the wider of theirs (collapsed). */
const widerLine = (cell: HTMLElement, side: 'borderTop' | 'borderBottom', beside: HTMLElement | undefined) =>
  [lineOf(cell, side), lineOf(beside, side === 'borderTop' ? 'borderBottom' : 'borderTop')].reduce((one, other) => other !== null && (one === null || widthOf(other) > widthOf(one)) ? other : one)
/** A whole row's own line stands half out of it (collapsed): at a page's head and foot the browser draws the half in the row alone. null: a hairline, which it draws whole. */
function ownLine(cell: HTMLElement, side: 'borderTop' | 'borderBottom', beside: HTMLElement | undefined): string | null {
  const line = widerLine(cell, side, beside)
  return line !== null && widthOf(line) > 1.5 ? line : null
}
/** The piece of an element in the page's own column. */
const pieceIn = (one: Element, page: Page) => [...one.getClientRects()].find(rect => rect.height > 0 && rect.left < page.right && rect.right > page.left)

/** A line that closes a cell. `isOwn`: of a whole row that ends there, which stands half in it, on the half the browser drew. */
interface Closing { line: string; cell: HTMLTableCellElement; isOwn: boolean }
/**
 * Where the part of a table on the page ends (`bottom`, on the screen) and the lines that close it there; `cells`: those that go on, `end`: the row the next page begins with. `grown`: the cells of the whole row that ends there, and
 * `from` where the browser ended them, where a cell that goes on has text lower than that row: the row reaches down to it (tabfrm.cxx SwTabFrame::Split, a row span broken: lcl_RecalcSplitLine formats the last row anew with that text).
 */
interface TableFoot { end: FirstRow; bottom: number; cells: HTMLTableCellElement[]; lines: Closing[]; widest: number; grown: HTMLTableCellElement[]; from: number }

/** The foot of the part of `table` on the page; null: it ends there, or none of it is there. `named`: the row the next page begins with, where that is known (namedRow). */
function tableFoot(table: HTMLElement, rows: readonly HTMLTableRowElement[], page: Page, perPixel: number, named?: FirstRow | null): TableFoot | null {
  const end = named === undefined ? rowAtFoot(rows, page, perPixel) : named
  if (!end || (!end.isCut && end.row === 0)) return null
  const row = rows[end.row]!, over = cellsOver(row, table), whole = end.isCut ? [] : [...rows[end.row - 1]!.cells].filter(cell => !over.includes(cell)), cells = end.isCut ? [...row.cells, ...over] : over
  const from = Math.max(...end.isCut ? cells.map(cell => footOf(cell, page, perPixel)) : whole.map(cell => Math.min(page.bottom, [...cell.getClientRects()].filter(rect => rect.height > 0 && rect.left < page.right).at(-1)?.bottom ?? -Infinity)))
  const reach = end.isCut ? from : Math.max(from, ...cells.map(cell => footOf(cell, page, perPixel))), isGrown = reach > from + 0.5 * perPixel && !hasTextHere(row, page, perPixel), bottom = isGrown ? reach : from
  // (not over text of the next page's row: in Chromium 131 at 125 % that page's start had it cut 0.4 px in, which is whole by namedRow, with 18 px of its second cell, a line, shown here)
  // (the cells over several rows which end in that row end with it, lower too)
  if (isGrown) whole.push(...cellsOver(rows[end.row - 1]!, table).filter(cell => !over.includes(cell)))
  if (!(bottom > page.top + 1)) return null
  const lines: Closing[] = []
  for (const cell of [...whole, ...cells]) {
    const isWhole = whole.includes(cell) && !isBare(cell), isOwn = isWhole && !isGrown
    const line = isWhole && isGrown ? widerLine(cell, 'borderBottom', cellLike(cell, row)) : isOwn ? ownLine(cell, 'borderBottom', cellLike(cell, row)) : lineOf(cell, 'borderBottom') ?? (isBare(cell) ? lineOf(cellLike(cell, rows[0]), 'borderTop') : null)
    if (line) lines.push({ line, cell, isOwn })
  }
  return { end, bottom, cells, lines, widest: Math.max(0, ...lines.map(({ line }) => widthOf(line))), grown: isGrown ? whole : [], from }
}

/** How far down the page a table in a cell reaches, with the line that closes it. */
function footOfTable(table: HTMLElement, page: Page, perPixel: number): number {
  const foot = tableFoot(table, rowsOf(table), page, perPixel)
  if (!foot) return pieceIn(table, page)?.bottom ?? -Infinity
  return foot.bottom + foot.widest * perPixel * (foot.end.isCut || foot.grown.length > 0 ? 1 : 0.5)
}

/**
 * How far down the page (on the screen) the text of a cell that goes on reaches: its last line there, with the cell's margin; where a table in it is cut there too, that one's closing line. The browser gives the line's room over its letters in
 * whole px (Blink FontHeight::AddLeading), the rest below them. Not further than the page, but for the lines that close a table in it; `isFree`: as far as it is.
 */
function footOf(cell: HTMLTableCellElement, page: Page, perPixel: number, isFree = false): number {
  const isHere = (rect: DOMRect | undefined) => rect !== undefined && rect.left < page.right && rect.top < page.bottom - 1
  const range = cell.ownerDocument.createRange(), isEmpty = (rect: DOMRect | undefined) => !rect || (rect.width === 0 && rect.height === 0)
  // (Chromium 131 tells a paragraph without width, in a cell no wider than its margins, as a point at the window's corner: there by its text, which stands out of it, and one without text not at all)
  const placeOf = (one: HTMLElement) => { const rect = one.getClientRects()[0]; if (!isEmpty(rect)) return rect; range.selectNodeContents(one); return [...range.getClientRects()].find(line => !isEmpty(line)) }
  const hasTable = cell.querySelector('table') !== null, blocks = [...cell.querySelectorAll<HTMLElement>(`p, h1, h2, h3, h4, h5, h6, .word-paragraph-block${hasTable ? ', table' : ''}`)]
  const paragraphs = hasTable ? blocks.filter(one => one.parentElement!.closest('td, th') === cell) : blocks, margin = parseFloat(getComputedStyle(cell).paddingBottom) * perPixel
  /** The last one up to `at`, from `first` on, that has a place (a hidden one has none either). */
  const placed = (at: number, first: number) => { while (at >= first && !placeOf(paragraphs[at]!)) at--; return at }
  let low = 0
  for (let high = paragraphs.length; low < high;) {
    const middle = (low + high) >> 1, at = placed(middle, low)
    if (at < low || isHere(placeOf(paragraphs[at]!))) low = middle + 1; else high = at
  }
  // (a cell of bare text, as another program's page has it, is one paragraph)
  // (bare text after the last paragraph or table, in such a page too)
  const bare = paragraphs.length > 0 && cell.lastChild?.nodeType === Node.TEXT_NODE && (cell.lastChild as Text).data.trim() !== '' ? cell.lastChild : null
  if (bare) range.selectNodeContents(bare)
  const last = paragraphs.length === 0 || (bare && isHere([...range.getClientRects()].find(line => line.height > 0))) ? cell : paragraphs[placed(low - 1, 0)]
  if (!last) return -Infinity
  if (last.tagName === 'TABLE') { const foot = footOfTable(last, page, perPixel); return foot + Math.min(margin, Math.max(0, page.bottom - foot)) }
  let foot = -Infinity
  const texts = cell.ownerDocument.createTreeWalker(last, NodeFilter.SHOW_TEXT)
  for (let node = last === cell && bare ? bare : texts.nextNode(); node; node = node === bare ? null : texts.nextNode()) {
    range.selectNodeContents(node)
    const rect = [...range.getClientRects()].filter(one => one.height > 0 && isHere(one)).at(-1)
    if (!rect) continue
    const room = Math.max(0, (parseFloat(getComputedStyle(node.parentElement!).lineHeight) || 0) - rect.height / perPixel)
    foot = Math.max(foot, rect.bottom + (room - Math.floor(room / 2)) * perPixel)
  }
  for (const picture of last.querySelectorAll(MEDIA)) { const rect = picture.getClientRects()[0]; if (isHere(rect)) foot = Math.max(foot, rect!.bottom) }
  if (foot === -Infinity && paragraphs.length > 0) foot = placeOf(last)!.bottom
  return isFree ? foot + margin : Math.min(page.bottom, foot + margin)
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
    const line = parseFloat(getComputedStyle(cell).borderBottomWidth) / 2 || 0, over = (footOf(cell, page, perPixel, true) - page.bottom) / perPixel + line
    if (over > 0 && over <= line + 0.1) more = Math.max(more, over)
  }
  if (more > 0) body.style.height = `${height + Math.ceil(more * stepsPerPixel(body) + 1) / stepsPerPixel(body)}px`
}

/**
 * The lines at the head and the foot of page `element` where it begins and ends within a table, as LibreOffice draws them: each part of a table on a page is a frame with cells of its own, closed by the cells' own lines
 * (paintfrm.cxx SwTabFramePainter::Insert), and where a cell has none above and below, by the table's first or last one (InsertMasterBottomBorder, InsertFollowTopBorder). The foot is that of the last line of text in the row cut, and
 * the cells' sides end there. A table in a cell that goes on is closed inside the one around it. `height`: the body's. Not in a section of columns of text.
 */
export function drawCutLines(element: HTMLElement, body: HTMLElement, height: number, start: PageStart, next: PageStart | null): void {
  // (its own children alone: a selector of them would look through the whole page)
  for (const layer of [...element.children]) if (layer.classList.contains(CUT_LINES)) layer.remove()
  body.style.clipPath = ''
  /** `top`: of the line, on the screen; `down`: how far under it the sides of the cell are drawn too, px; `covers`: what the browser drew is hidden by it. */
  const lines: { line: string; cell: HTMLElement; piece: DOMRect; top: number; down?: number; covers?: boolean }[] = [], area = body.getBoundingClientRect(), perPixel = area.height / height
  /** What the sides of the cells of a table in a cell leave under its foot: hidden to `bottom`, where the one around it ends. */
  const hidden: { cells: readonly HTMLTableCellElement[]; top: number; bottom: number }[] = []
  /** The grounds of cells beside the lines of the tables in them, where those stand out of the page's text. */
  const grounds: { cell: HTMLElement; top: number; bottom: number }[] = []
  if (!(perPixel > 0)) return
  const page = pageOf(area), tableOf = (at: PageStart) => {
    const block = body.querySelector<HTMLElement>(`:scope > .paged-block[data-block="${at.block}"]`), table = block && ownTable(block)
    return table && table.parentElement!.closest('td, th') === null && block.querySelector(':scope > table, :scope > .paged-cut-rest table') ? { table, rows: ownRows(block) } : null
  }
  /** The tables in cells that go on which go on themselves over the page's `edge`. */
  const cutIn = (cells: readonly HTMLElement[], edge: 'top' | 'bottom') => cells.flatMap(cell => tablesOf(cell) as HTMLElement[]).filter(table => {
    const piece = pieceIn(table, page)
    return piece && (edge === 'top' ? piece.top < page.top - perPixel && piece.bottom > page.top + perPixel : tableFoot(table, rowsOf(table), page, perPixel) !== null)
  })

  /** Closes `table` at the page's head; how high its lines are, and those of the tables in it under them, px. The text begins at the page's very top: the lines stand over it (LibreOffice puts it below them). */
  const closeHead = (table: HTMLElement, rows: readonly HTMLTableRowElement[], isInside: boolean, named?: FirstRow | null): number => {
    const first = named === undefined ? rowAtHead(rows, page, perPixel) : named
    if (!first) return 0
    const row = rows[first.row]!, cells = [...row.cells, ...cellsOver(row, table)], goingOn = cells.filter(cell => first.isCut || cell.parentElement !== row)
    const under = Math.max(0, ...cutIn(goingOn, 'top').map(inner => closeHead(inner, rowsOf(inner), true))), areOver = isInside || goingOn.length > 0
    let widest = 0
    for (const cell of cells) {
      const piece = pieceIn(cell, page), isOwn = !goingOn.includes(cell) && !isBare(cell)
      const line = isOwn ? ownLine(cell, 'borderTop', cellLike(cell, rows[first.row - 1])) : lineOf(cell, 'borderTop') ?? (isBare(cell) ? lineOf(cellLike(cell, rows[rows.length - 1]), 'borderBottom') : null)
      if (!piece || !line) continue
      const width = widthOf(line)
      widest = Math.max(widest, width, 1)
      // (a whole row's own stands half in it, as the browser draws it, but for where others stand beside it over the text)
      if (!isOwn && under > 0) grounds.push({ cell, top: page.top - under * perPixel, bottom: page.top })
      lines.push(isOwn ? { line, cell, piece, top: page.top - (areOver ? under + width : width / 2) * perPixel, down: areOver ? under + width / 2 : 0, covers: true } : { line, cell, piece, top: page.top - (under + width) * perPixel, down: under })
    }
    return under + widest
  }
  /** `to`: where the table around it ends, on the screen; -Infinity: there is none (a page over the window has places below 0). */
  const closeFoot = (foot: TableFoot, to: number): void => {
    const { end, bottom, cells, widest, grown, from } = foot
    // (the line the browser drew under the row goes, and the cells' sides go on)
    for (const cell of grown) {
      const piece = pieceIn(cell, page), half = Math.min(parseFloat(getComputedStyle(cell).borderBottomWidth) || 0, 20) / 2 + 0.5
      if (piece) lines.push({ line: '', cell, piece, top: from - half * perPixel, down: (bottom - from) / perPixel + half, covers: true })
    }
    // (and those of the cells that go on, which it draws no further than that row either: nothing under them is hidden, their text is there)
    for (const cell of grown.length > 0 ? cells : []) { const piece = pieceIn(cell, page); if (piece) lines.push({ line: '', cell, piece, top: from, down: (bottom - from) / perPixel }) }
    for (const { line, cell, isOwn } of foot.lines) {
      const piece = pieceIn(cell, page)
      // (under the page's text there are lines of the tables in it alone: the sides go on past them)
      if (piece && bottom > page.bottom + 0.1 * perPixel) { lines.push({ line: '', cell, piece, top: page.bottom, down: (bottom - page.bottom) / perPixel }); grounds.push({ cell, top: page.bottom, bottom }) }
      if (piece) lines.push({ line, cell, piece, top: bottom - (end.isCut || grown.length > 0 ? 0 : isOwn || cells.includes(cell) ? widthOf(line) / 2 : 0) * perPixel, covers: isOwn })
    }
    if (to > bottom + (widest + 0.5) * perPixel && cells.length > 0) hidden.push({ cells, top: bottom + widest * perPixel, bottom: to })
    for (const table of cutIn(cells, 'bottom')) closeFoot(tableFoot(table, rowsOf(table), page, perPixel)!, bottom)
  }

  const head = start.offset > 0 || start.y0 > 0 ? tableOf(start) : null
  if (head && !start.repeatsHeader) closeHead(head.table, head.rows, false, namedRow(start, head.rows))
  const last = next && (next.offset > 0 || next.y0 > 0) ? head && next.block === start.block ? head : tableOf(next) : null, foot = last && tableFoot(last.table, last.rows, page, perPixel, namedRow(next!, last.rows))
  if (foot) {
    closeFoot(foot, -Infinity)
    // (the sides of the cells go on to the page's end: they are cut there, but never above a line of text or an object of any cell)
    if (foot.lines.some(({ isOwn }) => !isOwn)) {
      let under = (page.bottom - foot.bottom) / perPixel - foot.widest
      const near = [...last!.rows[foot.end.row - 1]?.cells ?? [], ...last!.rows[foot.end.row]!.cells, ...foot.cells]
      const lowest = () => Math.max(...near.flatMap(cell => [footOf(cell, page, perPixel), ...[...cell.querySelectorAll(`${MEDIA}, .word-picture`)].filter(media => media.tagName !== 'TABLE').map(media => pieceIn(media, page)?.bottom ?? -Infinity)]))
      if (under > 0.5) under = Math.min(under, (page.bottom - lowest()) / perPixel)
      if (under > 0.5) body.style.clipPath = `inset(-1000vmax -1000vmax ${under}px -1000vmax)`
    }
  }
  if (lines.length === 0) return
  const layer = element.ownerDocument.createElement('div'), paper = element.getBoundingClientRect(), ground = (cell: HTMLElement | null): string => cell ? cell.style.backgroundColor || ground(cell.parentElement!.closest<HTMLElement>('td, th')) : 'var(--paged-page-background, #fff)'
  layer.className = CUT_LINES
  layer.setAttribute('aria-hidden', 'true')
  // (the lines of collapsed cells stand half on either side of their edge)
  const across = (one: HTMLElement, cell: HTMLElement, piece: DOMRect): boolean => {
    const sides = getComputedStyle(cell), before = parseFloat(sides.borderLeftWidth) / 2 || 0, after = parseFloat(sides.borderRightWidth) / 2 || 0
    let left = piece.left - before * perPixel, right = piece.right + after * perPixel, isCutLeft = false, isCutRight = false
    // (a table wider than the cell it stands in goes over the next one, which the browser draws under that one's text: nothing of this layer, over all text, goes further than the cell)
    for (let around = cell.closest('table')!.parentElement!.closest<HTMLElement>('td, th'); around; around = around.closest('table')!.parentElement!.closest<HTMLElement>('td, th')) {
      const edge = pieceIn(around, page), its = getComputedStyle(around)
      if (!edge) continue
      const first = edge.left + (parseFloat(its.borderLeftWidth) / 2 || 0) * perPixel, last = edge.right - (parseFloat(its.borderRightWidth) / 2 || 0) * perPixel
      if (first > left + 0.1 * perPixel) { left = first; isCutLeft = true }
      if (last < right - 0.1 * perPixel) { right = last; isCutRight = true }
    }
    if (right <= left) return false
    Object.assign(one.style, { left: `${(left - paper.left) / perPixel}px`, width: `${(right - left) / perPixel}px`, ...(isCutLeft ? { borderLeft: '0' } : {}), ...(isCutRight ? { borderRight: '0' } : {}) })
    return true
  }
  // (those of a table in a cell over the cell's)
  const depthOf = (cell: HTMLElement): number => { const around = cell.parentElement!.closest<HTMLElement>('td, th'); return around ? 1 + depthOf(around) : 0 }
  for (const { cell, top, bottom } of grounds.sort((one, other) => depthOf(one.cell) - depthOf(other.cell))) {
    const piece = cell.style.backgroundColor ? pieceIn(cell, page) : undefined, one = element.ownerDocument.createElement('div')
    if (piece && across(one, cell, piece)) { Object.assign(one.style, { top: `${(top - paper.top) / perPixel}px`, height: `${(bottom - top) / perPixel}px`, background: ground(cell) }); layer.append(one) }
  }
  for (const { cells, top, bottom } of hidden) for (const cell of cells) {
    const piece = pieceIn(cell, page), one = piece && element.ownerDocument.createElement('div'), around = cell.closest('table')!.parentElement!.closest<HTMLElement>('td, th')
    if (one && across(one, cell, piece)) { Object.assign(one.style, { top: `${(top - paper.top) / perPixel}px`, height: `${(bottom - top) / perPixel}px`, background: ground(around ?? cell) }); layer.append(one) }
  }
  for (const { line, cell, piece, top, down = 0, covers } of lines) {
    const one = element.ownerDocument.createElement('div')
    one.style.borderTop = line
    if (covers) one.style.background = ground(cell)
    if (down > 0) {
      // (as they are written, in the colours of both themes)
      Object.assign(one.style, { height: `${down + widthOf(line)}px`, boxSizing: 'border-box', direction: getComputedStyle(cell).direction })
      for (const side of ['borderLeft', 'borderRight', 'borderInlineStart', 'borderInlineEnd'] as const) if (cell.style[side]) one.style[side] = cell.style[side]
    }
    one.style.top = `${(top - paper.top) / perPixel}px`
    if (across(one, cell, piece)) layer.append(one)
  }
  element.append(layer)
}
