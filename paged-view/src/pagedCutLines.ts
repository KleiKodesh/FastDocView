import { ownRows, ownTable, spanningCells } from './pagedCutRow'
import { MEDIA } from './pagedFloats'
import { rowStarts, textBeforeStart, type PageStart } from './pagedFlow'

// The lines that close a table where a page's end cuts it (NOTES.md, "The lines of a table a page's end cuts"). The browser draws a cell's own lines at its own ends alone.

/** The layer of a page that holds them, over its text. */
export const CUT_LINES = 'paged-cut-lines'

/** The row of the table in `block` that a page begins with, and whether the page before shows a part of it. */
function rowOf(start: PageStart, rows: readonly HTMLTableRowElement[], table: HTMLElement): { row: number; isCut: boolean } | null {
  // (a row the table no longer has: the page is drawn with an edit's text before that edit is laid out, and is drawn again with its lines after it)
  const known = (row: number, isCut: boolean) => row < rows.length ? { row, isCut } : null
  if (start.cut) return known(start.cut.row, start.cut.into >= 0.5)
  if (start.handsOnRow !== undefined) return known(start.handsOnRow, false)
  const starts = rowStarts(table), text = textBeforeStart(start.offset)
  let row = -1
  for (const [i, one] of rows.entries()) { const from = starts.get(one); if (from !== undefined && from <= text) row = i; else if (from !== undefined) break }
  return row < 0 ? null : { row, isCut: starts.get(rows[row]!)! < text }
}

/** A cell's line as it is written, colours of both themes with it; null: none. */
const lineOf = (cell: HTMLElement | undefined, side: 'borderTop' | 'borderBottom') => { const line = cell?.style[side] ?? ''; return line === '' || /\bnone\b/.test(line) ? null : line }
/** A line's width, px. */
const widthOf = (line: string) => (parseFloat(line) || 0) * (/^[\d.]+px/.test(line) ? 1 : 4 / 3)
/** The cell of `row` in the place `cell` has in its own; where that one has fewer, its last (paintfrm.cxx: "Reference row has merged cells, work with the last possible one"). */
const cellLike = (cell: HTMLTableCellElement, row: HTMLTableRowElement | undefined) => row?.cells[Math.min(cell.cellIndex, row.cells.length - 1)]

/** How far down the page (on the screen) the text of a cell that goes on reaches: its last line there, with the cell's margin. Of a cell with a table in it: to the page's end. */
function footOf(cell: HTMLTableCellElement, page: { right: number; bottom: number }, perPixel: number): number {
  if (cell.querySelector('table')) return page.bottom
  const isHere = (rect: DOMRect | undefined) => rect !== undefined && rect.left < page.right && rect.top < page.bottom - 1
  const paragraphs = [...cell.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6, .word-paragraph-block')], margin = parseFloat(getComputedStyle(cell).paddingBottom) * perPixel
  let low = 0
  for (let high = paragraphs.length; low < high;) { const middle = (low + high) >> 1; if (isHere(paragraphs[middle]!.getClientRects()[0])) low = middle + 1; else high = middle }
  // (a cell of bare text, as another program's page has it, is one paragraph)
  const last = paragraphs.length === 0 ? cell : paragraphs[low - 1]
  if (!last) return -Infinity
  let foot = -Infinity
  const range = cell.ownerDocument.createRange(), texts = cell.ownerDocument.createTreeWalker(last, NodeFilter.SHOW_TEXT)
  for (let node = texts.nextNode(); node; node = texts.nextNode()) {
    range.selectNodeContents(node)
    const rect = [...range.getClientRects()].filter(one => one.height > 0 && isHere(one)).at(-1)
    if (!rect) continue
    const line = Math.max(rect.height, (parseFloat(getComputedStyle(node.parentElement!).lineHeight) || 0) * perPixel)
    foot = Math.max(foot, (rect.top + rect.bottom + line) / 2)
  }
  for (const picture of last.querySelectorAll(MEDIA)) { const rect = picture.getClientRects()[0]; if (isHere(rect)) foot = Math.max(foot, rect!.bottom) }
  if (foot === -Infinity && paragraphs.length > 0) foot = last.getClientRects()[0]!.bottom
  return Math.min(page.bottom, foot + margin)
}

/**
 * The lines at the head and the foot of page `element` where it begins and ends within a table, as LibreOffice draws them: each part of a table on a page is a frame with cells of its own, closed by the cells' own lines
 * (paintfrm.cxx SwTabFramePainter::Insert), and where a cell has none above and below, by the table's first or last one (InsertMasterBottomBorder, InsertFollowTopBorder). The foot is that of the last line of text in the row cut, and
 * the cells' sides end there. `height`: the body's. Not in a section of columns of text, and not of a table in a cell.
 */
export function drawCutLines(element: HTMLElement, body: HTMLElement, height: number, start: PageStart, next: PageStart | null): void {
  element.querySelector(`:scope > .${CUT_LINES}`)?.remove()
  body.style.clipPath = ''
  const lines: [line: string, cell: HTMLElement, piece: DOMRect, top: number, over: number][] = [], area = body.getBoundingClientRect(), perPixel = area.height / height
  if (!(perPixel > 0)) return
  const page = { right: area.right + area.width / 2, bottom: area.bottom }, tableOf = (at: PageStart) => {
    const block = body.querySelector<HTMLElement>(`:scope > .paged-block[data-block="${at.block}"]`), table = block && ownTable(block)
    return table && table.parentElement!.closest('td, th') === null && block.querySelector(':scope > table, :scope > .paged-cut-rest table') ? { block, table, rows: ownRows(block) } : null
  }
  const isHere = (rect: DOMRect | undefined): rect is DOMRect => rect !== undefined && rect.height > 0 && rect.left < page.right && rect.right > area.left - area.width
  /** A cell's piece on this page. */
  const pieceOf = (cell: Element) => [...cell.getClientRects()].find(isHere)
  const isBare = (cell: HTMLElement) => lineOf(cell, 'borderTop') === null && lineOf(cell, 'borderBottom') === null && !cell.classList.contains('grid-gap')

  const head = start.offset > 0 || start.y0 > 0 ? tableOf(start) : null, first = head && !start.repeatsHeader && rowOf(start, head.rows, head.table)
  if (head && first) {
    const row = head.rows[first.row]!, last = head.rows[head.rows.length - 1]!
    for (const cell of [...row.cells, ...spanningCells(row)]) {
      const piece = pieceOf(cell), goesOn = first.isCut || cell.parentElement !== row
      if (!piece || (!goesOn && !isBare(cell))) continue
      const line = lineOf(cell, 'borderTop') ?? (isBare(cell) ? lineOf(cellLike(cell, last), 'borderBottom') : null)
      if (line) lines.push([line, cell, piece, area.top, 0.5])
    }
  }
  const foot = next && (next.offset > 0 || next.y0 > 0) ? tableOf(next) : null, end = foot && rowOf(next!, foot.rows, foot.table)
  if (foot && end && (end.isCut || end.row > 0)) {
    const row = foot.rows[end.row]!, over = spanningCells(row), cells = end.isCut ? [...row.cells] : [...foot.rows[end.row - 1]!.cells].filter(cell => !over.includes(cell))
    const here = end.isCut ? [...cells, ...over] : cells
    let bottom = Math.max(...end.isCut ? here.map(cell => footOf(cell, page, perPixel)) : here.map(cell => [...cell.getClientRects()].filter(isHere).at(-1)?.bottom ?? -Infinity))
    if (bottom > area.top + 1) {
      bottom = Math.min(bottom, area.bottom)
      let widest = 0
      for (const cell of new Set([...cells, ...over])) {
        const piece = pieceOf(cell), goesOn = end.isCut || over.includes(cell)
        if (!piece || (!goesOn && !isBare(cell))) continue
        const line = lineOf(cell, 'borderBottom') ?? (isBare(cell) ? lineOf(cellLike(cell, foot.rows[0]), 'borderTop') : null)
        if (line) { lines.push([line, cell, piece, bottom, end.isCut ? 0 : 0.5]); widest = Math.max(widest, widthOf(line)) }
      }
      // (the sides of the cells go on to the page's end)
      const under = (area.bottom - bottom) / perPixel - widest
      if (lines.length > 0 && under > 0.5) body.style.clipPath = `inset(-1000vmax -1000vmax ${under}px -1000vmax)`
    }
  }
  if (lines.length === 0) return
  const layer = element.ownerDocument.createElement('div'), paper = element.getBoundingClientRect()
  layer.className = CUT_LINES
  layer.setAttribute('aria-hidden', 'true')
  for (const [line, cell, piece, top, over] of lines) {
    // (the lines of collapsed cells stand half on either side of their edge, one under a cut line of text below it)
    const sides = getComputedStyle(cell), before = parseFloat(sides.borderLeftWidth) / 2 || 0, after = parseFloat(sides.borderRightWidth) / 2 || 0
    const one = layer.appendChild(element.ownerDocument.createElement('div'))
    one.style.borderTop = line
    Object.assign(one.style, { left: `${(piece.left - paper.left) / perPixel - before}px`, width: `${piece.width / perPixel + before + after}px`, top: `${(top - paper.top) / perPixel - Math.max(0, widthOf(line) - 1) * over}px` })
  }
  element.append(layer)
}
