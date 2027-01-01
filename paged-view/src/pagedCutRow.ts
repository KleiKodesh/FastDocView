import type { PageStart } from './pagedFlow'

// A page that goes on in a row of a table: each cell from its own place, and those over it from rows above (NOTES.md, "Each cell goes on from its own place").

/**
 * The row a page goes on in (or begins with, where a cell over it began on a page before), each of whose cells goes on from a place of its own: LibreOffice's follow row has cell frames of its own, each with what is
 * left of that cell from the row's top on (tabfrm.cxx SwTabFrame::Split, lcl_InsertNewFollowFlowLine), and is as high as the highest rest (lcl_CalcMinRowHeight). `row`: its place in the table;
 * `into`: how far below that row's top y0 is; `cells`: [how many rows above it the cell begins, which cell of its row, how much of the cell (px, from its top) the pages before showed, and, where the page goes on in a
 * table in it, the cut of that one].
 */
export interface CutCells {
  row: number
  into: number
  cells: readonly CutCell[]
}
export type CutCell = readonly [up: number, cell: number, shown: number, inner?: InnerCut]
/** The cut of a table in a cell, `table`: which of the cell's. LibreOffice cuts it as the one around it, each of its cells with a rest of its own (tabfrm.cxx SwTabFrame::MakeAll, Split). */
export interface InnerCut extends CutCells { table: number }

export const isSameCut = (a: CutCells | undefined, b: CutCells | undefined): boolean => a === b || (!!a && !!b && a.row === b.row && Math.abs(a.into - b.into) < 0.5 && a.cells.length === b.cells.length
  && a.cells.every(([up, cell, shown, inner], i) => { const other = b.cells[i]!; return other[0] === up && other[1] === cell && Math.abs(other[2] - shown) < 0.5 && inner?.table === other[3]?.table && isSameCut(inner, other[3]) }))

/** The block's own table: neither the copy of its header rows over it, nor a table in a cell of that copy. */
export const ownTable = (block: HTMLElement) => block.querySelector<HTMLTableElement>('table:not(.paged-repeated-header, .paged-repeated-header *)')

/** The rows of a block's table, not those of a table in a cell. */
export function ownRows(block: HTMLElement): HTMLTableRowElement[] {
  const table = ownTable(block)
  return table ? rowsOf(table) : []
}

/** The rows of `table`, not those of a table in it. */
export const rowsOf = (table: Element) => [...table.querySelectorAll('tr')].filter(row => row.closest('table') === table)

/** The tables in `cell`, not those in a cell of one. */
export const tablesOf = (cell: Element) => [...cell.querySelectorAll('table')].filter(table => table.parentElement!.closest('td, th') === cell)

/** The cells of rows before `row`, in its own row group, whose row span reaches `row` (a vertically merged cell crossing into it). */
export function spanningCells(row: HTMLTableRowElement): HTMLTableCellElement[] {
  // a row span stays inside its own row group (thead / tbody / tfoot; rowspan 0: to the group's end)
  const section = row.parentElement as HTMLTableSectionElement | null
  if (!section || !('rows' in section)) return []
  const rows = [...section.rows]
  const index = rows.indexOf(row)
  const cells: HTMLTableCellElement[] = []
  for (let r = 0; r < index; r++) for (const cell of rows[r]!.cells) if (cell.rowSpan === 0 || r + cell.rowSpan > index) cells.push(cell)
  return cells
}

/** The row at or above `at` that no cell of a row before reaches into, by the cells that tie the rows between together. */
function firstJoined(rows: readonly HTMLTableRowElement[], at: number): number {
  let from = at
  for (let above = -1; above !== from;) { above = from; from = Math.min(from, ...spanningCells(rows[from]!).map(cell => rows.indexOf(cell.parentElement as HTMLTableRowElement))) }
  return from
}

/**
 * In a section of columns the rows of the pages before are taken out of the page, but for those a cell of which reaches the page's row (LibreOffice has none of them on the page: tabfrm.cxx SwTabFrame::Split).
 * Above the top of the page they were places to end a column: where the rows below keep with one another, Chromium broke there, its best place of all, and the page began with rows shown before.
 * settleCutRow puts the page's row at its place.
 */
export function holdRowsAbove(block: HTMLElement, { cut }: PageStart): void {
  if (!cut) return
  const rows = ownRows(block), rest = block.querySelector<HTMLElement>(':scope > .paged-cut-rest > *')
  // (up to a row no cell reaches into: without one that begins above them the cells of the rows left would stand a column aside)
  const from = firstJoined(rows, cut.row)
  for (const row of rows.slice(0, from)) row.classList.add('paged-row-shown-before')
  // (nor is a group left with no row: setRowsApart)
  for (const group of new Set(rows.slice(0, from).map(row => row.parentElement!))) if (group.lastElementChild!.classList.contains('paged-row-shown-before')) group.classList.add('paged-row-shown-before')
  if (from === cut.row) (rest ?? block).style.marginTop = `${-cut.into}px`
  // (nor before those left and what they begin: the table, and a group of rows, setRowsApart gives every row its own)
  for (const row of rows.slice(from, cut.row + 1)) for (const part of row.previousElementSibling ? [row] : [row, row.parentElement!]) part.classList.add('paged-row-hangs')
  for (let part: Element | null = rows[0]!.closest('table'); part && part !== block; part = part.parentElement) part.classList.add('paged-row-hangs')
}

/** A row that may not be split and is all the same: higher than a page by what is left of a cell over it (PagedMeasurer.splitRows). */
export const SPLIT_ROW = 'paged-row-split'
/** A drawn page whose next one goes on in a row that may not be split: that row is split here (PagedMeasurer.splitRows). */
export function splitRowGoingOn(body: HTMLElement, next: PageStart | null): void {
  for (const one of [...body.querySelectorAll(`.${SPLIT_ROW}`)]) { one.classList.remove(SPLIT_ROW); if (one.className === '') one.removeAttribute('class') }
  if (!next?.cut || next.cut.into < 0.5) return
  const block = body.querySelector<HTMLElement>(`.paged-block[data-block="${next.block}"]`), row = block && ownRows(block)[next.cut.row]
  if (row?.hasAttribute('data-cant-split') && !row.closest('.paged-columns')) row.classList.add(SPLIT_ROW)
}

export const RAISED = 'paged-cell-raised', RAISED_BY = '--paged-raised'
/** A row as high as merged cells need it, with the height it states (pagedRowHeights.ts). */
export const MERGED_ROW = 'data-paged-merged-height'
/** What a merged cell that ends in such a row needs over its rows, px. */
export const MERGED_NEED = 'data-paged-merged-need'
/**
 * A drawn page, when all is read of it, whose last line in a row it cuts ends at its foot, `height` px down: with less room under that line than the cell's own line takes, Chromium 131 paints the row on the next page whole,
 * though it tells it here, where it was measured (pagedFlow.ts misplacesRows). Half a pixel more, and it stays.
 */
export function holdCutRow(body: HTMLElement, next: PageStart, height: number): void {
  if (!next.cut || next.cut.into < 0.5) return
  const block = body.querySelector<HTMLElement>(`.paged-block[data-block="${next.block}"]`), row = block && ownRows(block)[next.cut.row]?.getClientRects()[0], area = body.getBoundingClientRect()
  if (row && (row.top - area.top) * height / area.height + next.cut.into > height - 1) body.style.height = `${height + 0.5}px`
}

const STAYS = 'paged-row-stays', HELD_ROW = 'data-paged-own-height'
/** px a cell is raised by for nothing of it to take room. */
export const NOTHING_LEFT = 1e5
/** Takes back what raiseCells did in `root`. */
export function lowerCells(root: ParentNode): void {
  for (const row of root.querySelectorAll('.paged-row-cut')) row.classList.remove('paged-row-cut')
  for (const row of root.querySelectorAll(`.${STAYS}`)) { row.classList.remove(STAYS); if (row.className === '') row.removeAttribute('class') }
  release(root.querySelectorAll(`.${GOES_ON_INSIDE}`))
  for (const cell of root.querySelectorAll<HTMLElement>(`.${RAISED}`)) {
    cell.classList.remove(RAISED)
    cell.style.removeProperty(RAISED_BY)
    for (const name of ['class', 'style']) if (cell.getAttribute(name) === '') cell.removeAttribute(name)
  }
  for (const row of root.querySelectorAll<HTMLElement>(`tr[${HELD_ROW}]`)) {
    row.style.height = row.getAttribute(HELD_ROW)!
    row.removeAttribute(HELD_ROW)
    if (row.getAttribute('style') === '') row.removeAttribute('style')
  }
}

/** Each cell of `cut` goes on from its own place; `rows`: the table's, those taken out too. */
export function raiseCells(block: HTMLElement, cut: CutCells | undefined, rows?: readonly HTMLTableRowElement[]): void {
  lowerCells(block)
  if (cut) raise(cut, rows ?? ownRows(block))
}
function raise(cut: CutCells, rows: readonly HTMLTableRowElement[]): void {
  for (const [up, at, shown, inner] of cut.cells) {
    const cell = rows[cut.row - up]?.cells[at]
    if (!cell) continue
    cell.classList.add(RAISED)
    // (of a cell from a row above: until that row's place is known, settleCutRow)
    cell.style.setProperty(RAISED_BY, `${up === 0 ? shown - cut.into : shown}px`)
    const table = inner && tablesOf(cell)[inner.table]
    if (table) { const own = rowsOf(table); raise(inner, own); own[inner.row]?.classList.add('paged-row-cut') }
  }
}

/** The cells over the page's row take no more height from the rows above it, and go on at its place; in a table in one of the row's cells first, whose own rows above the page's then stand otherwise in it. */
function settleCellsOver(cut: CutCells, rows: readonly HTMLTableRowElement[], perPixel: number): void {
  const shownNow = new Map<Element, number>()
  for (const [up, at, , inner] of cut.cells) if (inner && hasCellsOver(inner)) {
    const cell = rows[cut.row - up]?.cells[at], table = cell && tablesOf(cell)[inner.table]
    if (!cell || !table) continue
    const own = rowsOf(table), raised = parseFloat(cell.style.getPropertyValue(RAISED_BY))
    settleCellsOver(inner, own, perPixel)
    const from = cell.getClientRects()[0], here = own[inner.row]?.getClientRects()[0]
    if (!from || !here || here.left < from.left - 1 || here.left > from.right) continue                         // (told in another column: as it was found)
    const shown = (here.top - from.top) / perPixel + raised + inner.into
    shownNow.set(cell, shown)
    if (up === 0) cell.style.setProperty(RAISED_BY, `${shown - cut.into}px`)
  }
  // What a cell over the row needs from there on is for that row and those below, as in LibreOffice: its last row is as high as what is left of the cell less the rows between (lcl_CalcMinRowHeight, -1 == nRowSpan).
  // The browser shares it out among all rows of the cell, those above the page too, and more to them the more it is pushed down: so each row has the height it has with nothing of these cells in it, and the last one
  // the rest besides.
  const over = cut.cells.flatMap(([up, at, told]) => {
    const cell = up > 0 ? rows[cut.row - up]?.cells[at] : undefined, first = cut.row - up
    if (!cell) return []
    let last = first
    const shown = shownNow.get(cell) ?? told
    while (last + 1 < rows.length && rows[last + 1]!.parentElement === rows[first]!.parentElement && (cell.rowSpan === 0 || last + 1 < first + cell.rowSpan)) last++
    return [{ cell, shown, first, last }]
  }).sort((a, b) => a.last - b.last)
  if (over.length > 0) {
    const lastOf = (cell: HTMLTableCellElement, first: number) => Math.min(rows.length, cell.rowSpan === 0 ? rows.length : first + cell.rowSpan) - 1
    // (in the browser's own steps of 1/64 px: one a hair under a step, by the scale's last digit, it cuts down to the step below, and a page filled again lost one each time)
    const heightOf = (one: Element) => Math.round([...one.getClientRects()].reduce((sum, piece) => sum + piece.height, 0) / perPixel * 64) / 64
    // (from a row no cell reaches into: one that ends among them shares its height with those above them too. And to the end of every cell that begins on the page: one that goes on past the rows of those over it is emptied with
    // them, or the browser gives what it lacks to a row another one begins in)
    const from = firstJoined(rows, Math.min(...over.map(one => one.first))), room = parseFloat(rows[from]!.closest<HTMLElement>('.paged-page-body, .paged-measure')?.style.height ?? '') || Infinity
    let end = Math.max(...over.map(one => one.last)) + 1
    for (let i = from, below = 0; i < end && below < room; i++) {
      for (const cell of rows[i]!.cells) if (cell.rowSpan !== 1) end = Math.max(end, lastOf(cell, i) + 1)
      if (i >= cut.row) below += heightOf(rows[i]!)
    }
    const own = rows.slice(from, end)
    const hold = (one: HTMLElement, height: number | string) => { if (!one.hasAttribute(HELD_ROW)) one.setAttribute(HELD_ROW, one.style.height); one.style.height = typeof height === 'number' ? `${height}px` : height }
    const sumOf = (heights: readonly number[], first: number, past: number) => heights.slice(first - from, past - from).reduce((sum, height) => sum + height, 0)
    for (const { cell } of over) cell.style.setProperty(RAISED_BY, `${NOTHING_LEFT}px`)
    // (the cells that begin and end among these rows have what they need reckoned already, MERGED_NEED, and their last rows a height for it, MERGED_ROW: as high as it is without them first)
    const others: { cell: HTMLTableCellElement; raised: string; first: number; last: number }[] = []
    for (const [i, one] of own.entries()) {
      if (one.hasAttribute(MERGED_ROW)) hold(one, one.getAttribute(MERGED_ROW)!)
      for (const cell of one.cells) {
        if (!cell.hasAttribute(MERGED_NEED) || over.some(one => one.cell === cell)) continue
        others.push({ cell, raised: cell.style.getPropertyValue(RAISED_BY), first: from + i, last: lastOf(cell, from + i) })
        cell.classList.add(RAISED)
        cell.style.setProperty(RAISED_BY, `${NOTHING_LEFT}px`)
      }
    }
    const heights = own.map(heightOf)
    // (also the page's own and those under it: with the last one higher, a row that shares another cell's height with it would give its part back, and the browser made up for it in rows above the page)
    own.forEach((one, i) => { if (from + i < end - 1 || others.length > 0) hold(one, heights[i]!) })
    // (stretched by such a cell on the page before, it may have shown more than all of its own)
    if (rows[cut.row] && heights[cut.row - from]! < cut.into) hold(rows[cut.row]!, heights[cut.row - from] = cut.into)
    const isOver = new Map(over.map(one => [one.cell, one]))
    for (const { cell, first, last, raised } of [...over.map(one => ({ ...one, raised: '' })), ...others].sort((a, b) => a.last - b.last)) {
      const shown = isOver.get(cell)?.shown
      let more: number
      if (shown !== undefined) {
        cell.style.setProperty(RAISED_BY, `${shown - sumOf(heights, first, cut.row) - cut.into}px`)
        more = sumOf(own.map(heightOf), first, last + 1) - sumOf(heights, first, last + 1)
      } else more = last < end ? Number(cell.getAttribute(MERGED_NEED)) - (parseFloat(raised) || 0) - sumOf(heights, first, last + 1) : 0
      if (more > 0.01) hold(own[last - from]!, heights[last - from]! += more)
    }
    for (const { cell, raised } of others) {
      if (raised) { cell.style.setProperty(RAISED_BY, raised); continue }
      cell.classList.remove(RAISED)
      cell.style.removeProperty(RAISED_BY)
      for (const name of ['class', 'style']) if (cell.getAttribute(name) === '') cell.removeAttribute(name)
    }
  }
}
/** Whether the page goes on in cells of rows above the one it goes on in, in the table of `cut` or in one in a cell of it. */
const hasCellsOver = (cut: CutCells): boolean => cut.cells.some(([up, , , inner]) => up > 0 || (inner !== undefined && hasCellsOver(inner)))

/**
 * The row of `cut` stands at the page's top as it should, and each cell over it goes on there, though the rows above, no longer stretched by such a cell, are lower now. `top`: of the page's text, on the screen;
 * `rows`: the table's, those taken out too.
 */
export function settleCutRow(block: HTMLElement, cut: CutCells, top: number, perPixel: number, rows: readonly HTMLTableRowElement[] = ownRows(block)): void {
  const row = rows[cut.row], holdAgain = goOnInside(block, row, top)
  settleCellsOver(cut, rows, perPixel)
  // (the row was begun on the page before: one kept whole and higher than the page went on to the next once more)
  row?.classList.add('paged-row-cut')
  // where the row stands, or would without a page's end above it: before it is in its place a row kept whole may have gone on to the next page, under the rows above it all the same
  // (not told by a row without height: Chromium 131 has that at the table's outer edge, beside its border, and at the top of the page, wherever its neighbours are)
  const piecesOf = (one: Element) => [...one.getClientRects()].filter(piece => piece.height > 0)
  const standing = rows.find(one => one.isConnected && piecesOf(one).length > 0), left = standing ? piecesOf(standing)[0]!.left : 0
  const placeOfRow = (): number | undefined => {
    let below = 0
    for (let i = cut.row; i >= 0; i--) {
      const pieces = piecesOf(rows[i]!), here = pieces.filter(piece => Math.abs(piece.left - left) < 1)
      if (here.length > 0) return i === cut.row ? here[0]!.top : here.at(-1)!.bottom + pieces.reduce((sum, piece) => here.includes(piece) ? sum : sum + piece.height, below)
      if (i < cut.row) for (const piece of pieces) below += piece.height
    }
    return undefined
  }
  const rest = block.querySelector<HTMLElement>(':scope > .paged-cut-rest'), pulled = (rest?.firstElementChild as HTMLElement | null) ?? block
  const topOf = (element: Element) => element.getClientRects()[0]?.top
  const at = row && placeOfRow(), from = rest ? topOf(rest) : top
  if (at !== undefined && from !== undefined) {
    // (the table's rest may begin in another column than its first row is told in, pulled up out of it: Chromium 131 has what is above the rest's top at the foot of the column before)
    const flowTop = flowTopIn(block)
    const off = (rest ? flowTop({ left, top: at }) - flowTop(rest.getClientRects()[0]!) : at - from) / perPixel + cut.into
    if (Math.abs(off) > 0.01) pulled.style.marginTop = `${parseFloat(pulled.style.marginTop || '0') - off}px`
  }
  holdAgain()
  // Where little of the row fits, the browser ended the page before a row above it, over the page's top, and the next page began with that one again. (In columns those rows are not there: holdRowsAbove)
  const first = row && !block.closest('.paged-columns') ? (rest ?? block).getClientRects()[0] : undefined, begins = first && piecesOf(row!)[0]
  if (first && begins && (begins.left >= first.right || begins.right <= first.left)) for (let i = cut.row - 1; i >= 0 && rows[i]!.isConnected; i--) rows[i]!.classList.add(STAYS)
}

const GOES_ON_INSIDE = 'paged-goes-on-inside', ENDED_ABOVE = 'paged-ended-above'
function release(held: Iterable<Element>): void {
  for (const one of held) { one.classList.remove(GOES_ON_INSIDE, ENDED_ABOVE); if (one.className === '') one.removeAttribute('class') }
}

/**
 * What the page before cut though its lines keep together (higher than the room it had) goes on where that page ended: held whole, a column's end would send it on from its first line, and the table's rest with it. So
 * nothing in the cells the page goes on with, those of `row` and those over it, is held while the row is put at its place; what begins on this page is again, by the function returned. What ended above the page keeps
 * with nothing on it (its last line, shown already, went on to the next column with the paragraph after it).
 */
function goOnInside(block: HTMLElement, row: HTMLTableRowElement | undefined, top: number): () => void {
  const held = row ? [...row.cells, ...spanningCells(row)].flatMap(cell => [...cell.querySelectorAll<HTMLElement>('[data-keep-next]')]) : []
  for (const one of held) one.classList.add(GOES_ON_INSIDE)
  return () => {
    const flowTop = flowTopIn(block), rest = block.querySelector(':scope > .paged-cut-rest')?.getClientRects()[0], from = rest ? flowTop(rest) : top
    // (one with nothing after it in its cell says that its row keeps with the next one, rowKeeps: that stands)
    const ended = held.filter(one => { if (!one.nextElementSibling) return false; const last = [...one.getClientRects()].at(-1); return !!last && flowTop({ left: last.left, top: last.bottom }) <= from + 0.5 })
    release(held.filter(one => { const first = one.getClientRects()[0]; return !first || flowTop(first) >= from - 0.5 }))
    for (const one of ended) if (one.classList.contains(GOES_ON_INSIDE)) one.classList.add(ENDED_ABOVE)
  }
}

/** Down the columns `block` stands in, one after the other, how far below the first one's top a place is (on the screen; out of columns its top as it is). */
function flowTopIn(block: HTMLElement): (place: { left: number; top: number }) => number {
  const wrapper = block.closest<HTMLElement>('.paged-columns'), page = wrapper?.getClientRects()[0], count = Number(wrapper?.style.columnCount)
  if (!page || !(count > 1)) return ({ top }) => top
  const isRtl = getComputedStyle(wrapper!).direction === 'rtl'
  // (the middle of a column's share of the width, its gap with it, is in it whatever border a row stands beside)
  return ({ left, top }) => { const across = Math.floor((left - page.left) / page.width * count + 0.1); return top + (isRtl ? count - 1 - across : across) * page.height }
}
