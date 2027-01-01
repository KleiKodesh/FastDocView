import { placeOffset, textBeforeStart, isTextOffset, TABLE_PART, type PageStart } from './pagedFlow'
import { holdColumns, SAME } from './pagedTableRows'
import type { TableShape } from './pagedOwnRows'

// The measurer is given a long table as a shorter one: its header rows and the rows near the pages looked for, with the columns of the whole table (NOTES.md, "Tables laid out page by page"). As in LibreOffice, whose
// layout has a table frame of its own on each page (tabfrm.cxx SwTabFrame::Split). Each rule about where a page ends is asked of that table as of any other; a page start goes in and comes out with what was left out taken off and put on.

const FOOTNOTE = 'data-note-kind="footnote"'

/** Where each row of a table stands in its html, those of a table in a cell not counted. */
interface RowPlaces { readonly html: string; readonly starts: readonly number[]; readonly end: number }

/** Null: something else than rows stands between two rows. */
function rowPlaces(html: string): RowPlaces | null {
  const starts: number[] = [], tag = /<(\/?)(table|tr)\b/gi
  let depth = 0, end = -1
  for (let found = tag.exec(html); found; found = tag.exec(html)) {
    const isEnd = found[1] === '/', isTable = found[2]!.length === 5
    if (isTable) depth += isEnd ? -1 : 1
    else if (depth === 1 && !isEnd) { if (end >= 0 && html.slice(end, found.index).trim() !== '') return null; starts.push(found.index) }
    else if (depth === 1) end = html.indexOf('>', found.index) + 1
  }
  return starts.length > 0 && end > 0 ? { html, starts, end } : null
}

const notesIn = (html: string) => { let count = 0; for (let at = html.indexOf(FOOTNOTE); at >= 0; at = html.indexOf(FOOTNOTE, at + 1)) count++; return count }

/** Some rows of a long table: its first `headers`, and [from, end). What stands between is `rows` rows, `text` characters, `height` px and `notes` footnotes. */
export class TableSlice {
  html = ''
  height = 0
  readonly text: number
  readonly rows: number
  notes = 0
  private headerNotes = 0

  constructor(readonly index: number, readonly shape: TableShape, readonly from: number, readonly end: number) {
    const { headers, texts, tops } = shape
    this.rows = from - headers
    this.text = texts[from]! - texts[headers]!
    this.height = tops[from]! - tops[headers]!
  }

  /** `tops`: of the slice's own rows, laid out. False: a row is higher or lower than in the whole table. (The first row's line over it and the last one's under it may be another.) */
  takeTops(tops: readonly number[]): boolean {
    const known = Math.min(this.from + 1, this.end - 1), whole = this.shape.tops
    if (this.rows > 0) this.height = whole[known]! - tops[this.placeOf(known)]!
    for (let row = known; row < this.end - 1; row++) if (Math.abs(whole[row + 1]! - whole[row]! - tops[this.placeOf(row + 1)]! + tops[this.placeOf(row)]!) > SAME) return false
    return true
  }

  get isWhole(): boolean { return this.rows === 0 && this.isToEnd }
  get isToEnd(): boolean { return this.end === this.shape.joints.length - 1 }

  /** The table's html with these rows; `sides`: what its own table then needs, more, for its cells to stand between the sides they have in the whole one (keepSides in pagedOwnRows.ts). */
  make(places: RowPlaces, document: Document, sides?: SliceSides): void {
    const { html, starts } = places, { headers } = this.shape, at = (row: number) => starts[row] ?? places.end
    this.html = head(places, this, document, sides) + html.slice(at(0), at(headers)) + html.slice(at(this.from), at(this.end)) + html.slice(places.end)
    if (this.rows > 0 && html.includes(FOOTNOTE)) { this.headerNotes = notesIn(html.slice(0, at(headers))); this.notes = notesIn(html.slice(at(headers), at(this.from))) }
  }

  /** How many px below its block's top row `row` begins in the slice, by the whole table. */
  topOf(row: number): number { return this.shape.tops[row]! - (row < this.shape.headers ? 0 : this.height) }
  /** The place of row `row` of the table among the slice's own. */
  placeOf(row: number): number { return row - (row < this.shape.headers ? 0 : this.rows) }

  into(start: PageStart): PageStart { return this.move(start, -1) }
  out(start: PageStart): PageStart { return this.move(start, 1) }
  noteOut(ordinal: number): number { return ordinal < this.headerNotes ? ordinal : ordinal + this.notes }

  private move(start: PageStart, by: 1 | -1): PageStart {
    if (start.block !== this.index || (start.offset === 0 && start.y0 === 0) || this.rows === 0) return start
    const isRow = start.repeatsHeader === true && start.y0 === 0, moved: PageStart = { ...start, y0: isRow ? 0 : start.y0 + by * this.height }, rows = by * this.rows
    moved.offset = movedOffset(start, by * this.text, moved.y0)
    if (start.cut) moved.cut = { ...start.cut, row: start.cut.row + rows }
    if (start.handsOnRow !== undefined) moved.handsOnRow = start.handsOnRow + rows
    return moved
  }

  /** How far below the block's top, in the whole table, the page of `start` begins. */
  depthOf(start: PageStart): number { return start.repeatsHeader && start.y0 === 0 ? this.shape.tops[rowAt(this.shape, start) ?? 0]! : start.y0 }
}

/** `start`'s offset with `text` characters more before it and its place at `y0`. */
function movedOffset(start: PageStart, text: number, y0: number): number {
  const before = textBeforeStart(start.offset)
  return isTextOffset(start.offset) && start.offset > 0 ? start.offset + text : placeOffset(before + text, y0)
}

/** The row a page begins with, whole, under header rows made again. Null: none has its first letter there. */
function rowAt({ headers, texts, joints }: TableShape, start: PageStart): number | null {
  if (start.handsOnRow !== undefined) return start.handsOnRow
  const text = textBeforeStart(start.offset), count = joints.length - 1
  let low = 0
  for (let high = count; low < high;) { const middle = (low + high) >> 1; if (texts[middle]! < text) low = middle + 1; else high = middle }
  // (rows without text share the place of the one after them)
  while (low < count - 1 && texts[low + 1] === text) low++
  low = Math.max(low, headers)
  return low < count && texts[low] === text && joints[low] ? low : null
}

/** The rows of `shape`'s table for the pages from `start` (null: before the table) to `reach` px further. Null: the page's row is not told. */
export function sliceFor(index: number, shape: TableShape, start: PageStart | null, reach: number): TableSlice | null {
  const { headers, tops, texts, joints } = shape, count = joints.length - 1, before = (row: number) => { while (row > 0 && !joints[row]) row--; return row }
  let from = 0, top = tops[0]!
  if (start?.repeatsHeader && start.y0 === 0) {
    const row = rowAt(shape, start)
    if (row === null) return null
    from = row
    top = tops[row]!
  } else if (start && start.y0 > 0) {
    top = start.y0
    if (start.cut) from = start.cut.row + 1
    else for (let high = count; from < high;) { const middle = (from + high) >> 1; if (tops[middle]! <= top) from = middle + 1; else high = middle }
    // (a row more above: the first one has the table's own border over it)
    from = before(Math.max(0, before(Math.max(0, from - 1)) - 1))
  } else if (start && start.offset > 0) return null
  from = Math.max(headers, before(from))
  // (with text above the page, where the table has any: an offset of 0 is the table's beginning, no letter's)
  const text = start ? textBeforeStart(start.offset) : 0
  while (texts[headers] === 0 && from > headers && text > 0 && texts[from]! >= text) from = Math.max(headers, before(from - 1))
  let end = Math.min(count, from + 1)
  while (end < count && (tops[end]! <= top + reach || !joints[end])) end++
  return new TableSlice(index, shape, from, end)
}

/** How much less room the cells' sides take in a slice than in the whole table, and the margins its table has, px. */
export interface SliceSides { left: number; right: number; marginLeft: number; marginRight: number }

/** The table's html up to its first row, its columns held. */
function head(places: RowPlaces, slice: TableSlice, document: Document, sides?: SliceSides): string {
  const holder = document.createElement('template'), { html, starts } = places, { shape } = slice
  holder.innerHTML = html.slice(0, starts[0]) + html.slice(places.end)
  const table = holder.content.querySelector('table')!
  holdColumns(table, shape.widths, shape.width)
  const { lastFree } = shape
  table.setAttribute(TABLE_PART, `${shape.joints.length - 1} ${lastFree >= shape.headers && lastFree < slice.from ? shape.headers - 1 : lastFree < 0 ? -1 : slice.placeOf(lastFree)} ${lastFree < 0 ? 1 : 0}`)
  if (sides) Object.assign(table.style, { width: `${shape.width - sides.left - sides.right}px`, marginLeft: `${sides.marginLeft + sides.left}px`, marginRight: `${sides.marginRight + sides.right}px` })
  return opening(holder)
}
/** What of `holder`'s table stands before its closing tags. */
const opening = (holder: HTMLTemplateElement): string => { const html = holder.innerHTML, end = html.search(/<\/t(body|head|foot)>\s*(<\/table>|<t(body|head|foot)\b)|<\/table>/i); return end < 0 ? html : html.slice(0, end) }

/** The rows' places of the table last asked for: it is asked for again for each of its pages. */
let lastPlaces: RowPlaces | null = null
export function placesOf(html: string, rows: number): RowPlaces | null {
  if (lastPlaces?.html !== html) lastPlaces = rowPlaces(html)
  return lastPlaces?.starts.length === rows ? lastPlaces : null
}

/** What is kept for a table that is always laid out whole: with a height of its own, spaces between its cells, or not so long. */
export const refusedShape = (key: string): TableShape => ({ key, widths: [], width: 0, tops: new Float64Array(1), joints: new Uint8Array(1), left: 0, right: 0, headers: 0, lastFree: 0, texts: new Float64Array(1), isRefused: true })
