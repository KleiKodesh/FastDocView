import type { PageGeometry } from './pagedGeometry'
import type { ColumnsHeight } from './pagedFloats'
import type { NoteCarry, PageStart } from './pagedFlow'

/**
 * A footnote shown on a page: the block holding its reference, which footnote of that block it is, and the part shown
 * (px from its top: from = 0 and no `to` for a whole note; a note cut by the page has `to`, its continuation `from`).
 */
export interface PagedPageNote {
  block: number
  ordinal: number
  from?: number
  to?: number
}

/** Pages a piece holds at most; two neighbouring slices that fit in one are put together. */
const PIECE = 16
const NO_NOTES: readonly PagedPageNote[] = Object.freeze([])
const NO_COLUMNS: readonly ColumnsHeight[] = Object.freeze([])

/** What few pages have. */
interface PageExtras {
  repeatsHeader?: true
  beginsAnew?: true
  /** The row it begins with, a piece of which the browser put on the page before. */
  handsOnRow?: number
  /** The footnotes going on from the page before. */
  carry?: NoteCarry[]
  /** Empty pages before the page. */
  blanksBefore?: number
  notes?: readonly PagedPageNote[]
  /** The text's height where it is not its geometry's body height. */
  bodyHeight?: number
  /** How far the box of the last line reaches below that (lastLineGapAt). */
  lastLineGap?: number
  /** The page ends before the line the next one starts at, wherever that stands (endsAtNextAt). */
  endsAtNext?: true
  /** The sections of columns with objects that end on it, and how high they are there (columnsAt). */
  columns?: readonly ColumnsHeight[]
}

/** Up to PIECE pages, as columns (no object per page; extras for the few that have any). Pages are only ever added after the last. */
class PagePiece {
  length = 0
  readonly blocks = new Int32Array(PIECE)
  readonly offsets = new Float64Array(PIECE)           // a place without text is a fraction (pagedFlow placeOffset)
  readonly y0s = new Float64Array(PIECE)
  readonly geometries: PageGeometry[] = []
  readonly extras: (PageExtras | undefined)[] = []

  add(block: number, offset: number, y0: number, geometry: PageGeometry, extras: PageExtras | undefined): void {
    const at = this.length++
    this.blocks[at] = block
    this.offsets[at] = offset
    this.y0s[at] = y0
    const before = this.geometries[at - 1]
    this.geometries.push(before && isSameGeometry(before, geometry) ? before : geometry)
    this.extras.push(extras)
    PagedPageList.written++
  }
}

/**
 * Pages [from, end) of a piece: never changed, so what is worked out from it (the strip's part: pagedStrip.ts) holds as long as the slice is there, whatever list
 * holds it. Its block numbers are as the piece was made: PlacedPages.shift says what an edit before them added.
 */
export class PageSlice {
  constructor(readonly piece: PagePiece, readonly from: number, readonly end: number) {}
  get length(): number { return this.end - this.from }
  blockAt(k: number): number { return this.piece.blocks[this.from + k]! }
  offsetAt(k: number): number { return this.piece.offsets[this.from + k]! }
  geometryAt(k: number): PageGeometry { return this.piece.geometries[this.from + k]! }
  blanksBeforeAt(k: number): number { return this.piece.extras[this.from + k]?.blanksBefore ?? 0 }
}

/** A slice in a list; `shift`: added to every block number in it. */
export interface PlacedPages { readonly slice: PageSlice; readonly shift: number }

/**
 * The measured pages of a run, in pieces of up to 16. An edit renumbers the blocks of the pages after it by one addition per piece (`pagesAfter`), and joining two runs
 * puts the pieces of the second after those of the first (`pushAll`): no page after the edit is read or written. LibreOffice keeps its page frames the same way and only
 * counts the number of each page after a new one up (pagechg.cxx SwPageFrame::Paste, Cut).
 */
export class PagedPageList {
  /** Pages written in all lists: what a test counts. */
  static written = 0

  private placed: PlacedPages[] = []
  /** How many pages there are before each slice; those of the first `counted` slices hold. */
  private before: number[] = []
  private counted = 0
  /** The last slice's piece when this list made it and nothing else holds it: pages are added to it. */
  private open: PagePiece | null = null
  private count = 0
  /** The slice `locate` found last. */
  private at = 0

  get length(): number { return this.count }

  /** The pages, a slice at a time. */
  slices(): readonly PlacedPages[] { return this.placed }

  blockAt(i: number): number { const k = this.locate(i), { slice, shift } = this.placed[this.at]!; return slice.blockAt(k) + shift }
  offsetAt(i: number): number { const k = this.locate(i); return this.placed[this.at]!.slice.offsetAt(k) }
  y0At(i: number): number { const k = this.locate(i), { slice } = this.placed[this.at]!; return slice.piece.y0s[slice.from + k]! }
  repeatsHeaderAt(i: number): boolean { return this.extrasAt(i)?.repeatsHeader === true }
  beginsAnewAt(i: number): boolean { return this.extrasAt(i)?.beginsAnew === true }
  carryAt(i: number): NoteCarry[] | undefined { return shifted(this.extrasAt(i)?.carry, this.placed[this.at]!.shift) }
  blanksBeforeAt(i: number): number { return this.extrasAt(i)?.blanksBefore ?? 0 }
  geometryAt(i: number): PageGeometry { const k = this.locate(i); return this.placed[this.at]!.slice.geometryAt(k) }
  /** The text's height on page i: the page body less its footnotes (CSS px). */
  /** How far the box of page i's last line reaches below its text height: the line's gap, over the notes' area (PagedLayout.withLastLineGap). */
  lastLineGapAt(i: number): number { return this.extrasAt(i)?.lastLineGap ?? 0 }
  /** Page i ends before the next page's first line though it has room for it: a floating object of that line does not fit (pagedFloats.ts). */
  endsAtNextAt(i: number): boolean { return this.extrasAt(i)?.endsAtNext === true }
  /** The sections of columns with an object beside their text that end on page i, by their last block, and their height as the measurer found it (pagedFloats.ts fitColumns); another such one on the page goes on past it. */
  columnsAt(i: number): readonly ColumnsHeight[] { return shifted(this.extrasAt(i)?.columns, this.placed[this.at]!.shift) ?? NO_COLUMNS }
  bodyHeightAt(i: number): number { return this.extrasAt(i)?.bodyHeight ?? this.geometryAt(i).bodyHeight }
  /** The footnotes at page i's foot, in reference order. */
  notesAt(i: number): readonly PagedPageNote[] { return shifted(this.extrasAt(i)?.notes, this.placed[this.at]!.shift) ?? NO_NOTES }

  /** Page i's start as a fresh object (only the optional fields the page has). */
  startAt(i: number): PageStart {
    const start: PageStart = { block: this.blockAt(i), offset: this.offsetAt(i), y0: this.y0At(i) }
    if (this.repeatsHeaderAt(i)) start.repeatsHeader = true
    if (this.beginsAnewAt(i)) start.beginsAnew = true
    const row = this.extrasAt(i)?.handsOnRow
    if (row !== undefined) start.handsOnRow = row
    const carry = this.carryAt(i)
    if (carry) start.carry = carry
    const blanks = this.blanksBeforeAt(i)
    if (blanks) start.blanksBefore = blanks
    return start
  }

  /** Page i's start compared with `start` (block, then offset), without making an object. */
  compareStartAt(i: number, start: PageStart): number {
    const block = this.blockAt(i)
    return block !== start.block ? block - start.block : this.offsetAt(i) - start.offset
  }

  push(start: PageStart, geometry: PageGeometry, bodyHeight: number, notes: readonly PagedPageNote[], lastLineGap = 0, endsAtNext = false, columns: readonly ColumnsHeight[] = NO_COLUMNS): void {
    if (!this.open || this.open.length === PIECE) this.openPiece()
    this.open!.add(start.block, start.offset, start.y0, geometry, extrasOf(start, bodyHeight === geometry.bodyHeight ? undefined : bodyHeight, notes, lastLineGap, endsAtNext, columns))
    this.replaceLast({ slice: new PageSlice(this.open!, 0, this.open!.length), shift: 0 })
    this.count++
  }

  /** Adds every page of `other` after the last one: its slices, not its pages. */
  pushAll(other: PagedPageList): void {
    this.append(other.placed)
    other.open = null                                                            // its pages are in this list too
  }

  /** Drops the first page (the pages after it move down one index). */
  dropFirst(): void {
    if (this.count === 0) return
    const { slice, shift } = this.placed[0]!
    if (slice.length === 1) {
      this.placed.shift()
      if (this.placed.length === 0) this.open = null
    } else {
      this.placed[0] = { slice: new PageSlice(slice.piece, slice.from + 1, slice.end), shift }
      if (this.placed.length === 1) this.open = null
    }
    this.count--
    this.counted = this.at = 0
  }

  /** Keeps the first `length` pages only (an edit re-measures the rest). */
  truncate(length: number): void {
    if (length >= this.count) return
    this.open = null
    if (length <= 0) { this.placed = []; this.count = this.counted = this.at = 0; return }
    const k = this.locate(length), { slice, shift } = this.placed[this.at]!
    this.placed.length = k > 0 ? this.at + 1 : this.at
    if (k > 0) this.placed[this.at] = { slice: new PageSlice(slice.piece, slice.from, slice.from + k), shift }
    this.count = length
    this.counted = Math.min(this.counted, this.placed.length)
    this.at = 0
  }

  /** The pages from page `i` on as a new list: their slices, not their pages. */
  pagesFrom(i: number): PagedPageList {
    const after = new PagedPageList()
    if (i < this.count) after.append(this.slicesFrom(i, 0))
    this.open = null                                                             // its pages are in the new list too
    return after
  }

  private slicesFrom(i: number, delta: number): PlacedPages[] {
    const k = this.locate(i), rest = this.placed.slice(this.at).map(({ slice, shift }) => ({ slice, shift: shift + delta }))
    if (k > 0) { const { slice, shift } = rest[0]!; rest[0] = { slice: new PageSlice(slice.piece, slice.from + k, slice.end), shift } }
    return rest
  }

  /**
   * The pages starting after the block after `last` as a new list, the blocks after it renumbered by `delta` - an edit replaced blocks [first, last]. Not a page
   * that starts in the block right after them: its space before goes by the paragraph before it (pagedFlow.ts buildFlow). Not a page on which a
   * footnote of the edited blocks goes on: the note, its length or its reference may be gone, so the page is laid out again.
   */
  pagesAfter(first: number, last: number, delta: number): PagedPageList {
    const after = new PagedPageList()
    // the first page that starts after the block after it (the starts are in order)
    let low = 0, high = this.count
    while (low < high) {
      const middle = (low + high) >> 1
      if (this.blockAt(middle) <= last + 1) low = middle + 1
      else high = middle
    }
    // pages a footnote from before the edit's end goes on over: only what is after the edit moves in them. No page after them has one, a note going on from page to page
    let i = low
    const move = (note: { block: number }) => note.block > last ? note.block + delta : note.block
    for (; i < this.count && [...(this.carryAt(i) ?? []), ...this.notesAt(i)].some(({ block }) => block <= last); i++) {
      if (this.carriesFrom(i, first, last)) continue
      const start = this.startAt(i)
      start.block += delta
      if (start.carry) start.carry = start.carry.map(carry => ({ ...carry, block: move(carry) }))
      after.push(start, this.geometryAt(i), this.bodyHeightAt(i), this.notesAt(i).map(note => ({ ...note, block: move(note) })), this.lastLineGapAt(i), this.endsAtNextAt(i), this.columnsAt(i).map(one => ({ ...one, block: move(one) })))
    }
    if (i < this.count) after.append(this.slicesFrom(i, delta))
    this.open = null                                                             // its pages are in the new list too
    return after
  }

  /** A footnote of blocks [first, last] goes on on page i. */
  carriesFrom(i: number, first: number, last: number): boolean {
    return this.carryAt(i)?.some(({ block }) => block >= first && block <= last) === true
  }

  /** Gives page i `blanks` empty pages before it. */
  setBlanksBefore(i: number, blanks: number): void {
    if (this.blanksBeforeAt(i) === blanks) return
    const k = this.locate(i), piece = new PagePiece()
    copyPages(this.placed[this.at]!, piece)
    piece.extras[k] = { ...piece.extras[k], blanksBefore: blanks || undefined }
    this.placed[this.at] = { slice: new PageSlice(piece, 0, piece.length), shift: 0 }
    if (this.at === this.placed.length - 1) this.open = piece
  }

  /** Finds the slice of page i (`at`); returns the page's index in it. */
  private locate(i: number): number {
    if (i < 0 || i >= this.count) throw new Error(`paged page list: no page ${i} of ${this.count}`)
    if (i < this.placed[0]!.slice.length) { this.at = 0; return i }
    for (; this.counted < this.placed.length; this.counted++)
      this.before[this.counted] = this.counted === 0 ? 0 : this.before[this.counted - 1]! + this.placed[this.counted - 1]!.slice.length
    const { before } = this
    if (before[this.at]! <= i && i < before[this.at]! + this.placed[this.at]!.slice.length) return i - before[this.at]!
    let low = 0, high = this.placed.length - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if (before[middle]! <= i) low = middle
      else high = middle - 1
    }
    this.at = low
    return i - before[low]!
  }

  private extrasAt(i: number): PageExtras | undefined {
    const k = this.locate(i), { slice } = this.placed[this.at]!
    return slice.piece.extras[slice.from + k]
  }

  private replaceLast(placed: PlacedPages): void {
    this.placed[this.placed.length - 1] = placed
    this.counted = Math.min(this.counted, this.placed.length)
  }

  /** A piece of this list's own to add pages to: a new one, with the last slice's pages when they leave room. */
  private openPiece(): void {
    const last = this.placed[this.placed.length - 1]
    this.open = new PagePiece()
    if (last && last.slice.length < PIECE) copyPages(last, this.open)
    else this.placed.push({ slice: new PageSlice(this.open, 0, 0), shift: 0 })
  }

  /** Adds slices after the last one; two neighbours that fit in one piece become one, so that many edits leave no more slices than the pages need. */
  private append(slices: readonly PlacedPages[]): void {
    for (const placed of slices) {
      const last = this.placed[this.placed.length - 1]
      this.count += placed.slice.length
      if (!last || last.slice.length + placed.slice.length > PIECE) { this.placed.push(placed); continue }
      const piece = new PagePiece()
      copyPages(last, piece)
      copyPages(placed, piece)
      this.replaceLast({ slice: new PageSlice(piece, 0, piece.length), shift: 0 })
    }
    this.open = null
  }
}

/** Adds the pages of a slice to `piece`, by their numbers now. */
function copyPages({ slice, shift }: PlacedPages, piece: PagePiece): void {
  const { blocks, offsets, y0s, geometries, extras } = slice.piece
  for (let k = slice.from; k < slice.end; k++) {
    const own = extras[k]
    piece.add(blocks[k]! + shift, offsets[k]!, y0s[k]!, geometries[k]!, own && shift !== 0 && (own.carry || own.notes || own.columns) ? { ...own, carry: shifted(own.carry, shift), notes: shifted(own.notes, shift), columns: shifted(own.columns, shift) } : own)
  }
}

function shifted<T extends { block: number }, L extends readonly T[]>(notes: L | undefined, shift: number): L | undefined {
  return notes && shift !== 0 ? notes.map(note => ({ ...note, block: note.block + shift })) as unknown as L : notes
}

function extrasOf(start: PageStart, bodyHeight: number | undefined, notes: readonly PagedPageNote[], lastLineGap: number, endsAtNext: boolean, columns: readonly ColumnsHeight[]): PageExtras | undefined {
  if (lastLineGap <= 0 && !endsAtNext && !start.repeatsHeader && !start.beginsAnew && start.handsOnRow === undefined && !start.carry?.length && !start.blanksBefore && bodyHeight === undefined && notes.length === 0 && columns.length === 0) return undefined
  const extras: PageExtras = {}
  if (start.repeatsHeader) extras.repeatsHeader = true
  if (start.beginsAnew) extras.beginsAnew = true
  if (start.handsOnRow !== undefined) extras.handsOnRow = start.handsOnRow
  if (start.carry?.length) extras.carry = start.carry
  if (start.blanksBefore) extras.blanksBefore = start.blanksBefore
  if (bodyHeight !== undefined) extras.bodyHeight = bodyHeight
  if (lastLineGap > 0) extras.lastLineGap = lastLineGap
  if (endsAtNext) extras.endsAtNext = true
  if (notes.length > 0) extras.notes = notes
  if (columns.length > 0) extras.columns = columns
  return extras
}

const isSameGeometry = (a: PageGeometry, b: PageGeometry) => a === b || (a.key === b.key && a.pageWidth === b.pageWidth && a.pageHeight === b.pageHeight
  && a.bodyLeft === b.bodyLeft && a.bodyTop === b.bodyTop && a.bodyWidth === b.bodyWidth && a.bodyHeight === b.bodyHeight)
