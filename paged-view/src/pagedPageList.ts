import type { PageGeometry } from './pagedGeometry'
import type { CutCell, NoteCarry, PageStart } from './pagedFlow'
import { sameColumns, type TableColumns } from './tableWindow'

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

const REPEATS_HEADER = 1, ENDS_PAGE_BEFORE = 2, BREAKS_ANYWHERE = 4
const INITIAL_CAPACITY = 16
const NO_NOTES: readonly PagedPageNote[] = Object.freeze([])

/**
 * The measured pages of a run, held as columns of typed arrays (no object per page): block (Int32), offset (Float64:
 * a place without text is a fraction, pagedFlow placeOffset), y0 (Float64), geometry (Uint16 into a small table of
 * distinct geometries) and flags (Uint8) - 23 bytes a page. What few pages have sits in side tables by page: continued
 * footnotes, the cells of a cut row, a table's columns, empty pages before, the page's notes, and a text height that differs from its geometry's body height.
 * Logical index i is physical index first + i: dropping leading pages moves `first`, nothing is copied.
 */
export class PagedPageList {
  private blocks = new Int32Array(INITIAL_CAPACITY)
  private offsets = new Float64Array(INITIAL_CAPACITY)
  private y0s = new Float64Array(INITIAL_CAPACITY)
  private geometryIndexes = new Uint16Array(INITIAL_CAPACITY)
  private flags = new Uint8Array(INITIAL_CAPACITY)
  private first = 0
  private end = 0
  private readonly geometries: PageGeometry[] = []
  private carries = new Map<number, NoteCarry[]>()
  private cells = new Map<number, CutCell[]>()
  private columns = new Map<number, TableColumns>()
  private blanksBefore = new Map<number, number>()
  private notes = new Map<number, PagedPageNote[]>()
  private ownBodyHeights = new Map<number, number>()
  private lastLineGaps = new Map<number, number>()

  get length(): number { return this.end - this.first }

  blockAt(i: number): number { return this.blocks[this.first + i]! }
  offsetAt(i: number): number { return this.offsets[this.first + i]! }
  y0At(i: number): number { return this.y0s[this.first + i]! }
  repeatsHeaderAt(i: number): boolean { return (this.flags[this.first + i]! & REPEATS_HEADER) !== 0 }
  endsPageBeforeAt(i: number): boolean { return (this.flags[this.first + i]! & ENDS_PAGE_BEFORE) !== 0 }
  breaksAnywhereAt(i: number): boolean { return (this.flags[this.first + i]! & BREAKS_ANYWHERE) !== 0 }
  carryAt(i: number): NoteCarry[] | undefined { return this.carries.get(this.first + i) }
  cellsAt(i: number): CutCell[] | undefined { return this.cells.get(this.first + i) }
  blanksBeforeAt(i: number): number { return this.blanksBefore.get(this.first + i) ?? 0 }
  geometryAt(i: number): PageGeometry { return this.geometries[this.geometryIndexes[this.first + i]!]! }
  /** The text's height on page i: the page body less its footnotes (CSS px). */
  bodyHeightAt(i: number): number { return this.ownBodyHeights.get(this.first + i) ?? this.geometryAt(i).bodyHeight }
  /** How far the box of page i's last line reaches below its text height: the line's gap, over the notes' area (PagedLayout.withLastLineGap). */
  lastLineGapAt(i: number): number { return this.lastLineGaps.get(this.first + i) ?? 0 }
  /** The footnotes at page i's foot, in reference order. */
  notesAt(i: number): readonly PagedPageNote[] { return this.notes.get(this.first + i) ?? NO_NOTES }

  /** Page i's start as a fresh object (only the optional fields the page has). */
  startAt(i: number): PageStart {
    const start: PageStart = { block: this.blockAt(i), offset: this.offsetAt(i), y0: this.y0At(i) }
    if (this.repeatsHeaderAt(i)) start.repeatsHeader = true
    if (this.endsPageBeforeAt(i)) start.endsPageBefore = true
    if (this.breaksAnywhereAt(i)) start.breaksAnywhere = true
    const carry = this.carryAt(i)
    if (carry) start.carry = carry
    const cells = this.cellsAt(i)
    if (cells) start.cells = cells
    const columns = this.columns.get(this.first + i)
    if (columns) start.columns = columns
    const blanks = this.blanksBefore.get(this.first + i)
    if (blanks) start.blanksBefore = blanks
    return start
  }

  /** Page i's start compared with `start` (block, then offset), without making an object. */
  compareStartAt(i: number, start: PageStart): number {
    const block = this.blockAt(i)
    return block !== start.block ? block - start.block : this.offsetAt(i) - start.offset
  }

  push(start: PageStart, geometry: PageGeometry, bodyHeight: number, notes: readonly PagedPageNote[], lastLineGap = 0): void {
    if (this.end === this.blocks.length) this.grow()
    const physical = this.end++
    this.writeStart(physical, start)
    const geometryIndex = this.geometryIndex(geometry)
    this.geometryIndexes[physical] = geometryIndex
    if (bodyHeight !== this.geometries[geometryIndex]!.bodyHeight) this.ownBodyHeights.set(physical, bodyHeight)
    if (notes.length > 0) this.notes.set(physical, notes as PagedPageNote[])
    if (lastLineGap > 0) this.lastLineGaps.set(physical, lastLineGap)
  }

  /** Gives page i another paper (its start and notes stay; its text height becomes the new body's). */
  replaceGeometry(i: number, geometry: PageGeometry): void {
    const physical = this.first + i
    this.geometryIndexes[physical] = this.geometryIndex(geometry)
    this.ownBodyHeights.delete(physical)
    this.lastLineGaps.delete(physical)
  }

  /** Adds every page of `other` after the last one. */
  pushAll(other: PagedPageList): void {
    for (let i = 0; i < other.length; i++) other.copyPageTo(i, this)
  }

  /** Drops the first page (the pages after it move down one index). */
  dropFirst(): void {
    if (this.end <= this.first) return
    const physical = this.first++
    this.carries.delete(physical)
    this.cells.delete(physical)
    this.columns.delete(physical)
    this.blanksBefore.delete(physical)
    this.notes.delete(physical)
    this.ownBodyHeights.delete(physical)
    this.lastLineGaps.delete(physical)
  }

  /** Keeps the first `length` pages only (an edit re-measures the rest). */
  truncate(length: number): void {
    if (length >= this.length) return
    const end = this.first + Math.max(0, length)
    for (let physical = end; physical < this.end; physical++) {
      this.carries.delete(physical)
      this.cells.delete(physical)
      this.columns.delete(physical)
      this.blanksBefore.delete(physical)
      this.notes.delete(physical)
      this.ownBodyHeights.delete(physical)
      this.lastLineGaps.delete(physical)
    }
    this.end = end
  }

  /**
   * The pages starting after block `last` as a new list, every block number in them (starts, notes, carried notes) taken
   * through `move` - an edit replaced blocks up to `last` and renumbered the blocks after them.
   */
  pagesAfter(last: number, move: (block: number) => number): PagedPageList {
    const moved = new PagedPageList()
    for (let i = 0; i < this.length; i++) {
      if (this.blockAt(i) <= last) continue
      const start = this.startAt(i)
      start.block = move(start.block)
      if (start.carry) start.carry = start.carry.map(carry => ({ ...carry, block: move(carry.block) }))
      const notes = this.notesAt(i).map(note => ({ ...note, block: move(note.block) }))
      moved.push(start, this.geometryAt(i), this.bodyHeightAt(i), notes, this.lastLineGapAt(i))
    }
    return moved
  }

  /** Gives page i another start (its geometry, text height and notes stay). */
  replaceStart(i: number, start: PageStart): void {
    const physical = this.first + i
    this.carries.delete(physical)
    this.cells.delete(physical)
    this.columns.delete(physical)
    this.blanksBefore.delete(physical)
    this.writeStart(physical, start)
  }

  private copyPageTo(i: number, target: PagedPageList): void {
    const physical = this.first + i
    target.push(this.startAt(i), this.geometryAt(i), this.bodyHeightAt(i), this.notes.get(physical) ?? NO_NOTES, this.lastLineGapAt(i))
  }

  private writeStart(physical: number, start: PageStart): void {
    this.blocks[physical] = start.block
    this.offsets[physical] = start.offset
    this.y0s[physical] = start.y0
    this.flags[physical] = (start.repeatsHeader ? REPEATS_HEADER : 0) | (start.endsPageBefore ? ENDS_PAGE_BEFORE : 0) | (start.breaksAnywhere ? BREAKS_ANYWHERE : 0)
    if (start.carry?.length) this.carries.set(physical, start.carry)
    if (start.cells?.length) this.cells.set(physical, start.cells)
    if (start.columns) { const before = this.columns.get(physical - 1); this.columns.set(physical, sameColumns(before, start.columns) ? before! : start.columns) }
    if (start.blanksBefore) this.blanksBefore.set(physical, start.blanksBefore)
  }

  /** The table entry of a geometry equal to `geometry` (same key and sizes), added when new. */
  private geometryIndex(geometry: PageGeometry): number {
    for (let k = 0; k < this.geometries.length; k++) {
      const known = this.geometries[k]!
      if (known === geometry || (known.key === geometry.key && known.pageWidth === geometry.pageWidth && known.pageHeight === geometry.pageHeight
          && known.bodyLeft === geometry.bodyLeft && known.bodyTop === geometry.bodyTop && known.bodyWidth === geometry.bodyWidth
          && known.bodyHeight === geometry.bodyHeight)) return k
    }
    if (this.geometries.length > 0xffff) throw new Error('paged page list: more distinct page geometries than a Uint16 holds')
    this.geometries.push(geometry)
    return this.geometries.length - 1
  }

  /** Doubles the room (or reuses the room dropped pages left), moving the live pages to the front. */
  private grow(): void {
    const length = this.length
    const capacity = Math.max(INITIAL_CAPACITY, length * 2)
    const shift = this.first
    const move = <T extends Int32Array | Float64Array | Uint16Array | Uint8Array>(column: T, make: (size: number) => T): T => {
      const moved = make(capacity)
      moved.set(column.subarray(shift, this.end))
      return moved
    }
    this.blocks = move(this.blocks, size => new Int32Array(size))
    this.offsets = move(this.offsets, size => new Float64Array(size))
    this.y0s = move(this.y0s, size => new Float64Array(size))
    this.geometryIndexes = move(this.geometryIndexes, size => new Uint16Array(size))
    this.flags = move(this.flags, size => new Uint8Array(size))
    if (shift > 0) {
      const rekey = <T>(table: Map<number, T>) => { const moved = new Map<number, T>(); for (const [key, value] of table) moved.set(key - shift, value); return moved }
      this.carries = rekey(this.carries)
      this.cells = rekey(this.cells)
      this.columns = rekey(this.columns)
      this.blanksBefore = rekey(this.blanksBefore)
      this.notes = rekey(this.notes)
      this.ownBodyHeights = rekey(this.ownBodyHeights)
      this.lastLineGaps = rekey(this.lastLineGaps)
    }
    this.first = 0
    this.end = length
  }
}
