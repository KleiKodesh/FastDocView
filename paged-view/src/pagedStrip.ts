import { compareStarts, type PageStart } from './pagedFlow'
import type { PagedGap, PagedRegion, PagedRun } from './pagedLayout'

/** What a strip entry is: a measured page, a gap of estimated pages, or a blank page. */
export const STRIP_PAGE = 0, STRIP_GAP = 1, STRIP_BLANK = 2
/** No value (a page index of a gap, a blank index of a parity blank). */
export const STRIP_NONE = -1

const INITIAL_CAPACITY = 64

/**
 * Where an edit's pages have not met the pages after them: the blocks [from, to) are on no page yet, and count as `pages` estimated
 * pages (0 when they are less than half a page) in the ordinals and numbers after them. No entry and no row stands for them.
 */
export interface PagedSeam {
  /** The strip entry after it: the first page of the next run. */
  entry: number
  from: PageStart
  to: PageStart
  pages: number
  /** The printed number the first page of it would have. */
  number: number
}

/**
 * The page strip of a paged view as columns of typed arrays (no object per entry), one entry per measured page, blank
 * page or gap of estimated pages, in document order. 25 bytes an entry:
 * - kind (Uint8): page, gap or blank.
 * - y (Float64): the entry's position along the scrolling axis (zoom 1); pages of one row share it.
 * - ordinal (Int32): pages above the entry, those of the blocks on no page yet above it estimated (`seams`, the gap).
 * - number (Int32): the printed page number (a gap's first), section restarts applied.
 * - region (Int32): the entry's run or gap, an index into `regions` (the layout's regions when the strip was built).
 * - pageIndex (Int32): the page in its run (a blank: the page it stands before; a gap: STRIP_NONE).
 * Everything else is derived by the view from these and the layout (start, section, height, x, a blank's paper). Few
 * entries need more: which of the empty pages before a page a blank is sits in a side table; the first run's entries are exact,
 * and the one after them. Multi-page rows keep where each row starts (4 bytes a row). The buffers are kept between
 * rebuilds and grow by doubling; `length` entries are valid.
 */
export class PagedStrip {
  length = 0
  regions: PagedRegion[] = []
  kinds = new Uint8Array(INITIAL_CAPACITY)
  y = new Float64Array(INITIAL_CAPACITY)
  ordinal = new Int32Array(INITIAL_CAPACITY)
  number = new Int32Array(INITIAL_CAPACITY)
  region = new Int32Array(INITIAL_CAPACITY)
  pageIndex = new Int32Array(INITIAL_CAPACITY)
  /** The gap entry (-1: none): the pages not laid out yet, after all that are. */
  firstGap = -1
  /** Where each row of a multi-page arrangement starts (rowCount valid); empty for one page a row. */
  rowStarts = new Int32Array(INITIAL_CAPACITY)
  rowCount = 0
  /** Where runs have not met (none but after an edit), in order. */
  readonly seams: PagedSeam[] = []
  private readonly blankIndexes = new Map<number, number>()

  /** Empties the strip for a rebuild over `regions` (their references are kept, the buffers reused). */
  reset(regions: readonly PagedRegion[]): void {
    this.length = 0
    this.rowCount = 0
    this.firstGap = -1
    this.seams.length = 0
    this.blankIndexes.clear()
    this.regions.length = 0
    for (const region of regions) this.regions.push(region)
  }

  /** Adds an entry; returns its index. `blankIndex`: which of the empty pages before a page (STRIP_NONE otherwise). */
  add(kind: number, y: number, ordinal: number, number: number, region: number, pageIndex: number, blankIndex: number): number {
    if (this.length === this.kinds.length) this.grow()
    const i = this.length++
    this.kinds[i] = kind
    this.y[i] = y
    this.ordinal[i] = ordinal
    this.number[i] = number
    this.region[i] = region
    this.pageIndex[i] = pageIndex
    if (blankIndex !== STRIP_NONE) this.blankIndexes.set(i, blankIndex)
    if (kind === STRIP_GAP && this.firstGap < 0) this.firstGap = i
    return i
  }

  addRowStart(entry: number): void {
    if (this.rowCount === this.rowStarts.length) { const grown = new Int32Array(this.rowStarts.length * 2); grown.set(this.rowStarts); this.rowStarts = grown }
    this.rowStarts[this.rowCount++] = entry
  }

  /** The row holding entry `entry` (the last row starting at or before it). */
  rowOf(entry: number): number {
    let low = 0, high = this.rowCount - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      if (this.rowStarts[middle]! <= entry) { found = middle; low = middle + 1 } else high = middle - 1
    }
    return found
  }

  /** The entry after row `row`'s last. */
  rowEnd(row: number): number { return row + 1 < this.rowCount ? this.rowStarts[row + 1]! : this.length }

  isPage(i: number): boolean { return this.kinds[i] === STRIP_PAGE }
  isGap(i: number): boolean { return this.kinds[i] === STRIP_GAP }
  isBlank(i: number): boolean { return this.kinds[i] === STRIP_BLANK }
  /** True when every page above the entry is laid out, with nothing between them: a page after an edit's is not, until they have met. */
  isExact(i: number): boolean { return this.region[i] === 0 || (i === this.firstGap && this.region[i] === 1) }
  /** The first page of a run after another run: the blocks between the two are on no page yet. */
  isSeam(i: number): boolean { return this.seams.some(seam => seam.entry === i) }
  /** The entries [0, exactEnd) are laid out with nothing missing before them: the pages from the first on, to the first seam or the gap. */
  get exactEnd(): number { return this.seams.length > 0 ? this.seams[0]!.entry : this.laidOutEnd }
  /** The entries [0, laidOutEnd) are laid out: all but the gap, which is the last. */
  get laidOutEnd(): number { return this.firstGap < 0 ? this.length : this.firstGap }
  /** The place between two runs that holds `start` (on no page yet), if any. */
  seamAt(start: PageStart): PagedSeam | undefined { return this.seams.find(({ from, to }) => compareStarts(from, start) <= 0 && compareStarts(start, to) < 0) }
  /** Which of the empty pages before a page a blank entry is; STRIP_NONE for the parity blank and other entries. */
  blankIndex(i: number): number { return this.blankIndexes.get(i) ?? STRIP_NONE }
  /** The run of a page or blank entry (a blank's: the run of the page it stands before). */
  runOf(i: number): PagedRun | undefined { const region = this.regions[this.region[i]!]; return this.kinds[i] !== STRIP_GAP && region?.kind === 'run' ? region.run : undefined }
  /** The run of a page entry (blank pages and gaps have none). */
  run(i: number): PagedRun | undefined { return this.kinds[i] === STRIP_PAGE ? this.runOf(i) : undefined }
  /** The gap of a gap entry. */
  gap(i: number): PagedGap | undefined { const region = this.regions[this.region[i]!]; return this.kinds[i] === STRIP_GAP && region?.kind === 'gap' ? region.gap : undefined }

  private grow(): void {
    const capacity = this.kinds.length * 2
    const grown = <T extends Uint8Array | Int32Array | Float64Array>(column: T, make: (size: number) => T): T => { const next = make(capacity); next.set(column); return next }
    const ints = (size: number) => new Int32Array(size)
    this.kinds = grown(this.kinds, size => new Uint8Array(size))
    this.y = grown(this.y, size => new Float64Array(size))
    this.ordinal = grown(this.ordinal, ints)
    this.number = grown(this.number, ints)
    this.region = grown(this.region, ints)
    this.pageIndex = grown(this.pageIndex, ints)
  }
}
