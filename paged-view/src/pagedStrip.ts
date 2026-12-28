import { compareStarts, type PageStart } from './pagedFlow'
import { sectionIndexAt, startsNewPage, type PageGeometry } from './pagedGeometry'
import type { PagedSection } from './pagedDocumentSource'
import type { PagedGap, PagedLayout, PagedRegion, PagedRun } from './pagedLayout'
import type { PageSlice } from './pagedPageList'
import { needsBlankForSide } from './pagedNumbers'

/** What a strip entry is: a measured page, a gap of estimated pages, or a blank page. */
export const STRIP_PAGE = 0, STRIP_GAP = 1, STRIP_BLANK = 2
/** No value (a page index of a gap, a blank index of a parity blank). */
export const STRIP_NONE = -1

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

/** How the entries are listed: `perRow` pages side by side, or one row scrolled sideways (`perRow` 1). */
export interface PagedArrangement {
  isSideways: boolean
  perRow: number
  /** The first page alone in its row, as a book opened at its first page. */
  isFirstLone: boolean
}

/** What a section that starts in a part's pages gave it (StripPart): the part holds as long as these are the same, wherever its blocks are now. `first`: in the slice's own numbers. */
interface PartSection { first: number; pageNumberStart: number; start: PagedSection['start']; width: number; height: number; headers: string }

/**
 * The strip entries of one slice of pages, by themselves: what they are and how large, whatever is before them. Made once for a slice (16 pages at most) and kept with it,
 * so a strip built again after an edit makes the parts of the pages the edit changed, and only puts the others in their places (PagedStrip.build).
 */
class StripPart {
  length = 0
  readonly kinds: number[] = []
  /** The page in the slice (a blank: the page it stands before). */
  readonly pages: number[] = []
  readonly blankIndexes: number[] = []
  readonly heights: number[] = []
  readonly widths: number[] = []
  /** Where each entry starts down one column, and along one row; the part's own extent last (the gap after each entry counted). */
  readonly tops: number[] = [0]
  readonly lefts: number[] = [0]
  /** The printed numbers: from the number before the part on, but those from entry `restart` on (a section numbers its pages anew) as they are. */
  readonly numbers: number[] = []
  restart = Number.MAX_SAFE_INTEGER
  /** An odd / even section start counted on this parity of the number before the part (its blank page, or none); null: none did. */
  parity: number | null = null
  /** The size all entries have; NaN: they differ. */
  height = Number.NaN
  width = Number.NaN
  tallest = 0
  widest = 0
  seen: PartSection[] = []
  /** The first page laid out for another body than its header and footer leave it (PagedStripBuilder.firstWrongBody), for an odd and an even number before the part, as found at `wrongAt`; -1: none. */
  readonly wrong: number[] = []
  wrongAt = -1
  /** Several pages a row: the rows that start in the part, by how many of its entries end the row before and how many make a row. */
  private readonly rowsOf = new Map<number, { tops: number[]; widest: number }>()

  constructor(private readonly gap: number) {}

  add(kind: number, page: number, blankIndex: number, geometry: { pageHeight: number; pageWidth: number }, number: number): void {
    const { pageHeight, pageWidth } = geometry
    const at = this.length++
    this.kinds.push(kind)
    this.pages.push(page)
    this.blankIndexes.push(blankIndex)
    this.heights.push(pageHeight)
    this.widths.push(pageWidth)
    this.tops.push(this.tops[at]! + pageHeight + this.gap)
    this.lefts.push(this.lefts[at]! + pageWidth + this.gap)
    this.numbers.push(number)
    this.height = at === 0 || this.height === pageHeight ? pageHeight : Number.NaN
    this.width = at === 0 || this.width === pageWidth ? pageWidth : Number.NaN
    this.tallest = Math.max(this.tallest, pageHeight)
    this.widest = Math.max(this.widest, pageWidth)
  }

  /** The whole rows of `perRow` entries from entry `head` on: where each starts (the last: where they end), and the widest. */
  rows(head: number, perRow: number): { tops: number[]; widest: number } {
    const key = head * 1024 + perRow
    let rows = this.rowsOf.get(key)
    if (!rows) {
      rows = { tops: [0], widest: 0 }
      for (let first = head; first + perRow <= this.length; first += perRow) {
        let height = 0, width = -this.gap
        for (let i = first; i < first + perRow; i++) { height = Math.max(height, this.heights[i]!); width += this.widths[i]! + this.gap }
        rows.tops.push(rows.tops[rows.tops.length - 1]! + height + this.gap)
        rows.widest = Math.max(rows.widest, width)
      }
      this.rowsOf.set(key, rows)
    }
    return rows
  }
}

/** A part in its place. */
export interface PlacedPart {
  readonly part: StripPart
  readonly slice: PageSlice
  /** Added to the slice's block numbers. */
  readonly shift: number
  /** The run it is of (an index into `regions`), and its first page in it. */
  readonly region: number
  readonly page: number
  /** The entries, the pages and the printed number before it. */
  readonly entry: number
  readonly ordinal: number
  readonly number: number
  /** Along the axis: where its first entry starts, one page a row. */
  at: number
  /** Several pages a row: the rows started before it, the entries already in the last of them when it is not full (`open`), how many of its own end that row, and where that row and
   * the first row of its own start. */
  row: number
  open: number
  head: number
  openAt: number
}

/**
 * The page strip of a paged view: one entry per measured page, blank page or gap of estimated pages, in document order. An entry is found by a binary search over the
 * parts (one of up to 16 pages each); a strip is not changed once it is built and arranged, so the rows published from the one before can be compared with it (pagedRows.ts).
 *
 * LibreOffice gives every page after a new one its number and its place again (pagechg.cxx SwPageFrame::Paste, SwRootFrame::CheckViewLayout): one addition and
 * one position for each page. Here it is one of each for a part, whose pages keep their places in it.
 */
export class PagedStrip {
  length = 0
  readonly regions: PagedRegion[]
  readonly parts: PlacedPart[] = []
  /** Where runs have not met (none but after an edit), in order. */
  readonly seams: PagedSeam[] = []
  /** The gap of pages not laid out yet: the last entry, after all that are. */
  private last: { gap: PagedGap; region: number; ordinal: number; number: number; pages: number; width: number; height: number; at: number } | null = null
  /** The widest and the tallest page. */
  widest = 0
  private tallest = 0
  arrangement: PagedArrangement = { isSideways: false, perRow: 1, isFirstLone: false }
  /** The rows of the pages laid out. */
  rowCount = 0
  /** The last page is the document's last: the gap after it is its row's too. */
  isLaidOutToEnd = false
  width = 0
  height = 0
  /** The part `find` found last. */
  private found = 0

  constructor(regions: readonly PagedRegion[], private readonly gap: number) { this.regions = [...regions] }

  // ── building ────────────────────────────────────────────────────────────────────────────────────────────────

  addPages(part: StripPart, slice: PageSlice, shift: number, region: number, page: number, ordinal: number, number: number): void {
    if (part.length === 0) return
    this.parts.push({ part, slice, shift, region, page, entry: this.length, ordinal, number, at: 0, row: 0, open: 0, head: 0, openAt: 0 })
    this.length += part.length
    this.widest = Math.max(this.widest, part.widest)
    this.tallest = Math.max(this.tallest, part.tallest)
  }

  addGap(gap: PagedGap, region: number, ordinal: number, number: number, pages: number, geometry: PageGeometry): void {
    this.last = { gap, region, ordinal, number, pages, width: geometry.pageWidth, height: geometry.pageHeight, at: 0 }
    this.length++
    this.widest = Math.max(this.widest, geometry.pageWidth)
    this.tallest = Math.max(this.tallest, geometry.pageHeight)
  }

  /** Gives every part its place, part by part. */
  arrange(arrangement: PagedArrangement, isLaidOutToEnd: boolean): void {
    this.arrangement = arrangement
    this.isLaidOutToEnd = isLaidOutToEnd
    const { gap, parts, last } = this
    const { isSideways, perRow, isFirstLone } = arrangement
    let at = gap
    if (perRow === 1) {
      for (const placed of parts) {
        placed.at = at
        placed.row = placed.entry
        at += (isSideways ? placed.part.lefts : placed.part.tops)[placed.part.length]!
      }
      this.rowCount = this.laidOutEnd
      if (last) { last.at = at; at += this.gapExtent(last) + gap }
      this.width = isSideways ? at : this.widest + 2 * gap
      this.height = isSideways ? this.tallest + 2 * gap : at
      return
    }
    // rows of pages, a row's height its tallest page's. Going over the parts, `open` entries are in a row not full yet
    let rows = 0, open = 0, openAt = gap, openHeight = 0, openWidth = 0, widest = 0
    const close = () => { at = openAt + openHeight + gap; widest = Math.max(widest, openWidth); open = 0 }
    if (isFirstLone && parts.length > 0) {
      // the first page's row has its partner's slot, as if a page of its size stood there
      const width = parts[0]!.part.widths[0]!
      rows = 1; open = perRow - 1; openHeight = 0; openWidth = width
    }
    for (const placed of parts) {
      const { part } = placed
      placed.open = open
      placed.row = rows
      placed.openAt = openAt
      placed.head = open > 0 ? Math.min(part.length, perRow - open) : 0
      for (let i = 0; i < placed.head; i++) { openHeight = Math.max(openHeight, part.heights[i]!); openWidth += part.widths[i]! + gap }
      open += placed.head
      if (open === perRow) close()
      placed.at = at
      const rest = part.length - placed.head, full = Math.floor(rest / perRow)
      if (rest === 0) continue
      if (Number.isNaN(part.height) || Number.isNaN(part.width)) {
        const own = part.rows(placed.head, perRow)
        at += own.tops[full]!
        widest = Math.max(widest, own.widest)
      } else if (full > 0) {
        at += full * (part.height + gap)
        widest = Math.max(widest, perRow * (part.width + gap) - gap)
      }
      rows += full
      const left = rest - full * perRow
      if (left === 0) continue
      rows++
      open = left; openAt = at; openHeight = 0; openWidth = -gap
      for (let i = part.length - left; i < part.length; i++) { openHeight = Math.max(openHeight, part.heights[i]!); openWidth += part.widths[i]! + gap }
    }
    if (open > 0) close()
    this.rowCount = rows
    if (last) { last.at = at; at += this.gapExtent(last) + gap; widest = Math.max(widest, last.width) }
    this.width = widest + 2 * gap
    this.height = at
  }

  private gapExtent(last: { pages: number; width: number; height: number }): number {
    return last.pages * ((this.arrangement.isSideways ? last.width : last.height) + this.gap) - this.gap
  }

  // ── entries ─────────────────────────────────────────────────────────────────────────────────────────────────

  /** The part of a page or blank entry. */
  private find(i: number): PlacedPart {
    const { parts } = this
    const known = parts[this.found]!
    if (known.entry <= i && i < known.entry + known.part.length) return known
    let low = 0, high = parts.length - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if (parts[middle]!.entry <= i) low = middle
      else high = middle - 1
    }
    this.found = low
    return parts[low]!
  }

  isGap(i: number): boolean { return i === this.laidOutEnd && this.last !== null }
  kindAt(i: number): number { if (this.isGap(i)) return STRIP_GAP; const placed = this.find(i); return placed.part.kinds[i - placed.entry]! }
  isPage(i: number): boolean { return this.kindAt(i) === STRIP_PAGE }
  isBlank(i: number): boolean { return this.kindAt(i) === STRIP_BLANK }
  /** Where the entry starts along the scrolling axis (zoom 1); pages of one row share it. */
  yAt(i: number): number {
    if (this.isGap(i)) return this.last!.at
    const placed = this.find(i), { part } = placed, k = i - placed.entry, { isSideways, perRow } = this.arrangement
    if (perRow === 1) return placed.at + (isSideways ? part.lefts : part.tops)[k]!
    if (k < placed.head) return placed.openAt
    const row = Math.floor((k - placed.head) / perRow)
    return placed.at + (Number.isNaN(part.height) || Number.isNaN(part.width) ? part.rows(placed.head, perRow).tops[row]! : row * (part.height + this.gap))
  }
  /** The entry's extent along the scrolling axis (zoom 1): a page's height, or in a sideways row its width; a gap: its estimated pages with the gaps between them. */
  extentAt(i: number): number { return this.isGap(i) ? this.gapExtent(this.last!) : this.arrangement.isSideways ? this.widthAt(i) : this.heightAt(i) }
  widthAt(i: number): number { if (this.isGap(i)) return this.last!.width; const placed = this.find(i); return placed.part.widths[i - placed.entry]! }
  private heightAt(i: number): number { const placed = this.find(i); return placed.part.heights[i - placed.entry]! }
  /** The pages above the entry, those of the blocks on no page yet above it estimated (`seams`, the gap). */
  ordinalAt(i: number): number { if (this.isGap(i)) return this.last!.ordinal; const placed = this.find(i); return placed.ordinal + i - placed.entry }
  /** The printed page number (a gap's first), section restarts applied. */
  numberAt(i: number): number {
    if (this.isGap(i)) return this.last!.number
    const placed = this.find(i), k = i - placed.entry
    return placed.part.numbers[k]! + (k < placed.part.restart ? placed.number : 0)
  }
  /** The entry's run or gap, an index into `regions`. */
  regionAt(i: number): number { return this.isGap(i) ? this.last!.region : this.find(i).region }
  /** The entry of page `page` of the run at `region`; -1: it has none. */
  entryOfPage(region: number, page: number): number {
    const placed = this.parts[firstOf(this.parts.length, k => this.parts[k]!.region > region || (this.parts[k]!.region === region && this.parts[k]!.page > page)) - 1]
    if (placed?.region !== region) return STRIP_NONE
    const k = placed.part.pages.findIndex((of, i) => placed.page + of === page && placed.part.kinds[i] === STRIP_PAGE)
    return k < 0 ? STRIP_NONE : placed.entry + k
  }
  /** The page in its run (a blank: the page it stands before). */
  pageIndexAt(i: number): number { if (this.isGap(i)) return STRIP_NONE; const placed = this.find(i); return placed.page + placed.part.pages[i - placed.entry]! }
  /** Which of the empty pages before a page a blank entry is; STRIP_NONE for the parity blank and other entries. */
  blankIndex(i: number): number { if (this.isGap(i)) return STRIP_NONE; const placed = this.find(i); return placed.part.blankIndexes[i - placed.entry]! }
  /** The block an entry starts in: a page's (or its blank's) start block, or a gap's first block. */
  blockAt(i: number): number { if (this.isGap(i)) return this.last!.gap.first; const placed = this.find(i); return placed.slice.blockAt(placed.part.pages[i - placed.entry]!) + placed.shift }
  /** The text offset an entry starts at in its block (a gap: 0). */
  offsetAt(i: number): number { if (this.isGap(i)) return 0; const placed = this.find(i); return placed.slice.offsetAt(placed.part.pages[i - placed.entry]!) }

  /** True when every page above the entry is laid out, with nothing between them: a page after an edit's is not, until they have met. */
  isExact(i: number): boolean { const region = this.regionAt(i); return region === 0 || (region === 1 && this.isGap(i)) }
  /** The first page of a run after another run: the blocks between the two are on no page yet. */
  isSeam(i: number): boolean { return this.seams.some(seam => seam.entry === i) }
  /** The entries [0, exactEnd) are laid out with nothing missing before them: the pages from the first on, to the first seam or the gap. */
  get exactEnd(): number { return this.seams.length > 0 ? this.seams[0]!.entry : this.laidOutEnd }
  /** The entries [0, laidOutEnd) are laid out: all but the gap, which is the last. */
  get laidOutEnd(): number { return this.last ? this.length - 1 : this.length }
  /** The place between two runs that holds `start` (on no page yet), if any. */
  seamAt(start: PageStart): PagedSeam | undefined { return this.seams.find(({ from, to }) => compareStarts(from, start) <= 0 && compareStarts(start, to) < 0) }
  /** The run of a page or blank entry (a blank's: the run of the page it stands before). */
  runOf(i: number): PagedRun | undefined { const region = this.regions[this.regionAt(i)]; return region?.kind === 'run' ? region.run : undefined }
  /** The run of a page entry (blank pages and gaps have none). */
  run(i: number): PagedRun | undefined { return this.isPage(i) ? this.runOf(i) : undefined }
  /** The gap of a gap entry. */
  gapAt(i: number): PagedGap | undefined { return this.isGap(i) ? this.last!.gap : undefined }

  /** The first entry `isReached` holds for, all after it too (binary search); `length` when none does. */
  firstEntry(isReached: (entry: number) => boolean): number { return firstOf(this.length, isReached) }

  // ── rows: the laid-out pages' (and one more for the gap) ────────────────────────────────────────────────────

  /** The rows started before part `k` (all of them past the last part). */
  rowsBefore(k: number): number { return k === 0 ? 0 : this.parts[k]?.row ?? this.rowCount }

  /** Row `row`'s first entry; the gap's, or `length`, past the last row. */
  rowStart(row: number): number {
    if (row <= 0) return 0
    if (row >= this.rowCount) return this.laidOutEnd
    const { perRow } = this.arrangement
    if (perRow === 1) return row
    const { parts } = this
    let low = 0, high = parts.length - 1
    while (low < high) {
      const middle = (low + high + 1) >> 1
      if (parts[middle]!.row <= row) low = middle
      else high = middle - 1
    }
    const placed = parts[low]!
    return placed.entry + placed.head + (row - placed.row) * perRow
  }
  /** The entry after row `row`'s last. */
  rowEnd(row: number): number { return row >= this.rowCount ? this.length : this.rowStart(row + 1) }
  /** The row holding entry `entry`. */
  rowOf(entry: number): number {
    if (this.isGap(entry)) return this.rowCount
    const { perRow } = this.arrangement
    if (perRow === 1) return entry
    const placed = this.find(entry), k = entry - placed.entry
    return k < placed.head ? placed.row - 1 : placed.row + Math.floor((k - placed.head) / perRow)
  }
  /** Where row `row` starts along the axis: at the gap before its pages (zoom 1). */
  rowTop(row: number): number { return this.yAt(this.rowStart(row)) - this.gap }
  /** The row's extent along the axis (zoom 1): the gap before its pages and the tallest of them; the document's last row has the gap after it too. */
  rowExtent(row: number): number {
    let extent = 0
    for (let i = this.rowStart(row), end = this.rowEnd(row); i < end; i++) extent = Math.max(extent, this.extentAt(i))
    return extent + this.gap * (row === this.rowCount - 1 && this.isLaidOutToEnd ? 2 : 1)
  }
  /** The last row starting at or above `y`; 0 when there are none. */
  rowAt(y: number): number { return Math.max(0, firstOf(this.rowCount, row => this.rowTop(row) > y) - 1) }
}

/** The first of [0, count) `isReached` holds for, all after it too; `count` when none does. */
function firstOf(count: number, isReached: (i: number) => boolean): number {
  let low = 0, high = count
  while (low < high) {
    const middle = (low + high) >> 1
    if (isReached(middle)) high = middle
    else low = middle + 1
  }
  return low
}

/** Builds the strips of a view, one after each change of its layout; keeps the parts of the slices that are still there. */
export class PagedStripBuilder {
  private readonly parts = new WeakMap<PageSlice, StripPart>()
  /** Pages read to make parts, in all: what a test counts. */
  pagesRead = 0
  private readonly probe: PageStart = { block: 0, offset: 0, y0: 0 }

  constructor(private readonly layout: PagedLayout, private readonly gap: number) {}

  /** The strip of the layout as it is, not arranged yet (PagedStrip.arrange). */
  build(): PagedStrip {
    const { layout } = this, { regions } = layout
    const strip = new PagedStrip(regions, this.gap)
    let ordinal = 0, number = 0
    /** Where the blocks after the pages so far start: on no page yet, up to the next run. */
    let open: PageStart | null = null
    for (let index = 0; index < regions.length; index++) {
      const region = regions[index]!
      if (region.kind === 'gap') {
        const pages = layout.estimatedPages(region.gap)
        if (pages > 0) strip.addGap({ ...region.gap }, index, ordinal, number + 1, pages, layout.geometryAt(region.gap.first))
        break                                                                    // nothing is after the pages not laid out yet
      }
      const { pages, next } = region.run
      if (open !== null && pages.length > 0) {
        // the blocks between two runs: counted, with no entry of their own (the rows go on from page to page)
        const to = pages.startAt(0), between = layout.pagesBetween(open.block, to.block)
        strip.seams.push({ entry: strip.length, from: open, to, pages: between, number: number + 1 })
        number = this.numberAfter(number, open.block, to.block, between)
        ordinal += between
      }
      if (open === null || pages.length > 0) open = next
      let page = 0
      for (const { slice, shift } of pages.slices()) {
        const part = this.partOf(slice, shift, number)
        strip.addPages(part, slice, shift, index, page, ordinal, number)
        page += slice.length
        ordinal += part.length
        const last = part.length - 1
        number = part.numbers[last]! + (last < part.restart ? number : 0)
      }
    }
    return strip
  }

  /** The number of the last of `pages` estimated pages over blocks [first, end): the last restart inside sets where their numbering ends. */
  private numberAfter(number: number, first: number, end: number, pages: number): number {
    const restart = this.lastRestart(first, end), { sections } = this.layout
    return restart < 0 ? number + pages : sections[restart]!.pageNumberStart - 1 + Math.max(1, this.layout.pagesBetween(sections[restart]!.firstBlockIndex, end))
  }

  /** The last section starting in blocks (first, end) that starts a page and numbers it anew; -1: none. */
  lastRestart(first: number, end: number): number {
    const { sections } = this.layout
    let restart = -1
    for (let i = sectionIndexAt(sections, first); i < sections.length && sections[i]!.firstBlockIndex < end; i++) {
      if (sections[i]!.firstBlockIndex > first && sections[i]!.pageNumberStart >= 0 && startsNewPage(sections[i]!)) restart = i
    }
    return restart
  }

  /**
   * The section of the empty pages before the page starting at (`block`, `offset`): before a section's first page they
   * belong to the section before (its paper, its numbering).
   */
  blankSectionAt(block: number, offset: number): number {
    const section = sectionIndexAt(this.layout.sections, block)
    this.probe.block = block
    this.probe.offset = offset
    return this.layout.isSectionFirst(this.probe) && section > 0 ? section - 1 : section
  }

  /** The paper of the empty pages before the page starting at (`block`, `offset`): the block whose page geometry they take. */
  blankPaperAt(block: number, offset: number): number {
    const { sections } = this.layout, section = sectionIndexAt(sections, block)
    return this.blankSectionAt(block, offset) === section ? block : sections[section]!.firstBlockIndex - 1
  }

  /**
   * The first entry of the first run whose page has another body than its number and its section's headers and footers leave it (PagedLayout.isRightBody); -1: none. A part is read once for each side its
   * pages can be on, and again when a header changed (`version`: PagedHeaderFooters.version).
   */
  firstWrongBody(strip: PagedStrip, version: number): number {
    for (const { part, slice, shift, region, entry, number } of strip.parts) {
      if (region > 0) break
      if (part.wrongAt !== version) { part.wrong.length = 0; part.wrongAt = version }
      const found = part.wrong[number % 2] ??= this.wrongBodyIn(part, slice, shift, number)
      if (found >= 0) return entry + found
    }
    return -1
  }

  private wrongBodyIn(part: StripPart, slice: PageSlice, shift: number, number: number): number {
    this.pagesRead += slice.length
    return part.kinds.findIndex((kind, i) => {
      const page = part.pages[i]!
      return kind === STRIP_PAGE && !this.layout.isRightBody({ block: slice.blockAt(page) + shift, offset: slice.offsetAt(page), y0: 0 }, slice.geometryAt(page), part.numbers[i]! + (i < part.restart ? number : 0))
    })
  }

  private partOf(slice: PageSlice, shift: number, number: number): StripPart {
    const known = this.parts.get(slice)
    if (known && (known.parity === null || known.parity === number % 2) && this.isSameSections(known.seen, slice, shift)) return known
    const part = this.makePart(slice, shift, number)
    this.parts.set(slice, part)
    return part
  }

  /** The sections the slice's pages are in, and the one before them (its paper is that of empty pages before the first page): how their first page is numbered, and their paper. */
  private *sectionsOf(slice: PageSlice, shift: number): Iterable<PartSection> {
    const { sections } = this.layout, first = slice.blockAt(0) + shift, last = slice.blockAt(slice.length - 1) + shift
    for (let i = sectionIndexAt(sections, first - 1), k = 0; i < sections.length && (k === 0 || sections[i]!.firstBlockIndex <= last); i++, k++) {
      const { firstBlockIndex, pageNumberStart, start, pageWidthTwips: width, pageHeightTwips: height, headers, hasTitlePage, hasEvenAndOddHeaders } = sections[i]!
      yield { first: firstBlockIndex >= first ? firstBlockIndex - shift : -1, pageNumberStart, start, width, height,
        headers: headers ? `${hasTitlePage} ${hasEvenAndOddHeaders} ${Object.values(headers).join()}` : '' }
    }
  }

  private isSameSections(seen: readonly PartSection[], slice: PageSlice, shift: number): boolean {
    let k = 0
    for (const now of this.sectionsOf(slice, shift)) {
      const then = seen[k++]
      if (!then || now.first !== then.first || now.pageNumberStart !== then.pageNumberStart || now.start !== then.start || now.width !== then.width || now.height !== then.height || now.headers !== then.headers) return false
    }
    return k === seen.length
  }

  private makePart(slice: PageSlice, shift: number, before: number): StripPart {
    const { layout, probe } = this, { sections } = layout
    const part = new StripPart(this.gap)
    this.pagesRead += slice.length
    part.seen = [...this.sectionsOf(slice, shift)]
    /** The number before the next entry: from the number before the part on, until a section numbers its pages anew. */
    let number = 0
    for (let page = 0; page < slice.length; page++) {
      const block = slice.blockAt(page) + shift, offset = slice.offsetAt(page), geometry = slice.geometryAt(page)
      // empty pages before this one (page breaks in a row): blank paper, numbered like pages; before a section's first
      // page they belong to the section before (its paper, its numbering) - blankSectionAt / blankPaperAt
      const blanks = slice.blanksBeforeAt(page)
      for (let blank = 0; blank < blanks; blank++) part.add(STRIP_BLANK, page, blank, layout.geometryAt(this.blankPaperAt(block, offset)), ++number)
      probe.block = block
      probe.offset = offset
      number++
      if (layout.isSectionFirst(probe)) {
        const setup = sections[sectionIndexAt(sections, block)]!
        if (setup.pageNumberStart >= 0) {
          number = setup.pageNumberStart
          part.restart = Math.min(part.restart, part.length)
        }
        // an odd / even page start that lands on the wrong side: Word prints a blank page first (ECMA-376 17.18.77)
        if (setup.start === 'OddPage' || setup.start === 'EvenPage') {
          const isNumbered = part.length >= part.restart
          if (!isNumbered) part.parity = before % 2
          if (needsBlankForSide(setup, isNumbered ? number : number + before)) part.add(STRIP_BLANK, page, STRIP_NONE, geometry, number++)
        }
      }
      part.add(STRIP_PAGE, page, STRIP_NONE, geometry, number)
    }
    return part
  }
}
