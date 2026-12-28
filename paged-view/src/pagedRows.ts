import type { PagedStrip, PlacedPart } from './pagedStrip'

/** A run of rows whose sizes are others now: `removed` sizes from `at` replaced by `added` (CSS px at the zoom, whole pixels). */
export interface PagedRowSizesChange { at: number; removed: number; added: number[] }

/**
 * The one contiguous run of rows that became others: `removed` rows from `at` replaced by `inserted` new ones. `sizes`: the sizes that changed, those of the rows
 * that came and went and of rows that stay; to be put in one after the other (`at` counts the ones before it).
 */
export interface PagedRowsChange { at: number; removed: number; inserted: number; sizes: PagedRowSizesChange[] }

/** The block of a published row whose block was deleted: no row starts there. */
const NO_BLOCK = -1
/** A gone row's distance from any row now, for keptBefore: past every document's blocks, so such rows are the ones that go. */
const GONE_DISTANCE = 1e9

/**
 * The rows a paged view hands its scroller: one leaf of the arrangement each - a page, a blank page, a pair of pages side by
 * side, a row of wrapped pages - laid out pages only (the estimate of the pages not laid out yet is not shown: the rows grow
 * as the layout goes). They are read from the strip; what is kept is the strip they were last told by, to tell what changed.
 *
 * A row's size is its own extent at the zoom, rounded: it does not depend on where the row is, so a row that only moved keeps its size. (Rounded from where it starts
 * and ends instead, every row after an edit would change by a pixel now and then. A place in the rows is a row and the px into it, never a sum of sizes, so
 * nothing is lost by it.) VS Code's lines have a height of their own too, whole pixels, wherever they are (lineHeights.ts).
 */
export class PagedRows {
  private strip: PagedStrip | null = null
  private zoom = 1
  /** Edits since the rows were last published: how their blocks are numbered now. */
  private edits: { oldLast: number; newLast: number }[] = []
  /** Rows read to tell a change, in all: what a test counts. */
  rowsRead = 0

  get count(): number { return this.strip?.rowCount ?? 0 }

  /** The row's size along the axis at the zoom (CSS px, whole pixels). */
  sizeOf(row: number): number { return sizeOf(this.strip!, row, this.zoom) }

  /** The sizes of rows [first, end). */
  sizes(first: number, end: number): number[] { return Array.from({ length: Math.max(0, end - first) }, (_, k) => this.sizeOf(first + k)) }

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast]: the rows published that start after them are the same rows, by their
   * new numbers, and those that started in a block that is gone are no row any more (a block after it may have its number now). VS Code:
   * viewLayer.ts RenderedLinesCollection.onLinesInserted / onLinesDeleted keep the lines after the edit, their numbers moved, and take
   * the deleted ones out.
   */
  renumber(oldLast: number, newLast: number): void { if (oldLast !== newLast) this.edits.push({ oldLast, newLast }) }

  /** The number now of a block a published row started in. */
  private moved(block: number): number {
    for (const { oldLast, newLast } of this.edits) {
      if (block > oldLast) block += newLast - oldLast
      else if (block > newLast) return NO_BLOCK
    }
    return block
  }

  /**
   * Publishes the rows of `strip` at `zoom`: returns the run of rows that are not
   * the rows published before (none: nothing removed or inserted), and the sizes that changed. Rows that kept their identity but changed size or content
   * (a row of wrapped pages gaining one) are not in the run: they are the same rows, drawn again. Nor are rows whose page starts
   * elsewhere now (the text moved over the page's end): as many as there were take their place, only the rest came or went - where
   * the rows on both sides of them hold the most nearly the text they held (keptBefore), so the reader's row keeps the reader's text.
   * VS Code: viewModelImpl.ts onDidChangeContentOrInjectedText keeps the first visible line's text through an edit above it made in another editor.
   *
   * The strip's parts that are the same before and after are passed over as wholes; only the rows of the others are looked at.
   */
  publish(strip: PagedStrip, zoom: number): PagedRowsChange {
    const old = this.strip, oldZoom = this.zoom
    const { isSameArrangement, prefix, suffix } = old ? this.sameParts(old, strip) : { isSameArrangement: false, prefix: 0, suffix: 0 }
    const before = old?.rowCount ?? 0, after = strip.rowCount, delta = after - before
    // the rows [from, oldEnd) were, and [from, newEnd) are, those of the parts that changed
    const from = strip.rowsBefore(prefix)
    let oldEnd = before, newEnd = after, isTailInPlace = true
    if (old && suffix > 0) {
      const oldTail = old.parts.length - suffix, newTail = strip.parts.length - suffix
      isTailInPlace = old.parts[oldTail]!.open === strip.parts[newTail]!.open
      oldEnd = old.rowsBefore(oldTail)
      newEnd = strip.rowsBefore(newTail)
      if (!isTailInPlace) {
        // several pages a row, and the pages after the edit are in other places of their rows: every such row starts at another page now, and holds a page of those it
        // held if it moves by as many rows as came. So the rows that came or went are looked for among those of the parts that changed only
        oldEnd = Math.min(before, oldEnd + 1)
        newEnd = oldEnd + delta
        if (newEnd < from) { newEnd = from; oldEnd = from - delta }
      }
    }
    let first = from
    while (old && first < oldEnd && first < newEnd && this.isPublished(strip, first, old, first)) first++
    let same = 0
    while (old && same < oldEnd - first && same < newEnd - first && this.isPublished(strip, newEnd - 1 - same, old, oldEnd - 1 - same)) same++
    const removed = oldEnd - first - same, inserted = newEnd - first - same, kept = Math.min(removed, inserted)
    const at = first + (removed === inserted ? kept : this.keptBefore(strip, old, first, kept, removed, inserted))
    const sizes = old && isSameArrangement && oldZoom === zoom ? this.changedSizes(old, strip, Math.max(0, from - 1), oldEnd, newEnd, isTailInPlace ? null : strip.parts.length - suffix)
      : before > 0 || after > 0 ? [{ at: 0, removed: before, added: this.read(strip, 0, after, zoom) }] : []
    this.strip = strip
    this.zoom = zoom
    this.edits = []
    return { at, removed: removed - kept, inserted: inserted - kept, sizes }
  }

  /** How many of the first and of the last parts are the same in both strips: the same pages, starting in the same blocks by the numbers now. */
  private sameParts(old: PagedStrip, strip: PagedStrip): { isSameArrangement: boolean; prefix: number; suffix: number } {
    const a = old.arrangement, b = strip.arrangement
    // another number of pages in a row (the widest page changed): every row is another
    if (a.perRow !== b.perRow || a.isSideways !== b.isSideways || a.isFirstLone !== b.isFirstLone) return { isSameArrangement: false, prefix: 0, suffix: 0 }
    const count = Math.min(old.parts.length, strip.parts.length)
    const isSame = (was: PlacedPart, now: PlacedPart) => was.part === now.part && this.moved(was.slice.blockAt(0) + was.shift) === now.slice.blockAt(0) + now.shift
      && this.moved(was.slice.blockAt(was.slice.length - 1) + was.shift) === now.slice.blockAt(now.slice.length - 1) + now.shift
    let prefix = 0, suffix = 0
    while (prefix < count && isSame(old.parts[prefix]!, strip.parts[prefix]!)) prefix++
    while (suffix < count - prefix && isSame(old.parts[old.parts.length - 1 - suffix]!, strip.parts[strip.parts.length - 1 - suffix]!)) suffix++
    return { isSameArrangement: true, prefix, suffix }
  }

  /**
   * The sizes that changed: rows [from, oldEnd) are [from, newEnd) now; the rows after them are the same. But the last one's may be another (the document's end is
   * laid out, or is not now), and where the pages are in other places of their rows (`movedFrom`: the first such part) a row that holds pages of different sizes.
   */
  private changedSizes(old: PagedStrip, strip: PagedStrip, from: number, oldEnd: number, newEnd: number, movedFrom: number | null): PagedRowSizesChange[] {
    const { zoom } = this, changes: PagedRowSizesChange[] = []
    const was = this.read(old, from, oldEnd, zoom), now = this.read(strip, from, newEnd, zoom)
    let first = 0, same = 0
    while (first < was.length && first < now.length && was[first] === now[first]) first++
    while (same < was.length - first && same < now.length - first && was[was.length - 1 - same] === now[now.length - 1 - same]) same++
    if (was.length - same > first || now.length - same > first) changes.push({ at: from + first, removed: was.length - same - first, added: now.slice(first, now.length - same) })
    const delta = newEnd - oldEnd
    let read = newEnd
    const compare = (row: number) => {
      if (row < read || row >= strip.rowCount) return
      read = row + 1
      const [size] = this.read(strip, row, row + 1, zoom), [before] = this.read(old, row - delta, row - delta + 1, zoom)
      if (size === before) return
      const last = changes[changes.length - 1]
      if (last && last.at + last.added.length === row && last.removed === last.added.length) { last.removed++; last.added.push(size!) }
      else changes.push({ at: row, removed: 1, added: [size!] })
    }
    if (movedFrom !== null) for (let k = movedFrom; k < strip.parts.length; k++) {
      const { part } = strip.parts[k]!, before = strip.parts[k - 1]?.part
      if (Number.isNaN(part.height)) for (let row = strip.rowsBefore(k) - 1; row <= strip.rowsBefore(k + 1); row++) compare(row)
      else if (before && before.height !== part.height) for (let row = strip.rowsBefore(k) - 1; row <= strip.rowsBefore(k); row++) compare(row)
    }
    compare(strip.rowCount - 1)
    return changes
  }

  private read(strip: PagedStrip, first: number, end: number, zoom: number): number[] {
    this.rowsRead += Math.max(0, end - first)
    return Array.from({ length: Math.max(0, end - first) }, (_, k) => sizeOf(strip, first + k, zoom))
  }

  /**
   * How many of the `kept` rows from `first` stand before the rows that came or went: where the text the kept rows hold moves the
   * least in all (the blocks between a row's start before and now, summed); a row whose block is gone takes a place only when no other
   * can. One walk over the changed run.
   */
  private keptBefore(strip: PagedStrip, old: PagedStrip | null, first: number, kept: number, removed: number, inserted: number): number {
    if (!old) return kept
    const before = removed - kept, now = inserted - kept
    const position = (block: number, offset: number) => block + offset / (offset + 1000)
    const moved = (row: number, published: number) => {
      const start = strip.rowStart(row), was = old.rowStart(published), block = this.moved(old.blockAt(was))
      this.rowsRead += 2
      return block === NO_BLOCK ? GONE_DISTANCE : Math.abs(position(strip.blockAt(start), strip.offsetAt(start)) - position(block, old.offsetAt(was)))
    }
    // from every kept row after them, one row at a time to before them; the last best place (ties: the later one)
    let cost = 0, least = 0, best = 0
    for (let i = 0; i < kept; i++) {
      cost += moved(first + i, first + i) - moved(first + i + now, first + i + before)
      if (cost <= least) { least = cost; best = i + 1 }
    }
    return best
  }

  /**
   * Row `row` of `strip` is the row published at `published`: its first entry is of the same kind (for a blank page: in the same place among those before its page) and
   * starts at the same place in the text.
   */
  private isPublished(strip: PagedStrip, row: number, old: PagedStrip, published: number): boolean {
    this.rowsRead += 2
    const now = strip.rowStart(row), was = old.rowStart(published)
    return strip.kindAt(now) === old.kindAt(was) && strip.blankIndex(now) === old.blankIndex(was) && strip.offsetAt(now) === old.offsetAt(was) && strip.blockAt(now) === this.moved(old.blockAt(was))
  }
}

/** `strip`'s row `row` along the axis at `zoom` (CSS px, whole pixels). */
function sizeOf(strip: PagedStrip, row: number, zoom: number): number { return Math.round(strip.rowExtent(row) * zoom) }
