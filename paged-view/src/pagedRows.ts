/** The one contiguous run of rows that became others: `removed` rows from `at` replaced by `inserted` new ones. */
export interface PagedRowsChange { at: number; removed: number; inserted: number }

const INITIAL_CAPACITY = 64
/** The block of a published row whose block was deleted: no row starts there. */
const NO_BLOCK = -1

/**
 * The rows a paged view hands its scroller: one leaf of the arrangement each - a page, a blank page, a pair of pages side by
 * side, a row of wrapped pages - laid out pages only (the estimate of the pages not laid out yet is not shown: the rows grow
 * as the layout goes). Columns of typed arrays, no object per row; `count` rows are valid.
 * - first (Int32): the row's first strip entry (its pages are the entries up to the next row's first).
 * - start (Float64): where the row starts along the scrolling axis, zoom 1 (the gap before its pages; the strip's y).
 * - sizes (Float64): the row's size along the axis at the zoom (CSS px, whole pixels) - a new array whenever a size changes,
 *   so the scroller can tell.
 * - the row's identity, to tell which rows a rebuild changed: its first entry's tag (its kind, and a blank page's place among
 *   the blanks before its page), block and offset.
 */
export class PagedRows {
  count = 0
  first = new Int32Array(INITIAL_CAPACITY)
  start = new Float64Array(INITIAL_CAPACITY)
  sizes: Float64Array = new Float64Array(0)
  private tag = new Int32Array(INITIAL_CAPACITY)
  private block = new Float64Array(INITIAL_CAPACITY)
  private offset = new Float64Array(INITIAL_CAPACITY)
  // the identity of the rows as last published, to compare a rebuild with
  private publishedCount = 0
  private publishedTag = new Int32Array(0)
  private publishedBlock = new Float64Array(0)
  private publishedOffset = new Float64Array(0)

  /** Empties the rows for a rebuild (the buffers are reused). */
  reset(): void { this.count = 0 }

  /** Adds a row; `start` along the axis at zoom 1. */
  add(first: number, start: number, tag: number, block: number, offset: number): void {
    if (this.count === this.first.length) this.grow()
    const row = this.count++
    this.first[row] = first
    this.start[row] = start
    this.tag[row] = tag
    this.block[row] = block
    this.offset[row] = offset
  }

  /** The last row starting at or before `y` (zoom 1); 0 when there are none. */
  rowAt(y: number): number {
    let low = 0, high = this.count - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      if (this.start[middle]! <= y) { found = middle; low = middle + 1 } else high = middle - 1
    }
    return found
  }

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast]: the rows published that start after them are the same rows, by their
   * new numbers, and those that started in a block that is gone are no row any more (a block after it may have its number now) -
   * as VS Code's lineHeights.ts moves the lines after inserted ones (_doLinesInserted) and tells the deleted ones from those after them
   * (_doLinesDeleted).
   */
  renumber(oldLast: number, newLast: number): void {
    const delta = newLast - oldLast
    if (delta === 0) return
    for (let row = 0; row < this.publishedCount; row++) {
      const block = this.publishedBlock[row]!
      if (block > oldLast) this.publishedBlock[row] = block + delta
      else if (block > newLast) this.publishedBlock[row] = NO_BLOCK
    }
  }

  /**
   * Sets the rows' sizes at the zoom (CSS px, `count` long) and publishes the rebuild: returns the run of rows that are not
   * the rows published before (none: `at` = the row count, nothing removed or inserted). Rows that kept their identity
   * but changed size or content (a row of wrapped pages gaining one) are not in the run: they are the same rows, drawn again.
   */
  publish(sizes: Float64Array): PagedRowsChange {
    const sizesChanged = sizes.length !== this.sizes.length || sizes.some((size, row) => size !== this.sizes[row])
    if (sizesChanged) this.sizes = sizes
    const before = this.publishedCount, after = this.count
    let prefix = 0
    while (prefix < before && prefix < after && this.isPublished(prefix, prefix)) prefix++
    let suffix = 0
    while (suffix < before - prefix && suffix < after - prefix && this.isPublished(after - 1 - suffix, before - 1 - suffix)) suffix++
    if (this.publishedTag.length < after) {
      this.publishedTag = new Int32Array(this.first.length)
      this.publishedBlock = new Float64Array(this.first.length)
      this.publishedOffset = new Float64Array(this.first.length)
    }
    this.publishedTag.set(this.tag.subarray(0, after))
    this.publishedBlock.set(this.block.subarray(0, after))
    this.publishedOffset.set(this.offset.subarray(0, after))
    this.publishedCount = after
    return { at: prefix, removed: before - prefix - suffix, inserted: after - prefix - suffix }
  }

  /** Row `row` now is the row published at `published`. */
  private isPublished(row: number, published: number): boolean {
    return this.tag[row] === this.publishedTag[published] && this.block[row] === this.publishedBlock[published] && this.offset[row] === this.publishedOffset[published]
  }

  private grow(): void {
    const capacity = this.first.length * 2
    const first = new Int32Array(capacity); first.set(this.first); this.first = first
    const start = new Float64Array(capacity); start.set(this.start); this.start = start
    const tag = new Int32Array(capacity); tag.set(this.tag); this.tag = tag
    const block = new Float64Array(capacity); block.set(this.block); this.block = block
    const offset = new Float64Array(capacity); offset.set(this.offset); this.offset = offset
  }
}
