/** The one contiguous run of rows that became others: `removed` rows from `at` replaced by `inserted` new ones. */
export interface PagedRowsChange {
  at: number; removed: number; inserted: number
  /** Rows kept (outside [at, at + inserted)) whose size changed: [row by the new numbering, change in px], ascending. */
  resized?: [number, number][]
}

const INITIAL_CAPACITY = 64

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
   * Sets the rows' sizes at the zoom (CSS px, `count` long) and publishes the rebuild: returns the run of rows that are not
   * the rows published before (none: `at` = the row count, nothing removed or inserted). Rows that kept their identity
   * but changed size or content (a row of wrapped pages gaining one) are not in the run: they are the same rows, drawn again.
   */
  publish(sizes: Float64Array): PagedRowsChange {
    const oldSizes = this.sizes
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
    const removed = before - prefix - suffix, inserted = after - prefix - suffix
    // the kept rows' size changes (the scroller is told them: rowsResized), by the new numbering - found in the one pass that also
    // tells whether any size changed (the sizes are given whole, so that pass is needed anyway): no second loop, and only the rows
    // whose size differs are listed
    const resized: [number, number][] = []
    let sizesChanged = sizes.length !== oldSizes.length
    for (let row = 0; row < after; row++) {
      if (sizes[row] !== oldSizes[row]) sizesChanged = true
      if (row >= prefix && row < prefix + inserted) continue       // a new row: no size of its own before
      const old = row < prefix ? oldSizes[row] : oldSizes[row - inserted + removed]
      if (old !== undefined && old !== sizes[row]) resized.push([row, sizes[row]! - old])
    }
    if (sizesChanged) this.sizes = sizes
    return { at: prefix, removed, inserted, ...(resized.length > 0 ? { resized } : {}) }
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
