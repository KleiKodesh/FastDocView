/**
 * Dirty block ranges of the Pages view: blocks whose drawing changed, their count kept, not laid out again yet.
 *
 * LibreOffice's model, read in its source (github.com/LibreOffice/core, sw/source/core):
 * - text/txtfrm.cxx SwTextFrame::InvalidateRange_ / SwClientNotify: an edit of a node invalidates the size of that node's
 *   frame only; every other frame keeps its valid size (layout/wsfrm.cxx SwFrame::ImplInvalidateSize -> InvalidatePage).
 * - layout/layact.cxx SwLayAction::InternalAction + IsShortCut: the synchronous layout starts at the first visible page, formats
 *   the invalid frames (FormatContent skips valid ones) and stops at the first page below the visible area.
 * - layout/layact.cxx SwLayIdle: the rest is laid out when the application is idle (SetIdle: no shortcut), interrupted by
 *   any input (SetInputType / IsInterrupt), and run again until no page is invalid.
 * Here a range is a run of changed blocks; the view lays out the shown ones now, the others in idle steps, in this order.
 */

export interface DirtyRange { first: number; last: number }

/** Blocks [first, oldLast] became [first, newLast]. */
export interface BlocksEdit { first: number; oldLast: number; newLast: number }

/** Block ranges by the numbering after `edit`, without its own blocks (the edit measures them). */
export function renumberedRanges(ranges: readonly DirtyRange[], edit: BlocksEdit): DirtyRange[] {
  const { first, oldLast, newLast } = edit, delta = newLast - oldLast
  return ranges.flatMap(range => {
    if (range.last < first) return [range]
    if (range.first > oldLast) return [{ first: range.first + delta, last: range.last + delta }]
    const out: DirtyRange[] = []
    if (range.first < first) out.push({ first: range.first, last: first - 1 })
    if (range.last > oldLast) out.push({ first: newLast + 1, last: range.last + delta })
    return out
  })
}

/**
 * `dirty` (sorted, disjoint) with the ranges of `pairs` ([first, last, first, last, ...], ascending) added: one linear merge,
 * touching (adjacent) ranges joined. A Replace All over a large document hands thousands of ranges at once: never one sort a range.
 */
export function mergeDirtyRanges(dirty: readonly DirtyRange[], pairs: readonly number[]): DirtyRange[] {
  const merged: DirtyRange[] = []
  const push = (first: number, last: number) => {
    const end = merged[merged.length - 1]
    if (end && first <= end.last + 1) end.last = Math.max(end.last, last)
    else merged.push({ first, last })
  }
  let i = 0, k = 0
  while (i < dirty.length || k + 1 < pairs.length) {
    const fromDirty = k + 1 >= pairs.length || (i < dirty.length && dirty[i]!.first <= pairs[k]!)
    if (fromDirty) { push(dirty[i]!.first, dirty[i]!.last); i++ }
    else { if (pairs[k]! <= pairs[k + 1]!) push(pairs[k]!, pairs[k + 1]!); k += 2 }
  }
  return merged
}

/** Blocks [from, end) of a page, or of pages that follow each other. */
export interface BlockSpan { from: number; end: number }

/** `spans` in order, those that meet or overlap joined (a page's blocks are named with a few after it, so pages that follow each other overlap). */
export function joinedSpans(spans: readonly BlockSpan[]): BlockSpan[] {
  const joined: BlockSpan[] = []
  for (const { from, end } of [...spans].sort((a, b) => a.from - b.from)) {
    const before = joined[joined.length - 1]
    if (before && from <= before.end) before.end = Math.max(before.end, end)
    else joined.push({ from, end })
  }
  return joined
}

/** Ascending block numbers as [first, last, ...] pairs, adjacent ones joined. */
export function pairsOf(blocks: readonly number[]): number[] {
  const pairs: number[] = []
  for (const block of blocks) {
    if (pairs.length > 0 && block === pairs[pairs.length - 1]! + 1) pairs[pairs.length - 1] = block
    else pairs.push(block, block)
  }
  return pairs
}

/** True when `pairs` are [first, last] pairs, each first <= last, strictly ascending and disjoint. */
export function isOrderedPairs(pairs: readonly number[]): boolean {
  if (pairs.length % 2 !== 0) return false
  for (let k = 0; k < pairs.length; k += 2) {
    if (!Number.isInteger(pairs[k]) || !Number.isInteger(pairs[k + 1]) || pairs[k]! < 0 || pairs[k]! > pairs[k + 1]!) return false
    if (k > 0 && pairs[k]! <= pairs[k - 1]!) return false
  }
  return true
}

/**
 * The dirty range an idle step lays out next: the first one from the reader's place on (`shownFrom`: the block at the top of the view), then
 * those before it - as SwLayAction::InternalAction starts at the first visible page and goes on to the next invalid page.
 * Null when nothing is dirty.
 */
export function nextIdleRange(dirty: readonly DirtyRange[], shownFrom: number): DirtyRange | null {
  if (dirty.length === 0) return null
  let low = 0, high = dirty.length
  while (low < high) {
    const middle = (low + high) >> 1
    if (dirty[middle]!.last < shownFrom) low = middle + 1
    else high = middle
  }
  return dirty[low] ?? dirty[0]!
}

/**
 * The dirty blocks inside [from, to] taken out: `span` = the first and last of them (null when none), `kept` = the dirty ranges
 * left (sorted, disjoint). The view lays out `span` again as one edit (PagedView.cleanDirty).
 */
export function takeDirty(dirty: readonly DirtyRange[], from: number, to: number): { span: DirtyRange | null; kept: DirtyRange[] } {
  let first = Number.MAX_SAFE_INTEGER, last = -1
  const kept: DirtyRange[] = []
  for (const range of dirty) {
    if (range.last < from || range.first > to) { kept.push(range); continue }
    const a = Math.max(range.first, from), b = Math.min(range.last, to)
    first = Math.min(first, a); last = Math.max(last, b)
    if (range.first < a) kept.push({ first: range.first, last: a - 1 })
    if (range.last > b) kept.push({ first: b + 1, last: range.last })
  }
  kept.sort((x, y) => x.first - y.first)
  return { span: last < first ? null : { first, last }, kept }
}
