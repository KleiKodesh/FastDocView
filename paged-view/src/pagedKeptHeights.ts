import type { FlowItem, PageStart } from './pagedFlow'

/**
 * What a block measured in an earlier flow takes, kept with the block in the cache. As LibreOffice keeps a paragraph's height until something of its
 * own makes it invalid (calcmove.cxx SwContentFrame::MakeAll: Format only under `if (!isFrameAreaSizeValid())`), and places it by the one before
 * (SwFrame::MakePos: its top + its height).
 */
export interface BlockHeight {
  /** The page and paper it was measured at (PagedMeasurer.heightKey): at another it says nothing. */
  key: string
  /** In the browser's own layout units (whole numbers: 1/64 of a device pixel), so a sum of them is what the browser adds up. */
  units: number
  /** False: near it only (cut by a page, the last of its page, a neighbour changed since). Such a block is laid out itself. */
  isExact: boolean
  /** Laid out beside an object of a block before it, or with its own reaching past it: its height goes by them too, so it never stands as a kept box. */
  isBeside: boolean
  /** How far below its top its own object reaches that text goes round, in the same units (0: it holds none). */
  reach: number
  /** It stays on the page of the block after it. */
  keepsNext: boolean
  /** A page or column break in it or before it. */
  turnsPage: boolean
}

/**
 * How far off a page's end may be foretold, px: by a paragraph a page cut (a line of ordinary text left empty at its foot), and by one whose height is
 * near only. They only say how many blocks around it are laid out: an end elsewhere is found (undecidedAt) and laid out where it is.
 */
const CUT_DOUBT = 24, NEAR_DOUBT = 8
/** A paragraph up to this high (px) is taken to move whole: three lines have no place to cut (two stay, two go). */
const NEVER_CUT = 60
/** Fewer blocks than this in a row stay themselves. */
const FEWEST_KEPT = 3

export interface KeptFlowInput {
  items: readonly FlowItem[]
  start: PageStart
  /** The page body's height, and layout units per pixel. */
  bodyHeight: number
  unitsPerPixel: number
  /** What is known of a block, at this page and paper. */
  heightOf(index: number): BlockHeight | undefined
  /** The height of a block nothing is known of, px, roughly. */
  estimate(index: number): number
  isFirstOfSection(index: number): boolean
  /** Blocks laid out themselves whatever is known: around a page's end an earlier try did not expect there. */
  real: readonly (readonly [number, number])[]
}

/**
 * The flow of `items` with every run of blocks that cannot decide a page's start as one box of their heights: only the blocks around each page's
 * end, those of unknown height and those the browser breaks at are laid out. Where the pages end is foretold from the heights; whether it was right
 * the layout itself shows (PagedMeasurer.measure, undecidedAt). With no height known every block stays: the whole flow.
 */
export function shortenFlow({ items, start, bodyHeight, unitsPerPixel, heightOf, estimate, isFirstOfSection, real }: KeptFlowInput): readonly FlowItem[] {
  const count = items.length, isReal = new Uint8Array(count), known = items.map(item => heightOf(item.index))
  const mark = (from: number, to: number) => { for (let i = Math.max(0, from); i <= Math.min(count - 1, to); i++) isReal[i] = 1 }
  mark(0, 0)
  mark(count - 1, count - 1)
  for (const [first, last] of real) mark(first - items[0]!.index, last - items[0]!.index)
  // y: where the block's top is expected on its page; doubt: how far off that may be
  let y = -start.y0, doubt = 0
  for (let i = 0; i < count; i++) {
    const info = known[i], height = info ? info.units / unitsPerPixel : estimate(items[i]!.index)
    if (!info?.isExact || isFirstOfSection(items[i]!.index)) isReal[i] = 1
    const reach = (info?.reach ?? 0) / unitsPerPixel
    if (reach > height) {
      // the blocks beside its object, by their heights (each is higher there, its lines narrower: some more than needed)
      for (let k = i, foot = y; k < count && foot < y + reach; k++) { isReal[k] = 1; foot += (known[k]?.units ?? 0) / unitsPerPixel }
      if (y > 0 && y + reach > bodyHeight) { mark(i - 2, i + 3); if (reach <= bodyHeight) { y = 0; doubt += CUT_DOUBT } }   // it goes to the next page with its line
    }
    if (info?.turnsPage) { mark(i - 2, i + 3); y = 0; doubt += CUT_DOUBT }
    if (y <= doubt && doubt > 0) mark(i - 2, i + 2)                       // the page before may end here still
    // (one beside an object is laid out itself, as high as it was there: no doubt of its own, or a page of them would lay out the pages after it too)
    doubt += info ? (info.isExact || info.isBeside ? 0 : NEAR_DOUBT) : height / 2 + NEAR_DOUBT
    if (y + height + doubt > bodyHeight) mark(i - 2, i + 3)
    if (y + height <= bodyHeight) { y += height; continue }
    // the page ends in this block, or before the blocks that stay with it
    let head = i, whole = height
    while (head > 0 && known[head - 1]?.keepsNext && whole < bodyHeight) whole += known[--head]!.units / unitsPerPixel
    if (head < i) mark(head - 2, head)
    if ((head < i || height <= NEVER_CUT) && whole <= bodyHeight) y = whole
    else { y = (y + height) % bodyHeight; doubt += CUT_DOUBT }
  }
  // a chain of blocks that stay together goes to the next page as one: laid out whole where any of it is
  for (let i = count - 1; i > 0; i--) if (isReal[i] && known[i - 1]?.keepsNext) isReal[i - 1] = 1
  for (let i = 1; i < count; i++) if (isReal[i - 1] && known[i - 1]?.keepsNext) isReal[i] = 1
  const flow: FlowItem[] = []
  for (let i = 0; i < count;) {
    let end = i
    while (end < count && !isReal[end]) end++
    if (end - i >= FEWEST_KEPT) {
      let units = 0
      for (let k = i; k < end; k++) units += known[k]!.units
      // half a unit more: the browser rounds a length down to whole units
      flow.push({ index: items[i]!.index, html: items[end - 1]!.html, kept: { last: items[end - 1]!.index, firstHtml: items[i]!.html, height: (units + 0.5) / unitsPerPixel } })
      i = end
    } else for (end = Math.max(end, i + 1); i < end; i++) flow.push(items[i]!)
  }
  return flow.length === count ? items : flow
}
