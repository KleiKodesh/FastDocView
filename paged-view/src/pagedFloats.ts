import { PARAGRAPH_SELECTOR, placeMovedTabs, TABS_LATER } from './tabs'
import { BREAKING, endPagesInColumns, isObjectBesideText, isTextOffset, misplacesRows, type PageStart, textBeforeStart } from './pagedFlow'

/**
 * Floating objects that do not fit where they are anchored. Every Chromium puts such an object into the next column alone and leaves its text beside it, so that page would
 * begin with the object and show the text a second time. LibreOffice keeps the object on its anchor's page: it lifts it until it ends at the page's foot, never above
 * the page's top (anchoredobjectposition.cxx SwAnchoredObjectPosition::ImplAdjustVertRelPos), and wraps the lines above around it. Here:
 * - nothing shown above the object's line in its column: lifted the same way (`lift`);
 * - else CSS lifts no float over lines before it: the line goes to the next column with it, from the page's last one to the next page (`breakLine`, `moveOn`). What is kept with
 *   that line goes along by the browser's own rules, a chain that begins its column no further (as flowfrm.cxx SwFlowFrame::IsKeepFwdMoveAllowed).
 * - higher than columns that begin low on the page, and no more than a page: the page ends before the line.
 * Run over the measured flow and over every drawn page: both hold the same objects at the same places and break at the same line. Costs a few rectangles for each
 * floating object of the flow, and a layout or two for each line moved on; nothing without one.
 */

/** Text with a letter that shows (a paragraph's zero-width space is its empty line). */
export const SHOWN = /[^\s\p{Cf}]/u
/** What goes with the letter before it: blanks, points and accents, marks without a width. */
export const TRAILING = /[\s\p{M}\p{Cf}]/u
export const FLOATS = '.paged-block [style*="float:"]'
/** Out of the line's flow: a float, an object placed on the page; and what the pages before showed (pagedFlow.ts goOnFrom). */
export const OUT_OF_FLOW = '[style*="float:"], [style*="--page-top"], .paged-line-moves, .paged-cut-hidden'
export const MEDIA = 'img, svg, canvas, object, table, hr'
/** What `lift` changed of an object's own style: back with removePageDrawing. */
const OWN_STYLE = 'data-paged-own-style'

/** The line a page ends before: a block and its first letter's offset (0: the block's own beginning). */
export interface LineBreak { block: HTMLElement; offset: number }

/** The container's columns: the column a rectangle stands in, pixels of the container for one of the rectangles' (a zoom, a scaled page), and the browser's layout units in one of them. */
export interface FlowColumns { of: (rect: DOMRect) => number; perPixel: number; units: number }

/** The browser's layout units in a CSS pixel there: 1/64 of a device pixel (Chromium LayoutUnit), the CSS zooms included (a Chromium without currentCSSZoom gives rectangles without them: 1). */
export const unitsPerPixel = (element: Element) =>
  64 * (element.ownerDocument.defaultView?.devicePixelRatio || 1) * ((element as Element & { currentCSSZoom?: number }).currentCSSZoom || 1)

/** Whether anything floats in there at all: without, nothing is asked of the layout. */
export const holdsFloats = (container: Element) => container.querySelector(FLOATS) !== null

/** A written length in the browser's layout units: what is over a whole one is cut off (the little more is for a whole number a hair too low). */
export const wholeUnits = (length: number, units: number) => Math.floor(length * units + 0.001)

/** What the decoration gives a width that goes by where its line stands. */
const PLACED_BY_LINE = '[data-tabs], [data-ptab]'
const tabbedBeside = (container: HTMLElement) => [...container.querySelectorAll<HTMLElement>('.paged-beside')].filter(block => block.querySelector(PLACED_BY_LINE))
/** Where a block's tabs stand in it (placeInBlock) with the widths they have, found right there. */
const tabsPlaced = new WeakMap<HTMLElement, string>()
/** Where the block's tabs stand in it, and its paragraphs' pieces: with these the same, their widths are the same. Null: a tab whose width goes by the text after it too (tabs.ts: right, centred, decimal, placed on the page). */
function placeInBlock(block: HTMLElement): string | null {
  if (block.querySelector('[data-ptab]') || [...block.querySelectorAll<HTMLElement>('[data-tabs]')].some(one => /;[^;]* [rcd]\b/.test(one.dataset.tabs!))) return null
  const pieces = [...block.getClientRects()].filter(rect => rect.height > 0), own = pieces[0]
  if (!own) return null
  const at = (left: number, top: number) => `${(left - own.left).toFixed(2)},${(top - own.top).toFixed(2)}`
  return [...pieces.map(rect => `${at(rect.left, rect.top)} ${rect.width.toFixed(2)}`), ...[...block.querySelectorAll<HTMLElement>('.tab-space')].map(tab => { const { left, top } = tab.getBoundingClientRect(); return `${at(left, top)} ${tab.style.paddingInlineEnd}` })].join(' ')
}
/** Blocks whose tabs were left as they stood before the objects were placed: they are not on the page (fitFloats). */
const tabsLeft = new WeakSet<HTMLElement>()
export const hasTabsLeft = (block: HTMLElement) => tabsLeft.has(block)
/** The decoration of a flow (`decorate`) with objects beside text that fitFloats places after it: it leaves the tabs there to that (tabs.ts placeTabs). */
export function decorateBefore(container: HTMLElement, decorate: () => void): void {
  const isFitted = holdsFloats(container)
  if (isFitted) container.classList.add(TABS_LATER)
  try { decorate() } finally { if (isFitted) container.classList.remove(TABS_LATER) }
}
/** A justified paragraph with tabs while objects are placed: a tab goes by its line before that is stretched (tabs.ts placeTabs). */
const LEVEL = 'paged-tabs-level'
/** The justified paragraphs of the blocks, made so. */
function levelled(blocks: readonly HTMLElement[]): HTMLElement[] {
  const level = blocks.flatMap(block => [...block.querySelectorAll<HTMLElement>(PARAGRAPH_SELECTOR)]).filter(one => { const { textAlign, textAlignLast } = getComputedStyle(one); return textAlign === 'justify' || textAlignLast === 'justify' })
  for (const one of level) one.classList.add(LEVEL)
  return level
}

/** The columns a block's lines stand in: the page's one, or those of its section. A place is a column counted through the pages. */
interface Area { wrapper: HTMLElement | null; count: number; of: (rect: DOMRect, side?: 'left' | 'right') => number; top: number; height: number; /** Its height in whole layout units. */ room: number }

function areaOf(container: HTMLElement, block: HTMLElement, height: number, columns: FlowColumns): Area {
  const pageTop = container.getBoundingClientRect().top, wrapper = block.parentElement!.closest<HTMLElement>('.paged-columns'), room = wholeUnits(height, columns.units)
  if (!wrapper) return { wrapper, count: 1, of: columns.of, top: pageTop, height, room }
  const count = Number(wrapper.style.columnCount), gap = (parseFloat(wrapper.style.columnGap) || 0) * columns.perPixel, pieces = new Map<number, DOMRect>()
  for (const rect of wrapper.getClientRects()) if (rect.height > 0 && !pieces.has(columns.of(rect))) pieces.set(columns.of(rect), rect)
  const top = pieces.get(0)?.top ?? pageTop, down = (top - pageTop) / columns.perPixel
  return { wrapper, count, top, height: height - down, room: room - Math.round(down * columns.units), of: (rect, side) => {
    const page = columns.of(rect), piece = pieces.get(page)
    if (!piece) return page * count
    // (an object wider than its column: by the side it stands at)
    const pitch = (piece.width + gap) / count, half = Math.min(rect.width / 2, side ? pitch / 4 : Infinity), at = side === 'right' ? rect.right - half : rect.left + half
    const across = Math.max(0, Math.min(count - 1, Math.floor((at - piece.left + gap / 2) / pitch)))
    return page * count + (wrapper.dir === 'rtl' ? count - 1 - across : across)
  } }
}

/** The page the box of columns ends on: that of the last piece of its blocks and of their objects. */
function endOfColumns(wrapper: HTMLElement, columns: FlowColumns): number {
  let last = 0
  for (const part of wrapper.querySelectorAll(`.paged-block, ${FLOATS}`)) for (const rect of part.getClientRects()) if (rect.height > 0) last = Math.max(last, columns.of(rect))
  return last
}

/** The objects a section's height goes by. (LibreOffice asks fly frames only, wsfrm.cxx lcl_IsFlyHeightClipped DynCastFlyFrame, not drawn shapes: a named difference, NOTES.md.) */
const objectsInColumns = (wrapper: HTMLElement) => [...wrapper.querySelectorAll<HTMLElement>(FLOATS)].filter(float => isObjectBesideText(float) && !float.closest('.text-box-splits'))

/** Whether an object is higher than the columns: it juts over their foot, or is cut there and goes on in the next one. */
function isObjectClipped(wrapper: HTMLElement): boolean {
  const { bottom } = wrapper.getBoundingClientRect()
  return objectsInColumns(wrapper).some(float => {
    const pieces = [...float.getClientRects()].filter(rect => rect.height > 0)
    return pieces.length > 1 || (pieces[0]?.bottom ?? bottom) > bottom + 0.5
  })
}

/** How far down the objects of the columns go, those cut at the foot whole; with the space below them, without which a float has no room there. */
function footOfObjects(wrapper: HTMLElement, perPixel: number): number {
  return Math.max(...objectsInColumns(wrapper).map(float => {
    const pieces = [...float.getClientRects()].filter(rect => rect.height > 0)
    return pieces.length === 0 ? -Infinity : pieces[0]!.top + pieces.reduce((sum, rect) => sum + rect.height, 0) + (parseFloat(getComputedStyle(float).marginBottom) || 0) * perPixel
  }))
}
/**
 * How high a box of columns has to be for an object that found no room at its line in it, only for want of height, px (`lift`): the browser sent it to the next column, so it is not clipped where it stands.
 * LibreOffice leaves it at its line and grows the section (wsfrm.cxx SwLayoutFrame::FormatWidthCols, lcl_IsFlyHeightClipped).
 */
const heightWanted = new WeakMap<HTMLElement, number>()
/** So many times columns grow for an object that moved with the text; then they are filled. */
const GROWS = 4

/** The height a section of columns with objects has on the page it ends on: `block`, its last one there; px. */
export interface ColumnsHeight { block: number; height: number }

/** The boxes of columns with an object beside their text: how high each is on its page is decided here, not by the browser. */
const columnsWithObjects = (container: HTMLElement) => [...container.querySelectorAll<HTMLElement>(':scope > .paged-columns')].filter(wrapper => wrapper.querySelector('.paged-beside') !== null)
const lastBlockOf = (wrapper: HTMLElement) => Number([...wrapper.querySelectorAll<HTMLElement>('.paged-block')].at(-1)!.dataset.block)

/** The columns go on past the page, whatever follows them in the flow (pagedFlow.ts): filled to its foot. */
const GOES_ON = 'paged-columns-go-on'
const UNBALANCED = 'paged-columns-unbalanced'
/** On the page: going on past it, filled (null), or ending on it, so high (px). */
function setColumns(wrapper: HTMLElement, height: number | null): void {
  wrapper.classList.add(UNBALANCED)
  wrapper.classList.toggle(GOES_ON, height === null)
  wrapper.style.height = height === null ? '' : `${height}px`
}

/** The least a section grows for text that did not fit, px (LibreOffice wsfrm.cxx lcl_CalcMinColDiff: 240 twips where no line tells more). */
const LEAST_GROWTH = 16
/** The text and objects of columns of a fixed height that found no room in them, all together, px: the browser puts them in more columns beside those of the section. */
function pastColumns(wrapper: HTMLElement, perPixel: number): number {
  const box = wrapper.getBoundingClientRect(), past = new Map<number, number>()
  for (const part of wrapper.querySelectorAll(`.paged-block, ${FLOATS}`)) for (const rect of part.getClientRects())
    if (rect.height > 0 && (wrapper.dir === 'rtl' ? rect.right <= box.left + 0.5 : rect.left >= box.right - 0.5)) {
      const at = Math.round(rect.left)
      past.set(at, Math.max(past.get(at) ?? 0, rect.bottom - box.top))
    }
  return [...past.values()].reduce((sum, one) => sum + one, 0) / perPixel
}

/**
 * fitFloats for a flow of the measurer with sections of columns that have an object beside their text: decides which of them end on the flow's first page, and how high each is there (`ends`). The
 * drawn page takes both from it (`fitPage`) and looks for nothing: LibreOffice decides once too, on the section's frame, and paints that frame.
 * A section that goes on past the page is filled to its foot (sectfrm.cxx SwSectionFrame::ToMaximize: HasFollow). One that ends on it has the least height that holds its text and clips no object, up to
 * the page's room (wsfrm.cxx SwLayoutFrame::FormatWidthCols: nMinimum, nMaximum, lcl_IsFlyHeightClipped); where that does not do it is filled. Whether it goes on is asked of the filled flow with the
 * objects in their places: balanced they are not in them yet, and Chromium's answer goes by what follows the section.
 * `endsOn`: the later pages the others end on, which get a flow of their own (pagedLayout.ts ownCut).
 */
export function fitColumns(container: HTMLElement, height: number, columns: FlowColumns): { cut: number | null; ends: ColumnsHeight[]; endsOn: number[] } {
  const all = columnsWithObjects(container), { perPixel, units } = columns
  if (all.length === 0) return { cut: fitFloats(container, height, columns, null, true), ends: [], endsOn: [] }
  const isBalanced = new Set(all.filter(wrapper => !wrapper.classList.contains(UNBALANCED)))
  // (not one filled in any case that the flow ends in: its text goes on after the flow, or the document ends)
  const mayEnd = all.filter(wrapper => isBalanced.has(wrapper) || wrapper.nextElementSibling !== null)
  /** Those that end on the page: how high (px), or first as the browser has them, balanced or filled. */
  const ways = new Map<HTMLElement, number | 'balanced' | 'filled'>()
  /** How often each grew; Infinity: it is filled, and takes no other way any more. */
  const grown = new Map<HTMLElement, number>()
  /** Those that ended on the page while all were filled, and do not fit there otherwise. */
  const goOn = new Set<HTMLElement>()
  const fit = (): number | null => {
    takeObjectsBack(container)
    for (const wrapper of all) {
      const way = ways.get(wrapper)
      heightWanted.delete(wrapper)
      setColumns(wrapper, typeof way === 'number' ? way : null)
      if (way === 'balanced') wrapper.classList.remove(UNBALANCED, GOES_ON)
      if (way === 'filled') wrapper.classList.remove(GOES_ON)
    }
    endPagesInColumns(container)
    return fitFloats(container, height, columns, null, true)
  }
  /** In whole layout units, a quarter more, which the browser cuts off: never one less (a rectangle is told to a thousandth of a pixel only). */
  const inUnits = (length: number) => (Math.ceil(length * units - 0.1) + 0.25) / units
  let cut = fit()
  for (;;) {
    let isChanged = false
    // (balanced, the first are lower than filled, and one after them may end on the page too)
    for (const wrapper of mayEnd) if (!ways.has(wrapper) && !goOn.has(wrapper) && endOfColumns(wrapper, columns) === 0) {
      ways.set(wrapper, isBalanced.has(wrapper) ? 'balanced' : 'filled')
      grown.set(wrapper, isBalanced.has(wrapper) ? 0 : Infinity)
      isChanged = true
    }
    if (isChanged) { cut = fit(); continue }
    for (const [i, wrapper] of all.entries()) {
      const way = ways.get(wrapper), rounds = grown.get(wrapper)!
      if (way === undefined) continue
      const take = (next: number | 'filled') => { ways.set(wrapper, next); isChanged = true }
      const fill = () => { grown.set(wrapper, Infinity); take('filled') }
      const box = wrapper.getBoundingClientRect(), top = (box.top - container.getBoundingClientRect().top) / perPixel, own = box.height / perPixel
      if (endOfColumns(wrapper, columns) > 0) {
        if (rounds < Infinity) { fill(); break }
        // it goes on, and those after it do not begin here
        for (const after of all.slice(i)) if (ways.delete(after) || after === wrapper) goOn.add(after)
        isChanged = true
        break
      }
      const past = typeof way === 'number' ? pastColumns(wrapper, perPixel) : 0, needed = heightWanted.get(wrapper) ?? 0,
        foot = Math.max(isObjectClipped(wrapper) ? (footOfObjects(wrapper, perPixel) - box.top) / perPixel : 0, needed > own + 1 / units ? needed : 0)
      if (past === 0 && foot === 0) { if (typeof way !== 'number') take(inUnits(own)); continue }
      if (rounds === Infinity) {
        // (filled it is as high as its text: an object in it that goes further down is in it too)
        if (way === 'filled') take(inUnits(Math.max(own, foot)))
        else if (past > 0 && own < height - top - 1 / units) take(inUnits(height - top - 1 / units))
        continue
      }
      const wanted = Math.max(foot, past > 0 ? own + Math.max(LEAST_GROWTH, past / Number(wrapper.style.columnCount)) : 0)
      if (rounds >= GROWS || top + wanted > height) { fill(); break }
      grown.set(wrapper, rounds + 1)
      take(inUnits(wanted))
    }
    if (!isChanged) break
    cut = fit()
  }
  const endsOn = all.filter(wrapper => !ways.has(wrapper)).map(wrapper => endOfColumns(wrapper, columns)).filter(page => page > 0)
  return { cut, ends: [...ways].map(([wrapper, own]) => ({ block: lastBlockOf(wrapper), height: own as number })), endsOn }
}

/**
 * Puts the first page's objects where they belong: lifts those that have nothing above them, moves lines on to the next column with theirs, and ends the page before a line that
 * goes to the next one. `end`: the line a drawn page ends before; what is after it stays as it is. Returns the first page that ends before an object's line (the page of a later column gets a layout that begins with it). `pageEnd`: the last block with lines on a drawn page, none after it is settled. `staysLevel`: justified paragraphs with tabs stay unstretched, as nobody sees them. Null: every object stands with its text.
 */
export function fitFloats(container: HTMLElement, height: number, columns: FlowColumns, end: LineBreak | null = null, staysLevel = false, pageEnd: HTMLElement | null = null): number | null {
  const floats = [...container.querySelectorAll<HTMLElement>(FLOATS)].filter(float => {
    const parent = float.closest('.paged-block')!.parentElement!
    return (parent === container || (parent.parentElement === container && parent.classList.contains('paged-columns')))
      && isObjectBesideText(float)
  })
  if (floats.length === 0) {
    takeLayoutBack(container)
    // (the decoration left the tabs to here, decorateBefore)
    const tabbed = tabbedBeside(container), level = levelled(tabbed)
    placeMovedTabs(tabbed, columns.perPixel * 4 / 3)
    if (!staysLevel) for (const one of level) one.classList.remove(LEVEL)
    return null
  }
  // (read before the first layout, or that one was made for the paragraphs' margins alone and thrown away)
  leaveLayout(container)
  keepWordsWhole(container)
  for (const float of floats) takeLine(float, columns.units)
  const indented = indentedBeside(container, floats)
  // (forgotten only once the styles are read without it, which neither of these may have done: a flow of columns fitted again, balanced after it was filled, kept an object where it had stood)
  void getComputedStyle(floats[0]!).display
  const tabbed = tabbedBeside(container), level = levelled(tabbed)
  takeLayoutBack(container)
  let isFresh = true
  // (whether an object reaches past its block is read only while none did: the reading alone lays out all that changed)
  let isPast = false
  /** The last block that is settled: those after it wait (null: all are). While an object is being placed it is the last that has a part in where that stands: its own, or one that is kept with. */
  let last: HTMLElement | null = null, hasWaiting = false
  /** The last block that begins on the flow's first page, as it first stood (null: all do): more may, once an object is lifted. */
  let firstPage: HTMLElement | null = null, isFirst = true
  /** An object was moved since all up to `last` was settled. */
  let isMoved = false, placing: HTMLElement | null = null
  const isAfter = (block: HTMLElement, one: HTMLElement) => block !== one && (one.compareDocumentPosition(block) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
  /** The block, or the last one it is kept with. */
  const withKept = (block: HTMLElement) => {
    while (block.classList.contains('paged-keep-next') && block.nextElementSibling instanceof HTMLElement && block.nextElementSibling.matches('.paged-block')) block = block.nextElementSibling
    return block
  }
  /** In columns none waits: their height goes by all that is in them. */
  const hasColumns = container.querySelector(':scope > .paged-columns') !== null
  const isWaiting = (block: HTMLElement) => last !== null && isAfter(block, last)
  const placeTabsHere = () => {
    const moved = tabbed.filter(block => {
      if (isWaiting(block)) return false
      tabsLeft.delete(block)
      const at = placeInBlock(block)
      return at === null || tabsPlaced.get(block) !== at
    })
    const placed = placeMovedTabs(moved, columns.perPixel * 4 / 3)
    // (all of them are right in this one layout)
    for (const block of moved) { const at = placeInBlock(block); if (at !== null) tabsPlaced.set(block, at); else tabsPlaced.delete(block) }
    return placed
  }
  let indents: Indents
  const settle = () => {
    for (let pass = 0; ; pass++) {
      for (const begins of container.querySelectorAll('.paged-begins-on')) begins.remove()
      // (once more only because tabs have another width: the objects stand where they stood, and the indents beside them are asked again as they are, not built anew)
      if (pass === 0) indents = clearIndents(container)
      if (isPast) { if (!isFresh) forgetLayout(container) }
      else if (floats.some(reachesPast)) { isPast = true; forgetLayout(container) }
      else { isFresh = false; indentFromObjects(container, floats, indented, indents, height, columns); placeTabsHere(); return }
      isFresh = false
      // (what begins on later pages waits: this one may end before an object, and all of them be laid out again)
      if (isFirst && !hasColumns) {
        const later = [...container.querySelectorAll<HTMLElement>('.paged-block.paged-beside')].find(block => { const begins = [...block.getClientRects()].find(piece => piece.height > 0); return begins !== undefined && columns.of(begins) > 0 })
        const before = later && [...container.querySelectorAll<HTMLElement>('.paged-block')].filter(one => isAfter(later, one)).at(-1)
        isFirst = false
        if (before) last = firstPage = withKept(before)
        // (nor does what is after the first object that is to be moved tell where that goes: settled when the next one is asked)
        const first = floats.find(float => { const place = placeOfFloat(float, areaOf(container, float.closest<HTMLElement>('.paged-block')!, height, columns)); return place !== null && place > 0 })
        const its = first && withKept(first.closest<HTMLElement>('.paged-block')!)
        if (its && (last === null || isAfter(last, its))) last = its
      }
      const due = last === null ? indented : indented.filter(({ block }) => !isWaiting(block))
      if (last !== null) hasWaiting = true
      beginWithText(container, floats, height, columns, isWaiting)
      // (narrower by its indent, a paragraph may have no line beside the object any more, and goes on: the others' indents then stand elsewhere)
      while (indentFromObjects(container, floats, due, indents, height, columns) && beginWithText(container, floats, height, columns, isWaiting)) { /* each time a paragraph more goes on */ }
      // a tab's width goes by where its line stands, and that by the objects beside it as they are now (LibreOffice txttab.cxx SwTextFormatter::NewTabPortion: from the line's left edge and the
      // place reached in it, as the line is formatted). What a tab moves may move another: twice at the most. Only where the tabs or the paragraph's pieces moved in it
      if (pass === 2) return
      const { isWritten, changed } = placeTabsHere()
      // (written again, though the same: laid out from nothing all the same, or Chromium goes by what stood)
      if (changed.size === 0) { if (isWritten) forgetLayout(container); return }
    }
  }
  // (at the start forgotten before it is read: the tabs were placed by a layout of their own)
  isPast = floats.some(float => float.closest('.paged-beside'))
  settle()
  isPast &&= floats.some(reachesPast)
  /** For a trial of the object's place: down to its own block, with the tabs and indents there. A tab in its lines goes by where they stand now, and the lines by the tab (left as it was, a line's last word was on no page). */
  const trySettle = () => {
    if (isPast && placing && !hasColumns) { last = withKept(placing.closest<HTMLElement>('.paged-block')!); hasWaiting = true }
    settle()
  }
  /** Settles up to `to` (null: all), where something in it waits or an object was moved. */
  const settleTo = (to: HTMLElement | null) => {
    if (hasColumns) to = null
    if (!isMoved && !(hasWaiting && last !== null && (to === null || isAfter(to, last)))) return
    last = to
    hasWaiting = isMoved = false
    settle()
  }
  /** The object it comes to is placed next: false where that is on none of a drawn page's lines. */
  const turnTo = (float: HTMLElement) => {
    placing = float
    const block = withKept(float.closest<HTMLElement>('.paged-block')!), own = pageEnd && withKept(pageEnd)
    if (own && isAfter(block, own)) return false
    settleTo(!own && firstPage !== null && isAfter(block, firstPage) ? null : block)
    return true
  }
  const { cut, isWhole } = placeObjects(container, height, columns, end, floats, { settle, trySettle, turnTo, move: () => { isMoved = true } })
  // (what comes after a page that ends before an object is laid out again; what follows a drawn page is not on it, but its own lines down to an object past its end are)
  if (isWhole || !staysLevel) settleTo(pageEnd && withKept(pageEnd))
  if (hasWaiting) for (const block of tabbed) if (isWaiting(block)) tabsLeft.add(block)
  if (level.length > 0 && !staysLevel) { for (const one of level) one.classList.remove(LEVEL); if (isPast) forgetLayout(container) }
  return cut
}

/** What placeObjects does with the flow: settled whole, for a trial of an object's place, up to the object it comes to (false: it is not on the page), and that one was moved. */
interface Settling { settle: () => void; trySettle: () => void; turnTo: (float: HTMLElement) => boolean; move: () => void }
/** fitFloats, one object after the other. `isWhole`: all of them were asked, the flow stands to its end. */
function placeObjects(container: HTMLElement, height: number, columns: FlowColumns, end: LineBreak | null, floats: readonly HTMLElement[], { settle, trySettle, turnTo, move }: Settling): { cut: number | null; isWhole: boolean } {
  const top = container.getBoundingClientRect().top, bottom = top + height * columns.perPixel, again = new Set<HTMLElement>()
  for (let i = 0; i < floats.length; i++) {
    if (!turnTo(floats[i]!)) break
    // (those after the page's end are the next page's)
    if (end && isAfterStart(floats[i]!, end)) return { cut: null, isWhole: false }
    const float = floats[i]!, block = float.closest<HTMLElement>('.paged-block')!, area = areaOf(container, block, height, columns), place = placeOfFloat(float, area)
    if (place === null || place === 0) continue
    const anchor = anchorRect(float, block)
    if (!anchor) continue
    const at = area.of(anchor)
    // a picture that begins in a column before its line's (its text had no room beside it) stays there. Chromium 131 cuts one higher than the column in pieces, 147 none, and by the last it stood after its line:
    // as high as the column it begins in, as one is that is cut there (`lift`)
    const pieces = [...float.getClientRects()].filter(rect => rect.height > 0), begins = pieces.length > 1 && float.matches(MEDIA) ? area.of(pieces[0]!) : at
    if (begins < at && begins < area.count) {
      lift(float, area, begins, columns, trySettle)
      if (area.wrapper) { endPagesInColumns(container); move() }
      continue
    }
    // (a line below the page's end, of an object that runs over it; one above its top: of a box that goes on here)
    if (at >= place || anchor.top >= bottom || (anchor.bottom <= top && anchor.top < top)) continue
    const page = Math.floor(at / area.count)
    if (page > 0) return { cut: page, isWhole: false }
    const line = lineOf(float, block, anchor, area),
      // (it may stand far below its line: where it fits under the line itself it is lifted within that room, and the lines above it keep their place)
      isAbove = isShownAbove(container, block, line.before, float, area, at, top) && !fitsUnderLine(float, area, at, columns, trySettle)
    if (!area.wrapper) {
      if (isAbove) {
        for (let { offset } = line; ;) {
          const mover = breakLine(container, { block, offset }, height, columns)
          settle()
          const moved = anchorRect(float, block), now = moved && lineOf(float, block, moved, area), isGone = !moved || area.of(moved) > at
          if (now && isGone && (isShownAbove(container, block, now.before, float, area, at, top) || isBlockAbove(block, area, at))) return { cut: 0, isWhole: false }
          removeMover(mover)
          // the lines above are as wide as the page again without the object, and the one before took this one's words: that is its line now, and goes
          if (now && !isGone && now.offset < offset && isShownAbove(container, block, now.before, float, area, at, top)) { offset = now.offset; continue }
          // or they went along (the last two of a paragraph stay together): the next page would begin as this one does, and the one after it. Such a line is sent on once only
          // (LibreOffice layouter.cxx SwLayouter::InsertMovedFwdFrame, objectformattertxtfrm.cxx CheckMovedFwdCondition)
          settle()
          break
        }
      }
      // (settled down to it by its last trial: what comes after it waits)
      lift(float, area, at, columns, trySettle)
      continue
    }
    if (!isAbove && (area.height >= height - 1 || outerHeight(float, columns.perPixel) <= area.height)) {
      const style = float.getAttribute('style')!, isOwn = float.hasAttribute(OWN_STYLE)
      lift(float, area, at, columns, trySettle)
      const lifted = anchorRect(float, block)
      if (at > 0 && lifted && areaOf(container, block, height, columns).of(lifted) < at) {
        // the line stood in this column for the object's height alone, and went back without it (Chromium 131), the object over what is above it there: held here
        if (float.nextElementSibling?.classList.contains('paged-line-under')) float.nextElementSibling.remove()
        float.setAttribute('style', style)
        if (!isOwn) float.removeAttribute(OWN_STYLE)
        moveOn({ block, offset: line.offset }, 1)
        settle()
        lift(float, area, at, columns, trySettle)
      }
      endPagesInColumns(container); move(); continue
    }
    // from the page's last column, and past columns too low for it, to the next page
    const passed = isAbove ? 1 : area.count - at
    const first = isAbove ? firstOfNext(block, line.offset, anchor, area, at, columns.perPixel, trySettle) : { block, offset: line.offset }
    moveOn(first, passed)
    settle()
    // where it came to, not what was counted: a heading kept with it that stood in this column stands at the end of the one before again, and it begins this one
    const now = areaOf(container, block, height, columns).of(anchorRect(float, block) ?? anchor)
    if (now >= area.count) return { cut: 0, isWhole: false }
    endPagesInColumns(container)                                                      // the breaks after it stand elsewhere now, as after a lift
    settle()
    // (its object may not fit there either; it begins its column now, so it is lifted there or goes to the next page: once more at the most in each column)
    if (now > at || !again.has(float)) { again.add(float); i-- }
  }
  return { cut: null, isWhole: true }
}

/**
 * Where the objects text goes round stand, of the blocks whose objects reach past them (pagedFlow.ts, .paged-beside): the block, the box of columns it is in (null: the page), and of each piece
 * its column, whether the object begins with it, the column the object begins in (`first`), and its place with the space around it. Nothing without such a block.
 */
export interface ObjectPlace { block: HTMLElement; parent: Element; column: number; begins: boolean; first: number; top: number; bottom: number }
export function objectPlaces(container: HTMLElement, { of, perPixel }: FlowColumns): ObjectPlace[] {
  if (!container.querySelector('.paged-beside')) return []
  const places: ObjectPlace[] = []
  for (const float of container.querySelectorAll<HTMLElement>(FLOATS)) {
    const block = float.closest<HTMLElement>('.paged-block')!
    if (!isObjectBesideText(float) || !block.closest('.paged-beside')) continue
    const style = getComputedStyle(float), above = (parseFloat(style.marginTop) || 0) * perPixel, below = (parseFloat(style.marginBottom) || 0) * perPixel, pieces = [...float.getClientRects()]
    const own = pieces.find(piece => piece.height > 0), first = own ? of(own) : 0
    pieces.forEach((piece, i) => { if (piece.height > 0) places.push({ block, parent: containerOf(block), column: of(piece), begins: i === 0, first, top: piece.top - (i === 0 ? above : 0), bottom: piece.bottom + (i === pieces.length - 1 ? below : 0) }) })
  }
  return places
}
/** The page's flow a block stands in, or the box of its columns. */
export const containerOf = (block: Element) => block.closest('.paged-columns') ?? block.closest('.paged-paragraph')?.parentElement ?? block.parentElement!

/**
 * Lays the container out from nothing. Where an object reaches past its block, Chromium (131, 147) uses a block's last layout at another place by the height of the block alone: the object
 * stayed below the page's end when its paragraph moved down, and a heading and its paragraph came back from the next page to a place where the object does not fit. Which of them it asks
 * again goes by what was changed, so the measurer and the page, or a page typed in and the same page drawn new, differed. Nothing where every object stays within its block.
 */
export function forgetLayout(container: HTMLElement): void {
  const { display } = container.style
  container.style.display = 'none'
  void getComputedStyle(container).display                             // (the styles alone: what stood is forgotten)
  container.style.display = display
}
/** The container's text is laid out no more, and what stood is forgotten, while its own box stays: for what is read before the first layout. fitFloats takes it back. */
export function leaveLayout(container: HTMLElement): void { container.classList.add(NOT_LAID_OUT) }
export function takeLayoutBack(container: HTMLElement): void { container.classList.remove(NOT_LAID_OUT) }
const NOT_LAID_OUT = 'paged-not-laid-out'
function reachesPast(float: HTMLElement): boolean {
  const own = [...float.closest('.paged-beside')?.getClientRects() ?? []].at(-1), object = [...float.getClientRects()].at(-1)
  return own !== undefined && object !== undefined && (object.bottom > own.bottom + 0.5 || object.left >= own.right || object.right <= own.left)
}

/** A letter is no wider than this, em: words that fit by it are not measured. */
const WIDEST_LETTER = 1.3
/**
 * A word wider than the gap beside an object goes below the object, whole (LibreOffice portxt.cxx SwTextPortion::Format_, case B2; Word too). The reader tells it of the blocks that hold an object
 * (WordWholeWords.cs, data-whole-words); this of those that only stand beside one, which it cannot know. By the paragraph alone, not by where it stands: each page that shows a part of it
 * has the same lines. A word wider than the whole line is still cut, and so are all in a paragraph with something whose width is not known here.
 */
function keepWordsWhole(container: HTMLElement): void {
  const pageWidth = parseFloat(container.style.columnWidth)
  let pen: CanvasRenderingContext2D | null = null
  for (const paragraph of container.querySelectorAll<HTMLElement>('.paged-beside > p:not([data-whole-words], .paged-words-whole)')) {
    if (paragraph.querySelector('[style*="float:"]')) continue
    const wrapper = paragraph.closest<HTMLElement>('.paged-columns'), count = Number(wrapper?.style.columnCount) || 1, gap = parseFloat(wrapper?.style.columnGap ?? '') || 0
    const own = getComputedStyle(paragraph), side = (...lengths: string[]) => lengths.reduce((sum, length) => sum + (parseFloat(length) || 0), 0)
    const line = (pageWidth - gap * (count - 1)) / count - Math.max(0, parseFloat(own.textIndent) || 0)
      - side(own.marginLeft, own.marginRight, own.paddingLeft, own.paddingRight, own.borderLeftWidth, own.borderRightWidth)
    let widest = 0, word = 0
    const walker = paragraph.ownerDocument.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
    for (let node = walker.nextNode(); node && widest <= line; node = walker.nextNode()) {
      if (node instanceof HTMLElement) {
        if (node.matches('.tab-space, .list-marker')) word = 0                                  // (a box of its own: a line may end beside it)
        else if (getComputedStyle(node).display !== 'inline') widest = Infinity
        continue
      }
      if (!(node instanceof Text)) { widest = Infinity; continue }
      if (node.parentElement!.closest('.tab-space, .list-marker')) continue
      const look = getComputedStyle(node.parentElement!), size = parseFloat(look.fontSize), spacing = Math.max(0, parseFloat(look.letterSpacing) || 0)
      const isAsWritten = look.textTransform === 'none' && look.fontVariantCaps === 'normal'
      node.data.split(/[ \t\n]/).forEach((part, i) => {
        if (i > 0) word = 0
        let width = part.length * (size * WIDEST_LETTER + spacing)
        if (word + width > line) {
          pen ??= paragraph.ownerDocument.createElement('canvas').getContext('2d')!
          pen.font = `${look.fontStyle} ${look.fontWeight} ${look.fontSize} ${look.fontFamily}`
          width = pen.measureText(isAsWritten ? part : part.toUpperCase()).width + part.length * spacing + 1
        }
        word += width
        widest = Math.max(widest, word)
      })
    }
    if (widest <= line) paragraph.classList.add('paged-words-whole')
  }
}

/** What goes on to the next column with a block that ends in column `at` with others before it there: itself, or the first of those kept with it. Null: nothing stands before it. */
function headOf(block: HTMLElement, of: Area['of'], at: number): Element | null {
  /** The block or kept room before `one` that ends in the same column. */
  const before = (one: Element) => {
    const previous = one.previousElementSibling, last = previous && [...previous.getClientRects()].filter(piece => piece.height > 0).at(-1)
    return last && of(last) === at ? previous : null
  }
  if (!before(block)) return null
  let head: Element = block
  for (let previous = before(head); previous?.classList.contains('paged-keep-next'); previous = before(head)) head = previous
  return before(head) ? head : block
}
/** The block begins the next column. */
function beginNext(head: Element): void {
  const end = head.ownerDocument.createElement('span')
  end.className = 'paged-line-on paged-begins-on'
  end.setAttribute('aria-hidden', 'true')
  head.before(end)
}

/**
 * A paragraph none of whose lines has room beside an object goes on whole, the headings kept with it too, where something stands before it (LibreOffice widorp.cxx SwTextFrameBreak::IsBreakNow: the
 * first line of a frame with a GetIndPrev makes no split, the frame moves). The browser leaves an empty piece of it there, and Chromium 131 then tells its lines' places from that piece,
 * though it draws them in the next column: asked there by a box at the text's start (`isMarked`), which it tells right.
 */
function beginWithText(container: HTMLElement, floats: readonly HTMLElement[], height: number, columns: FlowColumns, isWaiting: (block: HTMLElement) => boolean): boolean {
  let hasMoved = false
  const isMarked = misplacesRows(container.ownerDocument)
  const begins = (block: HTMLElement) => [...block.getClientRects()].find(piece => piece.height > 0)!
  const blocks = [...container.querySelectorAll<HTMLElement>('.paged-block.paged-beside')].filter(block => !isWaiting(block))
  // one after the other: where a paragraph stands goes by those before it that went on
  for (let from = 0; ;) {
    const objects = floats.flatMap(float => [...float.getClientRects()]), marks: { at: number; begins: () => DOMRect; mark: HTMLElement | null }[] = []
    for (let i = from; i < blocks.length; i++) {
      const block = blocks[i]!
      if ([...block.getClientRects()].filter(piece => piece.height > 0).length < 2) continue
      const first = begins(block), text = block.querySelector<HTMLElement>(':scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6')
      // (only an object in it takes a line's room)
      if (!text || !objects.some(one => one.top < first.bottom && one.bottom > first.top && one.left < first.right && one.right > first.left)) continue
      // (one with an object of its own begins where that stands, its first letter may be further on)
      const letter = isMarked || text.querySelector('[style*="float:"]') ? null : firstLetterFrom(block, 0)
      if (letter) { marks.push({ at: i, begins: () => letter, mark: null }); continue }
      const mark = block.ownerDocument.createElement('span')
      mark.style.cssText = 'position:absolute;width:0;height:0'
      marks.push({ at: i, begins: () => mark.getBoundingClientRect(), mark })
      text.prepend(mark)
    }
    if (marks.length === 0) return hasMoved
    if (marks.some(({ mark }) => mark !== null)) forgetLayout(container)
    let head: Element | null = null
    for (const { at: i, begins: textBegins } of marks) {
      const block = blocks[i]!, { of } = areaOf(container, block, height, columns), at = of(begins(block))
      if (of(textBegins()) <= at) continue
      head = headOf(block, of, at)
      if (!head) continue
      from = i + 1
      break
    }
    for (const { mark } of marks) mark?.remove()
    if (head) beginNext(head)
    if (head || marks.some(({ mark }) => mark !== null)) forgetLayout(container)
    if (!head) return hasMoved
    hasMoved = true
  }
}

/** A paragraph with an indent at the side it begins at, and the objects of that side its lines may stand beside: px, `indent` of its lines, `first` of the first one more, from `edge`. */
interface Indented { index: number; paragraph: HTMLElement; block: HTMLElement; isRight: boolean; indent: number; first: number; edge: number; objects: HTMLElement[] }
const LINE_INDENT = 'paged-line-indent'
/** The paragraphs indentFromObjects looks at. Read before the first layout: a margin asked for later lays all out. */
function indentedBeside(container: HTMLElement, floats: readonly HTMLElement[]): Indented[] {
  const found: Indented[] = [], number = (length: string) => length.endsWith('%') ? 0 : parseFloat(length) || 0
  const sides = floats.map(float => getComputedStyle(float).float)
  if (sides.length === 0) return found
  for (const paragraph of container.querySelectorAll<HTMLElement>('.paged-block > :is(p, h1, h2, h3, h4, h5, h6):not(.paged-empty-line)')) {
    const isBeside = paragraph.parentElement!.classList.contains('paged-beside')
    if (!isBeside && !paragraph.querySelector('[style*="float:"]')) continue
    const own = getComputedStyle(paragraph), isRight = own.direction === 'rtl', marker = paragraph.querySelector('.list-marker'), at = marker && getComputedStyle(marker)
    // (a border and the space to it are no indent: in LibreOffice they stand outside the lines' room)
    const border = number(isRight ? own.borderRightWidth : own.borderLeftWidth), indent = number(isRight ? own.marginRight : own.marginLeft) + (border > 0 ? 0 : number(isRight ? own.paddingRight : own.paddingLeft))
    const first = number(own.textIndent) + (at ? Math.min(0, number(isRight ? at.marginRight : at.marginLeft)) : 0), edge = Math.min(0, indent, indent + first)
    if (indent - edge < 0.5) continue
    const objects = floats.filter((float, i) => sides[i] === (isRight ? 'right' : 'left')
      && (paragraph.contains(float) || (isBeside && (float.compareDocumentPosition(paragraph) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0)))
    // (one that hangs may have no line beside an object of the other side)
    if (objects.length > 0 || (first < 0 && isBeside)) found.push({ index: found.length, paragraph, block: paragraph.parentElement!, isRight, indent, first, edge, objects })
  }
  return found
}

/** What indentFromObjects has put in the flow: its floats by their place, and the padding above of the paragraphs it moved down as it was. */
interface Indents { drawn: Map<string, HTMLElement>; paddings: Map<HTMLElement, number>; /** The column each was moved down in, and what goes on with it from there (null: nothing stands before it). */ sent: Map<HTMLElement, { column: number; head: Element | null }> }
function clearIndents(container: HTMLElement): Indents {
  for (const one of container.querySelectorAll(`.${LINE_INDENT}`)) one.remove()
  for (const one of container.querySelectorAll<HTMLElement>('.paged-text-below')) raiseText(one)
  return { drawn: new Map(), paddings: new Map(), sent: new Map() }
}

/**
 * Beside an object at the side a paragraph begins at, its lines begin with their indents from the object, a hanging first line and a number too (LibreOffice itrform2.cxx
 * SwTextFormatter::CalcFlyWidth: nAddMar, the line's left margin from the frame's, is added to the object's width; an outdent counts from the outermost line, getFramePrintArea().Left() < 0).
 * The browser begins them at the object, and a hanging line stood on it. A float without a drawing takes the indent's room beside the object, by its shape only where the paragraph's lines are; a
 * line's place moves the ones after it, so until nothing changes. An object that ends within the indent takes the first line only, where that hangs over it. No float stands higher than one
 * before it in the text: so one for the lines above each object that stands lower, before that object, and one for the lines beside and under the last. Nor does it reach back to where a shorter object
 * ended: the lines under that one have another, too wide for the room above them by a pixel, so that it goes down to there. Returns whether any has one.
 */
function indentFromObjects(container: HTMLElement, floats: readonly HTMLElement[], indented: readonly Indented[], { drawn, paddings, sent }: Indents, height: number, columns: FlowColumns): boolean {
  if (indented.length === 0) return false
  const { perPixel, units } = columns, left = new Map<string, number>()
  const length = (value: number) => Math.max(0, Math.round(value / perPixel * units)) / units
  /** A stretch of lines: screen px, `past`: the object's end, `end`: that of the indent, `limit`: where the objects of the other side begin, `limitAbove`: just above it; all inwards from the container's side `isRight`. */
  interface Band { top: number; bottom: number; past: number; end: number; limit: number; limitAbove: number }
  /** `far`: how far inwards the paragraph that holds it goes. */
  interface Place { put: (one: HTMLElement) => void; isRight: boolean; column: number; far: number; bands: Band[] }
  for (let round = 0; round < 4 * indented.length + 8; round++) {
    const goOn: Element[] = [], places = new Map<string, Place>(), downs = new Map<HTMLElement, number>(), box = container.getBoundingClientRect()
    const inwards = (x: number, isRight: boolean) => isRight ? box.right - x : x - box.left
    const styles = floats.map(float => getComputedStyle(float))
    const rects = floats.map(float => [...float.getClientRects()].filter(rect => rect.height > 0))
    const farOf = (paragraph: HTMLElement, column: number, area: Area, isRight: boolean) => {
      const own = getComputedStyle(paragraph), rect = [...paragraph.getClientRects()].find(one => one.height > 0 && area.of(one) === column)
      if (!rect) return Infinity
      const inside = (isRight ? [own.paddingLeft, own.borderLeftWidth] : [own.paddingRight, own.borderRightWidth]).reduce((sum, one) => sum + (parseFloat(one) || 0), 0) * perPixel
      return inwards(isRight ? rect.left : rect.right, isRight) - inside
    }
    for (const { index, paragraph, block, isRight, indent, first, edge, objects } of indented) {
      const area = areaOf(container, block, height, columns), pieces = [...paragraph.getClientRects()].filter(rect => rect.height > 0)
      if (pieces.length === 0) continue
      const own = getComputedStyle(paragraph), room = (...lengths: string[]) => lengths.reduce((sum, one) => sum + (parseFloat(one) || 0), 0) * perPixel
      const padding = isRight ? room(own.paddingRight, own.borderRightWidth) : room(own.paddingLeft, own.borderLeftWidth), other = isRight ? room(own.paddingLeft, own.borderLeftWidth) : room(own.paddingRight, own.borderRightWidth)
      const before = floats.flatMap((float, i) => {
        if (rects[i]!.length === 0 || (!paragraph.contains(float) && !(float.compareDocumentPosition(paragraph) & Node.DOCUMENT_POSITION_FOLLOWING))) return []
        const isEnd = styles[i]!.float === (isRight ? 'left' : 'right'), isBeside = objects.includes(float) && !isEnd      // (`lift` may have turned it to the other side)
        /** The room a float takes: its pieces, the space around it too. (Not where one is painted that is laid over others, `lift`: it takes none there.) */
        const taken = (rects: DOMRect[], style: CSSStyleDeclaration) => rects.map(rect => {
          const across = style.position === 'relative' ? room(style.left) : 0
          return across === 0 ? rect : new DOMRect(rect.x - across, rect.y, rect.width, rect.height)
        }).map((rect, at) => ({
          column: area.of(rect), top: rect.top - (at === 0 ? room(style.marginTop) : 0), bottom: rect.bottom + (at === rects.length - 1 ? room(style.marginBottom) : 0),
          from: isEnd ? inwards(isRight ? rect.right : rect.left, isRight) - room(isRight ? style.marginRight : style.marginLeft) : Infinity,
          past: isBeside ? inwards(isRight ? rect.left : rect.right, isRight) + room(isRight ? style.marginLeft : style.marginRight) : -Infinity }))
        // (one lifted beside others takes the rest of its width under them by a float of its own: lift)
        const under = float.nextElementSibling?.classList.contains('paged-line-under') ? float.nextElementSibling : null
        return [{ float, i, isOwn: paragraph.contains(float), pieces: [...taken(rects[i]!, styles[i]!), ...under ? taken([...under.getClientRects()].filter(rect => rect.height > 0), getComputedStyle(under)) : []] }]
      })
      pieces.forEach((piece, at) => {
        const column = area.of(piece), isLower = (one: typeof before[number]) => one.pieces[0]!.column > column || (one.pieces[0]!.column === column && one.pieces[0]!.top > piece.top + 0.5)
        const lines = inwards(isRight ? piece.right : piece.left, isRight) + padding, room = piece.width - padding - other
        let begin = piece.top, firstWord: number | null = null
        /** Where the objects of the other side begin at a height. */
        const limitAt = (y: number) => Math.min(...before.flatMap(one => one.pieces).filter(one => one.column === column && one.top < y && one.bottom > y).map(one => one.from))
        const standing = before.flatMap(one => one.pieces).filter(one => one.column === column && one.past > -Infinity)
        const lower = before.filter(one => one.isOwn || isLower(one))
        // a hanging line has its hang as room even where there is none beside the object: the text begins below it (CalcFlyWidth: bFullLine)
        if (at === 0 && first < 0 && !paragraph.querySelector('[style*="float:"]')) {
          for (;;) {
            const beside = before.flatMap(one => one.pieces).filter(one => one.column === column && one.top < begin + perPixel && one.bottom > begin + 0.5)
            const line = lines + first * perPixel, starts = Math.max(line, ...beside.filter(one => one.past > line).map(one => one.past + (indent + first - edge) * perPixel)), ends = Math.min(lines + room, ...beside.map(one => one.from))
            // (nor where its first word is wider than the room: the browser moves a line like that down itself, but counts the hang as room, and the word stood on the object)
            if (beside.length === 0 || ends - starts >= Math.max(LEAST_LINE * perPixel, Math.min(firstWord ??= firstWordWidth(paragraph), room + first * perPixel))) break
            begin = Math.min(...beside.map(one => one.bottom))
          }
          if (begin > piece.top) { if (!paddings.has(paragraph)) paddings.set(paragraph, parseFloat(own.paddingTop) || 0); downs.set(paragraph, paddings.get(paragraph)! + length(begin - piece.top)); sent.set(paragraph, { column, head: headOf(block, area.of, column) }) }
          // (moved down past its column's foot it stands in the next one, and needs no room there: it begins that one, or it would come back)
          const gone = sent.get(paragraph)
          if (gone && begin === piece.top && column > gone.column) { sent.delete(paragraph); if (gone.head) goOn.push(gone.head) }
        }
        for (let part = 0; part <= lower.length; part++) {
          const above = lower[part - 1], below = lower[part], top = Math.max(begin, above ? (above.pieces[0]!.column > column ? Infinity : above.pieces[0]!.column < column ? -Infinity : above.pieces[0]!.top) : -Infinity)
          const isBefore = !above?.isOwn && below !== undefined && !below.isOwn, key = isBefore ? `before ${below.i}` : above?.isOwn ? `after ${above.i}` : `in ${index}`
          // (at first as far as the object goes: the paragraph has all of its lines then, and the next round ends it with them. By the paragraph's end now it took a round for each line more)
          const lastLine = isBefore || drawn.has(key) || at < pieces.length - 1 ? piece.bottom : Infinity
          const bottom = Math.min(lastLine, below && below.pieces[0]!.column === column ? below.pieces[0]!.top : below && below.pieces[0]!.column < column ? -Infinity : Infinity)
          if (top >= bottom - 0.5) continue
          const beside = standing.filter(one => one.top < top + perPixel && one.bottom > top + 0.5), ends = [...new Set(beside.map(one => Math.min(one.bottom, bottom)))].sort((a, b) => a - b), bands: Band[] = []
          let from = top
          for (const to of ends) {
            const past = Math.max(...beside.filter(one => one.bottom >= to).map(one => one.past)), limit = limitAt(from + perPixel), limitAbove = limitAt(from - perPixel)
            if (past > lines) { const end = Math.min(past + (indent - edge) * perPixel, lines + room); if (end > past) bands.push({ top: from, bottom: to, past, end, limit, limitAbove }) }
            else if (at === 0 && from === begin && past > lines + Math.min(0, first) * perPixel) bands.push({ top: from, bottom: from + 1 / units * perPixel, past: lines, end: past + (indent - edge) * perPixel, limit, limitAbove })
            from = to
          }
          if (bands.length === 0) continue
          const known = places.get(key)
          if (known) { if (known.column === column && known.isRight === isRight) known.bands.push(...bands) }
          else places.set(key, { put: one => isBefore ? below.float.before(one) : above?.isOwn ? above.float.after(one) : paragraph.prepend(one), isRight, column, bands,
            far: farOf(isBefore ? below.float.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6') ?? paragraph : paragraph, column, area, isRight) })
        }
      })
    }
    /** The stretches of each place, one after the other: a new one where the object that ended reached further in than what is left (its `past`), which a float beside it does not reach. */
    const stretches: { key: string; place: Place; bands: Band[]; isFirst: boolean }[] = []
    for (const [key, place] of places) {
      const parts: Band[][] = []
      for (const band of place.bands) { const last = parts.at(-1); if (last && band.past > last[0]!.past - 0.5 * perPixel) last.push(band); else parts.push([band]) }
      parts.forEach((bands, i) => stretches.push({ key: i === 0 ? key : `${key} under ${i}`, place, bands, isFirst: i === 0 }))
    }
    // (in columns that balance an indent may send its own paragraph to where it needs none: once taken out and needed again, it stays)
    const wanted = new Set(stretches.map(one => one.key))
    for (const key of drawn.keys()) if (!wanted.has(key)) left.set(key, (left.get(key) ?? 0) + 1)
    const stays = (key: string) => (left.get(key) ?? 0) > 1
    let isSame = [...drawn.keys()].every(key => wanted.has(key) || stays(key))
    for (const [key, one] of drawn) if (!wanted.has(key) && !stays(key)) { one.remove(); drawn.delete(key) }
    /** The stretch above in the same place, and how far in its float goes. */
    let above: { one: HTMLElement; reaches: number } | null = null
    for (const [i, { key, place: { put, isRight, far }, bands, isFirst }] of stretches.entries()) {
      if (isFirst) above = null
      let one = drawn.get(key), least = 0
      const [begin] = bands as [Band]
      if (!isFirst) {
        // a pixel wider than the room above it
        if (!above) continue
        least = Math.min(far, begin.limitAbove) - above.reaches + perPixel
        if (least > Math.min(far, begin.limit) - begin.past) { if (one) { one.remove(); drawn.delete(key); isSame = false } above = null; continue }
      }
      // (where it begins: one that ran past the page's foot has a piece at the next one's top too)
      const at = one && firstRect(one), top = Math.min(at?.top ?? Infinity, begin.top), begins = at ? inwards(isRight ? at.right : at.left, isRight) : Math.max(...bands.map(band => band.past))
      if (!one) {
        one = container.ownerDocument.createElement('span')
        one.className = LINE_INDENT + (isRight ? ' paged-line-indent-right' : '')
        one.setAttribute('aria-hidden', 'true')
        const following = stretches[i + 1], next = following && !following.isFirst ? drawn.get(following.key) : undefined
        if (above) above.one.after(one); else if (next) next.before(one); else put(one)
        drawn.set(key, one)
        isSame = false
      }
      const widths = bands.map(band => length(band.end - begins)), widest = Math.max(length(least), ...widths), x = (width: number) => `${isRight ? widest - width : width}px`
      const corners = bands.flatMap((band, i) => [[0, band.top], [widths[i]!, band.top], [widths[i]!, band.bottom], [0, band.bottom]].map(([width, y]) => `${x(width!)} ${length(y! - top)}px`))
      const style = `width:${widest}px;height:${length(Math.max(...bands.map(band => band.bottom)) - top)}px;shape-outside:polygon(${corners.join(',')})`
      if (one.getAttribute('style') !== style) { one.setAttribute('style', style); isSame = false }
      above = { one, reaches: begins + widest * perPixel }
    }
    for (const { paragraph } of indented) {
      const down = downs.has(paragraph) ? `${downs.get(paragraph)}px` : ''
      if (paragraph.style.getPropertyValue(BELOW) === down) continue
      raiseText(paragraph)
      if (down) { paragraph.classList.add('paged-text-below'); paragraph.style.setProperty(BELOW, down) }
      isSame = false
    }
    for (const head of goOn) { beginNext(head); isSame = false }
    if (isSame) break
    forgetLayout(container)
  }
  return drawn.size > 0 || indented.some(({ paragraph }) => paragraph.classList.contains('paged-text-below'))
}
/** Room that is less than this counts as none, px (LibreOffice: MINLAY, 23 twips). */
const LEAST_LINE = 23 / 15
const BELOW = '--paged-text-below'
/** The paragraph's text begins at its top again. */
/** The width of a paragraph's first word, screen px. */
function firstWordWidth(paragraph: HTMLElement): number {
  const range = paragraph.ownerDocument.createRange()
  let width = 0
  for (const { node } of textOf(paragraph)) {
    if (isIn(node.parentElement, paragraph, OUT_OF_FLOW)) continue
    const from = width > 0 ? 0 : node.data.search(/\S/)
    if (from < 0) continue
    const space = node.data.slice(from).search(/\s/)
    range.setStart(node, from); range.setEnd(node, space < 0 ? node.data.length : from + space)
    for (const rect of range.getClientRects()) width += rect.width
    if (space >= 0) break
  }
  return width
}

function raiseText(paragraph: HTMLElement): void {
  paragraph.classList.remove('paged-text-below'); paragraph.style.removeProperty(BELOW)
  if (paragraph.getAttribute('class') === '') paragraph.removeAttribute('class')
  if (paragraph.getAttribute('style') === '') paragraph.removeAttribute('style')
}

/**
 * A drawn page's objects as the measurer left them, and its end: before the line of `end`, where an object of that line did not fit. `next`: where the next page begins (null: with the document).
 * `ends`: the sections of columns that end on the page, as high as the measurer made them; the others go on past it.
 */
export function fitPage(container: HTMLElement, height: number, columns: FlowColumns, end: LineBreak | null, next: Pick<PageStart, 'block' | 'offset'> | null, ends: readonly ColumnsHeight[]): void {
  const isInColumns = end !== null && end.block.parentElement!.closest('.paged-columns') !== null, sections = columnsWithObjects(container)
  if (sections.length > 0) {
    for (const wrapper of sections) { const last = lastBlockOf(wrapper); setColumns(wrapper, ends.find(one => one.block === last)?.height ?? null) }
    takeLayoutBack(container)
    endPagesInColumns(container)
  }
  // first the objects, as the measurer has them: a line sent on before them took the one above along, with its object. (Not those after the page's end; in columns these too: their height goes by it)
  const last = next && container.querySelector<HTMLElement>(`:scope > .paged-block[data-block="${next.offset > 0 ? next.block : next.block - 1}"]`)
  fitFloats(container, height, columns, isInColumns ? null : end, false, last)
  if (!end && next && next.offset > 0 && isTextOffset(next.offset)) {
    // the line the next page begins with stands here all the same: Chromium sends the last line that has room beside an object on with a single one after it (widows) or keeps it, by how the
    // flow was laid out before (147 and 131, a screen at 125 %)
    const block = container.querySelector<HTMLElement>(`:scope > .paged-block[data-block="${next.block}"]`), first = block?.querySelector('table') ? null : block && firstLetterFrom(block, next.offset)
    if (block && first && columns.of(first) === 0) end = { block, offset: next.offset }
  }
  if (!end) return
  if (!isInColumns) {
    end.block.classList.add('paged-ends-inside')
    breakLine(container, end, height, columns)
    forgetLayout(container)
    return
  }
  const area = areaOf(container, end.block, height, columns), first = firstLetterFrom(end.block, end.offset) ?? firstRect(end.block), at = first ? area.of(first) : area.count
  if (at < area.count) { end.block.classList.add('paged-ends-inside'); moveOn(end, area.count - at) }
}

/**
 * Makes the line that begins at `offset` go to the next column, whatever room there is: something too high for the room left, without width, stands at its beginning, tied to its first
 * letter. The line before it stays as it was: it ended there already, inside its paragraph, after the same letter. No text, so every offset in the block stays.
 */
export function breakLine(container: HTMLElement, { block, offset }: LineBreak, height: number, columns: FlowColumns): HTMLElement {
  const first = firstLetterFrom(block, offset), isHere = first !== null && columns.of(first) === 0
  const down = isHere ? (Math.min(first.top, endBefore(block, offset, rect => columns.of(rect) === 0) ?? first.top) - container.getBoundingClientRect().top) / columns.perPixel : 0
  return putMover(block, offset, heightPastRoom(first, height, down, columns.perPixel))
}

/**
 * Higher than the room under `down`, by half a line: enough for a letter that begins below its line's top; at most by half of what stands above, so that it fits in the next column whatever
 * else its line holds. (By a whole line or more, Chromium 131 took the line before along where the line held an object.)
 */
function heightPastRoom(letter: DOMRect | null, height: number, down: number, perPixel: number): number {
  const above = Math.max(0, down)
  return height - above + Math.min(above / 2, (letter ? letter.height / perPixel : above) / 2)
}

/**
 * Where what stands before the line at `offset` ends: the last letter before it in its block, or the block's top (null: neither in that column). The line itself may stand far lower, pushed down
 * by objects that go with it: without them it would fit higher up, and stay.
 */
function endBefore(block: HTMLElement, offset: number, isHere: (rect: DOMRect) => boolean): number | null {
  const before = textBeforeStart(offset)
  for (const { node, start } of [...textOf(block)].reverse()) {
    if (start >= before || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = Math.min(node.data.length, before - start) - 1; i >= 0; i--) {
      const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null
      if (rect) return isHere(rect) ? rect.bottom : null
    }
  }
  return [...block.getClientRects()].find(isHere)?.top ?? null
}

/** The objects that begin the line that goes: not on this page. Left there, Chromium 131 ends a line between them and the line's first letter, and the mover stays with the line before. */
const GOES_ALONG = 'paged-line-object'

function putMover(block: HTMLElement, offset: number, height: number): HTMLElement {
  const mover = block.ownerDocument.createElement('span')
  mover.className = 'paged-line-moves'
  mover.setAttribute('aria-hidden', 'true')
  mover.appendChild(block.ownerDocument.createElement('span')).style.height = `${height}px`
  const place = lineStart(block, textBeforeStart(offset))
  // (a line without a letter is its object's alone: that names the next page's start)
  if (place) for (const float of block.querySelectorAll('[style*="float:"]')) {
    if (!isObjectBesideText(float)) continue
    const isAfter = (place.node.compareDocumentPosition(float) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
    if (isAfter && !shownBetween(block, place, float)) float.classList.add(GOES_ALONG)
  }
  if (!place) { (block.querySelector('p, h1, h2, h3, h4, h5, h6') ?? block.firstElementChild ?? block).prepend(mover); return mover }
  if (/\p{P}/u.test(place.node.data[place.at - 1]!)) mover.classList.add('paged-line-moves-mark')
  if (place.at < place.node.data.length) place.node.splitText(place.at)
  place.node.after(mover)
  return mover
}

/** Whether a letter of the block's lines stands after `place` and before the object. */
function shownBetween(block: HTMLElement, place: { node: Text; at: number }, float: Element): boolean {
  for (const { node } of textOf(block)) {
    if (!(node.compareDocumentPosition(float) & Node.DOCUMENT_POSITION_FOLLOWING)) return false
    if (isIn(node.parentElement, block, OUT_OF_FLOW) || (node !== place.node && (place.node.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_PRECEDING) !== 0)) continue
    if (SHOWN.test(node === place.node ? node.data.slice(place.at) : node.data)) return true
  }
  return false
}

/** Takes `putMover`'s mover out again. */
function removeMover(mover: HTMLElement): void {
  for (const object of mover.closest('.paged-block')!.querySelectorAll(`.${GOES_ALONG}`)) object.classList.remove(GOES_ALONG)
  const parent = mover.parentNode!
  mover.remove(); parent.normalize()
}

/**
 * What begins the next column when the line at `offset` goes there: that line, or what the browser takes along with it (a heading kept with it, a line that would stay alone).
 * Asked with `breakLine`'s mover, which then goes: it would make the line as high as itself, and here the column it comes to is on the same page.
 */
function firstOfNext(block: HTMLElement, offset: number, line: DOMRect, area: Area, at: number, perPixel: number, settle: () => void): LineBreak {
  const mover = putMover(block, offset, heightPastRoom(line, area.height, (Math.min(line.top, endBefore(block, offset, rect => area.of(rect) === at) ?? line.top) - area.top) / perPixel, perPixel))
  settle()
  let first: LineBreak = { block, offset }
  for (let one: HTMLElement | null = block; one?.classList.contains('paged-block'); one = one.previousElementSibling as HTMLElement | null) {
    const begins = beginsPast(one, one === block ? offset : Infinity, area, at)
    if (begins === null) break
    first = { block: one, offset: begins }
    if (begins > 0) break
  }
  removeMover(mover)
  return first
}

/** The offset of the block's first letter past the column `at`, 0 where all of the block is past it, null where nothing before `offset` is. */
function beginsPast(block: HTMLElement, offset: number, area: Area, at: number): number | null {
  let found = offset === Infinity ? null : offset
  for (const { node, start } of [...textOf(block)].reverse()) {
    if (start >= offset || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = Math.min(node.data.length, offset - start) - 1; i >= 0; i--) {
      const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null
      if (!rect) continue
      if (area.of(rect) <= at) return found
      found = start + i
    }
  }
  // no letter before it in the column: all of the block, unless a picture stands there
  for (const media of block.querySelectorAll(MEDIA)) if (!isIn(media, block, OUT_OF_FLOW)) for (const rect of media.getClientRects()) if (rect.height > 0 && area.of(rect) <= at) return found
  if (offset !== Infinity) return 0
  const first = firstRect(block)
  return first && area.of(first) > at ? 0 : found
}

/** Makes the line that begins at `offset` go on by `passed` columns of its section: a column's end for each. No text, so every offset in the block stays. */
function moveOn({ block, offset }: LineBreak, passed: number): void {
  const document = block.ownerDocument, ends = Array.from({ length: passed }, () => {
    const end = document.createElement('span')
    end.className = 'paged-line-on'
    end.setAttribute('aria-hidden', 'true')
    return end
  })
  const place = offset > 0 ? lineStart(block, textBeforeStart(offset)) : null
  if (!place) { block.before(...ends); return }
  // the line before it is the last of its box now, and stays justified: something as wide as the line after it, in the room the line that goes leaves
  if (document.defaultView!.getComputedStyle(place.node.parentElement!).textAlign === 'justify' || place.node.parentElement!.closest(`.${LEVEL}`)) {
    const wide = document.createElement('span')
    wide.className = 'paged-line-full'
    wide.setAttribute('aria-hidden', 'true')
    ends.unshift(wide)
  }
  if (place.at < place.node.data.length) place.node.splitText(place.at)
  place.node.after(...ends)
}

/**
 * Whether a letter's line does not fit above `foot`, though it stands there: a browser that tells rows at a wrong place (pagedFlow.ts misplacesRows), in rows tied by a cell over several of them, now and then leaves such a line at the
 * foot of its cell, its paragraph in two pieces (Chromium 131). By the line's box, not the letter's: those of an exact line may reach over its end. Lengths of the page, no zoom.
 */
export function hangsOverFoot(top: number, bottom: number, parent: Element | null, foot: number): boolean {
  if (bottom <= foot + 1) return false
  const lineHeight = parent ? Math.min(bottom - top, parseFloat(parent.ownerDocument.defaultView!.getComputedStyle(parent).lineHeight) || Infinity) : bottom - top
  return (top + bottom + lineHeight) / 2 > foot + 1
}

/** Sends such lines of the drawn page's last table on, as the measurer has them (pagedMeasurer splitStart begins the next page with them). */
export function sendHangingLinesOn(container: HTMLElement, block: HTMLElement, height: number, columns: FlowColumns): void {
  const { top } = container.getBoundingClientRect(), inPage = (y: number) => (y - top) / columns.perPixel
  const cells = [...block.querySelectorAll<HTMLElement>('td, th')].filter(cell => (cell.closest('tbody')?.rows.length ?? 1) > 1 && !cell.querySelector('table') && !cell.closest('.paged-repeated-header')
    && [...cell.getClientRects()].some(rect => columns.of(rect) === 0 && inPage(rect.bottom) >= height - 1))
  const found: LineBreak[] = []
  for (const { node, start } of textOf(block)) {
    const cell = node.parentElement!.closest<HTMLElement>('td, th')
    if (!cell || !cells.includes(cell) || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = 0; i < node.data.length; i++) {
      const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null
      if (!rect || columns.of(rect) !== 0 || !hangsOverFoot(inPage(rect.top), inPage(rect.bottom), node.parentElement, height)) continue
      found.push({ block, offset: start + i })
      cells.splice(cells.indexOf(cell), 1)                                            // (one line of a cell: what is after it goes with it)
      break
    }
  }
  for (const line of found.reverse()) moveOn(line, 1)
}

/** An object in a line of its own that no page holds under its line. */
const TOO_LOW = 'paged-object-too-low'
/**
 * Marks the objects in a line of their own whose offset below it and height together are more than the page's: the next column does not hold them either, so they stay where they are and
 * go on there, instead of moving whole (pagedFlow.ts break-inside). LibreOffice keeps such an object on its anchor's page and lifts it only where the text does not run through it
 * (anchoredobjectposition.cxx ImplAdjustVertRelPos, anchoredobject.cxx IsDraggingOffPageAllowed). By the file's lengths alone, so that the measurer and the page agree.
 * `pagePoints`: the page's height.
 */
export function markObjectsTooLow(block: HTMLElement, html: string, pagePoints: number): void {
  if (!Number.isFinite(pagePoints) || !html.includes('display:block;margin:')) return
  const points = (value: string) => /^[\d.]+pt$/.test(value) ? parseFloat(value) : NaN
  for (const object of block.querySelectorAll<HTMLElement>(':is(.word-shape, .text-box)[style*="display:block;margin:"][style*="margin-top:"]')) {
    // (one higher than the page by itself is cut there, as before; NaN: a height the browser finds)
    const height = points(object.style.height)
    if (height <= pagePoints && points(object.style.marginTop) + height > pagePoints) object.classList.add(TOO_LOW)
  }
}

/** Draws the object `by` px of the page further to the right; its room in the text stays. */
export function moveAcross(object: HTMLElement, by: number): void {
  if (!object.hasAttribute(OWN_STYLE)) object.setAttribute(OWN_STYLE, object.getAttribute('style') ?? '')
  Object.assign(object.style, { position: 'relative', left: `${(parseFloat(object.style.left) || 0) + by}px` })
}

/** The objects and lines as they were before `lift`, `breakLine` and `moveOn`. */
function takeObjectsBack(copy: Element): void {
  for (const begins of copy.querySelectorAll('.paged-begins-on')) begins.remove()
  for (const mover of copy.querySelectorAll(`.paged-line-moves, .paged-line-on, .paged-line-full, .paged-line-under, .${LINE_INDENT}`)) { const parent = mover.parentNode!; mover.remove(); parent.normalize() }
  for (const text of copy.querySelectorAll<HTMLElement>('.paged-text-below')) raiseText(text)
  for (const object of copy.querySelectorAll(`.${GOES_ALONG}`)) object.classList.remove(GOES_ALONG)
  for (const float of copy.querySelectorAll(`[${OWN_STYLE}]`)) { float.setAttribute('style', float.getAttribute(OWN_STYLE)!); float.removeAttribute(OWN_STYLE) }
}

/** Takes out of a copy of a drawn block what `lift`, `breakLine` and `moveOn` added, and buildFlow for them (markObjectsTooLow). */
export function removeFloatDrawing(copy: Element): void {
  takeObjectsBack(copy)
  for (const object of copy.querySelectorAll(`.${TOO_LOW}`)) object.classList.remove(TOO_LOW)
}

/** Whether a drawn block holds something of these for its page alone. */
export const hasFloatDrawing = (block: Element) => block.querySelector(`.paged-line-moves, .paged-line-on, .${LINE_INDENT}, .paged-text-below, [${OWN_STYLE}]`) !== null

const isIn = (element: Element | null, container: Element, selector: string) => { const found = element?.closest(selector); return found !== null && found !== undefined && container.contains(found) }

function firstRect(element: Element): DOMRect | null {
  for (const rect of element.getClientRects()) if (rect.width > 0 || rect.height > 0) return rect
  return null
}

/** Where the object ends: Chromium 131 cuts one higher than its column in pieces, 147 leaves it whole. One that may split (an .odt frame) goes on by itself: where it begins. */
function placeOfFloat(float: HTMLElement, area: Area): number | null {
  const rect = float.closest('.text-box-splits') ? firstRect(float) : [...float.getClientRects()].reverse().find(piece => piece.width > 0 || piece.height > 0), side = float.ownerDocument.defaultView!.getComputedStyle(float).float
  return rect ? area.of(rect, side === 'right' || side === 'inline-end' ? 'right' : 'left') : null
}

/** The box of a letter, null where it has none. */
function letterRect(node: Text, index: number): DOMRect | null {
  const range = node.ownerDocument.createRange()
  range.setStart(node, index); range.setEnd(node, index + 1)
  const rect = range.getClientRects()[0]
  return rect && rect.height > 0 && rect.width > 0 ? rect : null
}

/** Block's text nodes with their places, as page starts count them (pagedMeasurer textNodes). */
function* textOf(block: Element): Generator<{ node: Text; start: number }> {
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT)
  for (let start = 0, node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    if (isIn(node.parentElement, block, 'style, script, .paged-repeated-header')) continue
    yield { node, start }
    start += node.data.length
  }
}

/**
 * Whether an object placed on the page is of the pages before the one that begins at `start` or of that and those after it, by the letters: its line's place may be at both pages' edge. One between
 * the last letter of the page before and the first of this goes with the first, or with the page before where a line break stands between them: LibreOffice, the frame that holds its anchor character
 * (anchoredobject.cxx SwAnchoredObject::FindAnchorCharFrame). Null: the page begins in another block or not with a letter; nor of a cell, where the letters of one beside it do not tell what a
 * page showed of it.
 */
export function sideOfStart(object: HTMLElement, { block, offset }: { block: number; offset: number }): 'before' | 'after' | null {
  const own = object.closest<HTMLElement>('.paged-block')
  if (offset === 0 || !isTextOffset(offset) || !own || Number(own.dataset.block) !== block || object.closest('td, th')) return null
  const begins = textBeforeStart(offset)
  for (const { node, start } of textOf(own)) {
    if (isIn(node.parentElement, own, OUT_OF_FLOW)) continue
    const isAfter = (object.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0, at = Math.max(0, begins - start)
    if (isAfter && SHOWN.test(node.data.slice(0, at))) return 'before'
    if (!SHOWN.test(node.data.slice(at))) continue
    if (!isAfter) return 'after'
    const isBetween = (one: Element) => (object.compareDocumentPosition(one) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0 && (one.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
    return [...own.querySelectorAll(BREAKING + ', br')].some(isBetween) ? 'before' : 'after'
  }
  return 'before'
}

/** Whether an object is of the line `end` or after it. */
function isAfterStart(float: HTMLElement, { block, offset }: LineBreak): boolean {
  const own = float.closest('.paged-block')!
  return own === block ? offset === 0 || sideOfStart(float, { block: Number(block.dataset.block), offset }) === 'after' : (block.compareDocumentPosition(own) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
}

/** The box of the block's first letter from `offset` on. */
function firstLetterFrom(block: HTMLElement, offset: number): DOMRect | null {
  for (const { node, start } of textOf(block)) {
    if (start + node.data.length <= offset || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = Math.max(0, Math.ceil(offset) - start); i < node.data.length; i++) { const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null; if (rect) return rect }
  }
  return null
}

/** Where the line with the letter at `offset` begins: after the last letter before it and what belongs to that (its blanks may stand in the next run), before the line's objects. Null: at the block's beginning. */
function lineStart(block: HTMLElement, offset: number): { node: Text; at: number } | null {
  let place: { node: Text; at: number } | null = null
  for (const { node, start } of textOf(block)) {
    if (isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    const own = Math.max(0, Math.min(node.data.length, offset - start))
    let at = own
    while (at > 0 && !SHOWN.test(node.data[at - 1]!)) at--
    if (at > 0) place = { node, at }
    else if (!place && start >= offset) return null
    if (own === node.data.length && start + own < offset) continue
    let after = at > 0 ? at : 0
    while (after < node.data.length && TRAILING.test(node.data[after]!)) after++
    if (place && after > 0) place = { node, at: after }
    if (after < node.data.length && start + after >= offset) break
  }
  return place
}

/**
 * What stands on the line the object is anchored on: the letter, picture or line end after it, or before it where a page or column ends or the text does; a paragraph of objects
 * alone: its own box. Null: right after a picture or shape in a line of its own, where no line is. (LibreOffice frmcrsr.cxx SwTextFrame::GetFrameAtOfst: the frame that holds
 * the anchor's character.)
 */
function anchorRect(float: HTMLElement, block: HTMLElement): DOMRect | null {
  const { getComputedStyle } = block.ownerDocument.defaultView!
  /** Whether it is, or stands in, a box of its own among the lines. */
  const isOwnBox = (element: Element) => {
    const box = element.closest('.word-shape, .text-box')?.closest('.word-shape') ?? element.closest('.text-box') ?? (element.matches(MEDIA) ? element : null)
    return box !== null && block.contains(box) && !/^inline/.test(getComputedStyle(box).display)
  }
  for (const isAfter of [true, false]) {
    const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
    walker.currentNode = float
    for (let node = isAfter ? walker.nextNode() : walker.previousNode(); node; node = isAfter ? walker.nextNode() : walker.previousNode()) {
      const element = node.nodeType === Node.TEXT_NODE ? node.parentElement! : node as Element
      if (float.contains(node) || isIn(element, block, `${OUT_OF_FLOW}, .paged-line-on, .paged-line-full`)) continue
      if (isOwnBox(element)) { if (isAfter) break; return null }
      if (node.nodeType === Node.TEXT_NODE) {
        const { data } = node as Text
        for (let n = 0; n < data.length; n++) {
          const i = isAfter ? n : data.length - 1 - n, rect = SHOWN.test(data[i]!) ? letterRect(node as Text, i) : null
          if (rect) return rect
        }
      } else if (element.matches(BREAKING)) {
        if (isAfter) break
        const rect = firstRect(element)
        if (rect) return rect
        break
      } else if (element.matches(`br, ${MEDIA}`)) { const rect = firstRect(element); if (rect) return rect }
    }
  }
  return firstRect(float.closest('p, h1, h2, h3, h4, h5, h6') ?? block)
}

/** The first letter's offset of the line `anchor` stands on, and the letter before it (null: it is the block's first line). */
function lineOf(float: HTMLElement, block: HTMLElement, anchor: DOMRect, area: Area): { offset: number; before: DOMRect | null } {
  const runs = [...textOf(block)].filter(({ node }) => float.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_PRECEDING && SHOWN.test(node.data) && !isIn(node.parentElement, block, OUT_OF_FLOW))
  const at = area.of(anchor)
  let offset = -1
  for (const { node, start } of runs.reverse()) for (let i = node.data.length - 1; i >= 0; i--) {
    if (!SHOWN.test(node.data[i]!)) continue
    const rect = letterRect(node, i)
    if (!rect) continue
    // on the line by its middle: a raised letter's top, and an exact line's, reach over the one above
    if (area.of(rect) < at || (rect.top + rect.bottom) / 2 <= anchor.top) return { offset: offset >= 0 ? offset : start + i + 1, before: rect }
    offset = start + i
  }
  return { offset: 0, before: null }
}

/** Whether the line's column shows anything above it that no float is: the block's line before it, a picture or table, or a block above. */
function isShownAbove(container: HTMLElement, block: HTMLElement, before: DOMRect | null, float: HTMLElement, area: Area, at: number, top: number): boolean {
  const isHere = (rect: DOMRect | null | undefined) => rect !== null && rect !== undefined && rect.height > 0 && area.of(rect) === at && rect.bottom > top + 1
  if (isHere(before)) return true
  const showsMedia = (one: Element) => [...one.querySelectorAll(MEDIA)].some(media => !isIn(media, one, OUT_OF_FLOW)
    && (one !== block || (float.compareDocumentPosition(media) & Node.DOCUMENT_POSITION_PRECEDING) !== 0) && [...media.getClientRects()].some(isHere))
  if (showsMedia(block)) return true
  for (let above = block.previousElementSibling; above && container.contains(above); above = above.previousElementSibling) {
    if (above.classList.contains('paged-kept')) return true
    const last = [...textOf(above)].filter(({ node }) => SHOWN.test(node.data) && !isIn(node.parentElement, above, OUT_OF_FLOW)).at(-1)?.node
    if (last) for (let i = last.data.length - 1; i >= 0; i--) if (SHOWN.test(last.data[i]!)) { const rect = letterRect(last, i); if (rect) { if (isHere(rect)) return true; break } }
    if (showsMedia(above)) return true
  }
  return false
}

/**
 * Whether a paragraph stays in the column above a block that went on with what is kept with it, an empty one too: they may go then, and begin the next page (LibreOffice flowfrm.cxx
 * SwFlowFrame::IsKeepFwdMoveAllowed: with any frame before the kept ones). Lifted instead, the object covered the kept paragraph.
 */
function isBlockAbove(block: HTMLElement, area: Area, at: number): boolean {
  for (let above = block.previousElementSibling; above; above = above.previousElementSibling) {
    const last = above.matches('.paged-block, .paged-kept, .paged-columns') ? [...above.getClientRects()].filter(rect => rect.height > 0).at(-1) : undefined
    if (last) { if (area.of(last) <= at) return area.of(last) === at }
  }
  return false
}

/** The object's height with its space below, all its pieces together. */
const outerHeight = (float: HTMLElement, perPixel: number) => [...float.getClientRects()].reduce((sum, rect) => sum + rect.height, 0) / perPixel
  + (parseFloat(float.ownerDocument.defaultView!.getComputedStyle(float).marginBottom) || 0)

/**
 * The height of an object that only shows where its line stands: one layout unit, the least a float may take with its margins. One that takes none, below one that leaves it no room and close to
 * the page's foot, with a line after it, Chromium (131 and 147) never ends laying out.
 */
const leastHeight = (units: number) => `${1.25 / units}px`

/**
 * The least an object in columns takes with its margins, in layout units: its line's height, but for a unit (the line may end at the column's very foot). The line stands beside it all the same.
 * In columns Chromium (131 and 147) never ends laying out where an object leaves less than a line's room at the foot, one after it fits in there, and a line comes after both. So it takes
 * no less than that line. Our own way round the browser (NOTES.md): LibreOffice has no such need.
 */
function leastTaken(float: HTMLElement, units: number): number {
  if (!float.closest('.paged-columns')) return 1
  const { lineHeight, fontSize } = float.ownerDocument.defaultView!.getComputedStyle(float.parentElement!)
  return Math.max(1, wholeUnits(parseFloat(lineHeight) || parseFloat(fontSize), units) - 1)
}

/** An object after another one in its paragraph, in columns, takes its line's height (`leastTaken`). Before the first layout: that one would not end. */
function takeLine(float: HTMLElement, units: number): void {
  if (!float.closest('.paged-columns')) return
  const others = [...float.closest('p, h1, h2, h3, h4, h5, h6, .paged-block')!.querySelectorAll<HTMLElement>(FLOATS)]
  if (others[0] === float) return
  const style = float.ownerDocument.defaultView!.getComputedStyle(float), below = parseFloat(style.marginBottom) || 0
  const taken = wholeUnits((parseFloat(style.marginTop) || 0) + parseFloat(style.height) + below, units), least = leastTaken(float, units)
  if (!(taken < least)) return
  if (!float.hasAttribute(OWN_STYLE)) float.setAttribute(OWN_STYLE, float.getAttribute('style') ?? '')
  float.style.marginBottom = `${(wholeUnits(below, units) + least - taken + 0.25) / units}px`
}

/** Whether the object, with an offset below its line, fits in its column right under the line's top. */
function fitsUnderLine(float: HTMLElement, area: Area, at: number, { perPixel, units }: FlowColumns, settle: () => void): boolean {
  if (!(parseFloat(float.ownerDocument.defaultView!.getComputedStyle(float).marginTop) > 0)) return false
  const own = float.getAttribute('style'), tall = outerHeight(float, perPixel), least = leastTaken(float, units)
  Object.assign(float.style, { width: `${float.getClientRects()[0]!.width / perPixel}px`, boxSizing: 'border-box', aspectRatio: 'auto', minHeight: '0', height: leastHeight(units), marginTop: '0', ...(least > 1 ? { marginBottom: `${least / units}px` } : {}) })
  settle()
  const fits = placeOfFloat(float, area) === at && Math.round((float.getBoundingClientRect().top - area.top) / perPixel * units) + Math.round(tall * units) <= area.room
  if (own === null) float.removeAttribute('style'); else float.setAttribute('style', own)
  // (one that fits is lifted next, and that asks anew before it reads a place)
  if (!fits) settle()
  return fits
}

/** So many lines of an object's own paragraph stand at its foot, where it leaves them no room (`lift`): those that keep together, orphans and widows of two. */
const OWN_LINES = 4
/** The object moved up until it ends at the page's foot, not above its column's top; one higher than the column is cut at its foot. */
function lift(float: HTMLElement, area: Area, at: number, { perPixel, units }: FlowColumns, settle: () => void): void {
  const style = float.ownerDocument.defaultView!.getComputedStyle(float), above = parseFloat(style.marginTop) || 0, below = parseFloat(style.marginBottom) || 0
  const isRight = style.float === 'right' || style.float === 'inline-end', left = parseFloat(style.marginLeft) || 0, right = parseFloat(style.marginRight) || 0
  // (Chromium 131 cuts one higher than the page: its width is a piece's, its height all pieces')
  const { width } = float.getClientRects()[0]!, wide = Math.round(width / perPixel * units), own = float.getAttribute('style') ?? '', tall = outerHeight(float, perPixel)
  if (!float.hasAttribute(OWN_STYLE)) float.setAttribute(OWN_STYLE, own)
  // in the browser's whole layout units: a rectangle far down the strip is told only to a thousandth of a pixel, and a length is cut to a whole unit. Read so, an object as high as
  // its column stood a unit too low for it (a screen at 125 %: 1/80 px), and at 90 % one was a unit narrower on the page than measured: a word fitted beside it there alone
  const least = leastTaken(float, units), belowUnits = wholeUnits(below, units)
  const { room } = area, high = Math.round(tall * units), offset = wholeUnits(above, units), isCut = high > room
  /** A length of whole units (a quarter more, which the browser cuts off: never one less). */
  const px = (whole: number) => `${(whole + Math.sign(whole) / 4) / units}px`
  /** Placed by the line it stands at, with `sides`: its margins at the sides. Returns that line, in layout units below the column's top. */
  const place = (sides: Partial<CSSStyleDeclaration>): number => {
    // the line: as wide, with next to no height and no space above
    float.setAttribute('style', own)
    Object.assign(float.style, { boxSizing: 'border-box', width: px(wide), aspectRatio: 'auto', minHeight: '0', height: leastHeight(units), marginTop: '0' }, belowUnits + 1 < least ? { marginBottom: px(least - 1) } : {}, sides)
    settle()
    const line = Math.round((float.getBoundingClientRect().top - area.top) / perPixel * units)
    if (isCut) Object.assign(float.style, float.matches('img') ? { objectFit: 'cover', objectPosition: 'top' } : { overflow: 'clip' }, { height: px(room), marginBottom: '0' })
    else { float.setAttribute('style', own); Object.assign(float.style, sides) }
    // (a unit more: never a hair too low)
    const down = offset - Math.min(line + offset, Math.max(0, line + offset + Math.min(high, room) - room + 1))
    // below its line by an offset, the room above it kept free under it: Chromium 147 moves one with a large margin on though it fits (at-char-image-copy.odt)
    Object.assign(float.style, down > 0 ? { position: 'relative', top: px(down), marginTop: '0', marginBottom: px((isCut ? 0 : belowUnits) + down) } : { marginTop: px(down) })
    // lifted by its whole height (its line stands at the foot): a layout unit is left of it (leastHeight), in columns its line's height (leastTaken)
    const left = Math.min(high, room) + down
    if (left < least) float.style.marginBottom = px((isCut ? 0 : belowUnits) + (down > 0 ? down : 0) + least - left)
    settle()
    return line
  }
  /** What it covers, its margins too, of the room the others leave there, in layout units: the text goes round this much more (LibreOffice: round one object of the line after the other, itrform2.cxx CalcFlyWidth, txtfly.cxx SwTextFly::ForEach). */
  const takenBesideOthers = (): number => {
    const box = pieceHere(), leftEdge = () => { const rect = firstRect(float); return rect && rect.left - (parseFloat(getComputedStyle(float).marginLeft) || 0) * perPixel }
    if (!box) return 0
    // (nothing wide, it stands at the end of the room on its side; where it goes on as high as it is, asked with next to no height)
    if (placeOfFloat(float, area) !== at) { Object.assign(float.style, { height: leastHeight(units), marginTop: '0', marginBottom: px(least - 1) }); settle() }
    const here = leftEdge()
    float.style.cssFloat = isRight ? 'left' : 'right'
    settle()
    const there = leftEdge()
    if (here === null || there === null) return 0
    const whole = (left + right) * perPixel + width, from = Math.max(isRight ? there : here, isRight ? box.right - whole : box.left), to = Math.min(isRight ? here : there, isRight ? box.right : box.left + whole)
    return Math.max(0, Math.floor((to - from) / perPixel * units + 0.01))
  }
  /** The piece of its paragraph in its column. */
  const pieceHere = () => [...float.closest('p, h1, h2, h3, h4, h5, h6, .paged-block')!.getClientRects()].find(rect => area.of(rect) === at)
  const ownSide = isRight ? wholeUnits(right, units) : wholeUnits(left, units)
  /** It takes no more than this of the line's width, whatever it covers. */
  const taking = (width: number): Partial<CSSStyleDeclaration> => isRight ? { marginLeft: px(width - wide - ownSide) } : { marginRight: px(width - wide - ownSide) }
  /** Another object of the column ends at `line` or below: it may stand under that one alone, not at its own line. */
  const isUnderAnother = (line: number) => [...containerOf(float.closest('.paged-block')!).querySelectorAll<HTMLElement>(FLOATS)].some(other => other !== float && !float.contains(other) && [...other.getClientRects()].some(rect =>
    rect.height > 0 && area.of(rect) === at && (rect.bottom - area.top) / perPixel * units + (parseFloat(getComputedStyle(other).marginBottom) || 0) * units > line - 1))
  /** No line of its paragraph has room beside it: its text begins the next column. (Chromium 131 takes an object there with the first of them.) */
  const end = float.ownerDocument.createElement('span')
  const sendTextOn = () => {
    end.className = 'paged-line-on'
    end.setAttribute('aria-hidden', 'true')
    float.after(end)
    settle()
  }
  const hasTextBefore = () => {
    const block = float.closest<HTMLElement>('.paged-block')!
    return [...textOf(block)].some(({ node }) => SHOWN.test(node.data) && float.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_PRECEDING && !isIn(node.parentElement, block, OUT_OF_FLOW))
  }
  const line = place({})
  if (placeOfFloat(float, area) === at) {
    // (lifted from under another, the text would go round its foot only)
    const isLifted = line + offset + Math.min(high, room) > room
    if (!isLifted || !isUnderAnother(line)) return
    const ownLine = place(taking(0))
    if (ownLine >= line) { place({}); return }
  }
  else if (area.wrapper) {
    const wanted = Math.min(room, line + offset + high) / units
    if (wanted > area.wrapper.getBoundingClientRect().height / perPixel) heightWanted.set(area.wrapper, Math.max(wanted, heightWanted.get(area.wrapper) ?? 0))
  }
  // no width left beside the page's other objects: at its own side of the column over what stands there, not on a page of its own (LibreOffice: tocntntanchoredobjectposition.cxx
  // CalcOverlap returns where overlap is allowed, the default). Without a width for the others it stands at its line, and its place is found from there
  place(taking(0))
  const taken = takenBesideOthers()
  let isTaken = false
  if (taken > 0) {
    const stays = () => isTaken = placeOfFloat(float, area) === at
    place(taking(taken))
    if (!stays() && !hasTextBefore()) { sendTextOn(); if (!stays()) end.remove() }
    if (!isTaken) place(taking(0))
  }
  const box = pieceHere(), now = firstRect(float)
  if (!box || !now) return
  const across = (isRight ? box.right - right * perPixel - now.right : box.left + left * perPixel - now.left) / perPixel
  if (Math.abs(across) > 0.5) Object.assign(float.style, { position: 'relative', left: `${across}px` })
  // and the rest of its width from where the others end, down to its own end: nothing that shows, there where all of it has room
  const rest = Math.min(wide + wholeUnits(left, units) + wholeUnits(right, units), Math.floor(box.width / perPixel * units + 0.01)) - (isTaken ? taken : 0), under = float.ownerDocument.createElement('span')
  if (rest <= 0) return
  under.className = 'paged-line-under'
  under.setAttribute('aria-hidden', 'true')
  under.style.cssText = `float:${isRight ? 'right' : 'left'};width:${px(rest)};height:${leastHeight(units)};margin-bottom:${(least - 1) / units}px`
  float.after(under)
  settle()
  const top = under.getBoundingClientRect(), bottom = (float.getBoundingClientRect().bottom - top.top) / perPixel + (isCut ? 0 : below), length = Math.floor(bottom * units)
  if (area.of(top) !== at || length < 2) { under.remove(); settle(); return }
  Object.assign(under.style, { height: px(length), marginBottom: `${Math.max(0, least - length) / units}px` })
  settle()
  if (placeOfFloat(float, area) === at) return
  // its own paragraph has more lines, and an object that fills the column leaves them no room in it: they stand at its foot, on their own object, and nothing that follows does (without `under` that stood on it too)
  const lineHeight = Math.ceil(parseFloat(getComputedStyle(float.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6') ?? float).lineHeight) * units) || 0
  for (let lines = 1; lineHeight > 0 && lines <= OWN_LINES && length - lines * lineHeight > least; lines++) {
    under.style.height = px(length - lines * lineHeight)
    settle()
    if (placeOfFloat(float, area) === at) return
  }
  // no line of its paragraph has room there, and the paragraph begins the column with a space above it: Chromium moves both on. Without the space, which nothing follows on this page, it stays
  under.remove()
  const paragraph = float.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6')
  if (paragraph && box.top - (parseFloat(getComputedStyle(paragraph).marginTop) || 0) * perPixel <= area.top + 1) {
    const style = paragraph.getAttribute('style') ?? ''
    if (!paragraph.hasAttribute(OWN_STYLE)) paragraph.setAttribute(OWN_STYLE, style)
    paragraph.style.marginTop = '0'
    place({})
    if (placeOfFloat(float, area) === at) return
    paragraph.setAttribute('style', style)
    place(taking(0))
  } else settle()
}
