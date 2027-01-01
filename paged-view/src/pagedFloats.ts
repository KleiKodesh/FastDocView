import { keepRowsWhole } from './pagedCellFloats'
import { BREAKING, endPagesInColumns, isTextOffset, objectsBefore, textBeforeStart } from './pagedFlow'
import { stepsPerPixel, styleOf } from './pagedSteps'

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
/** Out of the line's flow: a float, an object the text runs through; and what the pages before showed (pagedFlow.ts goOnFrom). */
export const OUT_OF_FLOW = '[style*="float:"], [style*="--text-through:"], .paged-line-moves, .paged-strip, .paged-cut-hidden'
export const MEDIA = 'img, svg, canvas, object, table, hr'
/** What `lift` and `moveAcross` changed of an object's own style: back with removePageDrawing. */
export const OWN_STYLE = 'data-paged-own-style'

/** The line a page ends before: a block and its first letter's offset (0: the block's own beginning). */
export interface LineBreak { block: HTMLElement; offset: number; leavesObjects?: boolean | undefined }

/** The container's columns: the column a rectangle stands in, and pixels of the container for one of the rectangles' (a zoom, a scaled page). */
export interface FlowColumns { of: (rect: DOMRect) => number; perPixel: number }

/** Where a drawn page's next one begins: a block's index, and its letter (0: the block's own beginning). */
export interface PlaceAfter { block: number; offset: number }

/** Whether anything floats in there at all: without, nothing is asked of the layout. */
export const holdsFloats = (container: Element) => container.querySelector(FLOATS) !== null

/** The columns a block's lines stand in: the page's one, or those of its section. A place is a column counted through the pages. */
interface Area { wrapper: HTMLElement | null; count: number; of: (rect: DOMRect, side?: 'left' | 'right') => number; top: number; height: number }

function areaOf(container: HTMLElement, block: HTMLElement, height: number, columns: FlowColumns): Area {
  const pageTop = container.getBoundingClientRect().top, wrapper = block.parentElement!.closest<HTMLElement>('.paged-columns')
  if (!wrapper) return { wrapper, count: 1, of: columns.of, top: pageTop, height }
  const count = Number(wrapper.style.columnCount), gap = (parseFloat(wrapper.style.columnGap) || 0) * columns.perPixel, pieces = new Map<number, DOMRect>()
  for (const rect of wrapper.getClientRects()) if (rect.height > 0 && !pieces.has(columns.of(rect))) pieces.set(columns.of(rect), rect)
  const top = pieces.get(0)?.top ?? pageTop
  return { wrapper, count, top, height: height - (top - pageTop) / columns.perPixel, of: (rect, side) => {
    const page = columns.of(rect), piece = pieces.get(page)
    if (!piece) return page * count
    // (an object wider than its column: by the side it stands at)
    const pitch = (piece.width + gap) / count, half = Math.min(rect.width / 2, side ? pitch / 4 : Infinity), at = side === 'right' ? rect.right - half : rect.left + half
    const across = Math.max(0, Math.min(count - 1, Math.floor((at - piece.left + gap / 2) / pitch)))
    return page * count + (wrapper.dir === 'rtl' ? count - 1 - across : across)
  } }
}

/**
 * Puts the first page's objects where they belong: lifts those that have nothing above them, moves lines on to the next column with theirs, and ends the page before a line that
 * goes to the next one. Returns the first page that ends before an object's line (the page of a later column gets a layout that begins with it). Null: every object stands with its text.
 */
export function fitFloats(container: HTMLElement, height: number, columns: FlowColumns, isDrawn = false, next: PlaceAfter | null = null): { page: number; byRow: boolean } | null {
  let rowsPage = keepRowsWhole(container, height, columns), isMoved = false
  // (asked again where an object was moved: what stands after it did too, and the page told before may be there no more)
  const rows = () => { if (isMoved) { isMoved = false; rowsPage = keepRowsWhole(container, height, columns) } return rowsPage }
  const endsAt = (page: number) => page > 0 && (rows() ?? page) < page ? { page: rowsPage!, byRow: true } : { page, byRow: false }
  const floats = [...container.querySelectorAll<HTMLElement>(FLOATS)].filter(float => {
    const parent = float.closest('.paged-block')!.parentElement!
    return (parent === container || (parent.parentElement === container && parent.classList.contains('paged-columns')))
      && !float.closest('td, th, .paged-cut-hidden') && !float.parentElement!.closest('.text-box, .word-shape, [style*="float:"]')
  })
  const top = floats.length > 0 ? container.getBoundingClientRect().top : 0, bottom = top + height * columns.perPixel
  // where an object hangs over the page's foot: measured, by one of the browser's steps (pagedSteps.ts) already, for so the browser moves it on where the page is drawn, with its heading and the lines beside it, and they were on no page. What the
  // measurer sends on the drawn page can send on too (its end is told); the other way round it cannot, so there a pixel is none (a scaled page's rounding)
  const steps = stepsPerPixel(container), foot = isDrawn ? bottom + columns.perPixel : top + (Math.floor(height * steps) + 0.5) / steps * columns.perPixel
  const again = new Set<HTMLElement>()
  /** The paragraph looked at, with an object raised in it on the first page. */
  let raised: HTMLElement | null = null
  for (let i = 0; i < floats.length; i++) {
    const float = floats[i]!, block = float.closest<HTMLElement>('.paged-block')!
    if (raised && raised !== block) { if (keepRoomInStrips(container, raised, columns, isDrawn, next)) return endsAt(0); raised = null }
    const area = areaOf(container, block, height, columns), found = placeOfFloat(float, area)
    // (one that reaches past its paragraph the browser may leave hanging over the page's foot: it does not fit, as if it stood in the next column. With the space under it: the browser moves one for that too, or not, by what it laid out before.)
    const hangs = found !== null && !area.wrapper && block.classList.contains('paged-beside') && footOf(float, columns.perPixel) > foot
    const place = hangs ? found + 1 : found
    if (place === null) continue
    const anchor = anchorRect(float, block)
    if (!anchor) continue
    const at = area.of(anchor)
    // (only of one that stays by its line: with its space cut short one that has to go would seem to fit under it, here and not where the page is drawn)
    if (at === place && !hangs && !area.wrapper && keepSpaceOnPage(float, block, bottom, columns.perPixel)) isMoved = true
    // its own line found no room under it and stands on the page after: the line goes there with it, unless nothing stands above them (LibreOffice objectformattertxtfrm.cxx SwObjectFormatterTextFrame::CheckMovedFwdCondition,
    // DoFormatObj: the anchor's frame is moved forward to the page it came to, and the object with it, where it has one before it, GetIndPrev)
    // (of several before their paragraph's first letter: where the first of them stands, for they hang on one line)
    const head = area.wrapper || at === 0 ? [] : firstObjects(block), stands = head.includes(float) ? Math.min(place, placeOfFloat(head[0]!, area) ?? place) : place
    if (!area.wrapper && at > stands) {
      const line = lineOf(float, block, anchor, area)
      if (!isShownAbove(container, block, line.before, float, area, stands, top)) {
        if (stands === place) continue
        if (stands > 0) return endsAt(stands)
        isMoved = true
        lift(float, area, 0, columns.perPixel)
        raised = block
        continue
      }
      if (stands > 0) return endsAt(stands)
      breakLine(container, { block, offset: line.offset }, height, columns)
      return endsAt(0)
    }
    if (place === 0) continue
    // (a line below the page's end, of an object that runs over it; one above its top: of a box that goes on here)
    if (at >= place || anchor.top >= bottom || anchor.bottom <= top) continue
    const page = Math.floor(at / area.count)
    if (page > 0) return endsAt(page)
    const line = lineOf(float, block, anchor, area),
      // (it may stand far below its line: where it fits under the line itself it is lifted within that room, and the lines above it keep their place)
      isShown = isShownAbove(container, block, line.before, float, area, at, top), isAbove = isShown && !fitsUnderLine(float, area, at, columns.perPixel)
    if (!area.wrapper) {
      if (isAbove) { breakLine(container, { block, offset: line.offset }, height, columns); return endsAt(0) }
      // (its text finds no room under it, and the lines above are too few to stay without that: the paragraph goes on, and it with it)
      isMoved = true
      const isLifted = lift(float, area, at, columns.perPixel, isShown ? floats : null), after = isLifted && isShown ? anchorRect(float, block) : null
      // (or only now, raised to the page's foot, it leaves its own line none: as above)
      if (after && area.of(after) > at) takeDown(float)
      else if (isLifted) { raised = block; continue }
      breakLine(container, { block, offset: line.offset }, height, columns)
      return endsAt(0)
    }
    if (!isAbove && (area.height >= height - 1 || outerHeight(float, columns.perPixel) <= area.height)) { isMoved = true; lift(float, area, at, columns.perPixel); endPagesInColumns(container); continue }
    // from the page's last column, and past columns too low for it, to the next page
    const passed = isAbove ? 1 : area.count - at
    const first = isAbove ? firstOfNext(block, line.offset, anchor, area, at, columns.perPixel) : { block, offset: line.offset }
    isMoved = true
    moveOn(first, passed)
    // where it came to, not what was counted: a heading kept with it that stood in this column stands at the end of the one before again, and it begins this one
    const now = areaOf(container, block, height, columns).of(anchorRect(float, block) ?? anchor)
    if (now >= area.count) return endsAt(0)
    endPagesInColumns(container)                                                      // the breaks after it stand elsewhere now, as after a lift
    // (its object may not fit there either; it begins its column now, so it is lifted there or goes to the next page: once more at the most in each column)
    if (now > at || !again.has(float)) { again.add(float); i-- }
  }
  if (raised && keepRoomInStrips(container, raised, columns, isDrawn, next)) return endsAt(0)
  return rows() === null ? null : { page: rowsPage!, byRow: true }
}

/** The objects of a paragraph before anything of its lines: text, a break, a picture in the line. */
function firstObjects(block: HTMLElement): HTMLElement[] {
  const found: HTMLElement[] = [], walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (found.at(-1)?.contains(node)) continue
    if (node instanceof HTMLElement && node.matches('[style*="float:"]')) found.push(node)
    else if (node instanceof Element ? node.matches(`br, ${MEDIA}`) : SHOWN.test((node as Text).data) && !isIn(node.parentElement, block, OUT_OF_FLOW)) break
  }
  return found
}

/**
 * The words of a paragraph go round its objects where one raised on the page would stand over them: CSS keeps the room of a float only below the line it stands at, and none beside another that leaves it no width. In strips from one
 * object's edge to the next an empty float at either side keeps that room, and the objects stand over them at the places they have. A strip without room for a letter is closed, and a line that finds none goes to the next page, the
 * objects stay (PageStart.leavesObjects). Words before the objects stay too: where they would find none, the objects stand under their line. LibreOffice: every line goes round every object of its page wherever that stands (txtfly.cxx SwTextFly::ForEach, GetTop), and a line without room goes on, the objects before it alone on their page (24.2.7: 8 of 220 documents).
 * Whether it did.
 */
function keepRoomInStrips(container: HTMLElement, block: HTMLElement, columns: FlowColumns, isDrawn: boolean, next: PlaceAfter | null): boolean {
  const first = [...textOf(block)].find(({ node }) => SHOWN.test(node.data) && !isIn(node.parentElement, block, OUT_OF_FLOW))?.node, paragraph = first?.parentElement?.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6')
  if (!first || !paragraph) return false
  const { getComputedStyle } = block.ownerDocument.defaultView!, { perPixel } = columns
  const objects = [...paragraph.querySelectorAll<HTMLElement>('[style*="float:"]')].filter(float => !float.parentElement!.closest('[style*="float:"]') && !float.closest('.paged-cut-hidden')).flatMap(float => {
    const rect = firstRect(float)
    if (!rect || columns.of(rect) !== 0) return []
    // (its room from a pixel below its top: under words of its line it stands at that line's foot to a hair, and the line is not to go round it)
    const own = float.ownerDocument.createElement('span')
    own.setAttribute('style', float.getAttribute(OWN_MARGINS) ?? float.getAttribute(OWN_STYLE) ?? float.getAttribute('style') ?? '')
    const side = (name: 'marginLeft' | 'marginRight' | 'marginBottom') => Math.max(0, lengthOf(own.style[name])) * perPixel
    return [{ float, rect, left: rect.left - side('marginLeft'), right: rect.right + side('marginRight'), top: rect.top + perPixel, bottom: rect.bottom + side('marginBottom'), foot: rect.bottom, was: float.getAttribute('style') ?? '', isOwn: float.hasAttribute(OWN_STYLE) }]
  })
  // (half under one, a pixel decides, and a drawn page's objects stand up to one elsewhere than the measurer's: it has to find a line covered first. What it sends on, the drawn page is told as its end; the other way round the line was on no page)
  const slack = isDrawn ? 0 : 2 * perPixel
  const isUnder = (line: DOMRect) => line.width > 0 && columns.of(line) === 0 && objects.some(({ rect }) => Math.min(rect.right, line.right) - Math.max(rect.left, line.left) > perPixel && Math.min(rect.bottom, line.bottom) - Math.max(rect.top, line.top) > line.height / 2 - slack)
  const isCovered = [...textOf(block)].some(({ node }) => {
    if (!SHOWN.test(node.data) || isIn(node.parentElement, block, OUT_OF_FLOW)) return false
    const range = node.ownerDocument.createRange()
    range.selectNodeContents(node)
    return [...range.getClientRects()].some(isUnder)
  })
  if (!isCovered) return false
  const box = container.getBoundingClientRect(), own = [...paragraph.getClientRects()].find(rect => columns.of(rect) === 0)!, style = getComputedStyle(paragraph)
  const from = own.left + (parseFloat(style.paddingLeft) || 0) * perPixel, to = own.right - (parseFloat(style.paddingRight) || 0) * perPixel, top = own.top + (parseFloat(style.paddingTop) || 0) * perPixel
  const before = [...textOf(block)].filter(({ node }) => SHOWN.test(node.data) && !isIn(node.parentElement, block, OUT_OF_FLOW) && objects.every(({ float }) => (float.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_PRECEDING) !== 0)).at(-1)?.node
  const lastBefore = () => before ? letterRect(before, before.data.length - 1 - [...before.data].reverse().findIndex(letter => SHOWN.test(letter))) : null
  const inSteps = (length: number) => styleOf(length / perPixel, stepsPerPixel(container))
  let strips = putStrips(block, objects, from, to, top, box.bottom, perPixel)
  const place = () => {
    paragraph.prepend(...strips)
    for (const { float, left, width, top, bottom } of objects.map(one => ({ ...one, left: one.rect.left, width: one.rect.width, top: one.top - perPixel, bottom: one.foot }))) {
      if (!float.hasAttribute(OWN_STYLE)) float.setAttribute(OWN_STYLE, float.getAttribute('style') ?? '')
      Object.assign(float.style, { float: 'none', position: 'absolute', boxSizing: 'border-box', margin: '0', left: inSteps(left - box.left), top: inSteps(top - box.top), width: inSteps(width), height: inSteps(bottom - top), aspectRatio: 'auto' })
    }
  }
  // (on a drawn page: what the layout has on this page is on no other, so it stays, under an object if need be)
  const keepsItsWords = () => { const last = isDrawn ? lastLetterBefore(block, next?.block === Number(block.dataset.block) ? next.offset : Infinity) : null; return !last || columns.of(last) === 0 }
  place()
  const now = lastBefore()
  if ((!now || columns.of(now) === 0) && keepsItsWords()) return true
  // the words before the objects found no room here any more and would take the objects along to the next page, which would end as this one does, or begin where it began. They stay, the objects stand under them, cut by the page's end as
  // any one under words of its line (isUnderWords), and what comes after them goes on
  const undo = () => {
    for (const strip of strips) strip.remove()
    for (const { float, was, isOwn } of objects) { float.setAttribute('style', was); if (!isOwn) float.removeAttribute(OWN_STYLE) }
  }
  undo()
  const line = lastBefore()
  if (!line || columns.of(line) > 0 || line.bottom <= box.top) return false
  for (const one of objects) if (one.rect.top < line.bottom) {
    const lower = line.bottom - one.rect.top, foot = Math.max(line.bottom + perPixel, Math.min(one.foot + lower, Math.max(one.foot, box.bottom)))
    Object.assign(one, { top: line.bottom + perPixel, bottom: foot + (one.bottom - one.foot), foot })
  }
  strips = putStrips(block, objects, from, to, top, box.bottom, perPixel)
  place()
  // (their last line stays though fewer than the paragraph allows go on after it)
  paragraph.classList.add(LINE_ALONE)
  const stays = lastBefore()
  if (stays && columns.of(stays) === 0 && keepsItsWords()) return true
  paragraph.classList.remove(LINE_ALONE)
  undo()
  return false
}

/** What `keepRoomInStrips` keeps free for an object: its rectangle with its margins, from a pixel below its top, and its own foot. */
interface Kept { top: number; bottom: number; left: number; right: number }

/** An empty float at either side for each strip between two edges of the objects, as wide as they stand in. */
function putStrips(block: HTMLElement, objects: readonly Kept[], from: number, to: number, top: number, foot: number, perPixel: number): HTMLElement[] {
  const edges = [...new Set([top, ...objects.flatMap(one => [one.top, Math.min(one.bottom, foot)])])].filter(edge => edge >= top).sort((a, b) => a - b), strips: HTMLElement[] = []
  for (let i = 1; i < edges.length; i++) {
    const [above, below] = [edges[i - 1]!, edges[i]!]
    // the widest room between the objects of this strip
    let left = from, room = { left: to, right: to }
    for (const one of [...objects.filter(one => one.top < below - 0.01 && one.bottom > above + 0.01), { left: to, right: to }].sort((a, b) => a.left - b.left)) {
      if (one.left - left > room.right - room.left) room = { left, right: one.left }
      left = Math.max(left, one.right)
    }
    for (const [side, wide] of [['left', room.left - from], ['right', to - room.right]] as const) {
      const strip = block.ownerDocument.createElement('span')
      strip.className = `paged-strip paged-strip-${side}`
      strip.setAttribute('aria-hidden', 'true')
      Object.assign(strip.style, { width: styleOf(Math.max(0, wide) / perPixel, stepsPerPixel(block)), height: styleOf((below - above) / perPixel, stepsPerPixel(block)) })
      strips.push(strip)
    }
  }
  return strips
}

/** A length of an object's own style, px. */
const lengthOf = (value: string) => (parseFloat(value) || 0) * (value.endsWith('pt') ? 4 / 3 : 1)

/** The text after the object begins under all the objects before it. */
function putUnder(float: HTMLElement): void {
  const mover = float.ownerDocument.createElement('span')
  mover.className = 'paged-line-moves paged-line-clears'
  mover.setAttribute('aria-hidden', 'true')
  float.after(mover)
}

/** A drawn page's objects as the measurer left them, and its end: before the line of `end`, where an object of that line did not fit. */
export function fitPage(container: HTMLElement, height: number, columns: FlowColumns, end: LineBreak | null, next: PlaceAfter | null): void {
  const isInColumns = end !== null && end.block.parentElement!.closest('.paged-columns') !== null
  // (as the measurer went: an object before that line raised first, then the line sent on. The other way round an object with a distance above it took the lines before the end along, and they were on no page)
  fitFloats(container, height, columns, true, next)
  if (end && !isInColumns && !endsBefore(end, columns)) {
    takeMovesOut(container)
    end.block.classList.add('paged-ends-inside')
    breakLine(container, end, height, columns)
    fitFloats(container, height, columns, true, next)
    // (the lines are cut elsewhere than where they were measured, round objects a hair off: the words before that place, in its line here, went along and were on no page. Their line ends before it)
    const last = end.offset > 0 ? lastLetterBefore(end.block, end.offset) : null
    if (last && columns.of(last) > 0) end.block.querySelector<HTMLElement>('.paged-line-moves')?.style.setProperty('display', 'block')
  }
  if (!end || !isInColumns) return
  const area = areaOf(container, end.block, height, columns), columnOfEnd = () => { const first = firstLetterFrom(end.block, end.offset) ?? firstRect(end.block); return first ? area.of(first) : area.count }
  // (the page ends between two blocks, and the one before is not on it either: a heading that begins the next page keeps with a picture too high for any column here, and with little or nothing behind that
  // Chromium sends the whole section on, not only the heading as where the pages were measured. The words before it were on no page. A column's end for each of the page's columns leaves them here)
  const before = end.offset === 0 ? end.block.previousElementSibling : null, stood = before && [...before.getClientRects()].find(rect => rect.height > 0)
  if (stood && area.of(stood) >= area.count) { end.block.classList.add('paged-ends-inside'); moveOn(end, area.count) }
  // (where it came to, not what was counted, as in fitFloats: a table that keeps whole may stand in this column because the one before did not hold it, and one column's end leaves it there)
  for (let at = columnOfEnd(), tries = area.count; at < area.count && tries > 0; at = columnOfEnd(), tries--) { end.block.classList.add('paged-ends-inside'); moveOn(end, area.count - at) }
}

/** Whether the page ends right before that place: its letter past the page, the one before it not. */
function endsBefore({ block, offset }: LineBreak, columns: FlowColumns): boolean {
  const first = firstLetterFrom(block, offset)
  if (!first || columns.of(first) === 0) return false
  for (const { node, start } of [...textOf(block)].reverse()) {
    if (start >= offset || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = Math.min(node.data.length, textBeforeStart(offset) - start) - 1; i >= 0; i--) { const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null; if (rect) return columns.of(rect) === 0 }
  }
  return true
}

/**
 * Makes the line that begins at `offset` go to the next column, whatever room there is: something too high for the room left, without width, stands at its beginning, tied to its first
 * letter. The line before it stays as it was: it ended there already, inside its paragraph, after the same letter. No text, so every offset in the block stays.
 */
export function breakLine(container: HTMLElement, { block, offset, leavesObjects }: LineBreak, height: number, columns: FlowColumns): void {
  // (the objects before the next page's first letter are this page's: PageStart.leavesObjects)
  const last = leavesObjects ? objectsBefore(block, textBeforeStart(offset)).at(-1) : undefined
  if (last) { putUnder(last); return }
  const first = firstLetterFrom(block, offset), down = first && columns.of(first) === 0 ? (first.top - container.getBoundingClientRect().top) / columns.perPixel : 0
  // higher than the room by half of what stands above: enough for a letter that begins below its line's top, and it fits on the next page whatever else its line holds
  const mover = putMover(block, offset, height - Math.max(0, down) / 2)
  // the lines above it on the page went along, for fewer than the paragraph allows would stand alone after them, and nothing is left: the next page would begin as this one, on and on. They stay
  // (LibreOffice widorp.cxx WidowsAndOrphans::FindWidows, "Master cannot give lines to follow": a paragraph's one line at the head of its page is not given to the next)
  if (offset > 0 && container.querySelector('.paged-block') === block && !isShownBefore(block, offset, columns, container.getBoundingClientRect().top + 1))
    (mover.closest('p, h1, h2, h3, h4, h5, h6') ?? block).classList.add(LINE_ALONE)
  // the block's first line stays all the same: only what is kept with it stands above it, from the page's head on. The keep ends there (LibreOffice flowfrm.cxx SwFlowFrame::IsKeepFwdMoveAllowed)
  const now = offset === 0 ? firstLetterFrom(block, 0) : null
  if (now && columns.of(now) === 0 && container.querySelector('.paged-block') !== block) { mover.remove(); block.classList.add(GOES_OVER) }
}

/** Whether a letter of the block before `offset` stands on the page: looked for backwards, past what went on to the next one, up to the page's `top`. */
function isShownBefore(block: HTMLElement, offset: number, columns: FlowColumns, top: number): boolean {
  for (const { node, start } of [...textOf(block)].reverse()) {
    if (start >= offset || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = Math.min(node.data.length, textBeforeStart(offset) - start) - 1; i >= 0; i--) {
      const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null
      if (rect && columns.of(rect) === 0) return (rect.top + rect.bottom) / 2 > top
    }
  }
  return false
}

function putMover(block: HTMLElement, offset: number, height: number): HTMLElement {
  const mover = block.ownerDocument.createElement('span')
  mover.className = 'paged-line-moves'
  mover.setAttribute('aria-hidden', 'true')
  mover.appendChild(block.ownerDocument.createElement('span')).style.height = `${height}px`
  const place = lineStart(block, textBeforeStart(offset))
  if (!place) { (block.querySelector('p, h1, h2, h3, h4, h5, h6') ?? block.firstElementChild ?? block).prepend(mover); return mover }
  if (/\p{P}/u.test(place.node.data[place.at - 1]!)) mover.classList.add('paged-line-moves-mark')
  if (place.at < place.node.data.length) place.node.splitText(place.at)
  place.node.after(mover)
  return mover
}

/**
 * What begins the next column when the line at `offset` goes there: that line, or what the browser takes along with it (a heading kept with it, a line that would stay alone).
 * Asked with `breakLine`'s mover, which then goes: it would make the line as high as itself, and here the column it comes to is on the same page.
 */
function firstOfNext(block: HTMLElement, offset: number, line: DOMRect, area: Area, at: number, perPixel: number): LineBreak {
  const mover = putMover(block, offset, area.height - Math.max(0, (line.top - area.top) / perPixel) / 2)
  let first: LineBreak = { block, offset }
  for (let one: HTMLElement | null = block; one?.classList.contains('paged-block'); one = one.previousElementSibling as HTMLElement | null) {
    const begins = beginsPast(one, one === block ? offset : Infinity, area, at)
    if (begins === null) break
    first = { block: one, offset: begins }
    if (begins > 0) break
  }
  const parent = mover.parentNode!
  mover.remove(); parent.normalize()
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
/** `cell`: the line's own; where it is the first in it, the line before is another cell's. */
function moveOn({ block, offset }: LineBreak, passed: number, cell?: Element): void {
  const document = block.ownerDocument, ends = Array.from({ length: passed }, () => {
    const end = document.createElement('span')
    end.className = 'paged-line-on'
    end.setAttribute('aria-hidden', 'true')
    return end
  })
  const place = offset > 0 ? lineStart(block, textBeforeStart(offset)) : null
  if (place && cell && !cell.contains(place.node)) { for (const { node } of textOf(cell)) { node.before(...ends); break } return }
  if (!place) { block.before(...ends); return }
  // the line before it is the last of its box now, and stays justified: something as wide as the line after it, in the room the line that goes leaves
  if (document.defaultView!.getComputedStyle(place.node.parentElement!).textAlign === 'justify') {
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

/**
 * Sends such lines of the drawn page's last table on, as the measurer has them (pagedMeasurer splitStart begins the next page with them).
 * Not those of a row that may not be split: it has moved whole, though it is told at the page's foot, and a column's end in it would cut it there. (One the page goes on in may be.)
 */
export function sendHangingLinesOn(container: HTMLElement, block: HTMLElement, height: number, columns: FlowColumns): void {
  const { top } = container.getBoundingClientRect(), inPage = (y: number) => (y - top) / columns.perPixel
  const cells = [...block.querySelectorAll<HTMLElement>('td, th')].filter(cell => (cell.closest('tbody')?.rows.length ?? 1) > 1 && !cell.querySelector('table') && !cell.closest('.paged-repeated-header') && !cell.closest('tr[data-cant-split]:not(.paged-row-goes-on, .paged-row-split, .paged-row-cut)')
    && [...cell.getClientRects()].some(rect => columns.of(rect) === 0 && inPage(rect.bottom) >= height - 1))
  const found: (LineBreak & { cell: Element })[] = []
  for (const { node, start } of textOf(block)) {
    const cell = node.parentElement!.closest<HTMLElement>('td, th')
    if (!cell || !cells.includes(cell) || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = 0; i < node.data.length; i++) {
      const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null
      if (!rect || columns.of(rect) !== 0 || !hangsOverFoot(inPage(rect.top), inPage(rect.bottom), node.parentElement, height)) continue
      found.push({ block, offset: start + i, cell })
      cells.splice(cells.indexOf(cell), 1)                                            // (one line of a cell: what is after it goes with it)
      break
    }
  }
  for (const line of found.reverse()) moveOn(line, 1, line.cell)
}

/**
 * An object that fits its page, but not with the space under it, and nothing else goes on of its block: Chromium 131 has that rest of a space begin the next page, which then showed nothing where it was laid out and everything
 * wrong where it was drawn. The space ends with the page (147 does so itself).
 */
function keepSpaceOnPage(float: HTMLElement, block: HTMLElement, bottom: number, perPixel: number): boolean {
  const rects = [...block.getClientRects()], { bottom: foot } = float.getBoundingClientRect(), over = footOf(float, perPixel) - bottom
  if (rects.length < 2 || over <= perPixel || foot > bottom + perPixel || rects.at(-1)!.height > over + perPixel) return false
  float.setAttribute(OWN_STYLE, float.getAttribute('style') ?? '')
  float.style.marginBottom = `${Math.max(0, bottom - foot) / perPixel}px`
  return true
}

/** Where the object and the space under it end, in the window's px. */
const footOf = (float: HTMLElement, perPixel: number) => float.getBoundingClientRect().bottom + (parseFloat(float.ownerDocument.defaultView!.getComputedStyle(float).marginBottom) || 0) * perPixel

/** A block that begins the next page, whatever is kept with it. */
const GOES_OVER = 'paged-goes-over'
/** A paragraph whose lines may stand alone at the end and the head of a page. */
const LINE_ALONE = 'paged-line-alone'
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

/** Takes out of a copy of a drawn block what the page did for its objects. */
export function removeFloatDrawing(copy: Element): void {
  takeMovesOut(copy)
  for (const object of copy.querySelectorAll(`.${TOO_LOW}`)) object.classList.remove(TOO_LOW)
}

/** What `lift`, `breakLine` and `moveOn` added, in `root` and on it. */
function takeMovesOut(root: Element): void {
  for (const mover of root.querySelectorAll('.paged-line-moves, .paged-line-on, .paged-line-full, .paged-strip')) { const parent = mover.parentNode!; mover.remove(); parent.normalize() }
  for (const name of [LINE_ALONE, GOES_OVER]) { root.classList.remove(name); for (const one of root.querySelectorAll(`.${name}`)) one.classList.remove(name) }
  for (const float of root.querySelectorAll<HTMLElement>(`[${OWN_STYLE}]`)) takeDown(float)
}

const OWN_MARGINS = 'data-paged-own-margins'
/**
 * No object reaches past its column: the margin at its text side is what the column leaves it at most. No word finds room beside such an object with that margin or without it, so nothing moves.
 * Without it Chromium (131 to 159) lays columns out without end, and the tab is gone: an object wider than its column with its margins, one at the other side wholly under it, and less than a line left there. Blink closes the room beside
 * the first (exclusion_space.cc DerivedGeometry::Add) and passes it over where it begins past the column's edge (IterateAllLayoutOpportunities, Intersects), so the line begins under both, with the objects and the words in it
 * (inline_layout_algorithm.cc Layout); it finds no room, and the next column begins before the objects again (block_layout_algorithm.cc BreakBeforeChildIfNeeded). Ended at the column's edge, the room has no width, but it is there: the line
 * with the objects alone stands on the page. (A hair before the edge, more than one of the browser's steps: pagedSteps.ts.)
 */
export function keepInColumn(block: HTMLElement): void {
  const seen = new Map<Element, HTMLElement[]>()
  for (const float of block.querySelectorAll<HTMLElement>('[style*="float:"]')) {
    const line = float.parentElement!.closest('p, h1, h2, h3, h4, h5, h6, td, th, .paged-block, .text-box') ?? block, others = seen.get(line)
    if (others) others.push(float); else seen.set(line, [float])
  }
  for (const floats of seen.values()) for (const float of floats) {
    const { style } = float, isRight = style.float === 'right', [near, far] = isRight ? [style.marginRight, style.marginLeft] : [style.marginLeft, style.marginRight]
    const stated = style.width || (float.hasAttribute('width') ? `${float.getAttribute('width')}px` : ''), own = float.getAttribute('style')!
    if (stated === '' || stated === 'auto') continue
    // (a picture and a text box are drawn no wider than what they stand in: WordDocumentHtmlStylesheet.cs, max-width. Said here too, so that it does not hang on that sheet. Counted by the width they state, the words began under their edge)
    if (style.maxWidth === '' && float.matches('.word-picture, .text-box')) style.maxWidth = '100%'
    let wide = style.maxWidth === '100%' ? `min(${stated}, 100%)` : stated
    if (stated === 'fit-content') {
      // (as wide as its text, the column at most: with its margins; beside others only, for it is narrower so. Its least width goes before that)
      if (floats.length < 2) continue
      style.maxWidth = `calc(100% - ${near || '0px'} - ${far || '0px'} - 0.05px)`
      wide = style.minWidth || '0px'
    }
    // (100% counts as 0 where a cell of automatic width asks how wide its content is: the own margin there, or the cell would have no width)
    style[isRight ? 'marginLeft' : 'marginRight'] = `max(min(${far || '0px'}, 100% - ${wide} - ${near || '0px'} - 0.05px), ${far || '0px'} - 100000%)`
    float.setAttribute(OWN_MARGINS, own)
  }
}

/** Takes back what `keepInColumn` did in `copy`. */
export function giveMarginsBack(copy: Element): void {
  for (const float of copy.querySelectorAll(`[${OWN_MARGINS}]`)) { float.setAttribute('style', float.getAttribute(OWN_MARGINS)!); float.removeAttribute(OWN_MARGINS) }
}

/** Whether a drawn block holds something of these for its page alone. */
export const hasFloatDrawing = (block: Element) => block.classList.contains(GOES_OVER) || block.querySelector(`.paged-line-moves, .paged-line-on, [${OWN_STYLE}]`) !== null

export const isIn = (element: Element | null, container: Element, selector: string) => { const found = element?.closest(selector); return found !== null && found !== undefined && container.contains(found) }

export function firstRect(element: Element): DOMRect | null {
  for (const rect of element.getClientRects()) if (rect.width > 0 || rect.height > 0) return rect
  return null
}

/** Where the object ends: Chromium 131 cuts one higher than its column in pieces, 147 leaves it whole. One that may split (an .odt frame) goes on by itself: where it begins. */
function placeOfFloat(float: HTMLElement, area: Area): number | null {
  const rect = float.closest('.text-box-splits') ? firstRect(float) : [...float.getClientRects()].reverse().find(piece => piece.width > 0 || piece.height > 0), side = float.ownerDocument.defaultView!.getComputedStyle(float).float
  return rect ? area.of(rect, side === 'right' || side === 'inline-end' ? 'right' : 'left') : null
}

/** The box of a letter, null where it has none. */
export function letterRect(node: Text, index: number): DOMRect | null {
  const range = node.ownerDocument.createRange()
  range.setStart(node, index); range.setEnd(node, index + 1)
  const rect = range.getClientRects()[0]
  return rect && rect.height > 0 && rect.width > 0 ? rect : null
}

/** Block's text nodes with their places, as page starts count them (pagedMeasurer textNodes). */
export function* textOf(block: Element): Generator<{ node: Text; start: number }> {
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

/** The box of the block's first letter from `offset` on. */
function firstLetterFrom(block: HTMLElement, offset: number): DOMRect | null {
  for (const { node, start } of textOf(block)) {
    if (start + node.data.length <= offset || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = Math.max(0, textBeforeStart(offset) - start); i < node.data.length; i++) { const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null; if (rect) return rect }
  }
  return null
}

/** The box of the block's last letter before `offset`. */
function lastLetterBefore(block: HTMLElement, offset: number): DOMRect | null {
  for (const { node, start } of [...textOf(block)].reverse()) {
    if (start >= offset || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = Math.min(node.data.length, offset === Infinity ? Infinity : textBeforeStart(offset) - start) - 1; i >= 0; i--) { const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null; if (rect) return rect }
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
  const isHere = (rect: DOMRect | null | undefined) => rect !== null && rect !== undefined && rect.height > 0 && area.of(rect) === at && (rect.top + rect.bottom) / 2 > top + 1                                     // (by the middle: large letters of the line before the page hang over its top)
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

/** The object's height with its space below, all its pieces together. */
const outerHeight = (float: HTMLElement, perPixel: number) => [...float.getClientRects()].reduce((sum, rect) => sum + rect.height, 0) / perPixel
  + (parseFloat(float.ownerDocument.defaultView!.getComputedStyle(float).marginBottom) || 0)

/** Whether the object, with an offset below its line, fits in its column right under the line's top. */
function fitsUnderLine(float: HTMLElement, area: Area, at: number, perPixel: number): boolean {
  if (!(parseFloat(float.ownerDocument.defaultView!.getComputedStyle(float).marginTop) > 0)) return false
  const own = float.getAttribute('style'), tall = outerHeight(float, perPixel)
  Object.assign(float.style, { width: `${float.getClientRects()[0]!.width / perPixel}px`, boxSizing: 'border-box', aspectRatio: 'auto', minHeight: '0', height: '0', marginTop: '0' })
  const fits = placeOfFloat(float, area) === at && (float.getBoundingClientRect().top - area.top) / perPixel + tall <= area.height
  if (own === null) float.removeAttribute('style'); else float.setAttribute('style', own)
  return fits
}

/** The object with the style it had before `lift`. */
export function takeDown(float: HTMLElement): void { float.setAttribute('style', float.getAttribute(OWN_STYLE)!); float.removeAttribute(OWN_STYLE) }

/**
 * The foot of the words of the object's own line, where they stand above it, for they left it no width (px below the area's top); 0: none do. It is not raised over them, and what does not fit under them is cut (LibreOffice puts
 * such words beside it: here an object cannot change the line before it). Not where the object came to: other objects may have sent it further down.
 */
function footOfWords(float: HTMLElement, area: Area, at: number, top: number, perPixel: number): number {
  const paragraph = float.closest('p, h1, h2, h3, h4, h5, h6')
  if (!paragraph) return 0
  const before = [...textOf(paragraph)].filter(({ node }) => (float.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_PRECEDING) !== 0 && SHOWN.test(node.data) && !isIn(node.parentElement, paragraph, OUT_OF_FLOW)).at(-1)?.node
  const rect = before && letterRect(before, before.data.length - 1 - [...before.data].reverse().findIndex(letter => SHOWN.test(letter)))
  if (!rect || area.of(rect) !== at || rect.bottom <= area.top + 1 || (rect.top + rect.bottom) / 2 >= top) return 0
  const line = (parseFloat(float.ownerDocument.defaultView!.getComputedStyle(before.parentElement!).lineHeight) || 0) * perPixel
  const foot = rect.bottom + Math.max(0, line - rect.height) / 2
  // (right under them it stands at the line's foot itself, whatever larger letters that holds)
  return ((top - foot < Math.max(line, rect.height) ? top : foot) - area.top) / perPixel
}

/**
 * The object moved up until it ends at the page's foot, not above its column's top; one higher than the column is cut at its foot. `mayGo`: the page's objects, where the line may go to the next page
 * instead. False: it has to, for the object stays on the page at no height, and none of those takes its width.
 */
function lift(float: HTMLElement, area: Area, at: number, perPixel: number, mayGo: readonly HTMLElement[] | null = null): boolean {
  // (by its own style, not with the space under it cut short, keepSpaceOnPage: read as fitting and then given back, the rest of that space began an empty page)
  if (float.hasAttribute(OWN_STYLE)) takeDown(float)
  const style = float.ownerDocument.defaultView!.getComputedStyle(float), above = parseFloat(style.marginTop) || 0, below = parseFloat(style.marginBottom) || 0
  const isRight = style.float === 'right' || style.float === 'inline-end', left = parseFloat(style.marginLeft) || 0, right = parseFloat(style.marginRight) || 0
  // (Chromium 131 cuts one higher than the page: its width is a piece's, its height all pieces')
  const { width } = float.getClientRects()[0]!, wide = width / perPixel, own = float.getAttribute('style') ?? '', tall = outerHeight(float, perPixel), steps = stepsPerPixel(float)
  float.setAttribute(OWN_STYLE, own)
  /** Placed by the line it stands at, with `sides`: its margins at the sides. */
  let from = 0
  const place = (sides: Partial<CSSStyleDeclaration>) => {
    // the line: as wide, without height or space above or below (at the page's foot that space alone sent it on, and it was drawn a whole column beside its place in the text)
    float.setAttribute('style', own)
    Object.assign(float.style, { boxSizing: 'border-box', width: `${wide}px`, aspectRatio: 'auto', minHeight: '0', height: '0', marginTop: '0', marginBottom: '0' }, sides)
    from = float.getBoundingClientRect().top
    const line = (from - area.top) / perPixel, least = Math.max(0, footOfWords(float, area, at, from, perPixel)), room = area.height - least, isCut = tall > room, shown = Math.min(tall, room)
    if (isCut) Object.assign(float.style, float.matches('img') ? { objectFit: 'cover', objectPosition: 'top' } : { overflow: 'clip' }, { height: `${room}px`, marginBottom: '0' })
    else { float.setAttribute('style', own); Object.assign(float.style, sides) }
    // (up to a step of the browser's more: never a hair too low)
    const down = above - Math.min(line + above - least, Math.max(0, Math.ceil((line + above + shown - area.height) * steps + 1) / steps))
    // below its line by an offset, the room above it kept free under it: Chromium 147 moves one with a large margin on though it fits (at-char-image-copy.odt)
    Object.assign(float.style, down > 0 ? { position: 'relative', top: `${down}px`, marginTop: '0', marginBottom: `${(isCut ? 0 : below) + down}px` } : { marginTop: `${down}px` })
  }
  place({})
  if (placeOfFloat(float, area) === at) return true
  const isBeside = (other: HTMLElement) => other !== float && [...other.getClientRects()].some(rect => rect.height > 0 && area.of(rect) === at && rect.bottom > from && rect.top < from + (above + tall) * perPixel)
  if (mayGo && !mayGo.some(isBeside)) { takeDown(float); return false }
  // no width left beside the page's other objects: at its own side of the column over what stands there, not on a page of its own (LibreOffice: tocntntanchoredobjectposition.cxx
  // CalcOverlap returns where overlap is allowed, the default). Without a width for the others it stands at its line, and its place is found from there
  place(isRight ? { marginLeft: `${-wide - right}px` } : { marginRight: `${-wide - left}px` })
  const box = [...float.closest('p, h1, h2, h3, h4, h5, h6, .paged-block')!.getClientRects()].find(rect => area.of(rect) === at), now = firstRect(float)
  if (!box || !now) return true
  const across = (isRight ? box.right - right * perPixel - now.right : box.left + left * perPixel - now.left) / perPixel
  if (Math.abs(across) > 0.5) Object.assign(float.style, { position: 'relative', left: `${across}px` })
  return true
}
