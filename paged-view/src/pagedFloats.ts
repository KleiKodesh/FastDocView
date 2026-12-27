import { textBeforeStart } from './pagedFlow'

/**
 * Floating objects that do not fit where they are anchored. Every Chromium puts such an object into the next column alone and leaves its text beside it, so that page would
 * begin with the object and show the text a second time. LibreOffice keeps the object on its anchor's page: it lifts it until it ends at the page's foot, never above
 * the page's top (anchoredobjectposition.cxx SwAnchoredObjectPosition::ImplAdjustVertRelPos), and wraps the lines above around it. Here:
 * - nothing shown above the object's line on the page: lifted the same way (`lift`);
 * - else CSS lifts no float over lines before it: the page ends before the object's line, which goes to the next page with it (`breakLine`). What is kept with that line
 *   goes along by the browser's own rules, a chain that begins its page no further (as flowfrm.cxx SwFlowFrame::IsKeepFwdMoveAllowed).
 * Run over the measured flow and over every drawn page: both hold the same objects at the same places and break at the same line. Costs a few rectangles for each
 * floating object of the flow, nothing without one.
 */

/** Text with a letter that shows (a paragraph's zero-width space is its empty line). */
export const SHOWN = /[^\s\p{Cf}]/u
/** What goes with the letter before it: blanks, points and accents, marks without a width. */
export const TRAILING = /[\s\p{M}\p{Cf}]/u
export const FLOATS = '.paged-block [style*="float:"]'
/** Out of the line's flow: a float, an object placed on the page; and what the pages before showed (pagedFlow.ts goOnFrom). */
export const OUT_OF_FLOW = '[style*="float:"], [style*="--page-top"], .paged-line-moves, .paged-cut-hidden'
const MEDIA = 'img, svg, canvas, object, table, hr'
/** What `lift` changed of an object's own style: back with removePageDrawing. */
const OWN_STYLE = 'data-paged-own-style'

/** The line a page ends before: a block and its first letter's offset (0: the block's own beginning). */
export interface LineBreak { block: HTMLElement; offset: number }

/** The container's columns: the column a rectangle stands in, and pixels of the container for one of the rectangles' (a zoom, a scaled page). */
export interface FlowColumns { of: (rect: DOMRect) => number; perPixel: number }

/** Whether anything floats in there at all: without, nothing is asked of the layout. */
export const holdsFloats = (container: Element) => container.querySelector(FLOATS) !== null

/**
 * Lifts the first page's objects that have nothing above them, and finds the first page that ends before an object's line: its column, and the line when it is the first
 * page (the page of a later column gets a layout that begins with it). Null: every object stands with its text.
 */
export function fitFloats(container: HTMLElement, height: number, columns: FlowColumns): { column: number; line: LineBreak | null } | null {
  const floats = [...container.querySelectorAll<HTMLElement>(FLOATS)].filter(float =>
    float.closest('.paged-block')!.parentElement === container && !float.closest('td, th') && !float.parentElement!.closest('.text-box, .word-shape, [style*="float:"]'))
  const top = floats.length > 0 ? container.getBoundingClientRect().top : 0, bottom = top + height * columns.perPixel
  for (const float of floats) {
    const block = float.closest<HTMLElement>('.paged-block')!, column = columnOf(float, columns)
    if (column === null || column === 0) continue
    const beside = textAfter(float, block, columns)
    if (!beside || beside.column >= column) continue
    if (beside.rect.top >= bottom) continue                  // (a line below the page's end, of an object that runs over it)
    if (beside.rect.bottom <= top) { takeOut(float); continue }
    if (beside.column > 0) return { column: beside.column, line: null }
    const line = lineOf(float, block, beside.isInside ? beside.rect : null)
    if (isShownAbove(container, block, line.before, float, top, columns)) return { column: 0, line: { block, offset: line.offset } }
    lift(float, top, height, columns)
  }
  return null
}

/**
 * Makes the line that begins at `offset` go to the next column, whatever room there is: something too high for the room left, without width, stands at its beginning, tied to its first
 * letter. The line before it stays as it was: it ended there already, inside its paragraph, after the same letter. No text, so every offset in the block stays.
 */
export function breakLine(container: HTMLElement, { block, offset }: LineBreak, height: number, columns: FlowColumns): void {
  const mover = block.ownerDocument.createElement('span')
  mover.className = 'paged-line-moves'
  mover.setAttribute('aria-hidden', 'true')
  // higher than the room by half of what stands above: enough for a letter that begins below its line's top, and it fits on the next page whatever else its line holds
  const first = firstLetterFrom(block, offset), down = first && columns.of(first) === 0 ? (first.top - container.getBoundingClientRect().top) / columns.perPixel : 0
  mover.appendChild(block.ownerDocument.createElement('span')).style.height = `${height - Math.max(0, down) / 2}px`
  const place = lineStart(block, textBeforeStart(offset))
  if (!place) { (block.querySelector('p, h1, h2, h3, h4, h5, h6') ?? block.firstElementChild ?? block).prepend(mover); return }
  if (/\p{P}/u.test(place.node.data[place.at - 1]!)) mover.classList.add('paged-line-moves-mark')
  if (place.at < place.node.data.length) place.node.splitText(place.at)
  place.node.after(mover)
}

/** Takes out of a copy of a drawn block what `lift` and `breakLine` added. */
export function removeFloatDrawing(copy: Element): void {
  for (const mover of copy.querySelectorAll('.paged-line-moves')) { const parent = mover.parentNode!; mover.remove(); parent.normalize() }
  for (const float of copy.querySelectorAll(`[${OWN_STYLE}]`)) { float.setAttribute('style', float.getAttribute(OWN_STYLE)!); float.removeAttribute(OWN_STYLE) }
}

/** Whether a drawn block holds something of these for its page alone. */
export const hasFloatDrawing = (block: Element) => block.querySelector(`.paged-line-moves, [${OWN_STYLE}]`) !== null

const isIn = (element: Element | null, container: Element, selector: string) => { const found = element?.closest(selector); return found !== null && found !== undefined && container.contains(found) }

function columnOf(element: Element, columns: FlowColumns): number | null {
  for (const rect of element.getClientRects()) if (rect.width > 0 || rect.height > 0) return columns.of(rect)
  return null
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

/** The first shown text after the object: in its block, else the first thing of a block below. */
function textAfter(float: HTMLElement, block: HTMLElement, columns: FlowColumns): { rect: DOMRect; column: number; isInside: boolean } | null {
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT)
  walker.currentNode = float
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    if (float.contains(node) || !SHOWN.test(node.data) || isIn(node.parentElement, block, OUT_OF_FLOW)) continue
    for (let i = 0; i < node.data.length; i++) {
      const rect = SHOWN.test(node.data[i]!) ? letterRect(node, i) : null
      if (rect) return { rect, column: columns.of(rect), isInside: true }
    }
  }
  for (let below = block.nextElementSibling; below; below = below.nextElementSibling)
    for (const rect of below.getClientRects()) if (rect.width > 0 && rect.height > 0) return { rect, column: columns.of(rect), isInside: false }
  return null
}

/**
 * The line the object is anchored on: its first letter's offset and the letter before it (null: it is the block's first line). `beside`: the text right after the object on it;
 * without one the line of the text before it.
 */
function lineOf(float: HTMLElement, block: HTMLElement, beside: DOMRect | null): { offset: number; before: DOMRect | null } {
  const runs = [...textOf(block)].filter(({ node }) => float.compareDocumentPosition(node) & Node.DOCUMENT_POSITION_PRECEDING && SHOWN.test(node.data) && !isIn(node.parentElement, block, OUT_OF_FLOW))
  let line = beside, offset = -1
  for (const { node, start } of runs.reverse()) for (let i = node.data.length - 1; i >= 0; i--) {
    if (!SHOWN.test(node.data[i]!)) continue
    const rect = letterRect(node, i)
    if (!rect) continue
    // on the line by its middle: a raised letter's top, and an exact line's, reach over the one above
    if (line && (rect.top + rect.bottom) / 2 <= line.top) return { offset: offset >= 0 ? offset : start + i + 1, before: rect }
    line ??= rect
    offset = start + i
  }
  return { offset: 0, before: null }
}

/** Whether the page shows anything above the object's line that no float is: the block's line before it, a picture or table, or a block above. */
function isShownAbove(container: HTMLElement, block: HTMLElement, before: DOMRect | null, float: HTMLElement, top: number, columns: FlowColumns): boolean {
  const isHere = (rect: DOMRect | null | undefined) => rect !== null && rect !== undefined && rect.height > 0 && columns.of(rect) === 0 && rect.bottom > top + 1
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

/** An object whose line is on a page before was shown there, whole or cut at that page's foot: no column of its own after it. */
function takeOut(float: HTMLElement): void {
  float.setAttribute(OWN_STYLE, float.getAttribute('style') ?? '')
  Object.assign(float.style, { boxSizing: 'border-box', aspectRatio: 'auto', minHeight: '0', height: '0', margin: '0', padding: '0', border: '0', overflow: 'clip' })
}

/** The object moved up until it ends at the page's foot, not above the page's top; one higher than the page is cut at its foot. */
function lift(float: HTMLElement, top: number, height: number, columns: FlowColumns): void {
  const { perPixel } = columns
  const style = float.ownerDocument.defaultView!.getComputedStyle(float), below = parseFloat(style.marginBottom) || 0, above = parseFloat(style.marginTop) || 0
  // (Chromium 131 cuts one higher than the page: its width is a piece's, its height all pieces')
  const { width } = float.getClientRects()[0]!, own = float.getAttribute('style') ?? ''
  let tall = [...float.getClientRects()].reduce((sum, rect) => sum + rect.height, 0) / perPixel
  float.setAttribute(OWN_STYLE, own)
  // the line it stands at: as wide, without height or space above
  Object.assign(float.style, { boxSizing: 'border-box', width: `${width / perPixel}px`, aspectRatio: 'auto', minHeight: '0', height: '0', marginTop: '0' })
  const line = (float.getBoundingClientRect().top - top) / perPixel
  if (tall + below > height) {
    tall = height
    Object.assign(float.style, float.matches('img') ? { objectFit: 'cover', objectPosition: 'top' } : { overflow: 'clip' }, { height: `${height}px`, marginBottom: '0' })
  } else {
    float.setAttribute('style', own)
    tall += below
  }
  // (up to a layout unit, 1/64 px, more: never a hair too low)
  const down = above - Math.min(line + above, Math.max(0, Math.ceil((line + above + tall - height) * 64 + 1) / 64))
  // below its line by an offset, the room above it kept free under it: Chromium 147 moves one with a large margin on though it fits (at-char-image-copy.odt)
  Object.assign(float.style, down > 0 ? { position: 'relative', top: `${down}px`, marginTop: '0', marginBottom: `${(parseFloat(style.marginBottom) || 0) + down}px` } : { marginTop: `${down}px` })
  if (columns.of(float.getClientRects()[0]!) === 0) return
  // no width left beside the page's other objects: over the one at its side, not on a page of its own (LibreOffice: tocntntanchoredobjectposition.cxx CalcOverlap returns where overlap is allowed, the default)
  const side = style.float === 'right' || style.float === 'inline-end' ? 'marginRight' : 'marginLeft'
  float.style[side] = `${-width / perPixel - (parseFloat(side === 'marginLeft' ? style.marginRight : style.marginLeft) || 0)}px`
}
