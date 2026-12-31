/**
 * Tab stops laid out as Word (.docx / .doc / RTF) and LibreOffice (.odt) lay them out, with the browser's text metrics - what the
 * library's HTML writer cannot know. The library marks each paragraph that needs it with `data-tabs` (FastDocView
 * Html/WordParagraphFormatting.TabStopsAttribute: default interval, start indent, first-line indent, relative-to-indent flag, then
 * the stops in pt with alignment and leader) and each absolute position tab (.docx w:ptab) with `data-ptab`.
 *
 * Per paragraph, after its block is rendered: every tab character is wrapped in a `.tab-space` span (the text keeps its tab, so
 * search, copy and the document text are unchanged; an inline span, so the tab keeps its bidi class, a segment separator), all
 * spans are measured at zero width in one layout, and each one gets the width (end padding) that brings the text after it to its stop. The rules are LibreOffice's (sw/source/core/text/txttab.cxx, master read
 * 2026-11-17):
 *
 * - SwTextFormatter::NewTabPortion: the first custom stop past the current position; none -> the next default stop (multiples of
 *   the interval from the margin, or from the indent when tabs count from it), at least 50 twips away outside Word compatibility
 *   (TAB_COMPAT); inside the hanging indent the start indent itself is a stop when no custom stop comes before it; a non-left stop
 *   past the right edge acts as a right stop at the edge.
 * - SwTabPortion::PostFormat: right -> the text up to the next tab ends at the stop; centre -> centred on it (kept inside the line);
 *   decimal -> the first decimal point sits on it (no point: as a right stop); a text too wide leaves the tab no width. The point
 *   is the stop's own character (data-tabs: the system's decimal symbol, as Word uses; OpenDocument style:char), else '.'.
 * - A tab in an underlined run is underlined across its width, leaders included (Word 16; not with w:u words, where the tab sits
 *   outside the underlined words): padding never carries a text decoration, so the span gets data-underline and the run's line
 *   style, colour and thickness, and the library stylesheet draws them under no-break spaces clipped to the tab.
 * - Leaders fill the tab's width (a pseudo-element, not text); bar stops draw a vertical line through the paragraph and take no
 *   tab (Word draws them; LibreOffice ignores them, ww8par.cxx Read_Tab).
 *
 * - Turned text (a frame, cell or text box whose lines run down or up the page): the same rules along the line, wherever it runs. NewTabPortion turns the frame's end into the line's coordinates
 *   (SwitchHorizontalToVertical) and goes on as in level text; here every box is read along the line and across it (`boxOf`).
 *
 * All positions are in the paragraph's own coordinates (pt), so zooming does not need a new pass; after a width change the host
 * runs it again (line breaks move). The host runs it on what it draws only.
 */

type Stop = { position: number; alignment: string; leader: string; decimal?: string }
type Data = { interval: number; start: number; firstLine: number; fromIndent: boolean; stops: Stop[] }
type Tab = { span: HTMLElement; ptab: string[] | null }
type Paragraph = { element: HTMLElement; data: Data; tabs: Tab[]; flow: Flow }

export const PARAGRAPH_SELECTOR = 'p, h1, h2, h3, h4, h5, h6, .word-paragraph-block, .text-box-paragraph'
const OWNER_SELECTOR = `${PARAGRAPH_SELECTOR}, td, .list-marker, .text-box, .word-shape`
const DEFAULT_DATA: Data = { interval: 36, start: 0, firstLine: 0, fromIndent: false, stops: [] }

function parseTabData(value: string | undefined): Data {
  if (!value) return DEFAULT_DATA
  const [head = '', ...stops] = value.split(';')
  const [interval = 36, start = 0, firstLine = 0, fromIndent = 0] = head.split(' ').map(Number)
  return {
    interval: interval > 0 ? interval : 36, start, firstLine, fromIndent: fromIndent === 1,
    stops: stops.map((stop) => {
      // a decimal stop's own character as its UTF-16 code (the library writes it only when it is not '.')
      const [position = '0', alignment = 'l', leader = '', code = ''] = stop.split(' ')
      return { position: Number(position), alignment, leader, decimal: code ? String.fromCharCode(Number(code)) : '.' }
    })
      .filter((stop) => Number.isFinite(stop.position)),
  }
}

/**
 * The stop a tab at `x` (pt from the tab origin) goes to: LibreOffice's NewTabPortion. `right` is the text area's end (pt from
 * the origin). `pushed`: how far an object beside it moves a hanging first line in: the start indent moves with it, the other stops do not (txttab.cxx NewTabPortion, HasForcedLeftMargin:
 * nLeftMarginTabPos and the fly portion's width). Returns the stop's position and alignment (a default or hanging-indent stop is left-aligned, without a leader).
 */
function nextStop(data: Data, at: number, right: number, pushed: number): Stop {
  // in whole twips, as LibreOffice counts (SwTwips): after a tab the text stands on its stop, not a hundredth of a point before it, where the next tab would go to that stop again and have no width
  const x = Math.round(at * 20) / 20
  const stop = data.stops.find((s) => s.alignment !== 'b' && s.position > x + 0.01)
  // inside the hanging indent the start indent is a stop when no custom stop comes first (txttab.cxx #i115705)
  const start = data.start + pushed
  if (x < start - 0.01 && (!stop || stop.position > start)) return { position: start, alignment: 'l', leader: '' }
  if (stop) return stop.position > right && stop.alignment !== 'l' ? { ...stop, position: right, alignment: 'r' } : stop
  const origin = data.fromIndent ? data.start : 0
  const minimum = data.fromIndent ? 2.5 : 0                // 50 twips outside TAB_COMPAT (OpenDocument), none for Word
  const steps = Math.floor((x - origin) / data.interval)
  let position = origin + (steps + 1) * data.interval
  if (position <= x + minimum) position += data.interval
  return { position, alignment: 'l', leader: '' }
}

/** The tab's width (pt) for a tab at `x` going to `stop`, with `segment` the text after it up to the next tab and `decimal` the part before its decimal point. */
function tabWidth(stop: Stop, x: number, segment: number, decimal: number | null, right: number): number {
  let width: number
  switch (stop.alignment) {
    case 'r': width = Math.min(stop.position, Math.max(right, x)) - x - segment; break      // (txttab.cxx PostFormat: std::min(GetTabPos(), rInf.Width()))
    case 'c': width = stop.position + segment / 2 > right ? right - x - segment : stop.position - x - segment / 2; break
    case 'd': width = stop.position - x - (decimal ?? segment); break
    default: return Math.max(0, Math.min(stop.position, Math.max(right, x)) - x)
  }
  // text that ends at the line's end must not wrap on a rounding: a hair short of it
  return Math.max(0, width - 0.05)
}

function ownTabs(paragraph: HTMLElement): Tab[] {
  const owns = (node: Node) => (node.parentElement?.closest(OWNER_SELECTOR) ?? null) === paragraph
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT)
  const texts: Text[] = []
  for (let node = walker.nextNode(); node; node = walker.nextNode())
    if ((node.nodeValue ?? '').includes('\t') && !node.parentElement?.classList.contains('tab-space') && owns(node)) texts.push(node as Text)
  for (const text of texts) {
    const parts = (text.nodeValue ?? '').split('\t')
    const fragment = document.createDocumentFragment()
    parts.forEach((part, i) => {
      if (i > 0) { const span = document.createElement('span'); span.className = 'tab-space'; span.textContent = '\t'; fragment.appendChild(span) }
      if (part) fragment.appendChild(document.createTextNode(part))
    })
    text.replaceWith(fragment)
  }
  return [...paragraph.querySelectorAll<HTMLElement>('.tab-space')].filter(owns)
    .map((span) => ({ span, ptab: span.parentElement?.closest<HTMLElement>('[data-ptab]')?.dataset.ptab?.split(' ') ?? null }))
}

/** Which way a paragraph's lines run on the page: down or up it (turned text) or across it, and whether against the axis (`left` or `top` growing). */
type Flow = { isVertical: boolean; isReversed: boolean }
/** A box in the paragraph's own directions (px): `start` to `end` along the line, growing the way the text runs; `lineStart` to `lineEnd` across it. */
type Box = { start: number; end: number; lineStart: number; lineEnd: number }

function flowOf(style: CSSStyleDeclaration): Flow {
  const mode = style.writingMode
  // sideways-lr runs up the page, the other turned modes down it; right-to-left text the other way
  return { isVertical: mode !== 'horizontal-tb', isReversed: (mode === 'sideways-lr') !== (style.direction === 'rtl') }
}

function boxOf(rect: DOMRect, { isVertical, isReversed }: Flow): Box {
  const [from, to, lineStart, lineEnd] = isVertical ? [rect.top, rect.bottom, rect.left, rect.right] : [rect.left, rect.right, rect.top, rect.bottom]
  return { start: isReversed ? -to : from, end: isReversed ? -from : to, lineStart, lineEnd }
}

/** A paragraph's part in a column, and how far its lines may begin before it (a hanging first line). */
type Part = Box & { hang: number }

/** The parts of the paragraph that hold `box`'s start, or the nearest: several where they lie side by side with no room between them (an indent out into the gap between the columns). */
function partsAt(box: Box, parts: Part[]): { near: Part[]; isInside: boolean } {
  const middle = (box.lineStart + box.lineEnd) / 2
  const away = parts.map((part) => Math.max(0, part.start - part.hang - box.start, box.start - part.end) + Math.max(0, part.lineStart - middle, middle - part.lineEnd)), least = Math.min(...away)
  return { near: parts.filter((_, i) => away[i]! <= least + 0.5), isInside: least <= 0.5 }
}

/**
 * The part of the paragraph the tab stands in: a paragraph laid out in columns has one in each (LibreOffice: an SwTextFrame each, whose own width a tab goes by, txttab.cxx
 * SwTabPortion::PreFormat). Where its place may be in several, the text up to it is followed through them in its order: it goes on in the next part where a piece stands above
 * the one before it, or beside it after a break or at that part's start. (The place alone does not tell: one line's end may be the other's start.)
 */
function partOf(tab: HTMLElement, box: Box, parts: Part[], element: HTMLElement, flow: Flow): Part {
  const { near, isInside } = partsAt(box, parts)
  if (near.length === 1 && isInside) return near[0]!
  let at = -1, before: Box | null = null, isBroken = false
  const follow = (piece: Box) => {
    const holding = partsAt(piece, parts).near.map((part) => parts.indexOf(part)), next = holding.find((i) => i > Math.max(at, 0))
    const isAbove = before !== null && piece.lineEnd <= before.lineStart + 1, isBeside = before !== null && !isAbove && piece.lineStart < before.lineEnd - 1
    const startsNext = next !== undefined && Math.abs(piece.start - parts[next]!.start) <= 1 && Math.abs(piece.start - (before?.end ?? piece.start)) > 1
    const goesOn = isBeside && !isBroken && Math.abs(piece.start - before!.end) <= 1 && !startsNext      // (blanks past the line's end)
    if (at < 0) at = isBroken ? next ?? holding[0]! : holding[0]!
    else if (!goesOn && !holding.includes(at) || isAbove || isBeside && (isBroken || startsNext)) at = next ?? (holding.includes(at) ? at : holding[0]!)
    before = piece; isBroken = false
  }
  const walker = document.createTreeWalker(element, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT), range = document.createRange()
  for (let node = walker.nextNode(); node && node !== tab; node = walker.nextNode()) {
    if (node.nodeType === Node.ELEMENT_NODE) { if ((node as Element).matches('.page-break, .column-break')) isBroken = true; continue }
    if (node.parentElement?.closest(OWNER_SELECTOR) !== element) continue
    range.selectNodeContents(node)
    for (const rect of range.getClientRects()) if (rect.height > 0) follow(boxOf(rect, flow))
  }
  follow(box)
  return parts[at]!
}

/** Width of the part of `range` on the line of `line` (px), from its first to its last box there; `parts`: the paragraph's, `part` the line's. */
function widthOnLine(range: Range, line: Box, flow: Flow, parts: Part[], part: Part): number {
  let start = Infinity, end = -Infinity
  for (const rect of range.getClientRects()) {
    const box = boxOf(rect, flow)
    if (parts.length > 1 && !partsAt(box, parts).near.includes(part)) continue
    if (box.lineEnd <= line.lineStart + 1 || box.lineStart >= line.lineEnd - 1) continue
    start = Math.min(start, box.start); end = Math.max(end, box.end)
  }
  return end > start ? end - start : 0
}

/** Where the paragraph's first line begins, if `tab` stands on that line (null: on a later one). */
function firstLineStart(paragraph: HTMLElement, tab: HTMLElement, line: Box, flow: Flow): number | null {
  const range = document.createRange(), walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT)
  let start = line.start
  for (let node = walker.nextNode(); node && !tab.contains(node); node = walker.nextNode()) {
    if (node.parentElement?.closest(OWNER_SELECTOR) !== paragraph && !node.parentElement?.closest('.list-marker')) continue
    range.selectNodeContents(node)
    for (const rect of range.getClientRects()) if (rect.height > 0) {
      const box = boxOf(rect, flow)
      if (box.lineEnd <= line.lineStart + 1 || box.lineStart >= line.lineEnd - 1) return null
      start = Math.min(start, box.start)
    }
  }
  return start
}

// Not the run text after a tab: what sits inside the paragraph's text but is not part of it (note marks, fields shown as
// placeholders, shapes and text boxes, list labels, nested cells, equations) - a decimal point there does not count
const NOT_RUN_TEXT = '.note-reference, .note-mark, .field-page-placeholder, .text-box, .word-shape, .word-picture-missing, .list-marker, td, math, sup, sub'

/** The text after `tab` up to the next tab (or the paragraph's end, its bar stops' lines, drawn last, not taken). */
function segmentRange(paragraph: HTMLElement, tab: HTMLElement, next: HTMLElement | undefined): Range {
  const segment = document.createRange()
  segment.setStartAfter(tab)
  const end = next ?? paragraph.querySelector(':scope > .tab-bar')
  if (end) segment.setEndBefore(end); else segment.setEnd(paragraph, paragraph.childNodes.length)
  return segment
}

/**
 * The part of that text before its first `point` in the run text (null: none). Walked from the tab to the next one, no further:
 * a paragraph's tabs read its text once together (LibreOffice notes the point as the portions after the tab are made, itrform2.cxx
 * SwTextFormatter::NewPortion, and the next tab ends it, txttab.cxx SwTabPortion::Format).
 */
function decimalRange(paragraph: HTMLElement, tab: HTMLElement, next: HTMLElement | undefined, point: string): Range | null {
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT)
  walker.currentNode = tab.lastChild ?? tab                 // its own tab character is not after it
  for (let node = walker.nextNode(); node && !next?.contains(node); node = walker.nextNode()) {
    const nested = node.parentElement?.closest(NOT_RUN_TEXT)
    if (nested && paragraph.contains(nested)) continue
    const at = (node.nodeValue ?? '').indexOf(point)
    if (at < 0) continue
    const decimal = document.createRange()
    decimal.setStartAfter(tab)
    decimal.setEnd(node, at)
    return decimal
  }
  return null
}

/**
 * Bar stops: a vertical line through the paragraph at the stop. Measured like the tabs, from the text's start edge less the
 * start indent: a paragraph border's line and space sit inside the box here (Word draws them in the indent), so the line moves
 * in with the text by the box's start padding and border.
 */
function drawBars(paragraph: Paragraph) {
  const { element, data } = paragraph
  for (const old of element.querySelectorAll(':scope > .tab-bar')) old.remove()
  const bars = data.stops.filter((s) => s.alignment === 'b')
  if (!bars.length) return
  const style = getComputedStyle(element)
  if (style.position === 'static') element.style.position = 'relative'
  // the bar's inset counts from the padding box; the text starts after the padding (CSS px -> pt: 3/4)
  const padding = parseFloat(style.paddingInlineStart) * 0.75
  for (const bar of bars) {
    const line = document.createElement('span')
    line.className = 'tab-bar'
    line.style.insetInlineStart = `${+(bar.position - data.start + padding).toFixed(2)}pt`
    element.appendChild(line)
  }
}

type Planned = { span: HTMLElement; at: string; place: Place; width: number; leader: string; underline: Underline | null; wraps: boolean; isFirst: boolean; staysBroken: boolean }

/**
 * The line break before a tab that goes to the next line: an empty span whose break is CSS generated content (library stylesheet
 * `.tab-break::before { content: "\A"; white-space: pre }`), not a <br> - generated content is not text, so copying the paragraph
 * gives exactly the document's text (the tab, no extra line break).
 */
function isTabBreak(node: Node | null): node is HTMLElement {
  return node instanceof HTMLElement && node.classList.contains('tab-break')
}

/** The paragraphs of `root` whose tabs are placed here. */
function tabbedParagraphs(root: Element): Set<HTMLElement> {
  const found = new Set<HTMLElement>(root.querySelectorAll<HTMLElement>('[data-tabs]'))
  for (const ptab of root.querySelectorAll<HTMLElement>('[data-ptab]')) { const owner = ptab.closest<HTMLElement>(PARAGRAPH_SELECTOR); if (owner) found.add(owner) }
  return found
}

/** On a flow whose objects are placed after the decoration (pagedFloats.ts fitFloats): the tabs beside them get their widths there, where their lines then stand, and none before. */
export const TABS_LATER = 'paged-tabs-later'

/**
 * Lays out the tabs of every marked paragraph inside `root`: wrap and zero (writes), then `settleTabs`.
 */
export function placeTabs(root: Element) {
  const paragraphs: Paragraph[] = []
  const isLeft = (element: HTMLElement) => element.closest('.paged-beside')?.closest(`.${TABS_LATER}`) != null
  for (const element of tabbedParagraphs(root)) {
    const data = parseTabData(element.dataset.tabs)
    const hasTab = (element.textContent ?? '').includes('\t')
    const paragraph: Paragraph = { element, data, tabs: hasTab ? ownTabs(element) : [], flow: { isVertical: false, isReversed: false } }
    if (data.stops.some((s) => s.alignment === 'b')) drawBars(paragraph)
    if (!paragraph.tabs.length) continue
    if (isLeft(element)) { for (const { span } of paragraph.tabs) takeWidth(span); continue }
    paragraphs.push(paragraph)
  }
  if (!paragraphs.length) return

  // a justified line is measured as it is before its spaces are stretched (LibreOffice: the tab from the width reached as the line is formatted, txttab.cxx NewTabPortion rInf.X(), the stretching after
  // the whole line, itradj.cxx CalcNewBlock). Read stretched, a tab after another one stood too far on: the first one's width takes that much of the stretching. Lines break the same either way
  const stretched = paragraphs.filter(({ element }) => { const { textAlign, textAlignLast } = getComputedStyle(element); return textAlign === 'justify' || textAlignLast === 'justify' })
    .map(({ element }) => ({ element, own: element.getAttribute('style') }))
  for (const { element } of stretched) Object.assign(element.style, { textAlign: 'start', textAlignLast: 'auto' })

  // one layout: the scale (pt -> px, zoom included) from a box out of the line (a tab in a justified line is stretched with it), then every tab and its text
  for (const paragraph of paragraphs) for (const { span } of paragraph.tabs) takeWidth(span)
  const probe = root.ownerDocument.createElement('span')
  probe.style.cssText = 'position:absolute;inline-size:100pt;block-size:0;min-inline-size:0;max-inline-size:none;margin:0;border:0;padding:0;visibility:hidden'
  const scaleIn = (element: HTMLElement) => {
    element.append(probe)
    const box = boxOf(probe.getBoundingClientRect(), flowOf(getComputedStyle(element)))
    return (box.end - box.start) / 100
  }
  let pixelsPerPoint = scaleIn(paragraphs[0]!.element)
  // in the same layout: a tab in hidden text has no box, takes no room and ends no other tab's text (LibreOffice: the whole range is one hidden portion, itrform2.cxx lcl_BuildHiddenPortion)
  const shown = paragraphs.filter((paragraph) => (paragraph.tabs = paragraph.tabs.filter(({ span }) => span.getClientRects().length > 0)).length > 0)
  // (the first paragraph itself hidden: the scale is read in the first one shown)
  if (!pixelsPerPoint) pixelsPerPoint = (shown.length > 0 && scaleIn(shown[0]!.element)) || 4 / 3
  probe.remove()
  settleTabs(shown, pixelsPerPoint, true)
  for (const { element, own } of stretched) if (own === null) element.removeAttribute('style'); else element.setAttribute('style', own)
}

/** The tab has no width, and no break before it. */
function takeWidth(span: HTMLElement) {
  // (as it was made: a page drawn on is the page drawn new, to the letter)
  if (span.hasAttribute('style')) span.removeAttribute('style')
  delete span.dataset.leader
  delete span.dataset.underline
  const previous = span.previousSibling
  if (isTabBreak(previous)) previous.remove()
}

/** All tabs in `root` without a width, as they are before they are placed. */
export function bareTabs(root: Element): void { for (const span of root.querySelectorAll<HTMLElement>('.tab-space')) takeWidth(span) }

/** Gives a tab what was planned for it. */
function giveWidth({ span, width, leader, underline, wraps }: Planned) {
  // a left stop past the line's end: the tab goes to the next line (txttab.cxx PreFormat bFull) - a break before it
  if (wraps && !isTabBreak(span.previousSibling)) {
    const lineBreak = document.createElement('span'); lineBreak.className = 'tab-break'; span.before(lineBreak)
  }
  span.style.paddingInlineEnd = `${Math.floor(width * 100) / 100}pt`
  if (leader) span.dataset.leader = leader; else delete span.dataset.leader
  if (underline) {
    span.dataset.underline = ''
    span.style.setProperty('--fdv-tab-underline-style', underline.style)
    span.style.setProperty('--fdv-tab-underline-color', underline.color)
    span.style.setProperty('--fdv-tab-underline-thickness', underline.thickness)
  } else delete span.dataset.underline
}

/** Widths are cut to a hundredth of a point, and boxes to a layout unit. */
const SAME_WIDTH = 0.06
const widthOf = (span: HTMLElement) => parseFloat(span.style.paddingInlineEnd) || 0
const isSameWidth = ({ span, width }: Planned) => Math.abs(Math.floor(width * 100) / 100 - widthOf(span)) <= SAME_WIDTH

/** A width a tab had, and where it stood with it: the paragraph's piece, the line in it, the place in the line. */
interface Tried { width: number; isBroken: boolean; place: Place }
type Place = readonly [number, number, number]
const isFurther = (one: Place, other: Place) => { const at = one.findIndex((value, i) => Math.abs(value - other[i]!) > 0.5); return at >= 0 && one[at]! > other[at]! }
const isSameTry = (one: Tried, other: Tried) => one.isBroken === other.isBroken && Math.abs(one.width - other.width) <= SAME_WIDTH && !isFurther(one.place, other.place) && !isFurther(other.place, one.place)
/** So often a tab may be wrong at one place with one width (settleTabs): once is ordinary, a second time what stands beside it may have moved; then it goes round. */
const SAME_WRONG = 2

/**
 * Gives every tab of the paragraphs the width that takes it from its place to its stop: all of them read in one layout, those that are wrong written, and read again, until every one is right in the same
 * layout. LibreOffice places a tab once, as its line is formatted (itrform2.cxx SwTextFormatter::NewPortion, txttab.cxx NewTabPortion), from the place reached in it, and formats only lines that moved.
 * Lines are filled one after the other, so where each tab in turn has its width, all of them are right; each step sets the first wrong one of every paragraph for good, and those after it as their lines
 * stand now. Two are asked more: a tab sent on by a break before it has to go on still, from the place it left; and one that begins a line without a break may be there by a width it had elsewhere: it is
 * asked without one. Some have no width that is right where it takes them: an object anchored after the tab in its line goes elsewhere by it, and the line with it. Or the line goes to the next
 * page by it, for the widows' sake, and comes back by the width it needs there. Where one comes back to where it was found wrong before (`SAME_WRONG`), it keeps the width with which it stood furthest on: LibreOffice takes no line back that went on. `areBare`: no tab has a width yet. Returns whether anything was written.
 */
function settleTabs(paragraphs: readonly Paragraph[], pixelsPerPoint: number, areBare: boolean): boolean {
  /** The tabs that begin a line, and stood there without a width: at this place (null: asked now). */
  const asked = new Map<HTMLElement, string | null>()
  if (areBare) for (const { tabs } of paragraphs) for (const { span } of tabs) asked.set(span, null)
  /** What each tab had, and where it stood with it, each time it was the first wrong one; and those that keep one of these. */
  const tried = new Map<HTMLElement, Tried[]>(), kept = new Set<HTMLElement>()
  let isWritten = false
  for (let step = 4 * Math.max(0, ...paragraphs.map(({ tabs }) => tabs.length)) + 2; step > 0; step--) {
    const wrong: { plan: Planned; isDoubtful: boolean }[] = [], objects: ObjectEdges = { forward: new Map(), reversed: new Map() }
    for (const paragraph of paragraphs) {
      const planned = planTabs(paragraph, pixelsPerPoint, objects)
      for (const { span, at } of planned) if (asked.get(span) === null) asked.set(span, at)
      const first = planned.findIndex((plan) => !kept.has(plan.span) && !isRight(plan, paragraph, asked))
      if (first < 0) continue
      const plan = planned[first]!, isBroken = isTabBreak(plan.span.previousSibling), before = tried.get(plan.span) ?? []
      const now: Tried = { width: widthOf(plan.span), isBroken, place: plan.place }
      before.push(now)
      tried.set(plan.span, before)
      // (those after it stand elsewhere once it is right)
      for (const { span } of paragraph.tabs.slice(paragraph.tabs.findIndex(({ span }) => span === plan.span) + 1)) tried.delete(span)
      if (before.filter(one => isSameTry(one, now)).length > SAME_WRONG) {
        const furthest = before.reduce((one, other) => isFurther(other.place, one.place) ? other : one)
        kept.add(plan.span)
        wrong.push({ plan: { ...plan, width: furthest.width, wraps: furthest.isBroken }, isDoubtful: false })
        continue
      }
      if (isBroken ? !plan.staysBroken : !plan.wraps && isSameWidth(plan)) { wrong.push({ plan, isDoubtful: true }); continue }
      for (const one of planned.slice(first)) if (!kept.has(one.span) && (one.wraps || !isSameWidth(one))) wrong.push({ plan: one, isDoubtful: false })
    }
    if (wrong.length === 0) break
    isWritten = true
    for (const { plan, isDoubtful } of wrong) if (isDoubtful) { takeWidth(plan.span); asked.set(plan.span, null) } else { if (kept.has(plan.span)) takeWidth(plan.span); giveWidth(plan) }
  }
  return isWritten
}

/** Where a tab stands: its first box, its character. Where a line has to end right behind it (pagedFloats.ts breakLine) its width may go on alone at the next one's beginning, and the box round both leaves the empty character out. */
const tabRect = (span: HTMLElement): DOMRect => span.getClientRects()[0] ?? span.getBoundingClientRect()

/** Whether a tab is surely right where it stands with the width it has, those before it being right. Reads only. */
function isRight(plan: Planned, { element, flow }: Paragraph, asked: ReadonlyMap<HTMLElement, string | null>): boolean {
  const { span } = plan, isBroken = isTabBreak(span.previousSibling)
  // (on a line of its own already, and no stop there either)
  if (plan.wraps) return isBroken && plan.staysBroken && widthOf(span) === 0
  if (!isSameWidth(plan)) return false
  return isBroken ? plan.staysBroken : !plan.isFirst || asked.get(span) === plan.at || !beginsLine(element, span, boxOf(tabRect(span), flow), flow)
}

/**
 * The tabs in `roots`, placed before (placeTabs), where their lines may stand elsewhere now: an object beside them has moved. Read, and written only where one is not right any more (`settleTabs`).
 * Justified lines must not be stretched while this runs (placeTabs sees to that for itself). Returns whether anything was written, and the roots with a tab that has another width now.
 */
export function placeMovedTabs(roots: readonly HTMLElement[], pixelsPerPoint: number): { isWritten: boolean; changed: Set<HTMLElement> } {
  const paragraphs: Paragraph[] = [], changed = new Set<HTMLElement>(), before: { root: HTMLElement; span: HTMLElement; isBroken: boolean; width: number }[] = []
  for (const root of roots) for (const element of tabbedParagraphs(root)) {
    if (!element.querySelector('.tab-space')) continue                                       // (the host places none)
    const tabs = ownTabs(element).filter(({ span }) => span.getClientRects().length > 0)
    if (tabs.length === 0) continue
    paragraphs.push({ element, data: parseTabData(element.dataset.tabs), tabs, flow: { isVertical: false, isReversed: false } })
    for (const { span } of tabs) before.push({ root, span, isBroken: isTabBreak(span.previousSibling), width: widthOf(span) })
  }
  const isWritten = settleTabs(paragraphs, pixelsPerPoint, false)
  if (isWritten) for (const { root, span, isBroken, width } of before) if (isTabBreak(span.previousSibling) !== isBroken || Math.abs(widthOf(span) - width) > SAME_WIDTH) changed.add(root)
  return { isWritten, changed }
}

/**
 * Whether the tab is the first thing of a line that is not the paragraph's first, or its first word's end: no line breaks between a word and the tab after it, so that by the tab's width the word may have
 * gone along to where it stands (LibreOffice, filling the line from its beginning, has the word on the line before if it fits there: itrform2.cxx SwTextFormatter::BuildPortions).
 */
function beginsLine(paragraph: HTMLElement, tab: HTMLElement, line: Box, flow: Flow): boolean {
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT), range = document.createRange()
  walker.currentNode = tab
  let isPastWord = false
  for (let node = walker.previousNode() as Text | null; node; node = walker.previousNode() as Text | null) {
    if (node.length === 0 || node.parentElement?.closest(OWNER_SELECTOR) !== paragraph) continue
    for (let at = node.length - 1; at >= 0; at--) {
      const isSpace = /[ \t\u200b]/.test(node.data[at]!)
      // the word's letters, and the space before it: what stands before that is asked
      if (!isPastWord) { if (isSpace) isPastWord = true; if (node.data[at] !== '\t') continue }
      else if (isSpace && node.data[at] !== '\t') continue
      range.setStart(node, at); range.setEnd(node, at + 1)
      const rect = [...range.getClientRects()].at(-1)
      if (!rect) continue
      const box = boxOf(rect, flow)
      return box.lineEnd <= line.lineStart + 1 || box.lineStart >= line.lineEnd - 1
    }
  }
  return false
}

/** An object at the side lines end at: from where it takes room, and the lines it stands beside. */
type ObjectEdge = Box
/** Those read in one layout, by the flow they stand in and the way its lines run. */
interface ObjectEdges { forward: Map<HTMLElement, ObjectEdge[]>; reversed: Map<HTMLElement, ObjectEdge[]> }
/** Those a paragraph's lines may end at: of its own, and in the page's flow of the paragraphs before it. Read once a layout (`known`, by flow). */
function endObjects(element: HTMLElement, flow: Flow, known: ObjectEdges, zoom: number): ObjectEdge[] {
  const holder = element.closest('.paged-beside')?.closest<HTMLElement>('.paged-page-body, .paged-measure') ?? element
  const side = flow.isReversed ? known.reversed : known.forward
  let edges = side.get(holder)
  if (!edges) {
    edges = []
    for (const float of holder.querySelectorAll<HTMLElement>('[style*="float:"], .paged-line-under')) {
      const own = getComputedStyle(float)
      if (own.float !== (flow.isReversed ? 'left' : 'right') || float.parentElement!.closest('td, th, [style*="float:"]')) continue
      // (where it takes room, not where it is painted: `lift` moves one over the lines above its own, which stay as wide as they were, and one that takes no width beside another)
      const px = (length: string) => (parseFloat(length) || 0) * zoom, margin = px(flow.isReversed ? own.marginRight : own.marginLeft), isMoved = own.position === 'relative', across = isMoved ? px(own.left) * (flow.isReversed ? -1 : 1) : 0, down = isMoved ? px(own.top) : 0
      const pieces = [...float.getClientRects()].filter(rect => rect.height > 0)
      for (const [at, rect] of pieces.entries()) {
        const box = boxOf(rect, flow)
        edges.push({ start: box.start - margin - across, end: box.end - across, lineStart: box.lineStart - down - (at === 0 ? px(own.marginTop) : 0), lineEnd: box.lineEnd - down + (at === pieces.length - 1 ? px(own.marginBottom) : 0) })
      }
    }
    side.set(holder, edges)
  }
  return edges
}

/** The widths of a paragraph's tabs, from one layout - reads only. They stand where the widths they have took them (`shift`: what the ones before on the line will take more). */
function planTabs(paragraph: Paragraph, pixelsPerPoint: number, objects: ObjectEdges) {
  const { element, data, tabs } = paragraph
  const style = getComputedStyle(element)
  const flow = paragraph.flow = flowOf(style)
  const zoom = pixelsPerPoint * 0.75      // a computed style's lengths are CSS px before the zoom, the boxes after it
  const hang = Math.max(0, -parseFloat(style.textIndent) || 0) * zoom, shown = element.getClientRects()
  const parts: Part[] = (shown.length ? [...shown] : [element.getBoundingClientRect()]).map((rect) => ({ ...boxOf(rect, flow), hang }))
  const insetStart = (parseFloat(style.paddingInlineStart) + parseFloat(style.borderInlineStartWidth)) * zoom
  const insetEnd = (parseFloat(style.paddingInlineEnd) + parseFloat(style.borderInlineEndWidth)) * zoom
  // widths, line by line (a tab moves everything after it on its line); positions read live, so earlier tabs count as set
  let shift = 0, lineAt = NaN, partAt: Part | null = null, pushed = 0
  // (a hanging first line may stand beside an object: of its own paragraph, or of one before in the page's flow)
  const mayBePushed = data.firstLine < 0 && (element.closest('.paged-beside') !== null || element.querySelector('[style*="float:"]') !== null)
  const lineStart = data.start + Math.max(0, data.firstLine) + 0.5
  const planned: Planned[] = [], edges = flow.isVertical ? [] : endObjects(element, flow, objects, zoom)
  /** Where a line ends: at the paragraph's end, or at an object that stands beside it there (itrform2.cxx CalcFlyWidth: rInf.Width() is the fly portion's place). */
  const endOf = (line: Box, part: Part) => Math.min(part.end - insetEnd, ...edges.filter(one => one.start > part.start && one.start < part.end && one.lineStart < line.lineEnd - 1 && one.lineEnd > line.lineStart + 1 && one.end > line.start).map(one => one.start))
  for (let i = 0; i < tabs.length; i++) {
    const tab = tabs[i]!
    const line = boxOf(tabRect(tab.span), flow)
    const part = parts.length > 1 ? partOf(tab.span, line, parts, element, flow) : parts[0]!
    const isFirst = part !== partAt || Math.abs(line.lineStart - lineAt) > 1, 
      // (counted from the paragraph's piece: the ones above it are being settled too, and move it as a whole)
      place: Place = [parts.indexOf(part), line.lineStart - part.lineStart, line.start - part.start], at = place.map(value => value.toFixed(1)).join(' ')
    if (isFirst) { shift = 0; lineAt = line.lineStart; partAt = part }
    const toPoints = (x: number) => (x - part.start - insetStart) / pixelsPerPoint + data.start
    const right = toPoints(part.end - insetEnd), lineEnd = toPoints(endOf(line, part))
    if (isFirst) { const begins = mayBePushed ? firstLineStart(element, tab.span, line, flow) : null; pushed = begins === null ? 0 : Math.max(0, toPoints(begins) - data.start - data.firstLine) }
    const x = toPoints(line.start) + shift
    // (whether one sent on by a break before it still has no stop on the line it left)
    const before = tab.span.previousSibling, left = isTabBreak(before) ? boxOf(before.getBoundingClientRect(), flow) : null
    const leftAt = left && toPoints(left.start), leftStop = leftAt !== null ? nextStop(data, leftAt, right, 0) : null
    const staysBroken = left !== null && Math.abs(left.lineStart - line.lineStart) > 1 && leftAt! > lineStart && leftStop!.alignment === 'l' && leftStop!.position >= toPoints(endOf(left, part)) - 0.01
    let stop: Stop
    if (tab.ptab) {
      const [alignment = 'l', leader = '-', relativeTo = 'm'] = tab.ptab
      const start = relativeTo === 'i' ? data.start : 0
      stop = { position: alignment === 'r' ? right : alignment === 'c' ? (start + right) / 2 : start, alignment, leader: leader === '-' ? '' : leader }
    } else stop = nextStop(data, x, right, pushed)
    if (!tab.ptab && stop.alignment === 'l' && stop.position >= lineEnd - 0.01 && x > lineStart) {   // bFull: Width() <= X + PrtWidth() (txttab.cxx SwTabPortion::PreFormat)
      planned.push({ span: tab.span, at, place, width: 0, leader: '', underline: null, wraps: true, isFirst, staysBroken })
      break                                    // the rest is laid out after the break, on the next line
    }
    // the text after the tab is measured only for a stop that needs it (right / centre / decimal)
    const next = tabs[i + 1]?.span
    const segment = stop.alignment === 'l' ? 0 : widthOnLine(segmentRange(element, tab.span, next), line, flow, parts, part) / pixelsPerPoint
    const beforePoint = stop.alignment === 'd' ? decimalRange(element, tab.span, next, stop.decimal ?? '.') : null
    const decimal = beforePoint ? widthOnLine(beforePoint, line, flow, parts, part) / pixelsPerPoint : null
    const width = tabWidth(stop, x, segment, decimal, lineEnd)
    shift += width - widthOf(tab.span)
    planned.push({ span: tab.span, at, place, width, leader: width > 0 ? stop.leader : '', underline: width > 0 ? underlineOf(tab.span, element) : null, wraps: false, isFirst, staysBroken })
  }
  return planned
}

type Underline = { style: string; color: string; thickness: string }

/** The underline the tab's run draws (the nearest element inside the paragraph that sets one), or null. */
function underlineOf(span: HTMLElement, paragraph: HTMLElement): Underline | null {
  for (let element = span.parentElement; element && element !== paragraph; element = element.parentElement) {
    const style = getComputedStyle(element)
    if (style.textDecorationLine.includes('underline')) return { style: style.textDecorationStyle, color: style.textDecorationColor, thickness: style.textDecorationThickness }
  }
  return null
}
