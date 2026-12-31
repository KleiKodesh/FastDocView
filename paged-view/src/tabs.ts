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
    case 'r': width = stop.position - x - segment; break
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

/**
 * Where the text of the tab's line begins, after the tab before it at the earliest: the place in the text, not on the page.
 * What an earlier tab's width sends down to this line begins it anew, and moves the tab along it.
 */
function lineBegin(paragraph: HTMLElement, tab: HTMLElement, line: Box, flow: Flow, previous: HTMLElement | undefined): string {
  const range = document.createRange(), walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT)
  const isOnLine = (node: Text, from: number) => {
    range.setStart(node, from); range.setEnd(node, node.length)
    return [...range.getClientRects()].every((rect) => { const box = boxOf(rect, flow); return box.lineEnd > line.lineStart + 1 && box.lineStart < line.lineEnd - 1 })
  }
  let before = 0
  walker.currentNode = tab
  for (let node = walker.previousNode() as Text | null; node && !previous?.contains(node); node = walker.previousNode() as Text | null) {
    if (node.parentElement?.closest(OWNER_SELECTOR) !== paragraph) continue
    if (isOnLine(node, 0)) { before += node.length; continue }
    let from = 0, to = node.length
    while (to - from > 1) { const middle = (from + to) >> 1; if (isOnLine(node, middle)) to = middle; else from = middle }
    return `${before + node.length - to}`
  }
  return before + FROM_START
}
const FROM_START = ' from the start'

/** Where the paragraph's first line begins, the line `tab` stands on. */
function startOnLine(paragraph: HTMLElement, tab: HTMLElement, line: Box, flow: Flow): number {
  const range = document.createRange(), walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT)
  let start = line.start
  for (let node = walker.nextNode(); node && !tab.contains(node); node = walker.nextNode()) {
    if (node.parentElement?.closest(OWNER_SELECTOR) !== paragraph && !node.parentElement?.closest('.list-marker')) continue
    range.selectNodeContents(node)
    for (const rect of range.getClientRects()) if (rect.height > 0) start = Math.min(start, boxOf(rect, flow).start)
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

type Job = { paragraph: Paragraph; from: number; wrapped?: number }

/**
 * The line break before a tab that goes to the next line: an empty span whose break is CSS generated content (library stylesheet
 * `.tab-break::before { content: "\A"; white-space: pre }`), not a <br> - generated content is not text, so copying the paragraph
 * gives exactly the document's text (the tab, no extra line break).
 */
function isTabBreak(node: Node | null): node is HTMLElement {
  return node instanceof HTMLElement && node.classList.contains('tab-break')
}

/**
 * Lays out the tabs of every marked paragraph inside `root`: wrap and zero (writes), measure (one layout), set widths (writes),
 * then once more for each paragraph where a tab or its text landed on another line than it was measured on, or its line begins
 * with other words now (they moved the tab along it) - from that tab on, measured where it stands, as Word measures a tab on the
 * line it ends up on (LibreOffice: as the line is formatted, from the place reached in it, NewTabPortion). Each round fixes at least one more tab (a
 * tab's own place depends only on what comes before it), so it ends after at most two rounds per tab (moved, then to the next line).
 */
export function placeTabs(root: Element) {
  const paragraphs: Paragraph[] = []
  const candidates = new Set<HTMLElement>(root.querySelectorAll<HTMLElement>('[data-tabs]'))
  for (const ptab of root.querySelectorAll<HTMLElement>('[data-ptab]')) { const owner = ptab.closest<HTMLElement>(PARAGRAPH_SELECTOR); if (owner) candidates.add(owner) }
  for (const element of candidates) {
    const data = parseTabData(element.dataset.tabs)
    const hasTab = (element.textContent ?? '').includes('\t')
    const paragraph: Paragraph = { element, data, tabs: hasTab ? ownTabs(element) : [], flow: { isVertical: false, isReversed: false } }
    if (data.stops.some((s) => s.alignment === 'b')) drawBars(paragraph)
    if (!paragraph.tabs.length) continue
    paragraphs.push(paragraph)
  }
  if (!paragraphs.length) return

  // a justified line is measured as it is before its spaces are stretched (LibreOffice: the tab from the width reached as the line is formatted, txttab.cxx NewTabPortion rInf.X(), the stretching after
  // the whole line, itradj.cxx CalcNewBlock). Read stretched, a tab after another one stood too far on: the first one's width takes that much of the stretching. Lines break the same either way
  const stretched = paragraphs.filter(({ element }) => { const { textAlign, textAlignLast } = getComputedStyle(element); return textAlign === 'justify' || textAlignLast === 'justify' })
    .map(({ element }) => ({ element, own: element.getAttribute('style') }))
  for (const { element } of stretched) Object.assign(element.style, { textAlign: 'start', textAlignLast: 'auto' })

  let jobs: Job[] = paragraphs.map((paragraph) => ({ paragraph, from: 0 }))
  let pixelsPerPoint = 0
  const rounds = 2 * Math.max(...paragraphs.map((p) => p.tabs.length)) + 1
  for (let round = 0; round < rounds && jobs.length; round++) {
    for (const { paragraph, from, wrapped } of jobs)
      paragraph.tabs.slice(from).forEach(({ span }, k) => {
        if (span.style.paddingInlineEnd) span.style.paddingInlineEnd = '0px'
        delete span.dataset.leader
        delete span.dataset.underline
        const previous = span.previousSibling
        if (from + k !== wrapped && isTabBreak(previous)) previous.remove()
      })
    // one layout: the scale (pt -> px, zoom included) from a box out of the line (a tab in a justified line is stretched with it), then every tab and its text
    if (!pixelsPerPoint) {
      const probe = root.ownerDocument.createElement('span')
      probe.style.cssText = 'position:absolute;inline-size:100pt;block-size:0;min-inline-size:0;max-inline-size:none;margin:0;border:0;padding:0;visibility:hidden'
      const scaleIn = (element: HTMLElement) => {
        element.append(probe)
        const box = boxOf(probe.getBoundingClientRect(), flowOf(getComputedStyle(element)))
        return (box.end - box.start) / 100
      }
      pixelsPerPoint = scaleIn(paragraphs[0]!.element)
      // in the same layout: a tab in hidden text has no box, takes no room and ends no other tab's text (LibreOffice: the whole range is one hidden portion, itrform2.cxx lcl_BuildHiddenPortion)
      for (const paragraph of paragraphs) paragraph.tabs = paragraph.tabs.filter(({ span }) => span.getClientRects().length > 0)
      jobs = jobs.filter(({ paragraph }) => paragraph.tabs.length > 0)
      // (the first paragraph itself hidden: the scale is read in the first one shown)
      if (!pixelsPerPoint) pixelsPerPoint = (jobs.length > 0 && scaleIn(jobs[0]!.paragraph.element)) || 4 / 3
      probe.remove()
    }
    const results = jobs.map((job) => planTabs(job, pixelsPerPoint))
    for (const result of results)
      for (const { span, width, leader, underline, wraps } of result) {
        // a left stop past the line's end: the tab goes to the next line (txttab.cxx PreFormat bFull) - a break before it
        const previous = span.previousSibling
        if (wraps && !isTabBreak(previous)) {
          const lineBreak = document.createElement('span'); lineBreak.className = 'tab-break'; span.before(lineBreak)
        }
        span.style.paddingInlineEnd = `${Math.floor(width * 100) / 100}pt`
        if (leader) span.dataset.leader = leader
        if (underline) {
          span.dataset.underline = ''
          span.style.setProperty('--fdv-tab-underline-style', underline.style)
          span.style.setProperty('--fdv-tab-underline-color', underline.color)
          span.style.setProperty('--fdv-tab-underline-thickness', underline.thickness)
        }
      }
    // where a set width sent a tab or its text to another line, or a tab went to the next line, it is laid out again there
    const next: Job[] = []
    results.forEach((result, j) => {
      const { paragraph, from } = jobs[j]!
      const wrapped = result.findIndex((r) => r.wraps)
      if (wrapped === 0 && jobs[j]!.wrapped === from) return     // already on its own line: no stop fits there either
      const moved = result.findIndex(({ span, line, begin }, k) => {
        if (k === 0) return false
        const box = boxOf(span.getBoundingClientRect(), paragraph.flow)
        return Math.abs(box.lineStart - line) > 1 || begin !== null && lineBegin(paragraph.element, span, box, paragraph.flow, result[k - 1]!.span) !== begin
      })
      // (the first of them; a tab that goes to the next line has moved by the break before it)
      if (wrapped >= 0 && (moved < 0 || moved >= wrapped)) next.push({ paragraph, from: from + wrapped, wrapped: from + wrapped })
      else if (moved > 0) next.push({ paragraph, from: from + moved })
    })
    jobs = next
  }
  for (const { element, own } of stretched) if (own === null) element.removeAttribute('style'); else element.setAttribute('style', own)
}

/** Widths of the job's tabs (from its first one on; the ones before keep theirs), from one measuring pass - reads only. */
function planTabs({ paragraph, from }: Job, pixelsPerPoint: number) {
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
  const planned: { span: HTMLElement; line: number; begin: string | null; width: number; leader: string; underline: Underline | null; wraps: boolean }[] = []
  for (let i = from; i < tabs.length; i++) {
    const tab = tabs[i]!
    const line = boxOf(tab.span.getBoundingClientRect(), flow)
    const part = parts.length > 1 ? partOf(tab.span, line, parts, element, flow) : parts[0]!
    const isFirst = part !== partAt || Math.abs(line.lineStart - lineAt) > 1
    if (isFirst) { shift = 0; lineAt = line.lineStart; partAt = part }
    // (those after it on the line move with it)
    const begin = isFirst && i > from ? lineBegin(element, tab.span, line, flow, tabs[i - 1]!.span) : null
    const toPoints = (x: number) => (x - part.start - insetStart) / pixelsPerPoint + data.start
    const right = toPoints(part.end - insetEnd)
    if (isFirst) pushed = mayBePushed && lineBegin(element, tab.span, line, flow, undefined).endsWith(FROM_START) ? Math.max(0, toPoints(startOnLine(element, tab.span, line, flow)) - data.start - data.firstLine) : 0
    const x = toPoints(line.start) + shift
    let stop: Stop
    if (tab.ptab) {
      const [alignment = 'l', leader = '-', relativeTo = 'm'] = tab.ptab
      const start = relativeTo === 'i' ? data.start : 0
      stop = { position: alignment === 'r' ? right : alignment === 'c' ? (start + right) / 2 : start, alignment, leader: leader === '-' ? '' : leader }
    } else stop = nextStop(data, x, right, pushed)
    if (!tab.ptab && stop.alignment === 'l' && stop.position >= right - 0.01 && x > lineStart) {   // bFull: Width() <= X + PrtWidth()
      planned.push({ span: tab.span, line: line.lineStart, begin, width: 0, leader: '', underline: null, wraps: true })
      break                                    // the rest is laid out after the break, on the next line
    }
    // the text after the tab is measured only for a stop that needs it (right / centre / decimal)
    const next = tabs[i + 1]?.span
    const segment = stop.alignment === 'l' ? 0 : widthOnLine(segmentRange(element, tab.span, next), line, flow, parts, part) / pixelsPerPoint
    const beforePoint = stop.alignment === 'd' ? decimalRange(element, tab.span, next, stop.decimal ?? '.') : null
    const decimal = beforePoint ? widthOnLine(beforePoint, line, flow, parts, part) / pixelsPerPoint : null
    const width = tabWidth(stop, x, segment, decimal, right)
    shift += width
    planned.push({ span: tab.span, line: line.lineStart, begin, width, leader: width > 0 ? stop.leader : '', underline: width > 0 ? underlineOf(tab.span, element) : null, wraps: false })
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
