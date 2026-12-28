/**
 * Text effects (WordArt / Fontwork) of FastDocView blocks, finished with the browser's font metrics - what the library's
 * HTML writer cannot know. The library writes each effect line as SVG text on a path with `data-fontwork-*` attributes
 * (FastDocView Html/WordShapeHtml.cs AppendTextOnPaths); this module lays them out as LibreOffice's Fontwork does
 * (svx/source/customshapes/EnhancedCustomShapeFontWork.cxx, master read 2026-12-28):
 *
 * - single outline (`data-fontwork="single"`): CalculateHorizontalScalingFactor measures every line of the shape at
 *   the line height (shape height / lines) and takes the smallest outline-length / text-width ratio; GetFontWorkOutline
 *   multiplies the line height by it - the text is set at that size, so the widest line just fills its outline.
 *   Placed per the shape's alignment (gtextAlign: stretch / justify spread over the outline, centre, left, right -
 *   filter/source/msfilter/msdffimp.cxx:4466-4478, default centre); each line runs on the outline moved along its normals by the line's
 *   distance from the middle of them all, its letters' middle on it (FitTextOutlinesToShapeOutlines); textPath turns each glyph along it.
 * - paired outlines (`data-fontwork="pair"`): GetTextAreaOutline sets the lines of a text area one under the other, a font height apart, each as
 *   wide as it is at one and the same size and aligned with the others; FitTextOutlinesToShapeOutlines moves every point of every glyph to
 *   (fx, fy) of the area they cover -> upper(fx) + (lower(fx) - upper(fx)) * fy, fx and fy taken along each outline's length. The
 *   browser gives no glyph outlines: the lines are drawn once into a canvas and the edge of the letters is followed there, to a part of a pixel. The
 *   points are moved as LibreOffice's; the letters are one SVG path, sharp at every zoom, with the shape's fill and its line round them
 *   (CreateSdrObjectFromParagraphOutlines). The text itself stays in the DOM (transparent) for selection.
 *
 * `data-fontwork-shape="font"` (what Word does unless the file says trim): the area is not what the letters cover but the font's own, as Word prints it (WordTextEffectFit.Font):
 * the lines a font line height apart, from one em less the descent above the first baseline to the descent below the last, as wide as the text runs on. On a single
 * outline that area's middle is on the outline.
 *
 * Work: once for each shape put in the page, by its own letters (about 5 ms between two outlines, 2026-12-28); nothing when the page scrolls or zooms.
 */

export type Point = { x: number; y: number }

/** Points of an SVG path made of M / L commands (the library writes outlines that way). */
export function parsePolyline(data: string): Point[] {
  const points: Point[] = []
  const pattern = /[ML]\s*(-?[\d.]+)[ ,]+(-?[\d.]+)/g
  let match: RegExpExecArray | null
  while ((match = pattern.exec(data))) points.push({ x: Number(match[1]), y: Number(match[2]) })
  return points
}

/** The point at a fraction of a polyline's length (EnhancedCustomShapeFontWork.cxx CalcDistances, GetPoint), for many fractions of one. */
export function pointsAlong(points: readonly Point[]): (fraction: number) => Point {
  const ends = [0]
  for (let i = 1; i < points.length; i++) ends.push(ends[i - 1]! + Math.hypot(points[i]!.x - points[i - 1]!.x, points[i]!.y - points[i - 1]!.y))
  const total = ends[ends.length - 1]!
  return fraction => {
    if (points.length === 0) return { x: 0, y: 0 }
    const target = Math.max(0, Math.min(1, fraction)) * total
    let low = 1, high = points.length - 1
    while (low < high) { const middle = (low + high) >> 1; if (ends[middle]! >= target) high = middle; else low = middle + 1 }
    const a = points[low - 1] ?? points[0]!, b = points[low] ?? a, step = (ends[low] ?? 0) - (ends[low - 1] ?? 0)
    const t = step > 0 ? (target - ends[low - 1]!) / step : 1
    return { x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t }
  }
}

/** A polyline moved along its normals (each point's from its neighbours: FitTextOutlinesToShapeOutlines, vNorm), to the right of its direction for a positive distance: down, for a line that runs right. */
export function movedAlongNormals(points: readonly Point[], distance: number): Point[] {
  return points.map((point, i) => {
    const a = points[Math.max(0, i - 1)]!, b = points[Math.min(points.length - 1, i + 1)]!
    const length = Math.hypot(b.x - a.x, b.y - a.y)
    return length > 0 ? { x: point.x - ((b.y - a.y) / length) * distance, y: point.y + ((b.x - a.x) / length) * distance } : point
  })
}

/** The single-outline fit factor: the smallest outline-length / text-width over the shape's lines (CalculateHorizontalScalingFactor). */
export function fitFactor(lines: readonly { length: number; width: number }[]): number {
  const scales = lines.filter(({ width }) => width > 0).map(({ length, width }) => length / width)
  return scales.length > 0 ? Math.min(...scales) : 1
}

/**
 * The edges of what is drawn in a picture's alpha channel, as closed polygons (no point twice): between the pixels, where the alpha would be a half (marching squares).
 * What is drawn is on the same side all along an edge, so holes run the other way.
 */
export function tracedEdges(alpha: (x: number, y: number) => number, width: number, height: number): Point[][] {
  // a cell has four pixels at its corners (those outside the picture are empty) and four edges between them; an edge has one number, whichever of its two cells asks
  const across = width + 2, half = 127.5
  const at = (x: number, y: number) => x < 0 || y < 0 || x >= width || y >= height ? 0 : alpha(x, y)
  const top = (x: number, y: number) => 2 * ((y + 1) * across + x + 1), left = (x: number, y: number) => top(x, y) + 1
  const next = new Map<number, number>()
  for (let y = -1; y < height; y++) {
    let above = 0, below = 0                                       // the left pixels of the cell
    for (let x = -1; x < width; x++) {
      const aboveRight = at(x + 1, y) > half ? 1 : 0, belowRight = at(x + 1, y + 1) > half ? 1 : 0
      const kind = above | (aboveRight << 1) | (belowRight << 2) | (below << 3)
      above = aboveRight; below = belowRight
      if (kind === 0 || kind === 15) continue
      const T = top(x, y), B = top(x, y + 1), L = left(x, y), R = left(x + 1, y)
      const steps = STEPS[kind]!
      for (let i = 0; i < steps.length; i += 2) next.set([T, R, B, L][steps[i]!]!, [T, R, B, L][steps[i + 1]!]!)
    }
  }
  const pointOn = (edge: number): Point => {
    const cell = edge >> 1, x = (cell % across) - 1, y = Math.floor(cell / across) - 1
    const a = at(x, y), b = edge & 1 ? at(x, y + 1) : at(x + 1, y), t = (half - a) / (b - a)
    return edge & 1 ? { x: x + 0.5, y: y + 0.5 + t } : { x: x + 0.5 + t, y: y + 0.5 }
  }
  const polygons: Point[][] = []
  for (const start of next.keys()) {
    const polygon: Point[] = []
    for (let edge: number | undefined = start; edge !== undefined;) {
      const following = next.get(edge)
      if (following === undefined) break                           // back at the start: taken already
      polygon.push(pointOn(edge))
      next.delete(edge)
      edge = following
    }
    if (polygon.length > 2) polygons.push(polygon)
  }
  return polygons
}

/** Of a cell, by which corners are drawn (1 above left, 2 above right, 4 below right, 8 below left): from edge to edge (0 top, 1 right, 2 bottom, 3 left). */
const STEPS: readonly (readonly number[])[] = [[], [0, 3], [1, 0], [1, 3], [2, 1], [0, 3, 2, 1], [2, 0], [2, 3], [3, 2], [0, 2], [1, 0, 3, 2], [1, 2], [3, 1], [0, 1], [3, 0], []]

/** A closed polygon without the points that are nearer than `tolerance` to the line between those kept (Douglas-Peucker). */
export function simplified(polygon: readonly Point[], tolerance: number): Point[] {
  const count = polygon.length
  // a closed one has no ends: the first point and the one farthest from it
  let far = 0, most = 0
  for (let i = 1; i < count; i++) { const d = Math.hypot(polygon[i]!.x - polygon[0]!.x, polygon[i]!.y - polygon[0]!.y); if (d > most) { most = d; far = i } }
  const keep = new Uint8Array(count + 1)
  keep[0] = keep[far] = 1
  const open: [number, number][] = [[0, far], [far, count]]
  while (open.length > 0) {
    const [from, to] = open.pop()!, a = polygon[from]!, b = polygon[to % count]!
    const dx = b.x - a.x, dy = b.y - a.y, length = Math.hypot(dx, dy)
    let worst = -1, distance = tolerance
    for (let i = from + 1; i < to; i++) {
      const p = polygon[i]!, d = length > 0 ? Math.abs((p.x - a.x) * dy - (p.y - a.y) * dx) / length : Math.hypot(p.x - a.x, p.y - a.y)
      if (d > distance) { distance = d; worst = i }
    }
    if (worst >= 0) { keep[worst] = 1; open.push([from, worst], [worst, to]) }
  }
  return polygon.filter((_, i) => keep[i])
}

const SVG_NS = 'http://www.w3.org/2000/svg'
const numberOf = (text: Element, name: string, missing: number) => Number(text.getAttribute(`data-fontwork-${name}`) ?? missing)
const pathData = (points: readonly Point[]) => points.map(({ x, y }, i) => `${i === 0 ? 'M' : 'L'}${+x.toFixed(3)} ${+y.toFixed(3)}`).join('')
/** gtextAlign: 0 stretched, 4 letters and 5 words spread: every line as wide as its outline; 2 left, 3 right, else the middle. */
const fillsWidth = (align: number) => align === 0 || align === 4 || align === 5

/** The size a line is measured at in a canvas. */
const MEASURED = 100

/** Of a line of text in its font, in ems: how far it runs on, the font's height above and below the baseline, and what its letters cover (from the start of the line, and from the baseline). */
function measured(context: CanvasRenderingContext2D, text: SVGTextElement) {
  context.font = `${MEASURED}px ${text.getAttribute('font-family') ?? getComputedStyle(text).fontFamily}`
  context.textAlign = 'left'
  context.direction = getComputedStyle(text).direction === 'rtl' ? 'rtl' : 'ltr'
  const m = context.measureText(text.textContent ?? '')
  return {
    advance: m.width / MEASURED, ascent: m.fontBoundingBoxAscent / MEASURED, descent: m.fontBoundingBoxDescent / MEASURED,
    left: -m.actualBoundingBoxLeft / MEASURED, right: m.actualBoundingBoxRight / MEASURED, top: m.actualBoundingBoxAscent / MEASURED, bottom: m.actualBoundingBoxDescent / MEASURED,
  }
}

function layoutSingle(group: Element, context: CanvasRenderingContext2D) {
  const texts = [...group.querySelectorAll<SVGTextElement>('text[data-fontwork="single"]')]
  const byFont = group.getAttribute('data-fontwork-shape') === 'font'
  const lines = texts.map(text => {
    const height = numberOf(text, 'height', 0), metrics = measured(context, text)
    return { text, height, metrics, length: numberOf(text, 'length', 0), width: metrics.advance * height }
  })
  const factor = fitFactor(lines)
  for (const { text, height, metrics } of lines) {
    const size = height * factor, align = numberOf(text, 'align', 1), path = text.querySelector('textPath'), outline = text.previousElementSibling?.querySelector('path')
    if (!path || !outline) continue
    text.setAttribute('font-size', String(size))
    const distance = (numberOf(text, 'line', 0) - (numberOf(text, 'lines', 1) - 1) / 2) * size * (byFont ? metrics.ascent + metrics.descent : 1)
    const curve = distance === 0 ? null : movedAlongNormals(parsePolyline(outline.getAttribute('d') ?? ''), distance)
    if (curve) {
      // an outline of its own: the area's lines, and other shapes in the page, may have the same one
      outline.id += `-${Math.round(distance * 100)}`
      outline.setAttribute('d', pathData(curve))
      path.setAttribute('href', `#${outline.id}`)
    }
    // the middle of the font's em, or of the letters, on the outline
    text.setAttribute('dominant-baseline', 'alphabetic')
    text.setAttribute('dy', String(size * (byFont ? 0.5 - metrics.descent : (metrics.top - metrics.bottom) / 2)))
    if (fillsWidth(align)) {
      path.setAttribute('textLength', String(outline.getTotalLength()))
      path.setAttribute('lengthAdjust', align === 0 ? 'spacingAndGlyphs' : 'spacing')
    } else {
      path.removeAttribute('textLength')
      path.removeAttribute('lengthAdjust')
    }
    const place = fillsWidth(align) || align === 2 ? ['0', 'start'] : align === 3 ? ['100%', 'end'] : ['50%', 'middle']
    path.setAttribute('startOffset', place[0]!)
    text.setAttribute('text-anchor', place[1]!)
  }
}

/** The lines of one text area between its two outlines. */
function layoutPair(texts: SVGTextElement[], byFont: boolean, context: CanvasRenderingContext2D) {
  const first = texts[0]!, upperPoints = parsePolyline(first.getAttribute('data-fontwork-upper') ?? ''), lowerPoints = parsePolyline(first.getAttribute('data-fontwork-lower') ?? '')
  if (upperPoints.length < 2 || lowerPoints.length < 2) return
  // 1. the lines one under the other, in ems: their baselines, where each starts, and the area they are fitted by
  const lines = texts.map(text => ({ text, metrics: measured(context, text), align: numberOf(text, 'align', 1), line: numberOf(text, 'line', 0) }))
  const font = lines[0]!.metrics, pitch = byFont ? font.ascent + font.descent : 1
  const from = (m: typeof font) => byFont ? 0 : m.left, widthOf = (m: typeof font) => byFont ? m.advance : m.right - m.left
  const width = Math.max(...lines.map(({ metrics }) => widthOf(metrics)))
  if (!(width > 0)) return
  const tops = lines.map(({ metrics, line }) => line * pitch - metrics.top), bottoms = lines.map(({ metrics, line }) => line * pitch + metrics.bottom)
  const inkTop = Math.min(...tops), inkBottom = Math.max(...bottoms)
  const top = byFont ? font.descent - 1 : inkTop, height = byFont ? (numberOf(first, 'lines', 1) - 1) * pitch + 1 : inkBottom - inkTop
  if (!(height > 0)) return

  // 2. drawn once, large (300 px an em, less for a long text: at most about 200,000 pixels, a few milliseconds), and the edges of the letters followed. A pixel left free all round
  const drawn = lines.map(({ metrics, align }) => {
    const own = widthOf(metrics), stretch = fillsWidth(align) && own > 0 ? width / own : 1
    return { stretch, start: (fillsWidth(align) || align === 2 ? 0 : align === 3 ? width - own : (width - own) / 2) - from(metrics) * stretch }
  })
  const inkLeft = Math.min(...lines.map(({ metrics }, i) => drawn[i]!.start + metrics.left * drawn[i]!.stretch)), inkRight = Math.max(...lines.map(({ metrics }, i) => drawn[i]!.start + metrics.right * drawn[i]!.stretch))
  const em = Math.min(300, Math.sqrt(2e5 / ((inkRight - inkLeft) * (inkBottom - inkTop))))
  const canvas = context.canvas
  canvas.width = Math.ceil((inkRight - inkLeft) * em) + 4
  canvas.height = Math.ceil((inkBottom - inkTop) * em) + 4
  lines.forEach(({ text, line }, i) => {
    context.setTransform(drawn[i]!.stretch, 0, 0, 1, (drawn[i]!.start - inkLeft) * em + 2, (line * pitch - inkTop) * em + 2)
    context.font = `${em}px ${text.getAttribute('font-family') ?? getComputedStyle(text).fontFamily}`
    context.textAlign = 'left'
    context.direction = getComputedStyle(text).direction === 'rtl' ? 'rtl' : 'ltr'
    context.fillText(text.textContent ?? '', 0, 0)
  })
  const { width: across, height: down } = canvas, { data } = context.getImageData(0, 0, across, down)
  const edges = tracedEdges((x, y) => data[(y * across + x) * 4 + 3]!, across, down)

  // 3. every point between the outlines; on curved ones a long straight edge gets points between its ends (InsertMissingOutlinePoints)
  const upper = pointsAlong(upperPoints), lower = pointsAlong(lowerPoints), isCurved = upperPoints.length > 2 || lowerPoints.length > 2
  // by the letters: what the followed edges cover, for a browser tells the letters' bounds only roughly (on Windows two letters stretched over a wide shape stood 2 pt inside it)
  let [x0, y0, x1, y1] = [2 - inkLeft * em, 2 - (inkTop - top) * em, 2 + (width - inkLeft) * em, 2 + (top + height - inkTop) * em]
  if (!byFont && edges.length > 0) {
    [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity]
    for (const edge of edges) for (const { x, y } of edge) { x0 = Math.min(x0, x); y0 = Math.min(y0, y); x1 = Math.max(x1, x); y1 = Math.max(y1, y) }
  }
  const bent = (p: Point): Point => {
    const fx = (p.x - x0) / (x1 - x0), fy = (p.y - y0) / (y1 - y0)
    const u = upper(fx), l = lower(fx)
    return { x: u.x + (l.x - u.x) * fy, y: u.y + (l.y - u.y) * fy }
  }
  const longest = (width * em) / 128
  let outline = ''
  for (const edge of edges) {
    const points = simplified(edge, 0.1), moved: Point[] = []
    points.forEach((point, i) => {
      const following = points[(i + 1) % points.length]!, parts = isCurved ? Math.max(1, Math.ceil(Math.abs(following.x - point.x) / longest)) : 1
      for (let k = 0; k < parts; k++) moved.push(bent({ x: point.x + ((following.x - point.x) * k) / parts, y: point.y + ((following.y - point.y) * k) / parts }))
    })
    outline += `${pathData(moved)}Z`
  }

  // 4. one path with the shape's fill and line; the text stays for selection and reading aloud, not seen
  const letters = first.ownerDocument.createElementNS(SVG_NS, 'path')
  letters.setAttribute('class', 'fontwork-letters')
  letters.setAttribute('aria-hidden', 'true')
  letters.setAttribute('d', outline)
  letters.setAttribute('stroke-linejoin', 'round')
  for (const name of ['fill', 'stroke', 'stroke-width']) if (first.getAttribute(name) !== null) letters.setAttribute(name, first.getAttribute(name)!)
  first.before(letters)
  for (const text of texts) { text.setAttribute('fill-opacity', '0'); text.setAttribute('stroke', 'none') }
}

/**
 * The fill spans the text's own bounds: LibreOffice puts every glyph outline of the effect into ONE path object with the
 * shape's fill attributes (CreateSdrObjectFromParagraphOutlines: aPolyPoly of all
 * characters, SetMergedItemSet(the custom shape's set)), and a gradient fills its object's bounds. The library writes the
 * shape's paint over the shape's box; here a copy is made over the union of the letters: a linear gradient keeps its angle and is laid out again over the new box (the box
 * grown to the turned extent, basegfx gradienttools.cxx init1DGradientInfo :52-120), a rectangular shade is mapped onto it, a pattern keeps its tile size.
 */
function paintOverTextBounds(group: Element) {
  const painted = [...group.querySelectorAll<SVGGraphicsElement>('text[data-fontwork="single"], .fontwork-letters')]
  const references = painted.map(element => /^url\(#([^)]+)\)$/.exec(element.getAttribute('fill') ?? '')?.[1])
  if (!references.some(Boolean)) return
  let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity
  for (const element of painted) {
    const { x, y, width, height } = element.getBBox()
    if (width > 0) { minX = Math.min(minX, x); minY = Math.min(minY, y); maxX = Math.max(maxX, x + width); maxY = Math.max(maxY, y + height) }
  }
  if (!(maxX > minX && maxY > minY)) return
  const width = maxX - minX, height = maxY - minY
  painted.forEach((element, i) => {
    const server = references[i] ? group.ownerDocument.getElementById(references[i]!) : null
    if (!server) return
    const copy = server.cloneNode(true) as SVGElement
    copy.setAttribute('id', `${server.id}-text-${Math.round(minX * 100)}-${Math.round(minY * 100)}-${Math.round(width * 100)}-${Math.round(height * 100)}`)
    if (copy.tagName.toLowerCase() === 'lineargradient') {
      const x1 = Number(copy.getAttribute('x1')), y1 = Number(copy.getAttribute('y1')), x2 = Number(copy.getAttribute('x2')), y2 = Number(copy.getAttribute('y2'))
      const length = Math.hypot(x2 - x1, y2 - y1)
      if (length <= 0) return
      const dx = (x2 - x1) / length, dy = (y2 - y1) / length              // (sin a, cos a) of the gradient's turn
      const half = (height * Math.abs(dy) + width * Math.abs(dx)) / 2      // the turned extent of the text box
      const cx = minX + width / 2, cy = minY + height / 2
      copy.setAttribute('x1', String(cx - dx * half)); copy.setAttribute('y1', String(cy - dy * half))
      copy.setAttribute('x2', String(cx + dx * half)); copy.setAttribute('y2', String(cy + dy * half))
    } else if (copy.tagName.toLowerCase() === 'pattern') {
      const tileWidth = Number(copy.getAttribute('width')), tileHeight = Number(copy.getAttribute('height'))
      const isShade = server.id.startsWith('word-officeart-shade-')
      copy.setAttribute('patternTransform', isShade && tileWidth > 0 && tileHeight > 0
        ? `translate(${minX} ${minY}) scale(${width / tileWidth} ${height / tileHeight})`
        : `translate(${minX} ${minY})`)
    } else return
    const defs = group.ownerDocument.createElementNS(SVG_NS, 'defs')
    defs.appendChild(copy)
    group.insertBefore(defs, group.firstChild)
    element.setAttribute('fill', `url(#${copy.id})`)
  })
}

/** Lays out every text effect inside `root` once (marked done, so again on the same element is free). The fonts must be there. */
export function layoutFontwork(root: Element): void {
  let context: CanvasRenderingContext2D | null = null
  for (const group of root.querySelectorAll('g[data-fontwork-shape]:not([data-fontwork-done])')) {
    context ??= root.ownerDocument.createElement('canvas').getContext('2d', { willReadFrequently: true })
    if (!context) return
    group.setAttribute('data-fontwork-done', '')
    layoutSingle(group, context)
    const areas = new Map<string, SVGTextElement[]>()
    for (const text of group.querySelectorAll<SVGTextElement>('text[data-fontwork="pair"]')) {
      const outlines = `${text.getAttribute('data-fontwork-upper')} ${text.getAttribute('data-fontwork-lower')}`
      const area = areas.get(outlines)
      if (area) area.push(text)
      else areas.set(outlines, [text])
    }
    for (const texts of areas.values()) layoutPair(texts, group.getAttribute('data-fontwork-shape') === 'font', context)
    paintOverTextBounds(group)
  }
}
