/**
 * Which paragraphs go round the object of a paragraph before them. LibreOffice: every line of the page goes round every object of it (txtfly.cxx SwTextFly::InitAnchoredObjList). Here, as far as the browser
 * lays it out in one go and a page can say where it goes on: the object is the only one of its paragraph and in the page's one column, and the paragraphs after it are plain text. Before the first that is not
 * (a tab, an indent, a number, a border, a table, another object, a break) the reach ends, and that one begins below the object, as each does without this. Told by the HTML alone, before anything is laid out,
 * so that the measurer and every drawn page say the same.
 */

/** The least height of a paragraph, px: so many of them, and the object's height is passed. */
export const LEAST_PARAGRAPH = 8

const ROOT = /^\s*<(?:p|h[1-6])\b[^>]*>/, FLOAT = /<(?:span|img|svg|div)\b[^>]*\bstyle="[^"]*\bfloat:[^>]*>/g
/** On the paragraph: what makes it more than text from side to side. (none of 0) */
const ON_ROOT = /data-page-break-before|data-column-span|data-paged-inline|(?:margin-(?:inline-start|inline-end|left|right)|text-indent|padding[a-z-]*|border[a-z-]*|background[a-z-]*|width|float|position|column-count)\s*:\s*(?!0(?:\.0+)?(?:pt|px|em|%)?\s*[;"])/
const SIDES = /[;"\s]margin\s*:\s*([^;"]+)/
/** In it: what stands in no line of text, or goes by the paragraph's side. */
const INSIDE = /\t|float:|<table|<hr|list-marker|page-break|column-break|tab-space|tab-break|data-break-waits|drop-cap|text-box|word-shape|display:\s*block|--text-through|section-break/

const lengthOf = (style: string, name: string) => { const found = new RegExp(`(?:^|[;"\\s])${name}\\s*:\\s*(-?[\\d.]+)(px|pt)`).exec(style); return found ? Number(found[1]) * (found[2] === 'pt' ? 4 / 3 : 1) : null }

/**
 * The paragraph's only object that text goes round: how far below its line it reaches, px (its box and the spaces over and under it). None or more than one, or its height is not told: more than any page.
 * One higher than a page is cut over two, and text beside it would stand on neither.
 */
export function objectOf(html: string): number {
  if (!html.includes('float:') || !ROOT.test(html) || /drop-cap|text-box-splits|data-paged-inline|data-column-span|page-break|column-break|<table/.test(html)) return Infinity
  const floats = html.match(FLOAT)
  if (floats?.length !== 1) return Infinity
  const style = floats[0], width = lengthOf(style, 'width'), ratio = /aspect-ratio:\s*([\d.]+)\s*\/\s*([\d.]+)/.exec(style)
  const height = lengthOf(style, 'height') ?? (width !== null && ratio ? width * Number(ratio[2]) / Number(ratio[1]) : Infinity)
  const sides = (SIDES.exec(style)?.[1] ?? '').trim().split(/\s+/).map(side => { const value = parseFloat(side) || 0; return side.endsWith('pt') ? value * 4 / 3 : value })
  return height + Math.max(0, lengthOf(style, 'margin-top') ?? sides[0] ?? 0) + Math.max(0, lengthOf(style, 'margin-bottom') ?? sides[2] ?? sides[0] ?? 0)
}

/** Whether the block is a paragraph of plain text, that lines beside an object change nothing in but where they end. */
export function goesBeside(html: string): boolean {
  const root = ROOT.exec(html)?.[0]
  if (!root || ON_ROOT.test(root) || INSIDE.test(html)) return false
  const [, right, , left] = (SIDES.exec(root)?.[1] ?? '0').trim().split(/\s+/), [, across = '0'] = (SIDES.exec(root)?.[1] ?? '0').trim().split(/\s+/)
  return parseFloat(right ?? '0') === 0 && parseFloat(left ?? across) === 0
}

/** Whether every word of the text surely fits a line `width` px long: a letter is no wider than 1.25 em (html/WordWholeWords.cs measures the paragraphs of the objects themselves). */
export function hasShortWords(html: string, width: number): boolean {
  let size = 16
  for (const [, value, unit] of html.matchAll(/font(?:-size)?:[^;"]*?([\d.]+)(px|pt)/g)) size = Math.max(size, Number(value) * (unit === 'pt' ? 4 / 3 : 1))
  const most = Math.floor(width / (size * 1.25))
  let letters = 0
  for (let i = 0, isTag = false; i < html.length; i++) {
    const code = html.charCodeAt(i)
    if (code === 60) isTag = true
    else if (isTag) { if (code === 62) isTag = false }
    else if (code <= 32) letters = 0
    else if (++letters > most) return false
  }
  return true
}
