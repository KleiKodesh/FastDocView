import { DEFAULT_SECTION, PagedView, decodePagedLayout, encodePagedLayout, type PagedDocumentSource, type PagedSection } from '../src'
import { textNodes } from '../src/pagedMeasurer'
import { sameCells, type PageStart } from '../src/pagedFlow'
import { createDemoViewport } from './demoViewport'

// Random documents for playwright/randomPagesCheck.mjs: every word of the document is drawn whole in exactly one page, the page the layout
// put it on (repeated header rows excepted), the pages do not depend on the size of a pass, and edits lead to the pages of a fresh layout.
// Every word is its own ("w12"), so a word stands for its line.

// (overflow-wrap: as the renderers' stylesheet has it, WordDocumentHtmlStylesheet.cs: without it a table of tables was wider than the paper, its last words off it)
const STYLES = `p, .word-paragraph-block { margin: 0; font: 16px/20px Arial; min-height: 20px; overflow-wrap: anywhere } td { padding: 0; border: 0; vertical-align: top }
  table { border-collapse: collapse; border-spacing: 0 } .tall { line-height: 26px } sup { line-height: 0 }`
const LETTER = { textWidthTwips: 9360, columnLeftTwips: 1440 }
const pause = (milliseconds: number) => new Promise(resolve => setTimeout(resolve, milliseconds))
const frame = () => new Promise(resolve => requestAnimationFrame(resolve))

export type Kind = 'tables' | 'merged' | 'headers' | 'nested' | 'breaks' | 'breaks-mark-line' | 'columns' | 'doc' | 'rtf' | 'odt' | 'notes' | 'mixed' | 'first-page' | 'pictures' | 'cell-notes'
interface Note { kind: 'footnote'; number: number; html: string }
interface Block { html: string; notes?: Note[] }
/** `stories`: the headers and footers, by id. `pages`: how many it has, where that is known (LibreOffice's; NOTES.md). */
interface Doc { blocks: Block[]; sections: PagedSection[]; stories?: Record<number, string>; pages?: number }

/** The same numbers again from the same seed. */
class Random {
  private words = 0
  constructor(private state: number) { for (let i = 0; i < 3; i++) this.below(9) }
  below(limit: number): number { this.state = (Math.imul(this.state, 1103515245) + 12345) & 0x7fffffff; return (this.state >> 8) % limit }
  oneIn(count: number): boolean { return this.below(count) === 0 }
  text(count: number): string { return Array.from({ length: count }, () => `w${this.words++}`).join(' ') }
  lines(count: number): string { return Array.from({ length: count }, () => this.text(1)).join('<br>') }
}

const BREAK = '<span class="page-break"></span>', COLUMN_BREAK = '<span class="column-break"></span>'

/** A picture in the text, of fixed size (WordPictureHtml.cs); its word, in data-word, is followed like the text's. */
function picture(random: Random): string {
  const width = 20 + random.below(300), height = 10 + random.below(random.oneIn(4) ? 820 : 200)
  return `<img class="word-picture" alt="" data-word="${random.text(1)}" src="data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7" width="${width}" height="${height}" style="width:${width}px;height:${height}px">`
}
const footnote = (random: Random, number: number): Note => ({ kind: 'footnote', number, html: `<p>n${random.lines(1 + random.below(random.oneIn(6) ? 30 : 3))}</p>` })
const REFERENCE = '<sup class="note-reference" data-note-kind="footnote">1</sup>'

function paragraph(random: Random, kind: Kind): Block {
  const element = kind === 'odt' && random.oneIn(3) ? 'div class="word-paragraph-block"' : random.oneIn(12) ? 'p class="tall"' : 'p', end = element.slice(0, 3) === 'div' ? 'div' : 'p'
  const attributes = [random.oneIn(6) ? ' data-keep-next' : '', random.oneIn(14) ? ' data-keep-lines' : '', random.oneIn(16) ? ' data-widow-control="0"' : ''].join('')
  const text = () => random.oneIn(4) ? random.text(1 + random.below(random.oneIn(5) ? 400 : 60)) : random.lines(random.oneIn(8) ? 1 + random.below(55) : 1 + random.below(4))
  const html = (content: string, more = '') => ({ html: `<${element}${attributes}${more}>${content}</${end}>` })
  if (random.oneIn(16)) return html('')
  // .odt: a break before is ahead of the element (a column's), one after it behind (OdtBlockHtmlRenderer.cs OpenPagination, ClosePagination)
  if (kind === 'odt' && random.oneIn(20)) return random.oneIn(4) ? { html: COLUMN_BREAK + html(text()).html } : { html: html(text()).html + (random.oneIn(4) ? COLUMN_BREAK : BREAK) }
  if (kind === 'notes' && random.oneIn(4)) {
    const notes = Array.from({ length: 1 + random.below(2) }, (_, i) => footnote(random, i + 1))
    return { ...html(notes.map(() => `${text()} ${REFERENCE}`).join(' ')), notes }
  }
  if (kind === 'pictures' && random.oneIn(4)) return html(random.oneIn(2) ? picture(random) : `${text()} ${picture(random)} ${random.oneIn(2) ? picture(random) : text()}`)
  if (kind.startsWith('breaks') || kind === 'columns' || kind === 'doc' || kind === 'rtf' || kind === 'odt') switch (random.below(kind.startsWith('breaks') ? 14 : 40)) {
    case 0: return html(text(), ' data-page-break-before')
    case 1: return html(text() + BREAK)
    case 2: return html(BREAK)
    case 3: return html(text() + BREAK + text())
    case 4: return html(BREAK + BREAK)
    case 5: if (kind === 'columns') return html(text() + COLUMN_BREAK)
  }
  return html(text())
}

interface Row { attributes: string; cells: string[] }

/**
 * The rows of a table, with the attributes as the renderers write them. A row keeps with the next one when its first paragraph does: .docx and
 * .doc write data-keep-next on the paragraph AND data-row-keep on the row, .rtf and .odt only the row's (they write no pagination on a cell's
 * paragraphs); .docx writes no data-row-keep in a nested table, only its paragraphs' attributes (DocxBlockHtmlRenderer.cs RenderTable,
 * DocBinaryParagraphHtmlRenderer.cs RenderRowWithFields, RtfBlockHtmlRenderer.cs:470 and :1228, OdtBlockHtmlRenderer.cs RenderTable).
 */
function tableRows(random: Random, kind: Kind, depth: number, notes: Note[]): Row[] {
  const headers = kind === 'headers' || (kind === 'mixed' && random.oneIn(2)) ? 1 + random.below(3) : random.oneIn(4) ? 1 : 0, count = 1 + random.below(random.oneIn(3) ? 40 : 8)
  const pattern = random.below(4), at = random.below(count), columns = 1 + random.below(kind === 'merged' || kind === 'mixed' ? 3 : 2), rows: Row[] = []
  let isInHeader = false
  const hasOwnAttributes = kind !== 'rtf' && kind !== 'odt'
  const cellParagraph = (text: string, keeps: boolean, more = '') => {
    let content = text
    if (kind === 'pictures' && random.oneIn(9)) content += picture(random)
    // (not in a header row: whether a note of a repeated one is there again is not this check's question)
    if (kind === 'cell-notes' && !isInHeader && random.oneIn(9)) { notes.push(footnote(random, notes.length + 1)); content += ` ${REFERENCE}` }
    const attributes = !hasOwnAttributes ? '' : [keeps ? ' data-keep-next' : '', random.oneIn(20) ? ' data-keep-lines' : '', random.oneIn(20) ? ' data-widow-control="0"' : '', random.oneIn(60) ? ' data-page-break-before' : ''].join('')
    return `<p${more}${attributes}>${content}${random.oneIn(80) ? BREAK : ''}</p>`
  }
  /** The cell's html; `keepsFirst`: its first paragraph keeps with the next one. */
  const cell = (keepsFirst: boolean, keepsOthers: boolean, isOneLine: boolean) => {
    if (!isOneLine && (kind === 'nested' || kind === 'mixed') && depth < 2 && random.oneIn(9)) return `<table>${tableRows(random, kind, depth + 1, notes).map(rowHtml).join('')}</table>${random.oneIn(2) ? cellParagraph(random.text(1), keepsOthers) : ''}`
    if (!isOneLine && random.oneIn(4)) return cellParagraph(random.text(1 + random.below(12)), keepsFirst)
    return Array.from({ length: isOneLine ? 1 : random.oneIn(9) ? 1 + random.below(55) : 1 + random.below(2) }, (_, i) =>
      cellParagraph(random.oneIn(30) ? '' : random.text(1), i === 0 ? keepsFirst : keepsOthers, random.oneIn(20) ? ' class="tall"' : '')).join('')
  }
  /** Rows left of the merged cell of each column. */
  const spans = Array.from({ length: columns }, () => 0)
  for (let i = 0; i < headers + count; i++) {
    const isHeader = i < headers, left = isHeader ? headers - i : headers + count - i
    isInHeader = isHeader
    const keeps = isHeader ? random.oneIn(3) : pattern === 0 || (pattern === 1 && random.oneIn(4)) || (pattern === 2 && i - headers < at) || (pattern === 3 && i - headers !== at)
    // the row's other paragraphs mostly say what its first one does
    const keepsOthers = random.oneIn(5) ? !keeps : keeps
    // a row's height: at least, or exact, with the cell's text clipped to it (WordTableRowHeight.cs) and never split (every renderer writes data-cant-split)
    const height = random.oneIn(12) ? 30 + random.below(60) : 0, isExact = height > 0 && kind !== 'cell-notes' && kind !== 'pictures' && random.oneIn(2) && spans.every(span => span === 0)
    const isWide = columns === 2 && spans.every(span => span === 0) && random.oneIn(12)
    const cells: string[] = []
    // the first paragraph of a row that begins with a cell merged into the ones above is that hidden cell's, not one drawn here
    let isFirst = spans[0] === 0, keepsRow = keeps
    for (let c = 0; c < (isWide ? 1 : columns); c++) {
      if (spans[c]! > 0) { spans[c]!--; continue }
      // (never every cell of a row merged into the ones above)
      const span = (kind === 'merged' || kind === 'mixed') && c < columns - 1 && !isWide && !isExact && left > 1 && random.oneIn(6) ? 2 + random.below(Math.min(3, left - 1)) : 1
      spans[c] = span - 1
      const html = cell(isFirst ? keeps : keepsOthers, keepsOthers, isExact)
      if (isFirst && html.startsWith('<table')) keepsRow = /<p[^>]*>/.exec(html)?.[0].includes(' data-keep-next') === true
      isFirst = false
      cells.push(`<td${isWide ? ' colspan="2"' : ''}${span > 1 ? ` rowspan="${span}"` : ''}>${isExact ? `<div style="max-height:${height}pt;overflow:hidden">${html}</div>` : html}</td>`)
    }
    rows.push({ attributes: `${keepsRow && depth === 0 ? ' data-row-keep' : ''}${height > 0 ? ` style="height:${height}pt"` : ''}${random.oneIn(7) || isExact ? ' data-cant-split' : ''}${isHeader ? ' data-header-row' : ''}`, cells })
  }
  return rows
}
const rowHtml = (row: Row) => `<tr${row.attributes}>${row.cells.join('')}</tr>`

/** .doc and .rtf give a table row by row, each row a block of its own; .odt writes a table's own breaks and keeps on the table. */
function table(random: Random, kind: Kind): Block[] {
  const notes: Note[] = [], rows = tableRows(random, kind, 0, notes)
  if (kind === 'doc' || kind === 'rtf') return rows.map(row => ({ html: `<table class="table-row">${rowHtml(row)}</table>` }))
  const attributes = kind !== 'odt' ? '' : [random.oneIn(20) ? ' data-page-break-before' : '', random.oneIn(5) ? ' data-keep-next' : '', random.oneIn(8) ? ' data-keep-lines' : ''].join('')
  return [{ html: `<table${attributes}>${rows.map(rowHtml).join('')}</table>${kind === 'odt' && random.oneIn(20) ? BREAK : ''}`, ...notes.length > 0 ? { notes } : {} }]
}

function randomBlocks(random: Random, kind: Kind): Block[] {
  return random.oneIn(kind === 'notes' || kind.startsWith('breaks') ? 12 : 7) ? table(random, kind) : [paragraph(random, kind)]
}
/** One block for an edit (never of a kind whose tables are several). */
const randomBlock = (random: Random, kind: Kind): Block => randomBlocks(random, kind)[0]!

function randomDocument(random: Random, kind: Kind, blockCount: number): Doc {
  const mode = kind === 'doc' || kind === 'rtf' || kind === 'odt' ? null : [15, 15, 11, 14, null][random.below(5)]!
  const section: PagedSection = { ...DEFAULT_SECTION, ...LETTER, wordCompatibilityMode: mode }
  if (kind === 'breaks-mark-line' || kind === 'doc' || (kind === 'rtf' && random.oneIn(2))) section.hasMarkLineAfterPageBreak = true
  const blocks = Array.from({ length: blockCount }, () => randomBlocks(random, kind)).flat(), sections = [section]
  if (kind === 'columns') {
    section.columnCount = random.oneIn(3) ? 1 : 2
    if (blockCount > 6 && random.oneIn(2)) sections.push({ ...section, columnCount: 3 - section.columnCount, firstBlockIndex: 3 + random.below(blockCount - 5), start: random.oneIn(2) ? 'Continuous' : 'NextPage' })
  }
  // a first page's own header and footer, up to most of the page, the other pages' small
  const stories: Record<number, string> | undefined = kind !== 'first-page' ? undefined : { 1: `<p>${random.lines(1 + random.below(3))}</p>`, 2: `<p>${random.lines(1 + random.below(32))}</p>`, 3: `<p>${random.lines(1 + random.below(8))}</p>` }
  if (stories) for (let i = 0, count = 1 + random.below(3); i < count; i++) {
    const firstBlockIndex = i === 0 ? 0 : sections[i - 1]!.firstBlockIndex + 1 + random.below(Math.max(1, blocks.length >> 1))
    if (firstBlockIndex >= blocks.length) break
    sections[i] = { ...section, firstBlockIndex, hasTitlePage: random.below(4) > 0, headers: { headerDefault: 1, headerFirst: 2, headerEven: 0, footerDefault: 0, footerFirst: random.oneIn(2) ? 3 : 0, footerEven: 0 } }
  }
  return { blocks, sections, stories }
}

function sourceOf(document: Doc, delay: () => number = () => 0) {
  // the same array until a block changes, as the app's source gives it
  let weighed: Block[] = [], weights = new Int32Array()
  return {
    knownBlockCount: () => document.blocks.length, isIndexComplete: () => true, scan: async () => document.blocks.length, stylesheet: STYLES, isRightToLeft: false, anchors: [],
    get sections() { return document.sections },
    get weights() {
      if (weighed.length !== document.blocks.length || weighed.some((block, i) => block !== document.blocks[i])) {
        weighed = [...document.blocks]
        weights = Int32Array.from(weighed, ({ html }) => Math.max(1, html.replace(/<[^>]*>/g, '').length))
      }
      return weights
    },
    renderBlocks: async (first: number, count: number) => {
      const milliseconds = delay(), blocks = document.blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block }))
      if (milliseconds > 0) await pause(milliseconds)
      return blocks
    },
    renderHeaderFooter: async (id: number) => document.stories?.[id] ?? null,
  } as unknown as PagedDocumentSource
}

type Inside = { layout: { regions: { run?: { pages: { length: number; startAt(i: number): PageStart; bodyHeightAt(i: number): number; geometryAt(i: number): { key: string } } } }[] }; editsPending: number }
function startsOf(view: PagedView): PageStart[] {
  return (view as unknown as Inside).layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => run.pages.startAt(i)) : [])
}
const nameOf = (start: PageStart) => `${start.block}:${Math.round(start.offset * 1000) / 1000}@${Math.round(start.y0)}${start.repeatsHeader ? 'H' : ''}${start.endsPageBefore ? 'E' : ''}${start.breaksAnywhere ? 'A' : ''}${start.blanksBefore ? `B${start.blanksBefore}` : ''}${start.cells ? `[${start.cells.map(({ cell, up }) => `${cell}-${Math.round(up)}`).join()}]` : ''}`
/** Every page's start, text height and paper, or GAP where nothing is laid out. */
const pagesOf = (view: PagedView) => (view as unknown as Inside).layout.regions.flatMap(({ run }) => run
  ? Array.from({ length: run.pages.length }, (_, i) => `${nameOf(run.pages.startAt(i))}|${Math.round(run.pages.bodyHeightAt(i))}|${run.pages.geometryAt(i).key}`) : ['GAP'])
/** A start inside a table row of an older layout is named by a number from here on, not by a text offset: only its height places it. */
const NAMED_BY_PLACE = 1_000_000_000
const isBefore = (a: PageStart, b: PageStart) => a.block < b.block || (a.block === b.block
  && ((a.offset >= NAMED_BY_PLACE) !== (b.offset >= NAMED_BY_PLACE) && a.y0 > 0 && b.y0 > 0 ? a.y0 < b.y0 : a.offset < b.offset))
/** The first difference of two lists, or ''. */
function difference(a: string[], b: string[]): string {
  const i = a.findIndex((one, k) => one !== b[k])
  return i < 0 && a.length === b.length ? '' : `page ${(i < 0 ? a.length : i) + 1} of ${a.length}/${b.length}: ${a.slice(Math.max(0, i - 1), i + 2).join(' ')} <> ${b.slice(Math.max(0, i - 1), i + 2).join(' ')}`
}

/** Per word drawn whole in the text area of a page of `host`: the pages (their number among `starts`). */
function drawnWords(host: HTMLElement, starts: PageStart[], document: Doc, problems: string[]): Map<string, number[]> {
  const drawn = new Map<string, number[]>(), range = host.ownerDocument.createRange()
  for (const page of host.querySelectorAll<HTMLElement>('.paged-page:not(.paged-page-loading)')) {
    if (page.dataset.block === undefined || !page.querySelector('.paged-page-body')) continue
    const at = starts.findIndex(start => start.block === Number(page.dataset.block) && start.offset === Number(page.dataset.offset)), start = starts[at], next = starts[at + 1]
    if (!start) { problems.push(`a page drawn from ${page.dataset.block}:${page.dataset.offset}, where none starts`); continue }
    const area = page.querySelector('.paged-page-body')!.getBoundingClientRect(), paper = page.getBoundingClientRect()
    for (const block of page.querySelectorAll<HTMLElement>('.paged-page-body .paged-block')) {
      const index = Number(block.dataset.block), hasTable = block.querySelector('table') !== null
      // (under header rows repeated over a cut row: in their column)
      const rest = block.querySelector('.paged-cut-rest')?.getClientRects()[0]
      const words = new Set(document.blocks[index]?.html.match(/w\d+/g) ?? [])
      const topAt = (rect: DOMRect) => rest && rect.left < rest.right && rect.right > rest.left ? Math.max(area.top, rest.top) : area.top
      const isColumn = document.sections.some(section => section.columnCount > 1), outer = block.querySelector<HTMLTableElement>('table:not(.paged-repeated-header)')
      for (const image of block.querySelectorAll<HTMLElement>('img[data-word]')) {
        if (start.repeatsHeader && index === start.block && [...outer?.rows ?? []].some(row => row.hasAttribute('data-header-row') && row.contains(image))) continue
        const rect = image.getBoundingClientRect(), name = image.dataset.word!, shown = Math.min(rect.bottom, area.bottom) - Math.max(rect.top, topAt(rect))
        // (one taller than the page is on every page it runs through)
        if (rect.left >= area.right || rect.right <= area.left || shown <= 1) continue
        if (shown < rect.height - 1 && rect.height <= area.height) problems.push(`page ${at + 1} shows ${Math.round(shown)} of the ${Math.round(rect.height)} px of picture ${name}`)
        const pages = drawn.get(name)
        if (pages) pages.push(at + 1); else drawn.set(name, [at + 1])
      }
      for (const { node, start: offset } of textNodes(block)) {
        // (header rows repeated at the page's top: they are on the page their table began on)
        const isRepeated = start.repeatsHeader && index === start.block && [...outer?.rows ?? []].some(row => row.hasAttribute('data-header-row') && row.contains(node))
        if (isRepeated || node.parentElement!.closest('.paged-cell-over')) continue       // (hidden: it ended on the page before)
        for (const word of node.data.matchAll(/w\d+/g)) {
          range.setStart(node, word.index); range.setEnd(node, word.index + word[0].length)
          const rect = range.getClientRects()[0]
          // (what stands beside the text area, in the margin, is on the page as well: a table may be wider than the text)
          if (!rect || rect.height === 0 || rect.left >= paper.right || rect.right <= paper.left) continue
          const top = topAt(rect)
          if (rect.bottom <= top + 1 || rect.top >= area.bottom - 1) continue
          // (Word's gap below a page's last line: its text whole, its line not)
          if (rect.top < top - 1 || rect.bottom > area.bottom + 1) {
            if (Math.min(rect.bottom, area.bottom) - Math.max(rect.top, top) > 3) problems.push(`page ${at + 1} shows a part of ${word[0]} (${Math.round(rect.top - top)}..${Math.round(rect.bottom - top)} of ${Math.round(area.bottom - top)})`)
            continue
          }
          if (!words.has(word[0])) problems.push(`page ${at + 1} shows ${word[0]} in block ${index}, whose text now has no such word`)
          const pages = drawn.get(word[0])
          if (pages) pages.push(at + 1); else drawn.set(word[0], [at + 1])
          const place = { block: index, offset: offset + word.index, y0: 0 }
          if (!hasTable && !isColumn && (isBefore(place, start) || (next && !isBefore(place, next)))) problems.push(`page ${at + 1} shows ${word[0]} (${index}:${place.offset}), which is laid out on another page`)
        }
      }
    }
  }
  return drawn
}

/** Per word of a footnote drawn whole in the notes' area of a page of `host`: the pages, by their start. */
function drawnNoteWords(host: HTMLElement): Map<string, string[]> {
  const drawn = new Map<string, string[]>(), range = host.ownerDocument.createRange()
  for (const page of host.querySelectorAll<HTMLElement>('.paged-page:not(.paged-page-loading)')) for (const area of page.querySelectorAll<HTMLElement>('.paged-page-notes')) for (const { node } of textNodes(area)) {
    const clips = [area, node.parentElement!.closest('.paged-note-part')].flatMap(element => element ? [element.getBoundingClientRect()] : [])
    for (const word of node.data.matchAll(/w\d+/g)) {
      range.setStart(node, word.index); range.setEnd(node, word.index + word[0].length)
      const rect = range.getClientRects()[0]
      if (rect && rect.height > 0 && clips.every(clip => rect.top >= clip.top - 1 && rect.bottom <= clip.bottom + 1)) drawn.set(word[0], [...drawn.get(word[0]) ?? [], `${page.dataset.block}:${page.dataset.offset}`])
    }
  }
  return drawn
}

const wordsOf = (document: Doc) => document.blocks.flatMap(({ html }) => [...html.matchAll(/w\d+/g)].map(match => match[0]))

function documentOf(kind: Kind, seed: number): Doc {
  const random = new Random(seed)
  return randomDocument(random, kind, 2 + random.below(50))
}

/**
 * Lays a random document out (all its pages drawn) and in passes of other sizes: what is wrong, or []. `timedOut`: what was still being laid
 * out at the time limit - neither right nor wrong. Without end is only a layout with more pages than the document can fill.
 */
async function checkDocument(kind: Kind, seed: number, only?: Doc): Promise<{ problems: string[]; timedOut: string[]; pages: number; starts: string[]; document: Doc }> {
  const document = only ?? documentOf(kind, seed), problems: string[] = [], timedOut: string[] = []
  // (every page holds a word, but for the empty ones: at most two for a paragraph or break)
  const mostPages = 10 + document.blocks.flatMap(({ html, notes }) => [html, ...notes?.map(note => note.html) ?? []])
    .reduce((sum, html) => sum + (html.match(/w\d+/g)?.length ?? 0) + 2 * (html.match(/<p|<div|page-break|column-break/g)?.length ?? 0), 0)
  const host = window.document.getElementById('pages')!
  host.style.height = '400000px'                                                     // every page is near the window: all drawn at once
  const layOut = async (pagesPerPass: number, isDrawn = false, most = mostPages) => {
    let view: PagedView | null = null
    const viewport = createDemoViewport(host, () => view)
    view = new PagedView(host, sourceOf(document), { viewport, pagesPerPass })
    const began = performance.now(), name = `in passes of ${pagesPerPass}`
    while (!view.state().isComplete && performance.now() - began < 400_000 && startsOf(view).length <= most) await pause(3)
    const starts = startsOf(view), pages = pagesOf(view)
    if (!view.state().isComplete && !view.state().lastError) (starts.length > most ? problems : timedOut)
      .push(`${name}: ${starts.length > most ? most < mostPages ? `more than the ${most} pages in passes of 1` : 'without end' : 'not done in 400 s'} (${starts.length} pages: ${starts.slice(-4).map(nameOf).join(' ')})`)
    if (view.state().lastError) problems.push(`${name}: ${String(view.state().lastError)}`)
    for (let i = 1; i < starts.length; i++) if (!isBefore(starts[i - 1]!, starts[i]!)) { problems.push(`${name}: a page starts at or before the one before it: ${nameOf(starts[i - 1]!)} ${nameOf(starts[i]!)}`); break }
    if (isDrawn && view.state().isComplete) {
      // (the pages of the next opening are drawn from the saved layout: every start the same there, px to 1/64)
      const saved = decodePagedLayout(encodePagedLayout(view.snapshot().layout)).regions.flatMap(region => region.kind === 'run' ? Array.from({ length: region.run.pages.length }, (_, i) => region.run.pages.startAt(i)) : [])
      const lost = starts.findIndex((start, i) => { const other = saved[i]; return !other || nameOf(start) !== nameOf(other) || !sameCells(start.cells, other.cells) })
      if (lost >= 0 || saved.length !== starts.length) problems.push(`the saved layout has another page ${lost + 1}: ${JSON.stringify(saved[lost])} for ${JSON.stringify(starts[lost])}`)
      const isDrawnWhole = () => new Set([...host.querySelectorAll<HTMLElement>('.paged-page:not(.paged-page-loading)')].map(page => `${page.dataset.block}:${page.dataset.offset}`)).size >= starts.length
      for (let i = 0; i < 400 && !isDrawnWhole(); i++) await pause(5)
      await frame(); await frame()
      if (!isDrawnWhole()) problems.push('not every page is drawn')
      const drawn = drawnWords(host, starts, document, problems), words = wordsOf(document)
      const missing = words.filter(word => !drawn.has(word)), twice = words.filter(word => (drawn.get(word)?.length ?? 0) > 1)
      if (missing.length > 0) problems.push(`${missing.length} words on no page: ${missing.slice(0, 5).join(' ')}`)
      if (twice.length > 0) problems.push(`${twice.length} words on two pages: ${twice.slice(0, 4).map(word => `${word} on ${drawn.get(word)}`).join(', ')}`)
      const noteWords = document.blocks.flatMap(({ notes }) => notes?.flatMap(({ html }) => html.match(/w\d+/g) ?? []) ?? []), drawnNotes = drawnNoteWords(host)
      const wrongNotes = noteWords.filter(word => drawnNotes.get(word)?.length !== 1)
      if (wrongNotes.length > 0) problems.push(`${wrongNotes.length} footnote words not on exactly one page: ${wrongNotes.slice(0, 5).map(word => `${word} on ${drawnNotes.get(word)?.join(' and ') ?? 'none'}`).join(', ')}`)
      problems.push(...view.verifyMountedPages().slice(0, 2).map(problem => JSON.stringify(problem)))
    }
    const isComplete = view.state().isComplete
    view.dispose(); viewport.dispose()
    return isComplete ? pages : null
  }
  // (given sizes: without one the view fits its passes to the time they take, another size every run)
  // (one page at a time first: how many pages there are. A document that goes on past them in passes of 3 is wrong, not slow: mixed 7004,
  // 323 pages and going on after 400 s, 87 in all)
  const single = await layOut(1)
  const pages = await layOut(3, true, single?.length)
  const singly = single && pages ? difference(pages, single) : ''
  if (singly) problems.push(`other pages in passes of 1: ${singly}`)
  for (const size of [2, 4, 6, 9, 20]) {
    if (!pages) break
    const inPasses = await layOut(size), other = inPasses ? difference(pages, inPasses) : ''
    if (other) problems.push(`other pages in passes of ${size}: ${other}`)
  }
  if (pages && document.pages && pages.length !== document.pages) problems.push(`${pages.length} pages, not ${document.pages}`)
  return { problems: problems.slice(0, 8), timedOut, pages: pages?.length ?? 0, starts: pages ?? [], document }
}

const PAPERS: Partial<PagedSection>[] = [LETTER, { textWidthTwips: 10800, columnLeftTwips: 720 }, { textWidthTwips: 6480, columnLeftTwips: 2880 }, { topMarginTwips: 720, bottomMarginTwips: 720 },
  { topMarginTwips: 1440, bottomMarginTwips: 1440 }, { pageWidthTwips: 15840, pageHeightTwips: 12240, textWidthTwips: 12960 }, { pageWidthTwips: 12240, pageHeightTwips: 15840, textWidthTwips: 9360 }, { columnCount: 2 }, { columnCount: 1 }]

/**
 * Edits, undo, paper changes and jumps one after the other, some while the last is still laid out; then the pages of a fresh layout.
 * `passes`: the pages of every pass, as on a slow computer (else the view fits them to the time they take, or 1 to 3 in a third of the seeds).
 */
async function checkSequence(seed: number, hasPaperChanges = true, passes?: number): Promise<{ problems: string[]; timedOut: string[]; pages: number; steps: string[] }> {
  const random = new Random(seed), kind = (['tables', 'merged', 'headers', 'nested', 'breaks', 'breaks-mark-line', 'tables', 'notes'] as const)[random.below(8)]!
  // (tables in tables: a page is a pass over the whole table, so fewer of them)
  const document = randomDocument(random, kind, kind === 'nested' ? 26 + random.below(20) : 40 + random.below(160)), problems: string[] = [], timedOut: string[] = [], steps: string[] = [kind]
  if (random.oneIn(2)) document.sections.push({ ...document.sections[0]!, firstBlockIndex: 10 + random.below(document.blocks.length - 20), ...PAPERS[random.below(3)] })
  const host = window.document.getElementById('pages')!
  host.style.height = ''
  let slow = 0
  const reported: string[] = [], consoleError = console.error
  console.error = (...values: unknown[]) => { reported.push(values.map(value => value instanceof Error ? value.stack : typeof value === 'object' ? JSON.stringify(value) : String(value)).join(' ').slice(0, 400)); consoleError(...values) }
  const settled = async (view: PagedView, milliseconds: number) => {
    let quiet = 0, was = '', movedAt = performance.now()
    for (const began = performance.now(); performance.now() - began < milliseconds;) {
      const state = view.state() as ReturnType<PagedView['state']> & { dirtyBlocks?: number }
      quiet = state.isComplete && !state.dirtyBlocks && view.pageInfo().isExact && (view as unknown as Inside).editsPending === 0 ? quiet + 1 : 0
      if (quiet > 4) return 'settled'
      const now = `${startsOf(view).length} ${state.isComplete} ${state.dirtyBlocks}`
      if (now !== was) { was = now; movedAt = performance.now() }
      await pause(15)
    }
    return performance.now() - movedAt > 20_000 ? 'stuck' : 'busy'
  }
  let view: PagedView | null = null
  const viewport = createDemoViewport(host, () => view)
  const drawnPasses = random.oneIn(3) ? 1 + random.below(3) : undefined
  view = new PagedView(host, sourceOf(document, () => slow === 0 ? 0 : random.below(slow)), { viewport, pagesPerPass: passes ?? drawnPasses })
  const shown = view
  /** At rest; 'stuck' (nothing moved in the last 20 s) is wrong, 'busy' at the time limit is not known. */
  const mustSettle = async (view: PagedView, what: string) => {
    const end = await settled(view, 90_000)
    if (end !== 'settled') (end === 'stuck' ? problems : timedOut).push(`${what}: ${end}, ${JSON.stringify(view.state())}`.slice(0, 500))
    return end === 'settled'
  }
  if (random.below(3) > 0) await mustSettle(shown, 'the document'); else await pause(random.below(100))
  const history: { first: number; now: number; was: Block[] }[] = []
  const replace = (first: number, count: number, blocks: Block[], isUndo = false) => {
    const was = document.blocks.splice(first, count, ...blocks), delta = blocks.length - count
    document.sections = document.sections.map((section, i) => i > 0 && section.firstBlockIndex > first + count - 1 ? { ...section, firstBlockIndex: section.firstBlockIndex + delta } : section)
    if (!isUndo) history.push({ first, now: blocks.length, was })
    void shown.blocksChanged(first, first + count - 1, first + blocks.length - 1, {})
  }
  for (let left = 3 + random.below(8); left > 0; left--) {
    const count = document.blocks.length, at = random.below(count)
    slow = random.oneIn(3) ? 30 : 0
    switch (random.below(10)) {
      case 0: steps.push(`edit ${at}`); replace(at, 1, [randomBlock(random, kind)]); break
      case 1: { const undone = history.pop(); if (undone) { steps.push(`undo ${undone.first}`); replace(undone.first, undone.now, undone.was, true) } break }
      case 2: { const more = 1 + random.below(random.oneIn(4) ? 60 : 4); steps.push(`insert ${more} after ${at}`); replace(at, 1, [document.blocks[at]!, ...Array.from({ length: more }, () => randomBlock(random, kind))]); break }
      case 3: {
        const limit = document.sections[1]?.firstBlockIndex ?? 0
        const less = Math.min(1 + random.below(random.oneIn(4) ? 30 : 4), count - at - 1, limit > at ? limit - at - 1 : Infinity)
        if (less > 0 && count > 25) { steps.push(`delete ${at + 1}..${at + less}`); replace(at, less + 1, [document.blocks[at]!]) }
        break
      }
      case 4: case 5: {
        if (!hasPaperChanges) break
        const which = random.below(document.sections.length + 1), paper = PAPERS[random.below(PAPERS.length)]!, isAll = which === document.sections.length, second = document.sections[1]?.firstBlockIndex ?? count
        document.sections = document.sections.map((section, i) => isAll || i === which ? { ...section, ...paper } : section)
        const pairs = isAll ? [0, count - 1] : which === 0 ? [0, second - 1] : [second, count - 1]
        steps.push(`paper ${pairs} ${JSON.stringify(paper)}`)
        void shown.sectionsChanged(pairs)
        break
      }
      case 6: steps.push(`jump ${at}`); void shown.jumpToBlock(at); break
      case 7: { const y = random.below(host.scrollHeight); steps.push(`scroll ${y}`); host.scrollTop = y; break }
      case 8: {
        const pairs: number[] = []
        for (let i = random.below(10); i < count; i += 1 + random.below(30)) { document.blocks[i] = randomBlock(random, kind); pairs.push(i, i) }
        history.length = 0
        if (pairs.length > 0) { steps.push(`change ${pairs.filter((_, i) => i % 2 === 0)} in place`); void shown.blocksChangedInPlace(pairs, {}) }
        break
      }
      case 9: { const last = Math.min(count - 1, at + random.below(30)); steps.push(`read ${at}..${last} again`); void shown.blocksRefetched(at, last) }
    }
    switch (random.below(6)) {
      case 0: break
      case 1: await pause(random.below(20)); break
      case 2: for (let i = random.below(6); i >= 0; i--) await frame(); break
      case 3: await pause(100 + random.below(300)); break
      case 4: await settled(shown, 10_000); break
      default: await pause(random.below(120))
    }
  }
  slow = 0
  await mustSettle(shown, 'after the edits')
  const pages = pagesOf(shown), state = shown.state()
  if (state.lastError) problems.push(String(state.lastError))
  await pause(80)
  const isThere = await Promise.race([shown.goToPage(1 + random.below(Math.max(1, pages.length))).then(() => true), pause(5000).then(() => false)])
  if (!isThere) problems.push('a jump does not end')
  await pause(80)
  drawnWords(host, startsOf(shown), document, problems)
  problems.push(...shown.verifyMountedPages().slice(0, 2).map(problem => JSON.stringify(problem)))
  shown.dispose(); viewport.dispose()
  for (const pagesPerPass of [undefined, 1]) {
    let fresh: PagedView | null = null
    const freshViewport = createDemoViewport(host, () => fresh)
    fresh = new PagedView(host, sourceOf(document), { viewport: freshViewport, pagesPerPass })
    const other = await mustSettle(fresh, 'a fresh layout') ? difference(pages, pagesOf(fresh)) : ''
    if (other) problems.push(`a fresh layout${pagesPerPass ? ' in passes of 1' : ''} gives other pages: ${other}`)
    fresh.dispose(); freshViewport.dispose()
  }
  console.error = consoleError
  problems.push(...reported.slice(0, 2))
  return { problems: problems.slice(0, 8), timedOut, pages: pages.length, steps }
}

/**
 * A document written short: p3K is a paragraph of 3 lines that keeps with the next, T{H1 K2/1 W43} a table whose rows hold cells of so many
 * one-line paragraphs. Of a row: H header row, K keeps with the next, W not split, F of exactly 72 pt (its cells clipped); of a cell: rs2* merged over 2 rows, T{...} a table in it.
 */
export function writtenDocument(text: string, mode: number | null = 15): Doc {
  const random = new Random(1)
  let at = 0
  const take = (pattern: RegExp) => { pattern.lastIndex = at; const match = pattern.exec(text); if (match) at = pattern.lastIndex; return match }
  const tableHtml = (depth: number): string => {
    const rows: string[] = []
    while (!take(/ *\}/y)) {
      const marks: string = take(/ *([HKWF]*)/y)![1]!, cells: string[] = []
      do {
        const span = take(/rs(\d+)\*/y)?.[1], isTable = take(/T\{/y)
        const count = isTable ? 0 : Number(take(/\d+/y)?.[0] ?? NaN)
        if (Number.isNaN(count)) throw new Error(`not a document: ${text.slice(at)}`)
        const [clip, end] = marks.includes('F') ? ['<div style="max-height:72pt;overflow:hidden">', '</div>'] : ['', '']
        cells.push(`<td${span ? ` rowspan="${span}"` : ''}>${clip}${isTable ? tableHtml(depth + 1) : Array.from({ length: count }, (_, i) => `<p${marks.includes('K') && i === 0 && cells.length === 0 ? ' data-keep-next' : ''}>${random.text(1)}</p>`).join('')}${end}</td>`)
      } while (take(/\//y))
      rows.push(`<tr${marks.includes('K') && depth === 0 ? ' data-row-keep' : ''}${marks.includes('W') ? ' data-cant-split' : ''}${marks.includes('H') ? ' data-header-row' : ''}${marks.includes('F') ? ' style="height:72pt"' : ''}>${cells.join('')}</tr>`)
    }
    return `<table>${rows.join('')}</table>`
  }
  const blocks: Block[] = []
  while (at < text.length) {
    const paragraph = take(/ *p(\d+)(K?)/y)
    if (paragraph) blocks.push({ html: `<p${paragraph[2] ? ' data-keep-next' : ''}>${random.lines(Number(paragraph[1]))}</p>` })
    else if (take(/ *T\{/y)) blocks.push({ html: tableHtml(0) })
    else throw new Error(`not a document: ${text.slice(at)}`)
  }
  return { blocks, sections: [{ ...DEFAULT_SECTION, ...LETTER, wordCompatibilityMode: mode }] }
}
const checkWritten = (text: string, mode: number | null) => checkDocument('tables', 1, writtenDocument(text, mode))

;(window as unknown as { __randomPages: unknown }).__randomPages = { checkDocument, checkSequence, checkWritten, documentOf,
  /** Lays `document` out and leaves it shown (to look into one). */
  show(document: Doc, pagesPerPass?: number) {
    const host = window.document.getElementById('pages')!
    host.style.height = '400000px'
    let view: PagedView | null = null
    view = new PagedView(host, sourceOf(document), { viewport: createDemoViewport(host, () => view), pagesPerPass })
    return view
  } }
