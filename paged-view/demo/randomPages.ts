import { DEFAULT_SECTION, PagedView, type PagedDocumentSource, type PagedSection } from '../src'
import { textNodes } from '../src/pagedMeasurer'
import type { PageStart } from '../src/pagedFlow'
import { createDemoViewport } from './demoViewport'

// Random documents for playwright/randomPagesCheck.mjs: every word of the document is drawn whole in exactly one page, the page the layout
// put it on (repeated header rows excepted), the pages do not depend on the size of a pass, and edits lead to the pages of a fresh layout.
// Every word is its own ("w12"), so a word stands for its line.

const STYLES = `p, .word-paragraph-block { margin: 0; font: 16px/20px Arial; min-height: 20px } td { padding: 0; border: 0; vertical-align: top }
  table { border-collapse: collapse; border-spacing: 0 } .tall { line-height: 26px } sup { line-height: 0 }`
const LETTER = { textWidthTwips: 9360, columnLeftTwips: 1440 }
const pause = (milliseconds: number) => new Promise(resolve => setTimeout(resolve, milliseconds))
const frame = () => new Promise(resolve => requestAnimationFrame(resolve))

export type Kind = 'tables' | 'merged' | 'headers' | 'nested' | 'breaks' | 'breaks-mark-line' | 'columns' | 'doc' | 'rtf' | 'odt' | 'notes'
interface Note { kind: 'footnote'; number: number; html: string }
interface Block { html: string; notes?: Note[] }
interface Doc { blocks: Block[]; sections: PagedSection[] }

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

function paragraph(random: Random, kind: Kind): Block {
  const element = kind === 'odt' && random.oneIn(3) ? 'div class="word-paragraph-block"' : random.oneIn(12) ? 'p class="tall"' : 'p', end = element.slice(0, 3) === 'div' ? 'div' : 'p'
  const attributes = [random.oneIn(6) ? ' data-keep-next' : '', random.oneIn(14) ? ' data-keep-lines' : '', random.oneIn(16) ? ' data-widow-control="0"' : ''].join('')
  const text = () => random.oneIn(4) ? random.text(1 + random.below(random.oneIn(5) ? 400 : 60)) : random.lines(random.oneIn(8) ? 1 + random.below(55) : 1 + random.below(4))
  const html = (content: string, more = '') => ({ html: `<${element}${attributes}${more}>${content}</${end}>` })
  if (random.oneIn(16)) return html('')
  // .odt: a break before is ahead of the element (a column's), one after it behind (OdtBlockHtmlRenderer.cs OpenPagination, ClosePagination)
  if (kind === 'odt' && random.oneIn(20)) return random.oneIn(4) ? { html: COLUMN_BREAK + html(text()).html } : { html: html(text()).html + (random.oneIn(4) ? COLUMN_BREAK : BREAK) }
  if (kind === 'notes' && random.oneIn(4)) {
    const notes = Array.from({ length: 1 + random.below(2) }, (_, i): Note => ({ kind: 'footnote', number: i + 1, html: `<p>n${random.lines(1 + random.below(random.oneIn(6) ? 30 : 3))}</p>` }))
    return { ...html(notes.map(() => `${text()} <sup class="note-reference" data-note-kind="footnote">1</sup>`).join(' ')), notes }
  }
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
function tableRows(random: Random, kind: Kind, depth: number): Row[] {
  const headers = kind === 'headers' ? 1 + random.below(3) : random.oneIn(4) ? 1 : 0, count = 1 + random.below(random.oneIn(3) ? 40 : 8)
  const pattern = random.below(4), at = random.below(count), columns = 1 + random.below(kind === 'merged' ? 3 : 2), rows: Row[] = []
  const hasOwnAttributes = kind !== 'rtf' && kind !== 'odt'
  const cellParagraph = (content: string, keeps: boolean, more = '') => {
    const attributes = !hasOwnAttributes ? '' : [keeps ? ' data-keep-next' : '', random.oneIn(20) ? ' data-keep-lines' : '', random.oneIn(20) ? ' data-widow-control="0"' : '', random.oneIn(60) ? ' data-page-break-before' : ''].join('')
    return `<p${more}${attributes}>${content}${random.oneIn(80) ? BREAK : ''}</p>`
  }
  /** The cell's html; `keepsFirst`: its first paragraph keeps with the next one. */
  const cell = (keepsFirst: boolean, keepsOthers: boolean, isOneLine: boolean) => {
    if (!isOneLine && kind === 'nested' && depth < 2 && random.oneIn(9)) return `<table>${tableRows(random, kind, depth + 1).map(rowHtml).join('')}</table>${random.oneIn(2) ? cellParagraph(random.text(1), keepsOthers) : ''}`
    if (!isOneLine && random.oneIn(4)) return cellParagraph(random.text(1 + random.below(12)), keepsFirst)
    return Array.from({ length: isOneLine ? 1 : random.oneIn(9) ? 1 + random.below(55) : 1 + random.below(2) }, (_, i) =>
      cellParagraph(random.oneIn(30) ? '' : random.text(1), i === 0 ? keepsFirst : keepsOthers, random.oneIn(20) ? ' class="tall"' : '')).join('')
  }
  /** Rows left of the merged cell of each column. */
  const spans = Array.from({ length: columns }, () => 0)
  for (let i = 0; i < headers + count; i++) {
    const isHeader = i < headers, left = isHeader ? headers - i : headers + count - i
    const keeps = isHeader ? random.oneIn(3) : pattern === 0 || (pattern === 1 && random.oneIn(4)) || (pattern === 2 && i - headers < at) || (pattern === 3 && i - headers !== at)
    // the row's other paragraphs mostly say what its first one does
    const keepsOthers = random.oneIn(5) ? !keeps : keeps
    // a row's height: at least, or exact, with the cell's text clipped to it (WordTableRowHeight.cs)
    const height = random.oneIn(12) ? 30 + random.below(60) : 0, isExact = height > 0 && random.oneIn(2) && spans.every(span => span === 0)
    const isWide = columns === 2 && spans.every(span => span === 0) && random.oneIn(12)
    const cells: string[] = []
    // the first paragraph of a row that begins with a cell merged into the ones above is that hidden cell's, not one drawn here
    let isFirst = spans[0] === 0, keepsRow = keeps
    for (let c = 0; c < (isWide ? 1 : columns); c++) {
      if (spans[c]! > 0) { spans[c]!--; continue }
      // (never every cell of a row merged into the ones above)
      const span = kind === 'merged' && c < columns - 1 && !isWide && !isExact && left > 1 && random.oneIn(6) ? 2 + random.below(Math.min(3, left - 1)) : 1
      spans[c] = span - 1
      const html = cell(isFirst ? keeps : keepsOthers, keepsOthers, isExact)
      if (isFirst && html.startsWith('<table')) keepsRow = /<p[^>]*>/.exec(html)?.[0].includes(' data-keep-next') === true
      isFirst = false
      cells.push(`<td${isWide ? ' colspan="2"' : ''}${span > 1 ? ` rowspan="${span}"` : ''}>${isExact ? `<div style="max-height:${height}pt;overflow:hidden">${html}</div>` : html}</td>`)
    }
    rows.push({ attributes: `${keepsRow && depth === 0 ? ' data-row-keep' : ''}${height > 0 ? ` style="height:${height}pt"` : ''}${random.oneIn(7) ? ' data-cant-split' : ''}${isHeader ? ' data-header-row' : ''}`, cells })
  }
  return rows
}
const rowHtml = (row: Row) => `<tr${row.attributes}>${row.cells.join('')}</tr>`

/** .doc and .rtf give a table row by row, each row a block of its own; .odt writes a table's own breaks and keeps on the table. */
function table(random: Random, kind: Kind): Block[] {
  const rows = tableRows(random, kind, 0)
  if (kind === 'doc' || kind === 'rtf') return rows.map(row => ({ html: `<table class="table-row">${rowHtml(row)}</table>` }))
  const attributes = kind !== 'odt' ? '' : [random.oneIn(20) ? ' data-page-break-before' : '', random.oneIn(5) ? ' data-keep-next' : '', random.oneIn(8) ? ' data-keep-lines' : ''].join('')
  return [{ html: `<table${attributes}>${rows.map(rowHtml).join('')}</table>${kind === 'odt' && random.oneIn(20) ? BREAK : ''}` }]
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
  return { blocks, sections }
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
const isBefore = (a: PageStart, b: PageStart) => a.block < b.block || (a.block === b.block && a.offset < b.offset)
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
    const area = page.querySelector('.paged-page-body')!.getBoundingClientRect()
    for (const block of page.querySelectorAll<HTMLElement>('.paged-page-body .paged-block')) {
      const index = Number(block.dataset.block), hasTable = block.querySelector('table') !== null
      // (under header rows repeated over a cut row: in their column)
      const rest = block.querySelector('.paged-cut-rest')?.getClientRects()[0]
      const topAt = (rect: DOMRect) => rest && rect.left < rest.right && rect.right > rest.left ? Math.max(area.top, rest.top) : area.top
      const isColumn = document.sections.some(section => section.columnCount > 1), outer = block.querySelector<HTMLTableElement>('table:not(.paged-repeated-header)')
      for (const { node, start: offset } of textNodes(block)) {
        // (header rows repeated at the page's top: they are on the page their table began on)
        const isRepeated = start.repeatsHeader && index === start.block && [...outer?.rows ?? []].some(row => row.hasAttribute('data-header-row') && row.contains(node))
        if (isRepeated) continue
        for (const word of node.data.matchAll(/w\d+/g)) {
          range.setStart(node, word.index); range.setEnd(node, word.index + word[0].length)
          const rect = range.getClientRects()[0]
          if (!rect || rect.height === 0 || rect.left >= area.right || rect.right <= area.left) continue
          const top = topAt(rect)
          if (rect.bottom <= top + 1 || rect.top >= area.bottom - 1) continue
          // (Word's gap below a page's last line: its text whole, its line not)
          if (rect.top < top - 1 || rect.bottom > area.bottom + 1) {
            if (Math.min(rect.bottom, area.bottom) - Math.max(rect.top, top) > 3) problems.push(`page ${at + 1} shows a part of ${word[0]} (${Math.round(rect.top - top)}..${Math.round(rect.bottom - top)} of ${Math.round(area.bottom - top)})`)
            continue
          }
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

const wordsOf = (document: Doc) => document.blocks.flatMap(({ html }) => [...html.matchAll(/w\d+/g)].map(match => match[0]))

/** Lays a random document out (all its pages drawn) and in passes of other sizes: what is wrong, or []. */
async function checkDocument(kind: Kind, seed: number, only?: Doc): Promise<{ problems: string[]; pages: number; starts: string[]; document: Doc }> {
  const random = new Random(seed), document = only ?? randomDocument(random, kind, 2 + random.below(50)), problems: string[] = []
  const host = window.document.getElementById('pages')!
  host.style.height = '400000px'                                                     // every page is near the window: all drawn at once
  const layOut = async (pagesPerPass?: number, isDrawn = false) => {
    let view: PagedView | null = null
    const viewport = createDemoViewport(host, () => view)
    view = new PagedView(host, sourceOf(document), { viewport, pagesPerPass })
    const began = performance.now(), name = pagesPerPass ? `in passes of ${pagesPerPass}` : 'laid out'
    while (!view.state().isComplete && performance.now() - began < 90_000 && startsOf(view).length < 1500) await pause(3)
    const starts = startsOf(view), pages = pagesOf(view)
    if (!view.state().isComplete) problems.push(`${name}: no end (${starts.length} pages: ${starts.slice(-4).map(nameOf).join(' ')})`)
    if (view.state().lastError) problems.push(`${name}: ${String(view.state().lastError)}`)
    for (let i = 1; i < starts.length; i++) if (!isBefore(starts[i - 1]!, starts[i]!)) { problems.push(`${name}: a page starts at or before the one before it: ${nameOf(starts[i - 1]!)} ${nameOf(starts[i]!)}`); break }
    if (isDrawn && view.state().isComplete) {
      const isDrawnWhole = () => new Set([...host.querySelectorAll<HTMLElement>('.paged-page:not(.paged-page-loading)')].map(page => `${page.dataset.block}:${page.dataset.offset}`)).size >= starts.length
      for (let i = 0; i < 400 && !isDrawnWhole(); i++) await pause(5)
      await frame(); await frame()
      if (!isDrawnWhole()) problems.push('not every page is drawn')
      const drawn = drawnWords(host, starts, document, problems), words = wordsOf(document)
      const missing = words.filter(word => !drawn.has(word)), twice = words.filter(word => (drawn.get(word)?.length ?? 0) > 1)
      if (missing.length > 0) problems.push(`${missing.length} words on no page: ${missing.slice(0, 5).join(' ')}`)
      if (twice.length > 0) problems.push(`${twice.length} words on two pages: ${twice.slice(0, 4).map(word => `${word} on ${drawn.get(word)}`).join(', ')}`)
      problems.push(...view.verifyMountedPages().slice(0, 2).map(problem => JSON.stringify(problem)))
    }
    view.dispose(); viewport.dispose()
    return pages
  }
  // (given sizes: without one the view fits its passes to the time they take, another size every run)
  const pages = await layOut(3, true)
  for (const size of [1, 2, 4, 6, 9, 20]) {
    const other = difference(pages, await layOut(size))
    if (other) problems.push(`other pages in passes of ${size}: ${other}`)
  }
  return { problems: problems.slice(0, 8), pages: pages.length, starts: pages, document }
}

const PAPERS: Partial<PagedSection>[] = [LETTER, { textWidthTwips: 10800, columnLeftTwips: 720 }, { textWidthTwips: 6480, columnLeftTwips: 2880 }, { topMarginTwips: 720, bottomMarginTwips: 720 },
  { topMarginTwips: 1440, bottomMarginTwips: 1440 }, { pageWidthTwips: 15840, pageHeightTwips: 12240, textWidthTwips: 12960 }, { pageWidthTwips: 12240, pageHeightTwips: 15840, textWidthTwips: 9360 }, { columnCount: 2 }, { columnCount: 1 }]

/** Edits, undo, paper changes and jumps one after the other, some while the last is still laid out; then the pages of a fresh layout. */
async function checkSequence(seed: number): Promise<{ problems: string[]; pages: number; steps: string[] }> {
  const random = new Random(seed), kind = (['tables', 'merged', 'headers', 'nested', 'breaks', 'breaks-mark-line', 'tables', 'notes'] as const)[random.below(8)]!
  // (tables in tables: a page is a pass over the whole table, so fewer of them)
  const document = randomDocument(random, kind, kind === 'nested' ? 26 + random.below(20) : 40 + random.below(160)), problems: string[] = [], steps: string[] = [kind]
  if (random.oneIn(2)) document.sections.push({ ...document.sections[0]!, firstBlockIndex: 10 + random.below(document.blocks.length - 20), ...PAPERS[random.below(3)] })
  const host = window.document.getElementById('pages')!
  host.style.height = ''
  let slow = 0
  const reported: string[] = [], consoleError = console.error
  console.error = (...values: unknown[]) => { reported.push(values.map(value => value instanceof Error ? value.stack : typeof value === 'object' ? JSON.stringify(value) : String(value)).join(' ').slice(0, 400)); consoleError(...values) }
  const settled = async (view: PagedView, milliseconds: number) => {
    let quiet = 0
    for (const began = performance.now(); performance.now() - began < milliseconds;) {
      const state = view.state() as ReturnType<PagedView['state']> & { dirtyBlocks?: number }
      quiet = state.isComplete && !state.dirtyBlocks && view.pageInfo().isExact && (view as unknown as Inside).editsPending === 0 ? quiet + 1 : 0
      if (quiet > 4) return true
      await pause(15)
    }
    return false
  }
  let view: PagedView | null = null
  const viewport = createDemoViewport(host, () => view)
  view = new PagedView(host, sourceOf(document, () => slow === 0 ? 0 : random.below(slow)), { viewport, pagesPerPass: random.oneIn(3) ? 1 + random.below(3) : undefined })
  const shown = view
  if (random.below(3) > 0) { if (!await settled(shown, 90_000)) problems.push('the document is not laid out') } else await pause(random.below(100))
  const history: { first: number; now: number; was: Block[] }[] = []
  const replace = (first: number, count: number, blocks: Block[], isUndo = false) => {
    const was = document.blocks.splice(first, count, ...blocks), delta = blocks.length - count
    document.sections = document.sections.map((section, i) => i > 0 && section.firstBlockIndex > first + count - 1 ? { ...section, firstBlockIndex: section.firstBlockIndex + delta } : section)
    if (!isUndo) history.push({ first, now: blocks.length, was })
    void shown.blocksChanged(first, first + count - 1, first + blocks.length - 1)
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
        if (pairs.length > 0) { steps.push(`change ${pairs.filter((_, i) => i % 2 === 0)} in place`); void shown.blocksChangedInPlace(pairs) }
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
  const isSettled = await settled(shown, 90_000), pages = pagesOf(shown), state = shown.state() as unknown as Record<string, unknown>
  if (!isSettled) problems.push(`not settled: ${JSON.stringify({ isComplete: state.isComplete, dirtyBlocks: state.dirtyBlocks, isExact: shown.pageInfo().isExact, editsPending: (shown as unknown as Inside).editsPending })}`)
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
    if (!await settled(fresh, 90_000)) problems.push('a fresh layout does not end')
    const other = difference(pages, pagesOf(fresh))
    if (other) problems.push(`a fresh layout${pagesPerPass ? ' in passes of 1' : ''} gives other pages: ${other}`)
    fresh.dispose(); freshViewport.dispose()
  }
  console.error = consoleError
  problems.push(...reported.slice(0, 2))
  return { problems: problems.slice(0, 8), pages: pages.length, steps }
}

;(window as unknown as { __randomPages: unknown }).__randomPages = { checkDocument, checkSequence,
  /** Lays `document` out and leaves it shown (to look into one). */
  show(document: Doc, pagesPerPass?: number) {
    const host = window.document.getElementById('pages')!
    host.style.height = '400000px'
    let view: PagedView | null = null
    view = new PagedView(host, sourceOf(document), { viewport: createDemoViewport(host, () => view), pagesPerPass })
    return view
  } }
