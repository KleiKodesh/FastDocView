import { TABLE_WINDOW_CSS, setColumns, textLength, type TableColumns } from './tableWindow'
import type { PagedSection } from './pagedDocumentSource'
import { sectionColumns, sectionIndexAt, startsNewPage } from './pagedGeometry'

/**
 * Where a page starts: a block, the text offset in it (UTF-16 units of its text nodes in DOM order; 0 = the block's start;
 * not a whole number = a place where no text begins, e.g. a picture: placeOffset), and y0 = how far the block's first line on this page
 * sits below the block's top when the block is laid out whole at the page's text width (CSS px). A page shows its blocks
 * from `block` on, the first one pulled up by y0, so the page's first line is at the top. Pure data: two starts are the
 * same page start when block and offset are equal.
 */
export interface PageStart {
  block: number
  offset: number
  y0: number
  /** The page starts inside a table at a row boundary after the table's header rows: the header rows are repeated on top. */
  repeatsHeader?: boolean
  /**
   * The page starts in a table row cut by the page before: how much further up than y0 the content of each of its cells goes (CSS px,
   * CutCell). A page cuts every cell at a line of its own - the lines of two cells need not end at one height, and a cell can keep a
   * paragraph together that another splits -, so each goes on from its own place, as in LibreOffice each cell of a cut row has a follow
   * in the row's follow line; never empty for such a row (one cell with nothing to move up stands for it: endPageAt) (tabfrm.cxx SwTabFrame::Split, lcl_InsertNewFollowFlowLine :1522; lcl_RecalcSplitLine :714 cuts each).
   */
  cells?: CutCell[]
  /**
   * The columns of the table a page goes on with under repeated header rows, as the whole table has them (NO_COLUMNS: there is nothing to set).
   * The page is drawn without the rows between, and they are not laid out again to draw it: LibreOffice's follow table takes its columns
   * from the table's format too (tabfrm.cxx SwTabFrame(SwTabFrame&), one SwTableFormat for master and follow). One object for the pages of a table.
   */
  columns?: TableColumns
  /** Set by the measurer only, never stored: a pass does not go on over this page, the page is laid out from its own start (PagedLayout.beginsItsPass). */
  beginsPass?: boolean
  /** Footnotes continued from the previous page (shown first at this page's foot): the first was cut `shown` px into it. */
  carry?: NoteCarry[]
  /**
   * Empty pages right before this one: two page breaks in a row (or a page break right before a section that starts a new
   * page) leave a page with nothing on it, as Word and LibreOffice print it.
   */
  blanksBefore?: number
  /**
   * The page before ends right before this start, though it has room for more: a row that is not split while it fits on a page
   * or the first of a run of rows that keep (offset > 0), the text after a table whose last page goes without its repeated header rows
   * (PagedMeasurer.measure), or a table that does not fit on a page with the paragraphs keeping with it (tablesApartFromTitles). Stored with the page start, so a shown page ends where the measured
   * one did (pagedView buildPage), as VS Code's view draws the line breaks its model stored and wraps nothing again
   * (viewModelLines.ts ViewModelLinesFromProjectedModel.getViewLinesData).
   */
  endsPageBefore?: boolean
  /**
   * The page breaks where it is full, whatever asks to stay together: laid out as asked it held nothing (PagedLayout.measurePass,
   * a guard of our own: LibreOffice lets such a row be cut off at the page's bottom, tabfrm.cxx SwTabFrame::Split :1278-1350). Stored: the shown page is drawn the same way.
   */
  breaksAnywhere?: boolean
}

/** A cell of a cut row: its number among the block's cells (blockCells), and how far up its content is shown in it (CSS px). */
export interface CutCell {
  cell: number
  up: number
  /**
   * The height of its row (its first cell stands for the row), one above the cut row that a merged cell running on in it began in or crossed:
   * what is left of that cell asks less of the row than all of it.
   */
  rowHeight?: number
  /** Set on a cell of the row the page starts inside, where that row began on a page before (cutRowOf). */
  isCut?: true
}

/** A footnote continued on the next page: its block, which footnote of the block, and how much of it (px) was shown before. */
export interface NoteCarry {
  block: number
  ordinal: number
  shown: number
}

/** Places in a block are told apart by whole px below its top, up to this (Chromium lays out no box higher). */
const PLACE_STEPS = 2 ** 26
/**
 * The offset of a page start inside a block where no text begins (a picture, an empty paragraph cut, the text after a picture at the
 * block's start), `textBefore` characters of the block before it, `y0` px below the block's top. A fraction between the text offsets on
 * either side of it - (textBefore - 1, textBefore), the upper half of it; the lower half of (0, 1) with no text before -, higher
 * further down: the page starts of a block stay in one order, text or none, which every binary search over them needs (compareStarts).
 */
export function placeOffset(textBefore: number, y0: number): number {
  const place = Math.min(PLACE_STEPS - 1, Math.max(1, Math.round(y0))) / PLACE_STEPS / 2
  return textBefore === 0 ? place : textBefore - 0.5 + place
}
/** Whether a start's offset is a text offset, not a place without text (placeOffset). */
export const isTextOffset = (offset: number) => Number.isInteger(offset)
/** The characters of the block before a page start. */
export const textBeforeStart = (offset: number) => offset < 0.5 ? 0 : Math.ceil(offset)

export const sameStart = (a: PageStart, b: PageStart) => a.block === b.block && a.offset === b.offset
/** Whether two starts at the same place of a cut row show the same of every cell. */
export const sameCells = (a: readonly CutCell[] = [], b: readonly CutCell[] = []) => a.length === b.length && a.every((one, i) => one.cell === b[i]!.cell && one.isCut === b[i]!.isCut && Math.abs(one.up - b[i]!.up) < 0.5 && Math.abs((one.rowHeight ?? 0) - (b[i]!.rowHeight ?? 0)) < 0.5)
/** Whether two starts at the same place go on with the same notes, from the same place in them. */
export const sameCarry = (a: readonly NoteCarry[] = [], b: readonly NoteCarry[] = []) => a.length === b.length && a.every((one, i) => one.block === b[i]!.block && one.ordinal === b[i]!.ordinal && Math.abs(one.shown - b[i]!.shown) < 0.5)
/** The cells of a block, those of tables nested in it too, in document order (not the ones of header rows repeated over a cut row). */
export const blockCells = (block: HTMLElement) => [...block.querySelectorAll<HTMLTableCellElement>('td, th')].filter(cell => !cell.closest('.paged-repeated-header, .paged-rows-outside'))
/** The number of each cell of a block that may be a slice of its rows (tableWindow.ts sliceOf). */
export function cellNumbers(block: HTMLElement): Map<HTMLTableCellElement, number> {
  const numbers = new Map<HTMLTableCellElement, number>()
  let next = 0
  for (const cell of block.querySelectorAll<HTMLTableCellElement>('td, th')) {
    if (cell.closest('.paged-repeated-header')) continue
    const outside = cell.parentElement!.dataset.outsideCells
    if (outside !== undefined) next += Number(outside); else numbers.set(cell, next++)
  }
  return numbers
}
export const compareStarts = (a: PageStart, b: PageStart) => a.block !== b.block ? a.block - b.block : a.offset - b.offset
export const blockStart = (block: number): PageStart => ({ block, offset: 0, y0: 0 })

/**
 * The CSS of a paged flow: the pagination attributes of docs/paged-view/PAGINATION-CONTRACT.md mapped to CSS fragmentation,
 * Chromium deciding every break (orphans / widows / avoid / row splitting - docs/paged-view/research-chromium-multicol.md).
 * A page break is `break-before: column`: Chromium ignores `break-before: page` inside multicol.
 */
export const PAGED_FLOW_CSS = `${TABLE_WINDOW_CSS}
.paged-block { display: flow-root; }
/* a block that runs on in its paragraph (data-paged-inline): its text flows on the line of the block before (buildFlow) */
.paged-block.paged-inline { display: inline; }
.paged-paragraph { display: flow-root; }
.paged-cut-hidden { display: none; }
.paged-block .page-break { display: block; break-before: column; height: 0; margin: 0; border: 0; padding: 0; }
.paged-block .column-break { display: block; break-before: column; height: 0; margin: 0; border: 0; padding: 0; }
.paged-block hr.section-break { display: none; }
.paged-block [data-page-break-before], .paged-new-page, .paged-break-before { break-before: column; }
/* right after a page break whose paragraph ended there (its mark has no line): that page is begun already (break-starts-v1.docx) */
.paged-page-begun [data-page-break-before] { break-before: auto; }
.paged-block.word-document [data-page-break-before]:not(table)::before { display: none; }   /* the flow view's dashed rule (WordDocumentHtmlStylesheet.cs, as specific) */
/* breaks inside a table cell do not break the page (LibreOffice SwFlowFrame::IsPageBreak: not in tables, flowfrm.cxx:1306-1307;
   Word ignores them there, ww8par.cxx:3442-3444) */
.paged-block td .page-break, .paged-block th .page-break, .paged-block td .column-break, .paged-block th .column-break { display: none; }
.paged-block td [data-page-break-before], .paged-block th [data-page-break-before] { break-before: auto; }
/* a page / column break before the page's start inside its block broke the page before: here it breaks nothing (buildFlow) */
.paged-block .paged-break-done { break-before: auto; }
.paged-break-only::before, .paged-starts-with-break::before { content: ''; display: block; height: 1px; margin-bottom: -1px; }
/* none of a break-only paragraph goes past its break: LibreOffice's Word import moves the break to the next paragraph's start
   (DomainMapper.cxx: deferBreak(PAGE_BREAK) :4340, kept past the paragraph's end :4147-4154, BreakType_PAGE_BEFORE on the next
   paragraph :4115-4117), so the paragraph stays one line on its page; its min-height (1lh) would otherwise carry over the
   break and push the next page's content down a line (tdf102466.docx block 162: 15.3 px at the top of page 8) */
.paged-break-only > p, .paged-break-only > h1, .paged-break-only > h2, .paged-break-only > h3, .paged-break-only > h4,
.paged-break-only > h5, .paged-break-only > h6, .paged-break-only > .word-paragraph-block { min-height: 0; }
.paged-block [data-keep-next], .paged-keep-next { break-after: avoid; break-inside: avoid; }
/* keep-with-next is ignored for a paragraph in a table cell (LibreOffice flowfrm.cxx SwFlowFrame::IsKeep: "For compatibility reasons,
   the keep attribute is ignored for frames inside table cells"); a row's first one keeps the ROW with the next instead (data-row-keep,
   buildFlow: paged-row-keep, tabfrm.cxx SwRowFrame::ShouldRowKeepWithNext; SwTabFrame::Split moves the cut back over rows that keep, :1361-1395).
   Keeping lines together and widow control end there too: a row that may be split is split at any line (widorp.cxx
   WidowsAndOrphans::WidowsAndOrphans, :365-377, bResetFlags); one that may not stays whole by its own rule below */
.paged-block :is(td, th), .paged-block :is(td, th) * { orphans: 1; widows: 1; }
.paged-block :is(td, th) :is([data-keep-next], [data-keep-lines]) { break-after: auto; break-inside: auto; }
.paged-block tr.paged-row-keep { break-after: avoid; }
.paged-own-page { break-before: column; }
/* the part of a drawn page above the start of the next one (endPageAt) */
.paged-stays { break-after: avoid !important; break-inside: avoid !important; }
.paged-breaks-anywhere * { break-after: auto !important; break-inside: auto !important; orphans: 1 !important; widows: 1 !important; }
.paged-block [data-keep-lines]:not(td *, th *), .paged-keep-lines { break-inside: avoid; }
/* an empty paragraph: one line, never split (buildFlow) */
.paged-block .paged-empty-line { break-inside: avoid; }
.paged-block [data-widow-control="0"] { orphans: 1; widows: 1; }
/* a row that may not split (data-cant-split: a row of a fixed height too, tabfrm.cxx SwRowFrame::IsRowSplitAllowed), one that keeps with
   the next (SwTabFrame::Split, bTableRowKeep) and a repeated header row stay whole while they fit on a page */
.paged-block tr[data-cant-split], .paged-block tr[data-header-row], .paged-block tr.paged-row-whole { break-inside: avoid; }
/* the row the page before cut goes on here and fills the page: kept whole it went on to the next page from under its header rows */
.paged-block tr.paged-row-cut { break-inside: auto; }
.paged-block tr.paged-row-shown-before { display: none; }
/* an object placed on the page that the text runs through (--page-top, WordPictureHtml.AppendPlacement): out of the flow; the
   page view moves it onto the page where its anchor is (pagedView placeOnPage) */
.paged-block [style*="--page-top:"] { position: absolute !important; margin: 0 !important; }
/* the same in a header / footer (--text-through, AppendStoryPlace): a page background or watermark takes no room in the story,
   so it never pushes the body down; pagedHeaders placeStoryObjects puts it on the page, at its full size */
.paged-story [style*="--text-through:"] { position: absolute !important; max-width: none !important; }
.paged-story [style*="--text-through:behind"] { z-index: -1; }
/* a cell of a row cut by the page before: its content begins where the cell goes on (PageStart.cells) */
.paged-cut-cell { vertical-align: top !important; }
.paged-cut-cell::before { content: ''; display: block; margin-top: calc(-1 * var(--paged-cut-up)); }
.paged-row-held { height: var(--paged-row-height) !important; }
/* its cells that ended on the page before: a cell of the page's own row that goes on higher up than the merged cell brings their foot into view
   (LibreOffice's follow table has no such rows: tabfrm.cxx SwTabFrame::Split) */
.paged-row-held > .paged-cell-over { visibility: hidden; }
.paged-cut-rest { display: flow-root; overflow-y: clip; overflow-x: visible; }
/* repeated header rows never stay alone on a page: the only break in a chain of keeping rows below them was the one after them, and
   the page began again at the row it was to show */
.paged-repeated-header { margin-bottom: 0 !important; break-after: avoid; break-inside: avoid; }
.paged-columns { column-fill: balance; }
.paged-endnotes-separator { height: 18px; position: relative; }
.paged-endnotes-separator::after { content: ''; position: absolute; top: 60%; inset-inline-start: 0; width: 144px; border-top: 1px solid currentColor; }
.paged-columns.paged-columns-unbalanced { column-fill: auto; }
.paged-page-body > .paged-columns-of-page { background-size: 0 0 !important; }
.paged-page-body > .paged-columns-of-page::before { content: ''; position: absolute; inset: 0; background: inherit; background-size: 1px 100%; print-color-adjust: exact; pointer-events: none; }
`

/** The text width a block inside a section's columns lays out at. */
export function innerWidth(section: PagedSection, bodyWidth: number): number {
  const columns = sectionColumns(section)
  return columns.count <= 1 ? bodyWidth : (bodyWidth - columns.gap * (columns.count - 1)) / columns.count
}

/** A block that runs on in the paragraph of the block before (buildFlow, inline blocks). */
export const isInlineBlock = (html: string) => /^\s*<[^>]*\sdata-paged-inline(?=[\s>=/])/.test(html)

/** A block whose root element keeps with the next one (w:keepNext: DocxStyleCascade writes data-keep-next). */
const KEEP_NEXT = /^\s*<[^>]*\sdata-keep-next(?=[\s>=/])/

/** The most rows a table can have to keep as one (tabfrm.cxx SwTabFrame::MakeAll bLargeTable: "arbitrary value, virtually guaranteed to be larger than one page"). */
const MOST_KEPT_ROWS = 64

/**
 * A block keeps with the next one: a paragraph with w:keepNext (its root element carries data-keep-next), or a table every row of
 * which keeps. A row keeps when the first paragraph of its first cell does (data-row-keep, from the renderers): tabfrm.cxx
 * SwRowFrame::ShouldRowKeepWithNext (:5951-5962), AreAllRowsKeepWithNext (:2241-2253). The repeated header rows are not asked
 * (GetFirstNonHeadlineRow): they always keep with the row under them (markRowKeeps). buildFlow gives such a table the keep class:
 * break-after: avoid keeps it with the next block, break-inside: avoid moves it whole to the next page. Whether one that does not fit
 * there splits under its title or leaves it alone: tablesApartFromTitles. Side by side: NOTES.md, keep-with-next chains and tables.
 */
export function keepsWithNext(html: string): boolean {
  if (KEEP_NEXT.test(html)) return true
  if (!/^\s*<table(?=[\s>])/.test(html)) return false
  const tag = /<(\/?)(table|tr)\b([^>]*)>/gi
  let depth = 0, askedRows = 0
  for (let match = tag.exec(html); match; match = tag.exec(html)) {
    if (match[2]!.toLowerCase() === 'table') { depth += match[1] === '/' ? -1 : 1; continue }
    if (depth !== 1 || match[1] === '/') continue                         // a nested table's rows never count
    if (/\sdata-header-row(?=[\s>=/]|$)/.test(match[3]!)) continue
    if (!/\sdata-row-keep(?=[\s>=/]|$)/.test(match[3]!)) return false
    askedRows++
  }
  return askedRows > 0
}

/** Whether every row of a table keeps the table as one: LibreOffice's bEmulateTableKeep (tabfrm.cxx SwTabFrame::MakeAll :2462-2467), only with the keep set on the paragraphs themselves (bCheckParents=false), not by their style. */
function keepsAsOne(rows: HTMLTableRowElement[]): boolean {
  return rows.length <= MOST_KEPT_ROWS && rows.every(row => row.hasAttribute('data-header-row') || (row.hasAttribute('data-row-keep') && row.getAttribute('data-row-keep') !== 'style'))
}

/** Whether the row may be split (tabfrm.cxx SwRowFrame::IsRowSplitAllowed). */
export const maySplit = (row: HTMLTableRowElement) => !row.hasAttribute('data-cant-split') && !row.hasAttribute('data-header-row')

/**
 * Marks the rows of a table (not of tables nested in it) that keep with the next row: those with data-row-keep, and the repeated header
 * rows with the row under them (SwTabFrame::Split leaves no page with those alone: nRowCount == nRepeat). Their break-after: avoid makes
 * the layout cut the table before them where it can, as SwTabFrame::Split moves the cut back over rows that keep (tabfrm.cxx:1361-1395,
 * down to the repeated rows). Chromium's avoid is soft, so a run of keeping rows taller than the page still splits.
 * Where every row keeps, the block keeps the table on one page (keepsWithNext); one that does not fit there is split as if no row kept,
 * at any line of a row (bAllowSplitOfRow, bEmulateTableKeepSplitAllowed: bEffectiveTableRowKeep false, :3059-3066, 3236-3246).
 * The last row keeps with the text after the table: its break-after passes up to the table. Not when that text is of another section
 * (`isSectionEnd`) or begins a page or column itself, where a forced break wins over avoid (MakeAll :2938-2985; flowfrm.cxx SwFlowFrame::IsKeep
 * :303-345, bCheckIfLastRowShouldKeep).
 */
export function markRowKeeps(table: HTMLTableElement, isSectionEnd = false): void {
  const isHeaderRow = (row: HTMLTableRowElement) => row.hasAttribute('data-header-row'), keepsRow = (row: HTMLTableRowElement) => row.hasAttribute('data-row-keep')
  const allKeep = [...table.rows].every(row => isHeaderRow(row) || keepsRow(row))
  let isAtStart = true
  for (const row of table.rows) {
    const keeps = keepsRow(row) && !allKeep, isHeader = isHeaderRow(row)
    // a keeping row that may split and has a cell merged down is not taken along to the next page: that cell can be cut under it (Split
    // :1366-1385) - but the first rows of a table are what it needs to stand on the page at all (nMinNumOfLines, :3176-3196)
    const isLetGo = !isAtStart && maySplit(row) && [...row.cells].some(cell => cell.rowSpan !== 1)
    if (isHeader || (keeps && !isLetGo && !(isSectionEnd && row === table.rows[table.rows.length - 1]))) row.classList.add('paged-row-keep')
    // (not that row: Chromium's break-inside of a row is asked for its merged cells too, down to their last row)
    if (keeps && !isLetGo) row.classList.add('paged-row-whole')
    if (!isHeader && !keeps) isAtStart = false
  }
}

/** A table in a flow after paragraphs that keep with it (its title). */
export interface TitledTable {
  /** The first of the paragraphs keeping with each other and with the table (a table of the .odt that keeps itself among them). */
  first: HTMLElement
  /** The rows of a table before `first` that keep with it: the first of them; where they are all of it, its block or the first paragraph keeping with it. */
  above: HTMLElement | null
  table: HTMLElement
  /** The last row that must stand on the page with the table's first one, `isWhole`: all of it (else its first line). */
  lastRow: HTMLTableRowElement
  isWhole: boolean
}

/**
 * The tables of a flow (buildFlow's `container`) that go to the page after their title when both do not fit on one page: the title goes
 * to a page of its own (it stays where it is at a page's top) and the table starts the next one. What must fit is the paragraphs keeping
 * with the table, its header rows, the rows from the first one down that keep, and the row after them (its first line where it may be split):
 * tabfrm.cxx SwTabFrame::MakeAll, nMinNumOfLines (:3176-3204) and Split, which cannot leave a table without a row (:1408-1417); the table
 * then moves on (MoveFwd). Not a table that keeps as one: it starts under its title and splits (bEmulateTableKeepSplitAllowed, :3063-3075,
 * and its test tdf91083_tableKeep2). The last rows of a table before the title keep with it by their paragraphs alone (IsKeep,
 * bCheckIfLastRowShouldKeep): they go on with it, and it then goes on once more with its table (titled-by-table-v1.fodt). Read from soffice in every compatibility mode (cases Title* of word-pages.txt). The measurer decides which
 * do not fit (PagedMeasurer.measure) and gives the table's page start `endsPageBefore`. Not in a section of columns (UNSUPPORTED-FEATURES.md).
 */
export function tablesApartFromTitles(container: HTMLElement): TitledTable[] {
  const found: TitledTable[] = []
  const breaksInside = (block: HTMLElement) => block.querySelector('.page-break, .column-break') !== null
  const breaksBefore = (block: HTMLElement) => block.matches('.paged-new-page, .paged-break-before') || block.firstElementChild?.hasAttribute('data-page-break-before') === true
  /** The block before `block`, when it is a paragraph that keeps with it. */
  const keeperOf = (block: HTMLElement): HTMLElement | null => {
    const before = block.previousElementSibling as HTMLElement | null
    return before?.classList.contains('paged-keep-next') && (before.firstElementChild?.tagName !== 'TABLE' || before.firstElementChild.hasAttribute('data-keep-next')) && !breaksBefore(block) ? before : null
  }
  /** Up the blocks that keep; one with a page break in it is on two pages itself, what follows its break is what keeps. */
  const chainFrom = (block: HTMLElement): HTMLElement => {
    let first = block
    for (let before = keeperOf(first); before && !breaksInside(first); before = keeperOf(first)) first = before
    return first
  }
  const rowsAbove = (first: HTMLElement): HTMLElement | null => {
    const block = first.previousElementSibling as HTMLElement | null, table = block?.firstElementChild
    if (!block || table?.tagName !== 'TABLE' || breaksBefore(first) || breaksInside(first)) return null
    if (block.classList.contains('paged-keep-next')) return chainFrom(block)
    const rows = [...(table as HTMLTableElement).rows]
    let at = rows.length
    while (at > 0 && rows[at - 1]!.classList.contains('paged-row-keep')) at--
    return at > 0 && at < rows.length && !isMergedInto(rows, at) ? rows[at]! : null
  }
  for (const block of container.children as Iterable<Element> as Iterable<HTMLElement>) {
    const table = block.firstElementChild
    if (table?.tagName !== 'TABLE') continue
    const title = keeperOf(block)
    if (!title) continue
    const first = chainFrom(title)
    const rows = [...(table as HTMLTableElement).rows]
    if (rows.length === 0 || keepsAsOne(rows)) continue
    let last = 0
    while (last < rows.length - 1 && (rows[last]!.hasAttribute('data-row-keep') || rows[last]!.hasAttribute('data-header-row'))) last++
    const lastRow = rows[last]!, isWhole = !maySplit(lastRow) || lastRow.hasAttribute('data-row-keep')
    if (last > 0 || isWhole) found.push({ first, above: rowsAbove(first), table: block, lastRow, isWhole })
  }
  return found
}

/** Whether a cell of a row above runs on into row `at`. */
const isMergedInto = (rows: HTMLTableRowElement[], at: number) => rows.slice(0, at).some((row, i) => [...row.cells].some(cell => cell.rowSpan === 0 || i + cell.rowSpan > at))

/** A block of a flow. `slice`: the rows of its table this flow is for, instead of its html (tableWindow.ts). */
export interface FlowItem { index: number; html: string; slice?: { table: HTMLTableElement; keepsNext: boolean; before: string | null; after: string | null } }

/**
 * Builds the flow of blocks [items] into `container`: one `.paged-block.word-document` per block, a section that starts a
 * new page breaks before its first block, consecutive blocks of a section with columns go into one nested multicol wrapper
 * (Word's continuous section: balanced at its end - research-chromium-multicol.md §4). The first block is pulled up by
 * start.y0. The measurer and every displayed page build their flow with this one function, so a page shows exactly what
 * was measured.
 *
 * Inline blocks: a block whose root carries `data-paged-inline` runs on in a paragraph - consecutive ones go into one
 * `.paged-paragraph` (the attribute's value: its classes), each an inline `.paged-block`. A page starting inside such a
 * paragraph starts it again at its first letter (the block's text before it hidden, still in the DOM: every text offset in
 * the block stays as in the whole block): a page's first line begins at a line start anyway, and without a first-line indent
 * the lines after it break as measured.
 *
 * `columns`: of the table a page starts in under repeated header rows (PagedMeasurer.columnsUnderHeader). The rows between are not in the layout there,
 * nor any but the header rows in the copy over a cut row, and the columns are the whole table's on every page: LibreOffice's follow table takes the
 * table's width and format (SwTabFrame::Split, tabfrm.cxx: new SwTabFrame(*this)), its cells their widths from their own formats.
 */
export function buildFlow(container: HTMLElement, items: FlowItem[], sections: PagedSection[], start: PageStart,
                          previousHtml?: string, end?: PageStart | null, columns: TableColumns | null = null): void {
  const document = container.ownerDocument             // the window the page is drawn in, never the global one
  container.textContent = ''
  container.classList.toggle('paged-breaks-anywhere', start.breaksAnywhere === true)
  /** The page's height in points, which a space past Word's limits is at most (WordParagraphFormatting.SpaceCss). */
  const pagePoints = (Number.parseFloat(container.style.getPropertyValue('--paged-body-height')) || Number.POSITIVE_INFINITY) * 0.75
  const pointsOf = (value: string) => spacePoints(value, pagePoints)
  let columnsWrapper: HTMLElement | null = null
  let columnsSection = -1
  /** The paragraph inline blocks are going into now (null after a block that is not inline). */
  let paragraph: HTMLElement | null = null
  /** The previous block's paragraph and its space after (pt), for the larger-of spacing (PagedSection.usesLargerParagraphSpacing). */
  // the block before the first one (previousHtml): its space after, so the first block is spaced as when the measurer laid it
  // out after it - every flow from the same start must agree
  let previousParagraph: { afterPt: number; element?: HTMLElement } | null = null
  let previousEndsWithBreak = false, previousEndsAtBreak = false                    // ...AtBreak: with no line for its mark after the break
  let breakDue: string | null = null                                                // a break behind the previous block's paragraph or table (breaksAround)
  let isPageDue = false                                                             // a page break in columns, which the next block carries out
  // (a page break is all that begins a page here: a column break always has that line, hasMarkLineAfterBreak)
  if (previousHtml) {
    const template = document.createElement('template')
    const { html, after } = breaksAround(previousHtml)
    template.innerHTML = html
    const before = template.content.firstElementChild
    if (before instanceof HTMLElement && /^(P|H[1-6])$/.test(before.tagName) && !before.hasAttribute('data-paged-inline'))
      previousParagraph = { afterPt: Math.max(0, pointsOf(before.style.marginBottom) ?? 0) }
    previousEndsWithBreak = after !== null || endsWithBreak(before ?? null)
  }
  for (const item of items) {
    const sectionIndex = sectionIndexAt(sections, item.index)
    const section = sections[sectionIndex]!
    const block = document.createElement('div')
    block.className = 'paged-block word-document'
    block.dataset.block = String(item.index)
    const { slice } = item, { html, before: breakBefore, after: breakAfter } = slice ? { html: '', ...slice } : breaksAround(item.html)
    if (slice) block.append(slice.table); else block.innerHTML = html
    if ((breakBefore || breakDue) && item.index !== start.block) block.classList.add('paged-break-before')
    if (breakDue === 'page' && section.columnCount > 1) isPageDue = true
    breakDue = breakAfter
    const root = block.firstElementChild
    if (root) {
      if (root.hasAttribute('data-keep-next') || (root.tagName === 'TABLE' && (slice ? slice.keepsNext : keepsWithNext(html)))) block.classList.add('paged-keep-next')
      if (root.hasAttribute('data-keep-lines')) block.classList.add('paged-keep-lines')
      if (root instanceof (document.defaultView ?? globalThis).HTMLTableElement && !slice) markRowKeeps(root, sections[sectionIndex + 1]?.firstBlockIndex === item.index + 1 || root.hasAttribute('data-section-end'))
      if (root.hasAttribute('data-page-break-before') && item.index !== start.block) block.classList.add(previousEndsAtBreak ? 'paged-page-begun' : 'paged-break-before')
    }
    // a paragraph holding only a break: Word keeps its line before the break on the page (a page break right at a page's top
    // still leaves that page empty); Chromium drops a forced break at a column's start, so the line gets a sliver of height
    // an empty inline element right before a page / column break makes Chromium drop the break (tested in the paged view's
    // columns: <span></span> or a bookmark's <span class="bookmark"> before span.page-break keeps the next block in the same
    // column; after the break, or with no such element, the next block starts the next column); it shows nothing, so it moves
    // after the break and keeps its id (hon-yosef-libreoffice.docx: the cover page's break paragraph)
    for (const mark of block.querySelectorAll('.page-break, .column-break')) {
      const moved: Node[] = []
      for (let before = mark.previousSibling; before && isEmptyInline(before); before = before.previousSibling) moved.unshift(before)
      mark.after(...moved)                                                  // in their order
    }
    // (with a line for its mark after the break it is a paragraph like the others that end with one: below)
    const hasMarkLine = root !== null && hasMarkLineAfterBreak(root, section)
    if (isBreakOnly(block)) block.classList.add(hasMarkLine ? 'paged-starts-with-break' : 'paged-break-only')
    // an empty paragraph is one line (LibreOffice SwTextFrame::FormatEmpty, sw/source/core/text/porrst.cxx:422-426: the frame
    // gets EmptyHeight, the font's height), and pages break only between lines (SwTextFrameBreak::IsBreakNow, widorp.cxx:242-278:
    // a first line that does not fit moves the whole paragraph). Here it has no line box, only min-height (1lh), which Chromium
    // splits anywhere (tested: 11 px at a column's bottom, 9 px at the next one's top): kept whole, as a line is
    else if (root instanceof HTMLElement && isEmptyParagraph(root)) root.classList.add('paged-empty-line')
    // A paragraph that ends with a page / column break: where Word puts its mark on a line of its own after the break, that line is drawn;
    // else what follows starts at the page's top (NOTES.md, the mark after a page break: LibreOffice DomainMapper.cxx:4796-4825 splits
    // the paragraph there only with splitPgBreakAndParaMark, else the break is the next paragraph's)
    const rootEndsWithBreak = endsWithBreak(root)                         // before the mark line is added (it is text)
    if (rootEndsWithBreak && root) {
      if (hasMarkLine) root.appendChild(markLine(root))
      else if (!block.classList.contains('paged-break-only')) block.classList.add('paged-ends-at-break')
    }
    // Each block is its own formatting context (.paged-block flow-root), so CSS adds the spacings; where Word takes the larger,
    // the second paragraph's space before keeps only what exceeds the first's space after
    const isParagraph = root instanceof HTMLElement && /^(P|H[1-6])$/.test(root.tagName) && !root.hasAttribute('data-paged-inline')
    // Contextual spacing takes back a space as high as the page: the space would end the page before the negative one could take
    // it back on the next, so neither is laid out (Word has no space between the two at all)
    if (isParagraph && root.style.marginTop.startsWith('calc(')) {
      root.style.marginTop = '0pt'
      if (previousParagraph?.element) previousParagraph.element.style.marginBottom = '0pt'
    }
    // A negative space before (contextual spacing: it takes back the previous paragraph's space after) has nothing to take back
    // at the top of a page - after a page / column break in the flow, or as the page's first block: Word never draws a paragraph
    // above the top margin (hon-yosef.doc: the heading after a page break inside its paragraph starts below it, word-pdf.yml
    // paragraphInfo 78.75 pt; we drew it 15 pt above the margin)
    // decided by content only (the block before ends with a forced break), so the measurer and the page always agree
    if (isParagraph && previousEndsWithBreak && (pointsOf((root as HTMLElement).style.marginTop) ?? 0) < 0) (root as HTMLElement).style.marginTop = '0pt'
    // At a page's top too (LibreOffice flowfrm.cxx lcl_PartiallyCollapseUpper :1539, called from CalcUpperSpace :1762: the space before less the
    // previous paragraph's space after; not where the two add up, PARA_SPACE_MAX, and not after a table)
    if (isParagraph && previousParagraph && section.usesLargerParagraphSpacing) {
      const before = pointsOf(root.style.marginTop)
      if (before != null && before > 0 && previousParagraph.afterPt > 0) root.style.marginTop = `${Math.max(0, before - previousParagraph.afterPt)}pt`
    }
    previousParagraph = isParagraph ? { afterPt: Math.max(0, pointsOf(root.style.marginBottom) ?? 0), element: root } : null
    previousEndsWithBreak = rootEndsWithBreak || breakAfter !== null
    const isSectionStart = sectionIndex > 0 && section.firstBlockIndex === item.index && item.index !== start.block
    // (a section after a paragraph that ended at its page break begins on the page that break started, as a page break before does:
    // break-ends-v1.docx and break-starts-v1.docx)
    // A page break between two paragraphs of a section of columns starts a page, not the next column (LibreOffice flowfrm.cxx SwFlowFrame::CheckMoveFwd:
    // IsPageBreak moves on to a new page's leaf, IsColBreak to the next column's; Word: the Top* and TitleShort cases of table-keep-columns-*.docx). Inside the
    // columns' own box every forced break is a column's, so the block after it opens a new box on a page of its own
    const isPageBreakInColumns = isPageDue || (section.columnCount > 1 && item.index !== start.block && root?.hasAttribute('data-page-break-before') === true)
    const breaksPage = isPageBreakInColumns || (isSectionStart && startsNewPage(section) && !previousEndsAtBreak)
    previousEndsAtBreak = rootEndsWithBreak && !hasMarkLine
    isPageDue = previousEndsAtBreak && section.columnCount > 1 && !root!.hasAttribute('data-paged-inline')
    if (isPageDue) { const breaks = root!.querySelectorAll('.page-break'); breaks[breaks.length - 1]!.classList.add('paged-break-done') }
    if (isPageBreakInColumns) { columnsWrapper?.classList.add('paged-columns-unbalanced'); columnsWrapper = null }   // full columns above it, as above a page's end
    if (columns?.columns.length && item.index === start.block && start.repeatsHeader && root instanceof (document.defaultView ?? globalThis).HTMLTableElement) setColumns(root, columns)
    const inlineClasses = root?.getAttribute('data-paged-inline') ?? null
    const isInline = inlineClasses != null
    if (isInline) {
      // no y0: a page inside the paragraph starts it again at the cut
      block.classList.add('paged-inline')
      if (item.index === start.block && start.offset > 0 && isTextOffset(start.offset)) hideTextBefore(block, start.offset)
    }
    else if (item.index === start.block && start.repeatsHeader && start.y0 > 0) { keepRowsShownBefore(block, start); repeatHeaderOverCut(block, start.y0) }
    else if (item.index === start.block && start.repeatsHeader) repeatHeaderRows(block, start)
    else if (item.index === start.block && start.y0 > 0) block.style.marginTop = `${-start.y0}px`
    if (item.index === start.block && start.offset > 0 && !start.repeatsHeader) keepRowsShownBefore(block, start)
    if (item.index === start.block && start.cells) {
      const cells = new Map([...cellNumbers(block)].map(([cell, number]) => [number, cell]))
      for (const { cell, up, rowHeight } of start.cells) {
        const element = cells.get(cell), row = element?.closest('tr')
        if (element && up > 0) { element.classList.add('paged-cut-cell'); element.style.setProperty('--paged-cut-up', `${up}px`) }
        if (row && rowHeight !== undefined) { row.classList.add('paged-row-held'); row.style.setProperty('--paged-row-height', `${rowHeight}px`) }
      }
      hideCellsOver(block)
    }
    // a page starting inside its block after a page / column break of that block: the break made the page before end there,
    // and it must not break again here (it pushed the page's text on to the next page, whose start was then the same: the
    // page repeated without end, ofz21385-1.doc)
    if (item.index === start.block && start.offset > 0) markBreaksDone(block, textBeforeStart(start.offset))


    if (section.columnCount > 1 && root?.hasAttribute('data-column-span')) {
      // a block across all the columns (data-column-span, CSS column-span: all): the columns before it end here, balanced (their
      // end is in this flow, as at a continuous section break), it stands at the full width, and the blocks after it open new
      // columns - decided by the block's own markup as it arrives, so the measurer and every page agree
      columnsWrapper?.classList.remove('paged-columns-unbalanced')
      columnsWrapper = null
      columnsSection = -1
      paragraph = null
      if (section.isRightToLeft) block.dir = 'rtl'
      if (breaksPage) block.classList.add('paged-new-page')
      container.appendChild(block)
    } else if (section.columnCount > 1) {
      if (!columnsWrapper || columnsSection !== sectionIndex) {
        // balanced only when the section's end is in this flow: a flow that stops inside the section (a pass, a page) must not
        // balance what it holds - the measurer and the page would balance different content
        const sectionEnd = sections[sectionIndex + 1]?.firstBlockIndex ?? Number.MAX_SAFE_INTEGER
        const holdsEnd = items[items.length - 1]!.index >= sectionEnd - 1
        const columns = sectionColumns(section, sectionIndex === sections.length - 1 || !holdsEnd)
        columnsWrapper = document.createElement('div')
        columnsWrapper.className = 'paged-columns' + (columns.isBalanced ? '' : ' paged-columns-unbalanced') + (breaksPage ? ' paged-new-page' : '')
        columnsWrapper.dir = columns.isRightToLeft ? 'rtl' : 'ltr'
        columnsWrapper.style.columnCount = String(columns.count)
        columnsWrapper.style.columnGap = `${columns.gap}px`
        if (columns.hasSeparator) drawColumnLines(columnsWrapper, columns)
        columnsSection = sectionIndex
        container.appendChild(columnsWrapper)
      }
      paragraph = isInline ? inlineParagraph(columnsWrapper, paragraph, inlineClasses, columnsWrapper.dir === 'rtl') : null
      ;(paragraph ?? columnsWrapper).appendChild(block)
    } else {
      columnsWrapper = null
      columnsSection = -1
      // a block without its own direction (txt) reads in the document's, as in the continuous view (the page body is ltr)
      if (section.isRightToLeft) block.dir = 'rtl'
      if (breaksPage) block.classList.add('paged-new-page')
      paragraph = isInline ? inlineParagraph(container, paragraph, inlineClasses, section.isRightToLeft) : null
      ;(paragraph ?? container).appendChild(block)
    }
  }
  if (end) endPageAt(container, end)
}

/**
 * The lines between a section's columns: in every gap, over the section's height, beside a column without text too (LibreOffice paintfrm.cxx
 * SwLayoutFrame::PaintColLines: each column but the last, the height of the frame's print area). CSS column-rule draws only between two
 * columns that hold something. The page style's own columns (.odt): the frame is the page's body, so the line runs down all of it (the CSS of
 * .paged-columns-of-page). A background's percentage counts the box less the line's own 1 px.
 */
function drawColumnLines(wrapper: HTMLElement, { count, gap, areOfPage }: { count: number; gap: number; areOfPage: boolean }): void {
  const at = Array.from({ length: count - 1 }, (_, i) => (i + 1) / count)
  if (areOfPage) wrapper.classList.add('paged-columns-of-page')
  wrapper.style.background = at.map(part => `linear-gradient(currentColor, currentColor) calc(${100 * part}% + ${(1 + gap) * part - gap / 2 - 0.5}px) 0 / 1px 100% no-repeat`).join(', ')
  wrapper.style.setProperty('print-color-adjust', 'exact')
}

/**
 * The page drawn in `container` ends at `end`, the start of the next page, as the measurer found it: what is above that place stays on
 * this page and what begins there does not, whatever the rules of keeping and breaking would say about this page alone. Those rules
 * were applied once, when the page was measured (Chromium's breaks and PagedMeasurer.measure); asked again here, with other text around
 * the page, they could answer otherwise, and a line was on no page or on two. LibreOffice has one answer for the same reason: the frames
 * its layout made are the ones it paints, a cut paragraph or table being a frame and its follow, each with its own part (SwTextFrame::SplitFrame,
 * frmform.cxx:780; SwLayoutFrame::PaintSwFrame draws the lower frames of the page, paintfrm.cxx:3756, and SwTextFrame::PaintSwFrame the lines
 * of the frame, frmpaint.cxx:659).
 * - everything above `end` avoids a break after it and inside it: Chromium breaks there only where nothing below fits either;
 * - a row that starts the next page breaks before itself. A block that does is not drawn here at all (pagedView buildPage);
 * - a paragraph or a row cut by the page is cut by the page's height, as it was measured: at the same place under the same content.
 * In a section of columns only a row that starts the next page breaks before itself: what is above goes on over the columns, broken there as measured.
 */
function endPageAt(container: HTMLElement, end: PageStart): void {
  const last = container.lastElementChild as HTMLElement | null
  if (!last) return
  if (last.matches('.paged-columns')) {
    const block = last.lastElementChild as HTMLElement | null
    if (end.offset > 0 && block?.matches(`.paged-block[data-block="${end.block}"]`)) rowStartingNextPage(block, end)?.classList.add('paged-own-page')
    return
  }
  // (a paragraph of inline blocks runs on into the block the next page starts with)
  const isCut = end.offset > 0 || last.querySelector(`.paged-inline[data-block="${end.block}"]`) !== null
  for (const child of container.children) if ((child !== last || !isCut) && !child.matches('.paged-columns')) child.classList.add('paged-stays')
  if (!isCut) return
  const block = last.matches('.paged-block') ? last : null, table = block && splitTable(block)
  if (!table) return
  const starts = rowTextStarts(block), text = end.offset < 0.5 ? 0 : end.offset, rows = [...table.rows]
  const whole = rows.indexOf(rowStartingNextPage(block, end, table, starts)!)
  if (whole >= 0) rows[whole]!.classList.add('paged-own-page')
  // (else the last row that starts above is the one the page cuts)
  let cut = whole
  if (whole < 0) cut = cutRowOf(block, rows, end)
  if (whole < 0 && cut < 0) rows.forEach((row, i) => { if ((starts.get(row) ?? Infinity) < text) cut = i })
  for (let i = 0; i < cut; i++) rows[i]!.classList.add('paged-stays')
}

/** The cells of the rows above the page (CutCell.rowHeight) that do not reach into the page's own rows. */
function hideCellsOver(block: HTMLElement): void {
  const held = [...block.querySelectorAll<HTMLTableRowElement>('.paged-row-held')]
  for (const row of held) {
    let below = 0                                                    // rows of its group from it on that are held too
    for (let next: Element | null = row; next?.classList.contains('paged-row-held'); next = next.nextElementSibling) below++
    for (const cell of row.cells) if (cell.rowSpan > 0 && cell.rowSpan <= below) cell.classList.add('paged-cell-over')
  }
}

/** The table of `block` a page can end in: the block itself, or what is left of it after a cut. */
function splitTable(block: HTMLElement): HTMLTableElement | null {
  const table = block.querySelector<HTMLTableElement>('table:not(.paged-repeated-header, .paged-repeated-header *)')
  return table && (table.parentElement === block || table.parentElement!.closest('.paged-cut-rest')) ? table : null
}

/** The row the next page, which begins at `end`, begins with; null when it begins inside a row, or in no table. */
function rowStartingNextPage(block: HTMLElement, end: PageStart, table = splitTable(block), starts = rowTextStarts(block)): HTMLTableRowElement | null {
  if (!table || (end.cells && !end.endsPageBefore)) return null
  const text = end.offset < 0.5 ? 0 : end.offset
  return [...table.rows].find(row => starts.get(row) === text) ?? null
}

/** The text offset where each row holding text starts, in the block's text order. */
export function rowTextStarts(block: HTMLElement): Map<HTMLTableRowElement, number> {
  let offset = 0, waiting: HTMLTableRowElement[] = []                // rows entered, no text met yet
  const rowStart = new Map<HTMLTableRowElement, number>()
  // one walk, each row told by the walk itself: this runs for every page of a long table that is built, and asking every text for its row (closest) was
  // a fifth of building one
  const walk = (parent: Node) => {
    for (let node = parent.firstChild; node; node = node.nextSibling) {
      if (node.nodeType === 3) {
        // (the rows around a nested table too, whose text begins with that table's; a row left without text has none)
        for (const row of waiting) if (row.contains(node)) rowStart.set(row, offset)
        if (waiting.length > 0) waiting = []
        offset += textLength(node as Text)
      } else if (node.nodeType === 1) {
        const { tagName } = node as Element
        if (tagName === 'STYLE' || tagName === 'SCRIPT' || (node as Element).classList.contains('paged-repeated-header')) continue   // as the measurer counts
        if (tagName === 'TR') waiting.push(node as HTMLTableRowElement)
        walk(node)
      }
    }
  }
  walk(block)
  return rowStart
}

/**
 * The row a page starts inside, as the measurer named it (CutCell.isCut). Not by the text above the page: what is left may be of a merged cell of an
 * earlier row, whose text stands before this row's. -1: none, the first row of the page begins on it.
 */
function cutRowOf(block: HTMLElement, rows: HTMLTableRowElement[], start: PageStart): number {
  const cut = start.cells?.find(({ isCut }) => isCut)?.cell
  if (cut === undefined) return -1
  const numbers = cellNumbers(block)
  return rows.findIndex(row => [...row.cells].some(cell => numbers.get(cell) === cut))
}

/**
 * A page that starts at a row of a table, the rows before it above the page's top: those keep with the row the page starts at. Rows
 * that keep and do not fit on a page would otherwise go on to the next page from there, as from a row standing on this one, and leave
 * this page empty (case TitleFirstRowPlain of word-pages.txt).
 */
function keepRowsShownBefore(block: HTMLElement, start: PageStart): void {
  const table = block.firstElementChild
  if (table?.tagName !== 'TABLE') return
  const rowStart = rowTextStarts(block)
  const rows = [...(table as HTMLTableElement).rows], cut = cutRowOf(block, rows, start), at = cut >= 0 ? cut + 1 : rows.findIndex(row => (rowStart.get(row) ?? 0) >= start.offset)
  const above = at < 0 ? rows : rows.slice(0, at)
  // the page starts inside the last of them: what is left of it is shown, and keeps with the next as the row itself does
  if (cut >= 0 || at < 0 || rowStart.get(rows[at]!) !== start.offset) above.pop()?.classList.add('paged-row-cut')
  for (const row of above) row.classList.add('paged-row-keep')
}

/**
 * A page that starts inside a table at a row after its header rows: the table keeps its header rows and the rows from the
 * page's row on (the rows between were on earlier pages), so the header repeats as Word repeats it (w:tblHeader,
 * ECMA-376 17.4.49; LibreOffice SwTabFrame repeated headlines). The row is the one whose text starts at start.offset.
 */
function repeatHeaderRows(block: HTMLElement, start: PageStart): void {
  const table = block.querySelector('table')
  if (!table) return
  const rows = [...table.rows].filter(r => r.closest('table') === table)
  let headers = 0
  while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
  const rowStart = rowTextStarts(block), rowText = start.offset < 0.5 ? 0 : start.offset      // (0.5: rows without text above it)
  const first = rows.findIndex((row, i) => i >= headers && rowStart.get(row) === rowText)
  if (first < 0) return
  // hidden, not removed: their text stays in the block, so every offset on this page (and the next page's start found from
  // it) counts the whole block, as page starts and bookmarks do
  for (let i = headers; i < first; i++) rows[i]!.classList.add('paged-row-shown-before')
  // the repeated rows never stay alone at the page's top: the row the page starts at comes with them, keeping rows that do not fit on a
  // page included (Word: case TallHeader of word-pages.txt; LibreOffice SwTabFrame::Split counts the repeated rows into the least it
  // leaves on a page). The page would start at that same row again otherwise
  for (let i = 0; i < headers; i++) rows[i]!.classList.add('paged-row-keep')
}

/**
 * A page that starts inside a table row cut by the page before (or inside a merged cell running on): the table's header
 * rows are drawn on top, as LibreOffice repeats them over a follow flow row (SwTabFrame::Split, tabfrm.cxx:1470), and the
 * block goes on below them from y0 - its part above y0, shown on the page before, is clipped away.
 */
function repeatHeaderOverCut(block: HTMLElement, y0: number): void {
  const table = block.querySelector('table')
  const rows = table ? [...table.rows].filter(r => r.closest('table') === table) : []
  let headers = 0
  while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
  if (!table || headers === 0) { block.style.marginTop = `${-y0}px`; return }
  const header = table.cloneNode(true) as HTMLTableElement
  const ownRows = [...header.rows].filter(r => r.closest('table') === header)
  for (let i = headers; i < ownRows.length; i++) ownRows[i]!.remove()
  for (let i = 0; i < headers; i++) ownRows[i]!.classList.remove('paged-row-outside')
  header.classList.add('paged-repeated-header')
  // a copy: ids and anchor names stay with the original rows (bookmarks, links, lookups by id)
  for (const element of [header, ...header.querySelectorAll('[id], [name]')]) { element.removeAttribute('id'); element.removeAttribute('name') }
  // a block formatting context: the content's negative margin stays inside and is clipped at its top
  const rest = block.ownerDocument.createElement('div')
  rest.className = 'paged-cut-rest'
  // the shift on a wrapper of its own, as on the whole block otherwise: the content's own margins collapse with it the same way
  const shifted = block.ownerDocument.createElement('div')
  shifted.style.marginTop = `${-y0}px`
  shifted.append(...block.childNodes)
  rest.append(shifted)
  block.append(header, rest)
}

/**
 * The breaks an .odt block has outside its paragraph or table: ahead of it (fo:break-before column) and behind it (fo:break-after), OdtBlockHtmlRenderer.cs
 * OpenPagination and ClosePagination. The block itself, or the one after it, breaks before itself then, as in LibreOffice (SwFlowFrame::IsPageBreak and
 * IsColBreak, flowfrm.cxx: this frame's break before, or the previous frame's break after). An element for the break is no place a page can start at,
 * and one behind the document's last block would begin a page with nothing on it.
 */
export function breaksAround(html: string): { html: string; before: string | null; after: string | null } {
  const before = /^\s*<span class="(page|column)-break"><\/span>(?=<(?:p|h[1-6]|div|table)\b)/.exec(html)
  const after = /(?<=<\/(?:p|h[1-6]|div|table)>)<span class="(page|column)-break"><\/span>\s*$/.exec(html)
  return before || after ? { html: html.slice(before?.[0].length ?? 0, after?.index), before: before?.[1] ?? null, after: after?.[1] ?? null } : { html, before: null, after: null }
}

/** An element with nothing in it (no text, no children), or an empty text node: shows nothing in the line. */
function isEmptyInline(node: Node): boolean {
  if (node.nodeType === Node.TEXT_NODE) return (node as Text).data === ''
  return node.nodeType === Node.ELEMENT_NODE && node.childNodes.length === 0 && (node as Element).tagName === 'SPAN'
    && !(node as Element).classList.contains('page-break') && !(node as Element).classList.contains('column-break')
    && !(node as Element).hasAttribute('data-field')                     // a page field filled later shows where it is
}

/** A paragraph (.odt's div.word-paragraph-block too) with no character at all (not even a space: pre-wrap keeps it as a line),
 * picture, table or break: no line box, only min-height. */
function isEmptyParagraph(root: HTMLElement): boolean {
  return (/^(P|H[1-6])$/.test(root.tagName) || root.classList.contains('word-paragraph-block')) && !root.hasAttribute('data-paged-inline')
    && (root.textContent ?? '') === ''
    && !root.querySelector('img, svg, canvas, object, iframe, video, table, hr, br, .page-break, .column-break')
}

/** A block with no text and no picture whose only content is page / column breaks (not inside a table cell, where they are ignored). */
export function isBreakOnly(block: HTMLElement): boolean {
  if ((block.textContent ?? '').trim().length > 0) return false
  if (block.querySelector('img, svg, canvas, object, table, hr:not(.section-break)')) return false
  return [...block.querySelectorAll('.page-break, .column-break')].some(b => !b.closest('td, th'))
}


/** The paragraph an inline block goes into: the open one in `parent`, else a new one with `classes`. */
function inlineParagraph(parent: HTMLElement, open: HTMLElement | null, classes: string | null, isRightToLeft: boolean): HTMLElement {
  if (open && open.parentElement === parent && open === parent.lastElementChild) return open
  const paragraph = parent.ownerDocument.createElement('div')
  paragraph.className = `paged-paragraph ${classes ?? ''}`.trim()
  if (isRightToLeft) paragraph.dir = 'rtl'
  parent.appendChild(paragraph)
  return paragraph
}

/**
 * Hides the block's content before text offset `offset` (a page starting inside its paragraph), in place: whole nodes before it
 * hidden, the text node holding it split there. Nothing moves, so every text offset and element of the block stays.
 */
/** Marks the page / column breaks of `block` at or before text offset `offset` (text before them, UTF-16 units) as done. */
function markBreaksDone(block: HTMLElement, offset: number): void {
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let seen = 0
  for (let node = walker.nextNode(); node && seen <= offset; node = walker.nextNode()) {
    if (node.nodeType === Node.TEXT_NODE) {
      const parent = node.parentElement
      if (!parent || (parent.tagName !== 'STYLE' && parent.tagName !== 'SCRIPT' && !parent.closest('.paged-repeated-header'))) seen += textLength(node as Text)
    } else if ((node as Element).matches('.page-break, .column-break')) (node as Element).classList.add('paged-break-done')
  }
}

function hideTextBefore(block: HTMLElement, offset: number): void {
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT)
  let seen = 0
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    const parent = node.parentElement
    if (parent && (parent.tagName === 'STYLE' || parent.tagName === 'SCRIPT')) continue
    if (seen + node.data.length >= offset) {
      if (offset - seen > 0) node.splitText(offset - seen)                   // `node` is now the text before the cut
      else node = null                                                      // the cut is at this node's start
      hideNodesBefore(block, node ?? walker.currentNode, node !== null)
      return
    }
    seen += node.data.length
  }
}

/** Hides every node of `root` before `point` in document order, and `point` itself when `includePoint`. */
function hideNodesBefore(root: Node, point: Node, includePoint: boolean): void {
  const hide = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const span = node.ownerDocument!.createElement('span')
      span.className = 'paged-cut-hidden'
      node.parentNode!.insertBefore(span, node)
      span.appendChild(node)
    } else if (node instanceof Element) node.classList.add('paged-cut-hidden')
  }
  for (const child of [...root.childNodes]) {
    if (child === point) { if (includePoint) hide(child); return }
    if (child.contains(point)) { hideNodesBefore(child, point, includePoint); return }
    hide(child)
  }
}

/**
 * An inline style length in points ("10pt"), null for anything else. A space past Word's limits, "min(2000pt,var(--paged-body-height...))",
 * is at most the page's height; contextual spacing takes it back as "calc(-1 * min(...))" (WordParagraphFormatting.SpaceCss).
 */
function spacePoints(value: string, pagePoints: number): number | null {
  const match = /^(?:(-?[\d.]+)pt|(calc\(-1 \* )?min\(([\d.]+)pt,\s*var\(--paged-body-height\b.*)$/.exec(value)
  if (!match) return null
  if (match[1] !== undefined) return Number(match[1])
  return Math.min(Number(match[3]), pagePoints) * (match[2] ? -1 : 1)
}

/** A block whose paragraph ends with a page / column break (its last content, empty inline elements after it skipped; not in a table cell): the next block starts a column. */
export function endsWithBreak(root: Element | null): boolean {
  if (!root || root.tagName === 'TABLE') return false
  let node: Node | null = root.lastChild
  while (node) {
    if (node instanceof Element && node.matches('.page-break, .column-break')) return !node.closest('td, th')
    if (isEmptyInline(node) || (node.nodeType === Node.TEXT_NODE && !node.textContent?.trim())) { node = node.previousSibling; continue }
    if (node instanceof Element && node.lastChild) { node = node.lastChild; continue }              // inside a run's inline wrapper
    return false
  }
  return false
}

/** Whether the mark of the paragraph `root`, which ends with a break, has a line after it: always after a column break, after a page break where the document says (hasMarkLineAfterPageBreak). */
function hasMarkLineAfterBreak(root: Element, section: PagedSection): boolean {
  if (!endsWithBreak(root)) return false
  const breaks = root.querySelectorAll('.page-break, .column-break')
  return breaks[breaks.length - 1]!.matches('.column-break') || section.hasMarkLineAfterPageBreak === true
}

/**
 * The line of a paragraph mark after a break: a zero-width character in the paragraph's last run's style (its font and own
 * line-height - a paragraph without a strut gives a bare line no height).
 */
function markLine(root: Element): HTMLElement {
  const line = document.createElement('span')
  const runs = [...root.querySelectorAll('span[style]')].filter(run => !run.matches('.page-break, .column-break') && run.textContent?.trim())
  const last = runs[runs.length - 1]
  if (last) line.setAttribute('style', last.getAttribute('style')!)
  line.textContent = '\u200B'
  return line
}
