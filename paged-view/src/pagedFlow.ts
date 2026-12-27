import { TABLE_WINDOW_CSS, setColumns, textLength, type TableColumns } from './tableWindow'
import type { PagedSection } from './pagedDocumentSource'
import { removeFloatDrawing } from './pagedFloats'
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
  /**
   * The break the block before begins with (.docx) was the one the block before that had left waiting (joinWaitingBreaks): that block does not end with a break, though it holds nothing
   * else. Only the pass that laid them out knows; stored, for the page is drawn, and laid out again, with no more than the block before.
   */
  isBreakTaken?: boolean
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
 * A cut row is named by the smallest text offset one of its cells goes on from, never by the cell that is the highest (another one from page to
 * page): pagedMeasurer cutRowStart, which counts the text after a picture a cell goes on with too.
 */
export function placeOffset(textBefore: number, y0: number): number {
  const place = Math.min(PLACE_STEPS - 2, Math.max(1, Math.round(y0))) / PLACE_STEPS / 2
  return textBefore === 0 ? place : textBefore - 0.5 + place
}
/** The offset of a page that begins with the block's first letter, but not with the block: a picture, rows or a break before it have no text. After every place there (placeOffset). */
export const AT_FIRST_LETTER = (PLACE_STEPS - 1) / PLACE_STEPS / 2
/** Whether a start's offset is a text offset, not a place without text (placeOffset). */
export const isTextOffset = (offset: number) => Number.isInteger(offset)
/** The characters of the block before a page start. */
export const textBeforeStart = (offset: number) => offset < 0.5 ? 0 : Math.ceil(offset)

/** A character with a box of its own: no space, tab or combining mark (as the measurer reads a line's first and last letter). */
const LETTER = /[^\s\p{M}]/u

export const sameStart = (a: PageStart, b: PageStart) => a.block === b.block && a.offset === b.offset
/** Whether two starts at the same place of a cut row show the same of every cell. */
export const sameCells = (a: readonly CutCell[] = [], b: readonly CutCell[] = []) => a.length === b.length && a.every((one, i) => one.cell === b[i]!.cell && one.isCut === b[i]!.isCut && Math.abs(one.up - b[i]!.up) < 0.5 && Math.abs((one.rowHeight ?? 0) - (b[i]!.rowHeight ?? 0)) < 0.5)
/** Whether two starts at the same place go on with the same notes, from the same place in them. */
export const sameCarry = (a: readonly NoteCarry[] = [], b: readonly NoteCarry[] = []) => a.length === b.length && a.every((one, i) => one.block === b[i]!.block && one.ordinal === b[i]!.ordinal && Math.abs(one.shown - b[i]!.shown) < 0.5)
/** Pages from the two starts are the same pages: the same place, showing the same of every cell, with the same footnotes going on there from the same line. */
export const isSamePage = (a: PageStart, b: PageStart) => sameStart(a, b) && !a.isBreakTaken === !b.isBreakTaken && sameCells(a.cells, b.cells) && sameCarry(a.carry, b.carry)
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
/* the measurer's alone: one box for a run of blocks whose heights are known (pagedKeptHeights.ts) */
.paged-kept { break-inside: avoid; }
.paged-cut-hidden { display: none; }
.paged-block .paged-break-joined.paged-break-joined { display: none; }
.paged-block .page-break { display: block; break-before: column; height: 0; margin: 0; border: 0; padding: 0; }
.paged-block .column-break { display: block; break-before: column; height: 0; margin: 0; border: 0; padding: 0; }
/* no box of its own on a page. The document's stylesheet draws a break as a dashed rule with a space around it (the flow view),
   and an app may hold that sheet a second time, scoped to its page and after this one (its rule then wins at equal weight): the
   class twice outweighs it. With the rule's 17 px every line after a break stood lower than Word has it */
.paged-block .page-break.page-break, .paged-block .column-break.column-break { height: 0; margin: 0; border: 0; padding: 0; }
.paged-block hr.section-break { display: none; }
/* a note, a header or a footer has no page to break: nothing there (DomainMapper.cxx lcl_text IsInFootOrEndnote, lcl_utext IsInHeaderFooter) */
.paged-note .page-break.page-break, .paged-note .column-break.column-break, .paged-story .page-break.page-break, .paged-story .column-break.column-break { display: none; }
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
/* before a break that begins a paragraph at a page's top (markBreaksWithoutText) */
.paged-leading-break { display: block; height: 1px; margin-bottom: -1px; font-size: 1px; line-height: 1px; }
/* before a page break inside a paragraph in columns: a column of the page it passes over (endPagesInColumns) */
.paged-column-passed { display: block; break-before: column; height: 1px; margin-bottom: -1px; }
/* .paged-starts-with-break: the same with a line for its mark after the break */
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
/* a drawing or text box in a line of its own goes to the next page whole while it fits there, as a picture does: Chromium 143 on cut it, and what stood below the cut
   was on no page (LibreOffice fly.cxx SwFlyFrame::IsFlySplitAllowed: a frame is split only where it says so itself, GetFlySplit: .odt loext:may-break-between-pages) */
.paged-block :is(.word-shape, .text-box):not(.text-box-splits) { break-inside: avoid; }
/* nor in columns (the same function: no split in multi-column sections) */
.paged-columns .text-box { break-inside: avoid; }
.paged-block tr.paged-row-shown-before { display: none; }
/* the line that goes to the next page with its floating object, and in a drawn page the lines before it as the measurer left them (pagedFloats.ts breakLine) */
.paged-line-moves { font-size: 0; line-height: 0; white-space: nowrap; }
.paged-line-moves > span { display: inline-block; width: 0; vertical-align: top; }
/* a word joiner: no line ends between it and the letter after it, so it never stands at the end of the line before; generated, so no text of the block */
.paged-line-moves::after { content: '\\2060'; }
/* after a hyphen no line ends before the element by itself: a place for it */
.paged-line-moves-mark::before { content: '\\200B'; white-space: normal; }
.paged-block.paged-ends-inside, .paged-block.paged-ends-inside > * { orphans: 1; widows: 1; break-inside: auto; break-after: auto; }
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

/**
 * Added to PAGED_FLOW_CSS where the browser cuts a table's rows anywhere (cutsRowsAnywhere): a place in every cell where it may break, before the
 * first line. The line then goes on to the next page whole; the row's empty top stays at the page's foot, where a browser that breaks between rows moves the row.
 * Nor does it break before the row that begins the next page (endPageAt): what fits of that row, and of those after it, is not shown on this one.
 */
const FIRST_LINES_WHOLE_CSS = `
.paged-block td::before, .paged-block th::before { content: ''; display: block; height: 0; }
.paged-own-page, .paged-own-page ~ tr { visibility: hidden; }
`

let areRowsCutAnywhere: boolean | undefined                  // of the browser: the same in every window
/**
 * Whether the browser breaks no column between two rows of a table, `break-before` or not, and cuts a row's first line in two there: one part of its
 * letters is on the next page, the other on none. Seen in Chromium 109, 121, 131 and 137, not in 143, 147 and 159; WebView2 may be any of them.
 */
export function cutsRowsAnywhere(document: Document): boolean {
  if (areRowsCutAnywhere !== undefined) return areRowsCutAnywhere
  const probe = document.createElement('div'), cell = '<td style="padding:0;border:0;font:16px/20px Arial">a</td>'
  probe.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;contain:strict;width:100px;height:30px;column-width:100px;column-gap:0;column-fill:auto'
  probe.innerHTML = `<table style="border-spacing:0;border:0;margin:0"><tr>${cell}</tr><tr>${cell}</tr></table>`
  document.body.append(probe)
  const pieces = probe.querySelectorAll('td')[1]!.getClientRects().length
  probe.remove()
  // (no piece: the window is not laid out, asked again with the next view)
  if (pieces > 0) areRowsCutAnywhere = pieces > 1
  return pieces > 1
}

/** The CSS of a paged flow in the browser that draws it. */
export const pagedFlowCss = (document: Document) => PAGED_FLOW_CSS + (cutsRowsAnywhere(document) ? FIRST_LINES_WHOLE_CSS : '')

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
  const breaksInside = (block: HTMLElement) => block.querySelector(BREAKING) !== null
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

/** A block of a flow; `kept` (the measurer's flows only): blocks index..last stand as one box of that height (px), `html` is the last one's, `firstHtml` the first one's.
 * `slice` (the measurer's too): the rows of its table this flow is for, instead of its html (tableWindow.ts). */
export interface FlowItem { index: number; html: string; kept?: { last: number; firstHtml: string; height: number }; slice?: { table: HTMLTableElement; keepsNext: boolean; before: string | null; after: string | null } }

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
 *
 * `end`: where the next page starts, on a page drawn from its measured start (endPageAt).
 *
 * `drawn`: the page's own blocks as drawn before, by their numbers now, ascending (none: a new page). One that would be drawn the same stays, its element not moved, under its new
 * number; what is new is put between and the others go - as VS Code keeps the lines after an added one, moves only their number and makes only the lines missing at the ends (viewLayer.ts
 * RenderedLinesCollection.onLinesInserted, ViewLayerRenderer.render). Returned: the blocks standing now that the next drawing may keep.
 * `decoratedBy`: what the host's decoration of a block goes by beside the block (tab stops are widths in pixels: the text's width, the fonts); with another, none stays.
 */
export function buildFlow(container: HTMLElement, items: readonly FlowItem[], sections: PagedSection[], start: PageStart,
                          previousHtml?: string, end: PageStart | null = null, columns: TableColumns | null = null, drawn?: readonly DrawnBlock[], decoratedBy = ''): DrawnBlock[] {
  const document = container.ownerDocument             // the window the page is drawn in, never the global one
  if (!drawn) container.textContent = ''
  container.classList.toggle('paged-breaks-anywhere', start.breaksAnywhere === true)
  /** The page's height in points, which a space past Word's limits is at most (WordParagraphFormatting.SpaceCss). */
  const pagePoints = (Number.parseFloat(container.style.getPropertyValue('--paged-body-height')) || Number.POSITIVE_INFINITY) * 0.75
  const pointsOf = (value: string) => spacePoints(value, pagePoints)
  let columnsWrapper: HTMLElement | null = null
  let columnsSection = -1
  /** The paragraph inline blocks are going into now (null after a block that is not inline). */
  let paragraph: HTMLElement | null = null
  /** The page's old blocks not come to yet begin here: what is new goes before it, those passed over go. */
  let rest = drawn ? container.firstChild : null
  const put = (element: HTMLElement) => { container.insertBefore(element, rest) }
  const made: DrawnBlock[] = []
  let held = 0
  /** The previous block's paragraph and its space after (pt), for the larger-of spacing (PagedSection.usesLargerParagraphSpacing). */
  // the block before the first one (previousHtml): its space after, so the first block is spaced as when the measurer laid it
  // out after it - every flow from the same start must agree
  let previousParagraph: { afterPt: number; element?: HTMLElement } | null = null
  let previousEndsWithBreak = false
  /** The space after of the block before, less what the next one takes back of it (spaceTakenBack). */
  const takeBack = (points: number) => { if (points > 0 && previousParagraph?.element && !previousEndsWithBreak) setSpace(previousParagraph.element, 'marginBottom', `${Math.max(0, previousParagraph.afterPt - points)}pt`) }
  /** ...with a page break, with no line for its mark after it: this block begins the page. */
  let previousEndsAtBreak = false
  /** The block before ends with a page break that waits for this one's text (.docx: joinWaitingBreaks). */
  let previousBreakWaits = false
  /** The block before, in a section of columns, ended with a page break: this one begins a page. */
  let isPageDue = false
  const isFirstOfSection = (index: number) => index === 0 || sections[sectionIndexAt(sections, index)]!.firstBlockIndex === index
  /** A break behind the block before (.odt fo:break-after, breaksAround), which this one carries out. */
  let breakDue: string | null = null
  /** The block before the next one is block `index`, laid out elsewhere or not at all: what the next one's space and break take from it. */
  const goOnAfter = (index: number, html: string, isBreakTaken = false) => {
    const template = document.createElement('template'), { html: own, after } = breaksAround(html), section = sections[sectionIndexAt(sections, index)]!
    template.innerHTML = own
    const before = template.content.firstElementChild
    const waits = before !== null && joinWaitingBreaks(before, isBreakTaken, isFirstOfSection(index)), hasMarkLine = before !== null && hasMarkLineAfterBreak(before, section)
    previousBreakWaits = waits && !hasMarkLine
    breakDue = dueAfter(after, section)
    previousParagraph = before instanceof HTMLElement && /^(P|H[1-6])$/.test(before.tagName) && !before.hasAttribute('data-paged-inline')
      ? { afterPt: Math.max(0, pointsOf(before.style.marginBottom) ?? 0) } : null
    previousEndsWithBreak = after !== null || endsWithBreak(before)
    previousEndsAtBreak = endsWithBreak(before) && !hasMarkLine
    isPageDue = previousEndsAtBreak && section.columnCount > 1 && !before!.hasAttribute('data-paged-inline')
  }
  if (previousHtml) goOnAfter(items[0]!.index - 1, previousHtml, start.isBreakTaken)
  for (const [place, item] of items.entries()) {
    if (item.kept) {
      takeBack(spaceTakenBack(item.kept.firstHtml, pagePoints))
      const box = document.createElement('div')
      box.className = 'paged-kept'
      box.dataset.block = String(item.index)
      box.style.height = `${item.kept.height}px`
      put(box)
      columnsWrapper = paragraph = null
      columnsSection = -1
      goOnAfter(item.kept.last, item.html)
      continue
    }
    const sectionIndex = sectionIndexAt(sections, item.index)
    const section = sections[sectionIndex]!
    // what the block's drawing goes by beside its own text: what the one before leaves to it, its place in the section, and the page's start in it
    const under = drawn && [decoratedBy, pagePoints, previousBreakWaits, previousEndsAtBreak, previousEndsWithBreak, breakDue, isPageDue, section.usesLargerParagraphSpacing ? previousParagraph?.afterPt ?? '' : '',
      item.index === 0, isFirstOfSection(item.index), sectionIndex > 0 && startsNewPage(section), section.columnCount, section.isRightToLeft, section.hasMarkLineAfterPageBreak, sections[sectionIndex + 1]?.firstBlockIndex === item.index + 1,
      item.index === start.block ? JSON.stringify([start.offset, start.y0, start.repeatsHeader, start.cells, columns]) : '',
      item.index === end?.block ? JSON.stringify([end.offset, end.endsPageBefore, end.cells]) : ''].join('|')
    const nextTakes = drawn ? spaceTakenBack(items[place + 1]?.html, pagePoints) : 0
    if (drawn) {
      while (held < drawn.length && drawn[held]!.index < item.index) held++
      const old = drawn[held]
      if (old?.index === item.index && old.html === item.html && old.under === under && old.nextTakes === nextTakes && old.element.parentNode === container) {
        while (rest !== old.element) { const gone: ChildNode = rest!; rest = gone.nextSibling; gone.remove() }
        rest = old.element.nextSibling
        if (old.element.dataset.block !== String(item.index)) old.element.dataset.block = String(item.index)
        takeBack(old.takesBack)
        columnsWrapper = paragraph = null
        columnsSection = -1
        previousBreakWaits = old.leaves.breakWaits
        previousParagraph = old.leaves.afterPt === null ? null : { afterPt: old.leaves.afterPt, element: old.element.firstElementChild as HTMLElement }
        previousEndsWithBreak = old.leaves.endsWithBreak
        previousEndsAtBreak = old.leaves.endsAtBreak
        isPageDue = false
        breakDue = old.leaves.breakDue
        made.push(old)
        continue
      }
    }
    const block = document.createElement('div')
    block.className = 'paged-block word-document'
    block.dataset.block = String(item.index)
    const { slice } = item, { html, before: breakBefore, after: breakAfter } = slice ? { html: '', ...slice } : breaksAround(item.html)
    if (slice) block.append(slice.table); else block.innerHTML = html
    // a break behind the block before is this block's own break, as LibreOffice breaks before the frame whose predecessor has PageAfter / ColumnAfter
    // (SwFlowFrame::IsPageBreak, IsColBreak: sw/source/core/layout/flowfrm.cxx)
    const breaksBefore = item.index === start.block ? null : [breakDue, dueAfter(breakBefore, section)].sort((a, b) => Number(b === 'page') - Number(a === 'page')).find(kind => kind !== null) ?? null
    breakDue = dueAfter(breakAfter, section)
    if (breakAfter) block.classList.add('paged-break-follows')
    if (!slice && (breakBefore || breakAfter)) {
      const around = document.createElement('template')
      around.className = 'paged-breaks-around'
      around.dataset.before = item.html.slice(0, item.html.indexOf(html))
      around.dataset.after = item.html.slice(around.dataset.before.length + html.length)
      block.append(around)
    }
    const root = block.firstElementChild
    if (root) {
      if (root.hasAttribute('data-keep-next') || (root.tagName === 'TABLE' && (slice ? slice.keepsNext : keepsWithNext(html)))) block.classList.add('paged-keep-next')
      if (root.hasAttribute('data-keep-lines')) block.classList.add('paged-keep-lines')
      if (root instanceof (document.defaultView ?? globalThis).HTMLTableElement && !slice) markRowKeeps(root, sections[sectionIndex + 1]?.firstBlockIndex === item.index + 1 || root.hasAttribute('data-section-end'))
      if (root.hasAttribute('data-page-break-before') && item.index !== start.block) block.classList.add(previousEndsAtBreak ? 'paged-page-begun' : 'paged-break-before')
    }
    // the breaks stand in the paragraph itself, beside its runs, before anything is put beside them
    const marks = [...block.querySelectorAll('.page-break, .column-break')]
    for (const mark of marks) liftBreak(mark, root)
    const takesWaitingBreak = previousBreakWaits
    const waits = root !== null && joinWaitingBreaks(root, previousBreakWaits, isFirstOfSection(item.index))
    if (takesWaitingBreak && root?.querySelector('.paged-break-joined')) block.classList.add('paged-break-taken')      // (PageStart.isBreakTaken)
    // (with a line for its mark after the break it is a paragraph like the others that end with one: below. The mark took the break: none waits)
    const hasMarkLine = root !== null && hasMarkLineAfterBreak(root, section)
    previousBreakWaits = waits && !hasMarkLine
    // a paragraph holding only a break: Word keeps its line before the break on the page (a page break right at a page's top
    // still leaves that page empty); Chromium drops a forced break at a column's start, so the line gets a sliver of height
    // an empty inline element right before a page / column break makes Chromium drop the break (tested in the paged view's
    // columns: <span></span> or a bookmark's <span class="bookmark"> before span.page-break keeps the next block in the same
    // column; after the break, or with no such element, the next block starts the next column); it shows nothing, so it moves
    // after the break and keeps its id (hon-yosef-libreoffice.docx: the cover page's break paragraph)
    for (const mark of marks) {
      const moved: Node[] = []
      for (let before = mark.previousSibling; before && isEmptyInline(before); before = before.previousSibling) moved.unshift(before)
      mark.after(...moved)                                                  // in their order
    }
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
    // A page break in a section of columns begins a page, at its first column (LibreOffice flowfrm.cxx SwFlowFrame::CheckMoveFwd: IsPageBreak moves the frame on until it
    // stands on another page, IsColBreak to the next column only). Inside the columns' own box every forced break is a column's, so what comes after the break opens a new
    // box on a page of its own: the next block, or this one where the break is all it begins with. A break with text on both
    // sides is moved on once the columns stand (endPagesInColumns).
    const pageMarks = section.columnCount > 1 && root && !root.hasAttribute('data-paged-inline') ? marks.filter(mark => mark.matches('.page-break:not(.paged-break-joined)') && !mark.closest('td, th, .text-box')) : []
    const breaksAtEnd = rootEndsWithBreak && !hasMarkLine && pageMarks.length > 0 && pageMarks[pageMarks.length - 1] === marks.filter(mark => mark.matches(BREAKING)).pop()
    const breaksAtStart = pageMarks.length > (breaksAtEnd ? 1 : 0) && !(isFirstOfSection(item.index) && (item.index === 0 || startsNewPage(section))) && beginsWith(root!, pageMarks[0]!)
    const breaksInside = pageMarks.slice(breaksAtStart ? 1 : 0, breaksAtEnd ? -1 : undefined)
    for (const mark of breaksInside) mark.classList.add('paged-break-inside')
    if (breaksAtStart) pageMarks[0]!.classList.add('paged-break-done')
    if (breaksAtEnd) pageMarks[pageMarks.length - 1]!.classList.add('paged-break-done')
    const breaksPageInColumns = (isPageDue && item.index !== start.block) || (breaksBefore === 'page' && section.columnCount > 1) || (section.columnCount > 1 && item.index !== start.block && (breaksAtStart || root?.hasAttribute('data-page-break-before') === true))
    isPageDue = breaksAtEnd
    if (!block.matches('.paged-break-only, .paged-starts-with-break') && root && root.tagName !== 'TABLE') {
      // by content only, so that the measurer and the page agree
      const beginsPage = item.index === 0 || previousEndsAtBreak || root.hasAttribute('data-page-break-before')
        || (sectionIndex > 0 && section.firstBlockIndex === item.index && startsNewPage(section))
      markBreaksWithoutText(root, beginsPage)
    }
    if (rootEndsWithBreak && root) {
      if (hasMarkLine) root.appendChild(markLine(root))
      else if (!block.classList.contains('paged-break-only')) block.classList.add('paged-ends-at-break')
    }
    // Each block is its own formatting context (.paged-block flow-root), so CSS adds the spacings; where Word takes the larger,
    // the second paragraph's space before keeps only what exceeds the first's space after
    const isParagraph = root instanceof HTMLElement && /^(P|H[1-6])$/.test(root.tagName) && !root.hasAttribute('data-paged-inline')
    // A negative space before (contextual spacing: WordParagraphFormatting.ToCss) takes back the space after of the paragraph before. That space is left out there, and this paragraph
    // has none: a page may end between the two, and the paragraph stood half above the page's top. LibreOffice flowfrm.cxx SwFlowFrame::CalcUpperSpace: 0 between the two,
    // never less, and the first of a page has no frame before it; Word never draws a paragraph above the top margin (hon-yosef.doc, word-pdf.yml paragraphInfo 78.75 pt).
    // Decided by the content alone, so the measurer and the page always agree. After a page / column break the space before stays with its break.
    const takesBack = isParagraph ? Math.max(0, -(pointsOf(root.style.marginTop) ?? 0)) : 0
    if (takesBack > 0) { setSpace(root as HTMLElement, 'marginTop', '0pt'); takeBack(takesBack) }
    // .docx: the paragraph that takes the page break waiting from the one before has no space before, in every compatibility mode (LibreOffice
    // DomainMapper.cxx lcl_startParagraphGroup: PROP_PARA_TOP_MARGIN 0 under isBreakDeferred(PAGE_BREAK), set before the paragraph's own)
    if (isParagraph && takesWaitingBreak && (pointsOf(root.style.marginTop) ?? 0) !== 0) setSpace(root, 'marginTop', '0pt')
    if (isParagraph && previousParagraph && section.usesLargerParagraphSpacing) {
      const before = pointsOf(root.style.marginTop)
      if (before != null && before > 0 && previousParagraph.afterPt > 0) setSpace(root, 'marginTop', `${Math.max(0, before - previousParagraph.afterPt)}pt`)
    }
    // a paragraph of a break alone ends its page there: its space after is on that page, never at the next one's top (LibreOffice
    // flowfrm.cxx SwFlowFrame::CalcUpperSpace counts the space of a frame before it on the same page only). After the break it moved
    // the next page's text down where a pass ran on through it, and not where a pass began at that page
    // (what the next paragraph's space before loses by it, above, it loses all the same: lcl_PartiallyCollapseUpper there, and Word:
    // hon-yosef.doc's heading after the break stands 6.75 pt down, 16.8 less the 10 after the break's paragraph)
    previousParagraph = isParagraph ? { afterPt: Math.max(0, pointsOf(root.style.marginBottom) ?? 0), element: root } : null
    // Nor its space before: with no line above its break Chromium carried that over the break too, when a pass ran on through it (8.5 px in a random
    // document), and not when one began at the next page
    if (isParagraph && block.classList.contains('paged-break-only')) for (const side of ['marginTop', 'marginBottom'] as const)
      if ((pointsOf(root.style[side]) ?? 0) !== 0) setSpace(root, side, '0pt')
    previousEndsWithBreak = rootEndsWithBreak || breakAfter !== null
    const isSectionStart = sectionIndex > 0 && section.firstBlockIndex === item.index && item.index !== start.block
    // (a section after a paragraph that ended at its page break begins on the page that break started, as a page break before does:
    // break-ends-v1.docx and break-starts-v1.docx; before a new set of columns the columns break, not the block inside them too)
    const opensColumns = section.columnCount > 1 && columnsSection !== sectionIndex
    const breaksPage = breaksPageInColumns || (isSectionStart && startsNewPage(section) && !previousEndsAtBreak) || (breaksBefore !== null && opensColumns)
    previousEndsAtBreak = rootEndsWithBreak && !hasMarkLine
    if (breaksPageInColumns) { columnsWrapper?.classList.add('paged-columns-unbalanced'); columnsWrapper = null }     // full columns above it, as above a page's end
    if (breaksBefore && !breaksPage) block.classList.add('paged-break-before')
    if (columns?.columns.length && item.index === start.block && start.repeatsHeader && root instanceof (document.defaultView ?? globalThis).HTMLTableElement) setPageColumns(root, columns)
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
      const begun = rowsBegunWith(block, start.cells)
      for (const row of begun) row.classList.add('paged-row-cut')
      hideCellsOver(block, begun)
    }
    // a page starting inside its block after a page / column break of that block: the break made the page before end there,
    // and it must not break again here (it pushed the page's text on to the next page, whose start was then the same: the
    // page repeated without end, ofz21385-1.doc). Whatever names the start: a text offset, or a place without text (placeOffset)
    if (item.index === start.block && start.offset > 0) markBreaksDone(block, start.offset)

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
      put(block)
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
        put(columnsWrapper)
      }
      paragraph = isInline ? inlineParagraph(columnsWrapper, null, paragraph, inlineClasses, columnsWrapper.dir === 'rtl') : null
      ;(paragraph ?? columnsWrapper).appendChild(block)
      if (breaksInside.length > 0) columnsWrapper.classList.add('paged-columns-unbalanced')      // full columns above it, as above a page's end
    } else {
      columnsWrapper = null
      columnsSection = -1
      // a block without its own direction (txt) reads in the document's, as in the continuous view (the page body is ltr)
      if (section.isRightToLeft) block.dir = 'rtl'
      if (breaksPage) block.classList.add('paged-new-page')
      paragraph = isInline ? inlineParagraph(container, rest, paragraph, inlineClasses, section.isRightToLeft) : null
      if (paragraph) paragraph.appendChild(block)
      else {
        put(block)
        if (drawn) made.push({ index: item.index, html: item.html, under: under!, nextTakes, takesBack, element: block,
          leaves: { breakWaits: previousBreakWaits, afterPt: previousParagraph?.afterPt ?? null, endsWithBreak: previousEndsWithBreak, endsAtBreak: previousEndsAtBreak, breakDue } })
      }
    }
  }
  while (rest) { const gone: ChildNode = rest; rest = gone.nextSibling; gone.remove() }
  if (drawn) for (const child of container.children) child.classList.remove('paged-stays')
  if (end) endPageAt(container, end)
  return made
}

/** What a break around a block breaks: a column break nothing where the page has one column (flowfrm.cxx SwFlowFrame::IsColBreak: only in a column frame). */
const dueAfter = (kind: string | null, section: PagedSection) => kind === 'column' && section.columnCount <= 1 ? null : kind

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

/**
 * The rows the page starts with, whole or cut, where merged cells of rows above run on beside them, in the block's table and in the tables of its cells: the lowest
 * named (cutRowStart holdRows). Their contents are moved up to the page's top, their boxes stand further down; kept whole there, they went on to the next page with all they hold.
 */
function rowsBegunWith(block: HTMLElement, cells: readonly CutCell[]): Set<HTMLTableRowElement> {
  const byNumber = new Map([...cellNumbers(block)].map(([cell, number]) => [number, cell])), lowest = new Map<Element, HTMLTableRowElement>()
  for (const { cell, rowHeight } of cells) {
    const row = byNumber.get(cell)?.parentElement as HTMLTableRowElement | undefined, table = row?.closest('table'), was = table && lowest.get(table)
    if (row && table && rowHeight !== undefined && (!was || was.rowIndex < row.rowIndex)) lowest.set(table, row)
  }
  return new Set(lowest.values())
}

/** The cells of the rows above the page (CutCell.rowHeight) that do not reach into the page's own rows. */
function hideCellsOver(block: HTMLElement, begun: ReadonlySet<Element>): void {
  for (const row of block.querySelectorAll<HTMLTableRowElement>('.paged-row-held')) {
    if (begun.has(row)) continue
    let below = 0                                                    // rows of its group from it on that are held too
    for (let next: Element | null = row; next?.classList.contains('paged-row-held') && !begun.has(next); next = next.nextElementSibling) below++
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
  // (merged cells of rows above run on in it: not the row whose text goes on there)
  if (end.cells) { const row = lastRowNamed(block, [...table.rows], end.cells); if (row >= 0) return table.rows[row]! }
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

/** The row a page starts at that merged cells of rows above run on in: the lowest with a cell named (pagedMeasurer.ts splitStart names its own first one). */
function lastRowNamed(block: HTMLElement, rows: HTMLTableRowElement[], cells: readonly CutCell[]): number {
  const numbers = cellNumbers(block), named = new Set(cells.map(({ cell }) => cell))
  for (let at = rows.length - 1; at >= 0; at--) if ([...rows[at]!.cells].some(cell => named.has(numbers.get(cell)!))) return at
  return -1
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
  // (a row the page starts at whole, merged cells above it running on: rowsBegunWith)
  const begun = cut < 0 && start.cells ? lastRowNamed(block, rows, start.cells) : -1
  if (begun >= 0) { for (const row of rows.slice(0, begun)) row.classList.add('paged-row-keep'); return }
  const above = at < 0 ? rows : rows.slice(0, at)
  // the page starts inside the last of them: what is left of it is shown, and keeps with the next as the row itself does
  if (cut >= 0 || at < 0 || rowStart.get(rows[at]!) !== start.offset) above.pop()?.classList.add('paged-row-cut')
  for (const row of above) row.classList.add('paged-row-keep')
}


/**
 * A block as a page drew it: standing alone in the page's one column, from its text and what it stood under (`under`: what the block before leaves to it, its section, the page's
 * start in it, what its decoration goes by; `nextTakes`, `takesBack`: what the one after takes back of its space after, and it of the one before, pt). `leaves`: what the block after it takes from it. The same again, and the drawing is the same.
 */
export interface DrawnBlock {
  index: number
  html: string
  under: string
  nextTakes: number
  takesBack: number
  element: HTMLElement
  leaves: { breakWaits: boolean; afterPt: number | null; endsWithBreak: boolean; endsAtBreak: boolean; breakDue: string | null }
}

/** How much of the space after of the paragraph before it a paragraph takes back (contextual spacing), pt: buildFlow. */
function spaceTakenBack(html: string | undefined, pagePoints: number): number {
  const space = html && /^\s*<(?:p|h[1-6])\b[^>]*?[\s;"]margin(?:-top)?:(-[\d.]+pt|calc\([^;"]*\))/i.exec(html.slice(0, html.indexOf('>') + 1))
  return space && !/^\s*<[^>]*\bdata-paged-inline\b/.test(html) ? Math.max(0, -(spacePoints(space[1]!, pagePoints) ?? 0)) : 0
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

/** Lays `table` out with the whole table's columns; its own are kept in a template for `removePageDrawing`. */
function setPageColumns(table: HTMLTableElement, columns: TableColumns): void {
  const own = table.ownerDocument.createElement('template')
  own.className = 'paged-own-columns'
  own.dataset.style = table.getAttribute('style') ?? ''
  own.content.append(...[...table.querySelectorAll(':scope > colgroup, :scope > col')].map(one => one.cloneNode(true)))
  setColumns(table, columns)
  table.append(own)
}

/** The file's own spaces of a paragraph whose spaces a page changed: back with `removePageDrawing`. */
const OWN_SPACE = { marginTop: 'data-paged-own-space-before', marginBottom: 'data-paged-own-space-after' } as const
function setSpace(paragraph: HTMLElement, side: keyof typeof OWN_SPACE, value: string): void {
  if (!paragraph.hasAttribute(OWN_SPACE[side])) paragraph.setAttribute(OWN_SPACE[side], paragraph.style[side])
  paragraph.style[side] = value
}

/**
 * Takes out of a copy of a drawn block (its .paged-block) what the page it stands on added, so that the copy lays out as the file's drawing does:
 * a host stores such a copy of a block typed into, and every page is laid out from it (NOTES.md). All that `buildFlow` adds to a block is taken
 * off here, but for the cut a break makes in the run or link around it (liftBreak): made again it is the same.
 * (pagedDrawingCheck.mjs: over the break fixtures, the flow of the cleaned copy is the flow of the file's drawing.)
 */
export function removePageDrawing(copy: Element): void {
  for (const added of copy.querySelectorAll('.paged-mark-line, .paged-repeated-header')) added.remove()
  for (const kept of copy.querySelectorAll<HTMLTemplateElement>('template.paged-object-kept')) kept.replaceWith(kept.content.cloneNode(true))
  for (const own of copy.querySelectorAll<HTMLTemplateElement>('template.paged-own-columns')) {
    const table = own.parentElement!
    for (const set of table.querySelectorAll(':scope > colgroup, :scope > col')) set.remove()
    table.prepend(own.content.cloneNode(true))
    if (own.dataset.style) table.setAttribute('style', own.dataset.style); else table.removeAttribute('style')
    own.remove()
  }
  for (const [name, property] of [['paged-cut-cell', '--paged-cut-up'], ['paged-row-held', '--paged-row-height']] as const) for (const element of copy.querySelectorAll<HTMLElement>(`.${name}`)) {
    element.style.removeProperty(property)
    if (element.getAttribute('style') === '') element.removeAttribute('style')
  }
  removeFloatDrawing(copy)
  // a table cut by the page before: its content is two boxes down (repeatHeaderOverCut)
  const cutRest = copy.querySelector(':scope > .paged-cut-rest')
  if (cutRest?.firstElementChild) cutRest.replaceWith(...cutRest.firstElementChild.childNodes)
  // the breaks of an .odt block that stand outside its paragraph (breaksAround)
  for (const around of copy.querySelectorAll<HTMLTemplateElement>('template.paged-breaks-around')) {
    around.remove()
    copy.insertAdjacentHTML('afterbegin', around.dataset.before!)
    copy.insertAdjacentHTML('beforeend', around.dataset.after!)
  }
  for (const hidden of copy.querySelectorAll('span.paged-cut-hidden')) if (hidden.className === 'paged-cut-hidden' && hidden.attributes.length === 1) hidden.replaceWith(...hidden.childNodes)
  for (const name of PAGE_CLASSES) for (const element of copy.querySelectorAll(`.${name}`)) {
    element.classList.remove(name)
    if (element.className === '') element.removeAttribute('class')
  }
  for (const side of ['marginTop', 'marginBottom'] as const) for (const paragraph of copy.querySelectorAll<HTMLElement>(`[${OWN_SPACE[side]}]`)) {
    paragraph.style[side] = paragraph.getAttribute(OWN_SPACE[side])!
    paragraph.removeAttribute(OWN_SPACE[side])
  }
}
/** Stands in a block for an object placed on the page (PagedView.placeOnPage): the object itself, in a template - not drawn, no text of the block. */
export function objectKept(object: HTMLElement): HTMLTemplateElement {
  const kept = object.ownerDocument.createElement('template')
  kept.className = 'paged-object-kept'
  kept.content.append(object.cloneNode(true))
  return kept
}
/** The classes a page puts on the elements inside a block. */
const PAGE_CLASSES = ['paged-ends-inside', 'paged-break-taken', 'paged-break-done', 'paged-break-inside', 'paged-break-joined', 'paged-empty-line', 'paged-row-shown-before', 'paged-cut-hidden',
  'paged-row-keep', 'paged-row-whole', 'paged-row-cut', 'paged-row-held', 'paged-cut-cell', 'paged-cell-over', 'paged-own-page', 'paged-stays', 'paged-columns-set']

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

/** A block with no text and no picture whose only content is one page / column break (not inside a table cell, where it is
 * ignored). Two or more leave an empty page between them, as in a paragraph with text: markBreaksWithoutText gives each its line. */
export function isBreakOnly(block: HTMLElement): boolean {
  if ((block.textContent ?? '').trim().length > 0) return false
  if (block.querySelector('img, svg, canvas, object, table, hr:not(.section-break)')) return false
  const breaks = [...block.querySelectorAll(BREAKING)].filter(b => !b.closest('td, th'))
  if (breaks.length !== 1) return false
  // blanks or a line break after the break are lines of the next page: the break is not the paragraph's end
  const after = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  after.currentNode = breaks[0]!
  for (let node = after.nextNode(); node; node = after.nextNode()) if (node.nodeType === Node.TEXT_NODE ? /[^\u200B]/.test((node as Text).data) : (node as Element).matches('br')) return false
  return true
}


/** The paragraph an inline block goes into: the open one in `parent` right before `rest` (null: the end), else a new one there with `classes`. */
function inlineParagraph(parent: HTMLElement, rest: ChildNode | null, open: HTMLElement | null, classes: string | null, isRightToLeft: boolean): HTMLElement {
  if (open && open.parentElement === parent && open.nextSibling === rest) return open
  const paragraph = parent.ownerDocument.createElement('div')
  paragraph.className = `paged-paragraph ${classes ?? ''}`.trim()
  if (isRightToLeft) paragraph.dir = 'rtl'
  parent.insertBefore(paragraph, rest)
  return paragraph
}

/**
 * Marks the page / column breaks of `block` before the first letter at or after text offset `offset` (UTF-16 units) as done.
 * That letter is the first on the page: the measurer names a start by the offset right after the last letter of the page
 * before (pagedMeasurer splitStart: spaces, tabs and combining marks have no box of their own), so between the two there may be
 * blanks and points, the break after them ("abc " and a break) and more blanks. A place without text (placeOffset) is a picture or a line beside the text before it:
 * a break after a picture there is still to come (a page that begins with something else after a break has a mark's character first, markBreaksWithoutText).
 */
function markBreaksDone(block: HTMLElement, offset: number): void {
  if (!block.querySelector('.page-break, .column-break')) return
  const isPlace = !isTextOffset(offset) && offset !== AT_FIRST_LETTER, before = textBeforeStart(offset)
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let seen = 0, hasLeaf = false                                              // a picture or a line break since the last character
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType === Node.TEXT_NODE) {
      const parent = node.parentElement
      if (parent && (parent.tagName === 'STYLE' || parent.tagName === 'SCRIPT' || parent.closest('.paged-repeated-header'))) continue
      const text = (node as Text).data, length = textLength(node as Text)
      if (seen + length > before && LETTER.test(text.slice(Math.max(0, before - seen)))) return
      if (length > 0) hasLeaf = false
      seen += length
    } else if ((node as Element).matches('.page-break, .column-break')) {
      if (isPlace && hasLeaf && seen >= before) return
      ;(node as Element).classList.add('paged-break-done')
    } else if ((node as Element).matches('img, svg, canvas, object, table, br')) hasLeaf = true
  }
}

/**
 * Hides the block's content before text offset `offset` (a page starting inside its paragraph), in place: whole nodes before it
 * hidden, the text node holding it split there. Nothing moves, so every text offset and element of the block stays.
 */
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

/**
 * Takes a break out of the inline elements around it (its run's span), up to the paragraph's own box: Chromium 131 breaks before
 * the line the outermost inline element begins on, not at a break inside it (tested: "<span>W1</span><span>{break}</span>W2" stays
 * on one page, and after a box in the same paragraph W1 goes over with W2; with the break beside the spans both are right).
 * Chromium 159 breaks at the break either way. What follows the break inside the element goes on in a copy of it.
 */
function liftBreak(mark: Element, root: Element | null): void {
  if (mark.closest('td, th')) return                                        // breaks nothing there (PAGED_FLOW_CSS)
  for (let parent = mark.parentElement; parent && parent !== root && root?.contains(parent); parent = mark.parentElement) {
    if (!parent.matches(INLINE_ELEMENTS) || parent.matches(LINE_BOXES)) return
    if (parent.matches('a')) mark.setAttribute(IN_LINK_ATTRIBUTE, '')
    // a note's mark or a field is counted by its place in the paragraph: it stays one, whole before the break
    if (mark.nextSibling && !parent.matches('.note-reference, .note-mark, [data-note-kind], [data-field]')) {
      const rest = root.ownerDocument.createElement(parent.tagName)
      for (const name of ['class', 'style', 'lang', 'dir', 'href', 'title', 'data-app-link']) if (parent.hasAttribute(name)) rest.setAttribute(name, parent.getAttribute(name)!)
      if (parent.matches('a')) rest.setAttribute(LINK_GOES_ON_ATTRIBUTE, '')
      while (mark.nextSibling) rest.append(mark.nextSibling)
      // still one run: its border and the space of it stand at its two ends, not at the cut, as where an element breaks inside
      if (/border|padding|margin/.test(parent.getAttribute('style') ?? '')) {
        parent.setAttribute('style', `${parent.getAttribute('style')};border-inline-end:0;padding-inline-end:0;margin-inline-end:0`)
        rest.setAttribute('style', `${rest.getAttribute('style')};border-inline-start:0;padding-inline-start:0;margin-inline-start:0`)
      }
      parent.after(rest)
    }
    parent.after(mark)
    if (!parent.hasChildNodes() && !parent.id) parent.remove()
  }
}
/** The breaks that break: not one joined to another (it stays in the page, one character of the paragraph's text to the editor). */
export const BREAKING = '.page-break:not(.paged-break-joined), .column-break:not(.paged-break-joined)'
/** The inline elements the renderers write around text (.docx, .doc, .rtf, .odt: grepped; a <ruby> is never cut). */
const INLINE_ELEMENTS = 'span, a, sup'
/** Spans that are boxes of their own: a break in one breaks at its place. */
const LINE_BOXES = '.justified-lines, .after-justified-lines, .text-box'
/** On a break taken out of a link, and on the link's part after it: a reader of the page counts them as the one link they are. */
export const IN_LINK_ATTRIBUTE = 'data-paged-in-link', LINK_GOES_ON_ATTRIBUTE = 'data-paged-link-goes-on'

/**
 * The breaks of a .docx paragraph as LibreOffice's import takes them (`data-break-waits`; .doc and .rtf have their own import, where every break counts, and
 * are left as they are): a break only sets a flag, which the next text takes (writerfilter DomainMapper_Impl.cxx deferBreak), so
 * - breaks with nothing between them are one, a page break before a column break (DomainMapper.cxx lcl_text, lcl_utext);
 * - a paragraph that begins with a break is moved whole (IsFirstRun): nothing more where the paragraph before ended with a page break, or where it
 *   has a page break before; a section's first paragraph is split there instead (GetIsFirstParagraphInSection), and leaves its page empty;
 * - a page break at a paragraph's end is the next paragraph's; a column break there comes before the paragraph's mark (lcl_utext, at the paragraph's end).
 * Word prints an empty page for each break more (NOTES.md). Returns whether the paragraph ends with a page break that waits.
 */
function joinWaitingBreaks(root: Element, isBreakDue: boolean, isFirstOfSection: boolean): boolean {
  const waits = [...root.querySelectorAll('[data-break-waits]')].filter(mark => !mark.closest('td, th, .text-box'))
  for (const mark of waits) mark.classList.remove('paged-break-joined')      // (a drawing typed into, laid out again)
  if (waits.length === 0) return false
  const isWaiting = new Set<Node>(waits)
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let hasContent = false                                                     // anything of the paragraph was met
  let row: Element[] = []                                                    // the breaks since the last content
  const join = (isAtEnd: boolean) => {
    if (row.length === 0) return
    const kept = row.find(mark => mark.matches('.page-break')) ?? row[0]!
    for (const mark of row) if (mark !== kept) mark.classList.add('paged-break-joined')
    if (!hasContent && !isFirstOfSection && (!isAtEnd || kept.matches('.column-break'))) {
      if (isAtEnd) {                                                         // the mark's line stands after the column break
        const line = markLine(root)
        line.classList.add('paged-mark-before')
        kept.after(line)
      }
      if (isBreakDue || root.hasAttribute('data-page-break-before')) kept.classList.add('paged-break-joined')
    }
  }
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (isWaiting.has(node)) row.push(node as Element)
    else if (node.nodeType === Node.TEXT_NODE ? (node as Text).data !== '' : (node as Element).matches('img, svg, canvas, object, table, br, [data-field]')) {
      join(false)
      hasContent = true
      row = []
    }
  }
  join(true)
  return row.some(mark => mark.matches('.page-break'))
}

/**
 * The page breaks inside paragraphs of several columns (`paged-break-inside`) moved on to the next page. A forced break in the columns' box moves on by one column, and
 * LibreOffice moves the text on until it stands on another page (flowfrm.cxx SwFlowFrame::CheckMoveFwd: `while ( MoveFwd( rbMakePage, true ) )`). Which column a break
 * comes to is known only when all before it is laid out, so this runs over the laid out container, a break after the other: one layout for each such break.
 */
export function endPagesInColumns(container: HTMLElement): void {
  for (const mark of container.querySelectorAll<HTMLElement>('.paged-columns .paged-break-inside:not(.paged-break-done)')) {
    const wrapper = mark.closest<HTMLElement>('.paged-columns')!, count = Number(wrapper.style.columnCount), at = mark.getBoundingClientRect(), middle = (at.left + at.right) / 2
    const page = [...wrapper.getClientRects()].find(rect => middle >= rect.left && middle <= rect.right)
    if (!page) continue
    const across = Math.min(count - 1, Math.floor((middle - page.left) / page.width * count)), column = wrapper.dir === 'rtl' ? count - 1 - across : across
    if (column > 0) for (let passed = column; passed < count; passed++) {
      const over = markLine(mark.parentElement!)
      over.className += ' paged-mark-before paged-column-passed'
      over.removeAttribute('style')
      over.textContent = ''
      mark.before(over)
    }
  }
}

/** Whether nothing of the paragraph `root` stands before `mark`: no text, picture, line or other break. */
function beginsWith(root: Element, mark: Element): boolean {
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  for (let node = walker.nextNode(); node && node !== mark; node = walker.nextNode())
    if (node.nodeType === Node.TEXT_NODE ? (node as Text).data !== '' : (node as Element).matches(`img, svg, canvas, object, table, br, [data-field], ${BREAKING}`)) return false
  return true
}

/** A block whose paragraph ends with a page / column break (its last content, empty inline elements after it skipped; not in a table cell): the next block starts a column. */
export function endsWithBreak(root: Element | null): boolean {
  if (!root || root.tagName === 'TABLE') return false
  let node: Node | null = root.lastChild
  while (node) {
    if (node instanceof Element && node.matches(BREAKING)) return !node.closest('td, th')
    if (isEmptyInline(node) || (node instanceof Element && node.matches('.paged-break-joined')) || (node.nodeType === Node.TEXT_NODE && !node.textContent?.trim())) {
      while (!node.previousSibling && node.parentNode && node.parentNode !== root) node = node.parentNode   // a run of blanks alone: what stands before the run
      node = node.previousSibling
      continue
    }
    if (node instanceof Element && node.lastChild) { node = node.lastChild; continue }              // inside a run's inline wrapper
    return false
  }
  return false
}

/** Whether the mark of the paragraph `root`, which ends with a break, has a line after it: always after a column break, after a page break where the document says (hasMarkLineAfterPageBreak). */
function hasMarkLineAfterBreak(root: Element, section: PagedSection): boolean {
  if (!endsWithBreak(root)) return false
  const breaks = root.querySelectorAll(BREAKING)
  return breaks[breaks.length - 1]!.matches('.column-break') || section.hasMarkLineAfterPageBreak === true
}

/**
 * A page that starts after a break is named by its first letter (pagedMeasurer splitStart). Where something else stands before
 * the first letter - a picture, a line break, another break (Word prints an empty page between two: word-pdf.yml of
 * test-data/paged-breaks/break-end-two-v1.docx) - or there is no letter, the page was named by a later line, or by the break
 * itself: it lost its picture, repeated a note of the page before, or was laid out from the wrong place, without end. Such a page
 * gets a mark line's character at its start, on the line that is there. So does the paragraph's part before its first break,
 * which would else have the start of the page after it; with nothing at all there it needs none: its page is the block
 * before's (a paragraph of breaks alone has its line there).
 */
function markBreaksWithoutText(root: Element, beginsPage: boolean): void {
  // a justified paragraph's lines before its last line break stand in a box of their own (DocxBlockHtmlRenderer justified-lines):
  // empty where the paragraph begins with that line break, and of no height, so a break after it had nothing above it
  if (root.querySelector('.page-break, .column-break')) for (const lines of root.querySelectorAll('.justified-lines')) {
    if ((lines.textContent ?? '') !== '' || lines.querySelector('img, svg, canvas, object, table, br, .page-break, .column-break')) continue
    const line = markLine(root)
    line.classList.add('paged-mark-before')
    lines.append(line)
  }
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  const marks: { at: Element; isAfter: boolean }[] = []
  /** The break the part begins after; null: the paragraph's first part. */
  let opening: Element | null = null
  let hasText = false                                                       // a letter of the part was met
  let isMarked = false
  let hasContent = !/[^\s\u200B]/u.test(root.textContent ?? '') && !root.querySelector('img, svg, canvas, object, table')
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType === Node.TEXT_NODE) {
      if (LETTER.test((node as Text).data)) hasText = true
      else if ((node as Text).data !== '') hasContent = true                 // a tab or a space alone: a line of the page too
      continue
    }
    const element = node as Element
    const isBreak = element.matches(BREAKING) && !element.closest('td, th, .text-box')
    if (!isBreak) {
      // (a justified paragraph's line break is no <br>: what comes after it stands in a box of its own, DocxBlockHtmlRenderer)
      if (!element.matches('img, svg, canvas, object, table, br, .after-justified-lines')) continue
      hasContent = true
      if (opening && !hasText && !isMarked) { marks.push({ at: opening, isAfter: true }); isMarked = true }
      continue
    }
    if (!hasText && !isMarked && (opening || hasContent)) marks.push({ at: element, isAfter: false })
    // a paragraph at a page's top that begins with the break leaves that page empty (Word: break-end-two-start-v1.docx); Chromium
    // drops a forced break at a column's start. The mark has no height: the paragraph's first line is the one after the break
    else if (beginsPage && !hasText && !opening) {
      const line = markLine(root)
      line.removeAttribute('style')
      line.classList.add('paged-mark-before', 'paged-leading-break')
      element.before(line)
    }
    opening = element
    hasText = isMarked = false
  }
  for (const { at, isAfter } of marks) {
    const line = markLine(root)
    line.classList.add('paged-mark-before')
    if (isAfter) at.after(line)
    else at.before(line)
  }
}

/**
 * The line of a paragraph mark after a break: a zero-width character in the paragraph's last run's style (its font and own
 * line-height - a paragraph without a strut gives a bare line no height). The span that is the run's line: a raised, underlined or scaled piece stands inside it.
 */
function markLine(root: Element): HTMLElement {
  const line = document.createElement('span')
  const runs = [...root.querySelectorAll('span[style]')].filter(run => !run.matches('.page-break, .column-break') && run.textContent?.trim())
  let last = runs[runs.length - 1]
  for (let around = last; around && around !== root; around = around.parentElement ?? undefined)
    if (around.matches('span[style*="line-height"]') && !/^0(?!\.)/.test((around as HTMLElement).style.lineHeight)) { last = around; break }
  if (last) line.setAttribute('style', last.getAttribute('style')!)
  line.className = 'paged-mark-line'
  line.textContent = '\u200B'
  return line
}
