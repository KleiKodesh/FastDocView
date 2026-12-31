import type { PagedSection } from './pagedDocumentSource'
import { FLOATS, markObjectsTooLow, OUT_OF_FLOW, removeFloatDrawing, SHOWN, TRAILING } from './pagedFloats'
import { goesBeside, hasShortWords, LEAST_PARAGRAPH, objectOf, reachOf } from './pagedReach'
import { pageGeometry, sectionColumns, sectionIndexAt, startsNewPage } from './pagedGeometry'
import { rowLines, shareLine, sharedLine } from './pagedRowLines'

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
  /** The cells the page goes on with where they do not all go on from y0 (CutCells). */
  cut?: CutCells
  /** The page starts inside a table at a row boundary after the table's header rows: the header rows are repeated on top. */
  repeatsHeader?: boolean
  /**
   * Set by the measurer only, never stored: the page starts inside a table cut by the page before. Chromium lays a table it
   * fragments out taller than the page draws it (the page shows the block from y0 with the part above clipped), so the
   * page gets a layout of its own, as the page draws it (measurePass).
   */
  cutsTable?: boolean
  /**
   * The page goes on with a paragraph that began beside an object of a paragraph before it: it begins the paragraph again at `offset` (goOnFrom). Laid out whole, without the
   * object, its lines end elsewhere.
   */
  beginsAnew?: boolean
  /**
   * The page begins with this row of the block's table, whole, though the browser put a piece of it on the page before (movedRow): that page is drawn without it (hideRowsHandedOn). A row the page before
   * only cuts has none: its first letter and its height do not tell the two apart.
   */
  handsOnRow?: number
  /** Footnotes continued from the previous page (shown first at this page's foot): the first was cut `shown` px into it. */
  carry?: NoteCarry[]
  /**
   * Empty pages right before this one: two page breaks in a row (or a page break right before a section that starts a new
   * page) leave a page with nothing on it, as Word and LibreOffice print it.
   */
  blanksBefore?: number
}

/**
 * The row a page goes on in (or begins with, where a cell over it began on a page before), each of whose cells goes on from a place of its own: LibreOffice's follow row has cell frames of its own, each with what is
 * left of that cell from the row's top on (tabfrm.cxx SwTabFrame::Split, lcl_InsertNewFollowFlowLine), and is as high as the highest rest (lcl_CalcMinRowHeight). `row`: its place in the table;
 * `into`: how far below that row's top y0 is; `cells`: [how many rows above it the cell begins, which cell of its row, how much of the cell (px, from its top) the pages before showed].
 */
export interface CutCells {
  row: number
  into: number
  cells: readonly (readonly [up: number, cell: number, shown: number])[]
}
const isSameCut = (a: CutCells | undefined, b: CutCells | undefined) => a === b || (!!a && !!b && a.row === b.row && Math.abs(a.into - b.into) < 0.5 && a.cells.length === b.cells.length
  && a.cells.every(([up, cell, shown], i) => { const other = b.cells[i]!; return other[0] === up && other[1] === cell && Math.abs(other[2] - shown) < 0.5 }))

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
 * page): pagedMeasurer splitStart. A cell that goes on with a picture, its next text on a later page, names a place before that text.
 */
export function placeOffset(textBefore: number, y0: number): number {
  const place = Math.min(PLACE_STEPS - 1, Math.max(1, Math.round(y0))) / PLACE_STEPS / 2
  return textBefore === 0 ? place : textBefore - 0.5 + place
}
/** Whether a start's offset is a text offset, not a place without text (placeOffset). */
export const isTextOffset = (offset: number) => Number.isInteger(offset)
/** The characters of the block before a page start. */
export const textBeforeStart = (offset: number) => offset < 0.5 ? 0 : Math.ceil(offset)

/** A character with a box of its own: no space, tab or combining mark (as the measurer reads a line's first and last letter). */
export const LETTER = /[^\s\p{M}]/u

export const sameStart = (a: PageStart, b: PageStart) => a.block === b.block && a.offset === b.offset
/**
 * Pages from the two starts are the same pages: the same place, with the same footnotes going on there from the same line. The place is its height in the block too: a row the page before cuts lower is named by the
 * same letter while another of its cells goes on from there. (px; a stored start is rounded)
 */
export const isSamePage = (a: PageStart, b: PageStart) => sameStart(a, b) && isSameCut(a.cut, b.cut) && !a.beginsAnew === !b.beginsAnew && (a.carry?.length ?? 0) === (b.carry?.length ?? 0)
  && Math.abs(a.y0 - b.y0) < 0.5 && a.handsOnRow === b.handsOnRow
  && (a.carry ?? []).every(({ block, ordinal, shown }, i) => { const other = b.carry![i]!; return other.block === block && other.ordinal === ordinal && Math.abs(other.shown - shown) < 0.5 })
export const compareStarts = (a: PageStart, b: PageStart) => a.block !== b.block ? a.block - b.block : a.offset - b.offset
export const blockStart = (block: number): PageStart => ({ block, offset: 0, y0: 0 })

/**
 * The CSS of a paged flow: the pagination attributes of docs/paged-view/PAGINATION-CONTRACT.md mapped to CSS fragmentation,
 * Chromium deciding every break (orphans / widows / avoid / row splitting - docs/paged-view/research-chromium-multicol.md).
 * A page break is `break-before: column`: Chromium ignores `break-before: page` inside multicol.
 */
export const PAGED_FLOW_CSS = `
.paged-block { display: flow-root; }
/* a block that runs on in its paragraph (data-paged-inline): its text flows on the line of the block before (buildFlow) */
.paged-block.paged-inline { display: inline; }
.paged-paragraph { display: flow-root; }
/* a paragraph whose object the ones after it go round, and those (pagedReach.ts): in the page's own context, so that the object reaches past its block. Their spaces are the block's own (keepSpaceOnBlock),
   so that they add up as before. No box between the blocks: nothing parts it from its paragraph, and then the browser leaves an object that does not fit hanging over the page's foot */
.paged-block.paged-beside { display: block; }
.paged-block.paged-beside > * { margin-top: 0 !important; margin-bottom: 0 !important; }
/* words the gap beside the object is too narrow for stay whole, below it */
.paged-beside > .paged-words-whole { overflow-wrap: normal; }
.paged-reach-ends, .paged-endnotes-separator { clear: both; }
/* the measurer's alone: one box for a run of blocks whose heights are known (pagedKeptHeights.ts) */
.paged-kept { break-inside: avoid; }
/* (an object has a display of its own in its style) */
.paged-cut-hidden { display: none !important; }
.paged-block .paged-break-joined.paged-break-joined { display: none; }
/* the paragraph a page goes on with, begun again there (goOnFrom): nothing of what stands above its first line, no indent of a first line (LibreOffice itrcrsr.cxx
   SwTextMargin::CtorInitTextMargin: a follow's first line begins where the others do), and no space of a run at the cut */
.paged-block .paged-goes-on.paged-goes-on { margin-top: 0 !important; border-top: 0 !important; padding-top: 0 !important; text-indent: 0 !important; }
.paged-block .paged-goes-on:is(span, a, sup) { margin-inline-start: 0 !important; border-inline-start: 0 !important; padding-inline-start: 0 !important; }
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
.paged-block.word-document [data-page-break-before]:not(table)::before { display: none; }   /* the flow view's dashed line (WordDocumentHtmlStylesheet.cs, whose rule was the stronger one) */
/* breaks inside a table cell do not break the page (LibreOffice SwFlowFrame::IsPageBreak: not in tables, flowfrm.cxx:1306-1307;
   Word ignores them there, ww8par.cxx:3442-3444) */
.paged-block td .page-break, .paged-block th .page-break, .paged-block td .column-break, .paged-block th .column-break { display: none; }
.paged-block td [data-page-break-before], .paged-block th [data-page-break-before] { break-before: auto; }
/* a page / column break before the page's start inside its block broke the page before: here it breaks nothing (buildFlow) */
.paged-block .paged-break-done { break-before: auto; }
/* what draws nothing but has a place in the text (an edited page: DocxBlockHtmlRenderer.MarkPlace): no box, or the break after it breaks nothing (buildFlow) */
.paged-block :is(fdv-place, span[data-place]:not(.page-break, .column-break)):empty { display: none; }
/* a break after the whole paragraph (.odt fo:break-after): the next block starts the page (buildFlow), the mark draws nothing */
.paged-block > .paged-break-after.paged-break-after { display: none; }
/* before a break that begins a paragraph at a page's top (markBreaksWithoutText) */
.paged-leading-break { display: block; height: 1px; margin-bottom: -1px; font-size: 1px; line-height: 1px; }
/* before a page break inside a paragraph in columns: a column of the page it passes over (endPagesInColumns) */
.paged-column-passed { display: block; break-before: column; height: 1px; margin-bottom: -1px; }
/* before a line of columns that goes to the next one with its floating object, and after a justified line before it (pagedFloats.ts moveOn). Generated boxes: an element of its own box
   there gave the selected text a line end and the caret a stop. Two: inside a run Chromium 131 breaks only between boxes (as liftBreak has it), and only after one with a height */
.paged-line-on::before, .paged-line-on::after { content: ''; display: block; }
.paged-line-on::before { height: 1px; margin-bottom: -1px; }
.paged-line-on::after { break-before: column; }
.paged-line-full { display: inline-block; width: 100%; height: 0; }
.paged-break-only::before { content: ''; display: block; height: 1px; margin-bottom: -1px; }
/* none of a break-only paragraph goes past its break: LibreOffice's Word import moves the break to the next paragraph's start
   (DomainMapper.cxx: deferBreak(PAGE_BREAK) :4340, kept past the paragraph's end :4147-4154, BreakType_PAGE_BEFORE on the next
   paragraph :4115-4117), so the paragraph stays one line on its page; its min-height (1lh) would otherwise carry over the
   break and push the next page's content down a line (tdf102466.docx block 162: 15.3 px at the top of page 8) */
.paged-break-only > p, .paged-break-only > h1, .paged-break-only > h2, .paged-break-only > h3, .paged-break-only > h4,
.paged-break-only > h5, .paged-break-only > h6, .paged-break-only > .word-paragraph-block { min-height: 0; }
.paged-block [data-keep-next], .paged-keep-next { break-after: avoid; break-inside: avoid; }
/* (in a table's cells nothing but the row keeps with what follows, and which row begins the next page is reckoned: movedRow; not in a section of columns, where the browser breaks) */
/* (nor the paragraphs of a table all of whose rows keep, in columns: it stays in one piece, and one that does not fit is split as if none did: tabfrm.cxx MakeAll, bAllowSplitOfRow) */
.paged-block:not(.paged-columns *) :is(td, th) [data-keep-next], .paged-block :is(td, th) table [data-keep-next], .paged-columns .paged-keep-next > table [data-keep-next] { break-after: auto; break-inside: auto; }
/* in columns the browser keeps rows by it: only the first paragraph of a row's first cell says so (rowKeeps; tabfrm.cxx SwRowFrame::ShouldRowKeepWithNext), in a cell it is no paragraph's own (flowfrm.cxx SwFlowFrame::IsKeep) */
.paged-columns :is(td, th) > [data-keep-next]:not(:first-child), .paged-columns :is(td, th):not(:first-child, .grid-gap:first-child + *) > [data-keep-next] { break-after: auto; break-inside: auto; }
/* the row a page hands on to the next one (hideRowsHandedOn): it and what comes after it go to the next column, off the page. (Not by a rule for the rows after it: the browser then looks for it from each row of the table) */
.paged-block tr.paged-row-handed-on { break-before: column; }
/* a cell the page goes on with from a place of its own (raiseCells): what the pages before showed of it stands above the page's top */
/* holdRowsAbove (both: with one of the two alone the column ended between the header rows made again and the table; Chromium 131 ended it there without columns too, and what goes on was drawn a page too high) */
.paged-block .paged-row-hangs { break-before: avoid; }
.paged-repeated-header, .paged-repeated-header :is(tbody, thead, tr) { break-after: avoid; }
.paged-block .paged-cell-raised { vertical-align: top !important; }
.paged-block .paged-cell-raised.paged-cell-raised::before { content: ''; display: block; height: max(0px, -1 * var(--paged-raised)); margin-top: min(0px, -1 * var(--paged-raised)); }
.paged-block [data-keep-lines], .paged-keep-lines { break-inside: avoid; }
/* an empty paragraph: one line, never split (buildFlow) */
.paged-block .paged-empty-line { break-inside: avoid; }
.paged-block [data-widow-control="0"] { orphans: 1; widows: 1; }
.paged-block tr[data-cant-split] { break-inside: avoid; }
/* one higher than a page is split all the same (LibreOffice tabfrm.cxx SwTabFrame::Split: SetForceRowSplitAllowed); going on under header rows it was pushed off page after page */
.paged-block tr.paged-row-goes-on { break-inside: auto; }
/* in a row the page cuts, each cell ends with the last line that fits (LibreOffice widorp.cxx WidowsAndOrphans::WidowsAndOrphans: no keep, widows or orphans inside a row that may split).
   With widow control a cell of four lines ended after two beside one of five after three: the next page has one top for all cells, and one cell's line was on both.
   Differences: LibreOffice keeps the control in a floating table's cells with Word's row rules (IsInFly and TABLE_ROW_KEEP there; a floating table is an ordinary one here), and in a row that may not split
   (IsRowSplitAllowed) but is higher than a page */
.paged-block :is(td, th) { orphans: 1; widows: 1; }
.paged-block :is(td, th) [data-keep-lines] { break-inside: auto; }
/* a drawing or text box in a line of its own goes to the next page whole while it fits there, as a picture does: Chromium 143 on cut it, and what stood below the cut
   was on no page (LibreOffice fly.cxx SwFlyFrame::IsFlySplitAllowed: a frame is split only where it says so itself, GetFlySplit: .odt loext:may-break-between-pages) */
.paged-block :is(.word-shape, .text-box):not(.text-box-splits, .paged-object-too-low) { break-inside: avoid; }
/* nor in columns (the same function: no split in multi-column sections) */
.paged-columns .text-box:not(.paged-object-too-low) { break-inside: avoid; }
.paged-block :is(tr, tbody, thead, tfoot).paged-row-shown-before { display: none; }
.paged-block .paged-goes-on-inside.paged-goes-on-inside.paged-goes-on-inside { break-inside: auto; }
.paged-block .paged-ended-above.paged-ended-above.paged-ended-above { break-after: auto; }
.paged-block tr.paged-row-cut { break-inside: auto; break-before: avoid; }
/* the rows above it, where the browser would rather end the column there, over the page's top (settleCutRow) */
.paged-block tr.paged-row-stays { break-before: avoid; break-inside: avoid; }
/* a table without a width of its own (DocxBlockHtmlRenderer.OwnColumnsWidth) is as wide as its columns, past the text area too */
:is(.paged-block, .paged-story, .paged-note) table[style*="--columns-width:"] { min-width: var(--columns-width); }
/* where a table of a known width stands, one wider than the text area too (WordTableSides.cs) */
:is(.paged-block, .paged-story, .paged-note) table[style*="--side-start:"] { margin-inline: var(--side-start) var(--side-end) !important; }
/* a cell's stated width holds its side margins in Word's formats, a web page's cell says otherwise (MarkupWindowedDocument.Stylesheet: --cell-sizing) (LibreOffice tabfrm.cxx SwCellFrame::Format: the frame is the stated width, SetXMargins takes the margins from inside it) */
:is(.paged-block, .paged-story, .paged-note) td { box-sizing: var(--cell-sizing, border-box); }
/* a table whose columns are held (pagedTableRows.ts holdColumns): its own ones say nothing */
.paged-block table[data-paged-held-style] > :is(col, colgroup):not(.paged-held-columns) { display: none; }
/* the rows above the one a page begins with (openAboveRow): off the paper, their room and the columns' widths kept; collapsed borders are the table's drawing and stay where they were */
.paged-block tr.paged-row-above { position: relative; top: -99999px; }
.paged-block tr.paged-row-above > :is(td, th) { border-top-color: transparent !important; border-left-color: transparent !important; border-right-color: transparent !important; }
.paged-block tr.paged-row-above:not(.paged-row-above-last) > :is(td, th) { border-bottom-color: transparent !important; }
/* the line that goes to the next page with its floating object, and in a drawn page the lines before it as the measurer left them (pagedFloats.ts breakLine) */
.paged-block .paged-line-alone { orphans: 1 !important; widows: 1 !important; }
.paged-line-moves { font-size: 0; line-height: 0; white-space: nowrap; }
.paged-line-moves > span { display: inline-block; width: 0; vertical-align: top; }
/* a word joiner: no line ends between it and the letter after it, so it never stands at the end of the line before; generated, so no text of the block */
.paged-line-moves::after { content: '\\2060'; }
/* after a hyphen no line ends before the element by itself: a place for it */
.paged-line-moves-mark::before { content: '\\200B'; white-space: normal; }
.paged-block.paged-ends-inside, .paged-block.paged-ends-inside > * { orphans: 1; widows: 1; break-inside: auto; break-after: auto; }
/* an object the text runs through (--text-through, WordPictureHtml.AppendPlacement): out of the flow, as LibreOffice's lines and breaks pass it over (txtfly.cxx SwTextFly::ForEach:
   WrapTextMode_THROUGH); the page view moves it onto the page where its anchor is (pagedView placeOnPage). One inside another goes with that */
.paged-block [style*="--text-through:"]:not([style*="--text-through:"] *) { position: absolute !important; margin: 0 !important; }
/* the same in a header / footer (--text-through, AppendStoryPlace): a page background or watermark takes no room in the story,
   so it never pushes the body down; pagedHeaders placeStoryObjects puts it on the page, at its full size */
.paged-story [style*="--text-through:"] { position: absolute !important; max-width: none !important; }
.paged-story [style*="--text-through:behind"] { z-index: -1; }
.paged-cut-rest { display: flow-root; overflow-y: clip; overflow-x: visible; }
.paged-repeated-header { margin-bottom: 0 !important; }
.paged-columns { column-fill: balance; }
.paged-endnotes-separator { height: 18px; position: relative; }
.paged-endnotes-separator::after { content: ''; position: absolute; top: 60%; inset-inline-start: 0; width: 144px; border-top: 1px solid currentColor; }
.paged-columns.paged-columns-unbalanced { column-fill: auto; }
`

let areRowsMisplaced: boolean | undefined                    // of the browser: the same in every window
/**
 * Whether the browser tells a table's row that moved whole to the next column at the place it would have had: getClientRects of the row, of its letters and of every row after it leave out
 * the gap it left. It paints them moved. Seen in Chromium 109, 121, 131 and 137, not in 143, 147 and 159; WebView2 may be any of them.
 */
export function misplacesRows(document: Document): boolean {
  if (areRowsMisplaced !== undefined) return areRowsMisplaced
  const probe = document.createElement('div'), cell = '<td style="padding:0;border:0;font:16px/20px Arial">a</td>'
  probe.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;contain:strict;width:100px;height:30px;column-width:100px;column-gap:0;column-fill:auto'
  probe.innerHTML = `<table style="border-spacing:0;border:0;margin:0"><tr>${cell}</tr><tr>${cell}</tr></table>`
  document.body.append(probe)
  const pieces = probe.querySelectorAll('td')[1]!.getClientRects().length
  probe.remove()
  // (no piece: the window is not laid out, asked again with the next view)
  if (pieces > 0) areRowsMisplaced = pieces > 1
  return pieces > 1
}

/**
 * Added to PAGED_FLOW_CSS in such a browser, for the rows a cell over several of them ties together (setRowsApart): a place in every cell where it may break, before the first line.
 * The line then goes on to the next page whole; the row's empty top stays at the page's foot, where a browser that breaks between rows moves the row.
 */
const FIRST_LINES_WHOLE_CSS = `
.paged-block tr ~ tr > td::before, .paged-block tr ~ tr > th::before { content: ''; display: block; height: 0; }
`

/** The CSS of a paged flow in the browser that draws it. */
export const pagedFlowCss = (document: Document) => PAGED_FLOW_CSS + (misplacesRows(document) ? FIRST_LINES_WHOLE_CSS : '')

/** The text width a block inside a section's columns lays out at. */
export function innerWidth(section: PagedSection, bodyWidth: number, isLastSection: boolean): number {
  const columns = sectionColumns(section, isLastSection)
  return columns.count <= 1 ? bodyWidth : (bodyWidth - columns.gap * (columns.count - 1)) / columns.count
}

/** A block of a flow; `kept` (the measurer's flows only): blocks index..last stand as one box of that height (px), `html` is the last one's, `firstHtml` the first one's. */
export interface FlowItem { index: number; html: string; kept?: { last: number; firstHtml: string; height: number } }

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
 * `drawn`: the page's own blocks as drawn before, by their numbers now, ascending (none: a new page). One that would be drawn the same stays, its element not moved, under its new
 * number; what is new is put between and the others go - as VS Code keeps the lines after an added one, moves only their number and makes only the lines missing at the ends (viewLayer.ts
 * RenderedLinesCollection.onLinesInserted, ViewLayerRenderer.render). Returned: the blocks standing now that the next drawing may keep.
 * `decoratedBy`: what the host's decoration of a block goes by beside the block (tab stops are widths in pixels: the text's width, the fonts); with another, none stays.
 * `leavesStart`: the caller itself draws the table the page begins in as that page has it (its header rows, the cells that go on), but in a section of columns, whose blocks are not among those returned.
 */
export function buildFlow(container: HTMLElement, items: readonly FlowItem[], sections: PagedSection[], start: PageStart,
                          previousHtml?: string, drawn?: readonly DrawnBlock[], decoratedBy = '', leavesStart = false): DrawnBlock[] {
  const document = container.ownerDocument             // the window the page is drawn in, never the global one
  if (!drawn) container.textContent = ''
  /** The page's height in points, which a space past Word's limits is at most (WordParagraphFormatting.SpaceCss). */
  const pagePoints = (Number.parseFloat(container.style.getPropertyValue('--paged-body-height')) || Number.POSITIVE_INFINITY) * 0.75
  const pointsOf = (value: string) => spacePoints(value, pagePoints)
  /** What the page's notes, header and footer leave of it for the text, px: the height it is laid out and drawn with. */
  const roomDown = Number.parseFloat(container.style.height)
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
  const takeBack = (points: number) => { if (points > 0 && previousParagraph?.element && !previousEndsWithBreak) setSpace(previousParagraph.element, 'marginBottom', `${Math.max(0, previousParagraph.afterPt - points)}pt`)
    if (previousParagraph?.element) keepSpaceOnBlock(previousParagraph.element) }
  /** The block before is a row of a .doc or .rtf table: its lines, and its table where it stands in this flow. */
  let rowAbove: { lines: { over: number; under: number }; element?: HTMLElement } | null = null
  const pixelRatio = document.defaultView?.devicePixelRatio ?? 1
  const shareLineWith = (html: string) => { if (rowAbove?.element) shareLine(rowAbove.element, sharedLine(rowAbove.lines, rowLines(html), pixelRatio)) }
  const standsAbove = (html: string, element?: HTMLElement) => { const lines = rowLines(html); rowAbove = lines && { lines, element } }
  /** The block before is a break alone: this one begins a page. */
  let previousIsBreakOnly = false
  /** The block before ends with a page break that waits for this one's text (.docx: joinWaitingBreaks). */
  let previousBreakWaits = false
  /** The block before, in a section of columns, ended with a page break: this one begins a page. */
  let isPageDue = false
  const isFirstOfSection = (index: number) => index === 0 || sections[sectionIndexAt(sections, index)]!.firstBlockIndex === index
  /** The block before asks for a break after it (.odt fo:break-after). */
  let breaksAfterPrevious = false
  /** The object the paragraphs go round now (pagedReach.ts): its section, and what is left of its height at the least, px. */
  let reach: { section: number; left: number } | null = null
  /** The block before the next one is block `index`, laid out elsewhere or not at all: what the next one's space and break take from it. */
  const goOnAfter = (index: number, html: string) => {
    standsAbove(html)
    const template = document.createElement('template')
    template.innerHTML = html
    const before = template.content.firstElementChild
    previousBreakWaits = before !== null && joinWaitingBreaks(before, false, isFirstOfSection(index))
    previousParagraph = before instanceof HTMLElement && /^(P|H[1-6])$/.test(before.tagName) && !before.hasAttribute('data-paged-inline')
      ? { afterPt: Math.max(0, pointsOf(before.style.marginBottom) ?? 0) } : null
    previousEndsWithBreak = endsWithBreak(before)
    const holder = document.createElement('div')
    holder.append(template.content)
    previousIsBreakOnly = isBreakOnly(holder)
  }
  if (previousHtml) goOnAfter(items[0]!.index - 1, previousHtml)
  for (const [place, item] of items.entries()) {
    if (item.kept) {
      takeBack(spaceTakenBack(item.kept.firstHtml, pagePoints))
      shareLineWith(item.kept.firstHtml)
      const box = document.createElement('div')
      box.className = 'paged-kept'
      box.dataset.block = String(item.index)
      box.style.height = `${item.kept.height}px`
      put(box)
      columnsWrapper = paragraph = null
      columnsSection = -1
      reach = null                                                       // (never beside an object: shortenFlow)
      goOnAfter(item.kept.last, item.html)
      continue
    }
    const sectionIndex = sectionIndexAt(sections, item.index)
    const section = sections[sectionIndex]!
    const after = items[place + 1], isReached: boolean = reach?.section === sectionIndex && goesBeside(item.html)
    let isOpen = !isReached && section.columnCount <= 1 && after !== undefined && sectionIndexAt(sections, after.index) === sectionIndex && item.html.includes('float:') && reachOf(item.html, pageGeometry(section).bodyWidth, roomDown || pageGeometry(section).bodyHeight) !== null && goesBeside(after.kept?.firstHtml ?? after.html)
    const endsReach = reach !== null && !isReached
    const reachAfter = (isOpen: boolean): typeof reach => isOpen ? { section: sectionIndex, left: objectOf(item.html)!.height } : isReached && reach!.left > LEAST_PARAGRAPH ? { section: sectionIndex, left: reach!.left - LEAST_PARAGRAPH } : null
    // what the block's drawing goes by beside its own text: what the one before leaves to it, its place in the section, and the page's start in it
    const beside = drawn && [decoratedBy, previousBreakWaits, previousIsBreakOnly, previousEndsWithBreak, breaksAfterPrevious, isPageDue, section.usesLargerParagraphSpacing ? previousParagraph?.afterPt ?? '' : '',
      item.index === 0, isFirstOfSection(item.index), sectionIndex > 0 && startsNewPage(section), section.columnCount, section.isRightToLeft, isReached, isOpen, endsReach].join('|')
    const under = drawn && [pagePoints, item.index === start.block ? [start.offset, start.y0, start.repeatsHeader, start.beginsAnew, JSON.stringify(start.cut)] : '', beside].join('|')
    const nextTakes = drawn ? spaceTakenBack(items[place + 1]?.html, pagePoints) + sharedLine(rowLines(item.html), rowLines(items[place + 1]?.html), pixelRatio) : 0
    if (drawn) {
      while (held < drawn.length && drawn[held]!.index < item.index) held++
      const old = drawn[held]
      const isPulled = old?.isPulledOnly === true && old.beside === beside && item.index === start.block && (start.y0 > 0 || start.repeatsHeader)
      if (old?.index === item.index && old.html === item.html && (old.under === under || isPulled) && old.nextTakes === nextTakes && old.element.parentNode === container) {
        while (rest !== old.element) { const gone: ChildNode = rest!; rest = gone.nextSibling; gone.remove() }
        rest = old.element.nextSibling
        if (old.element.dataset.block !== String(item.index)) old.element.dataset.block = String(item.index)
        if (isPulled) { old.element.style.marginTop = start.repeatsHeader ? '' : `${-start.y0}px`; old.under = under!; if (!leavesStart) raiseCells(old.element, start.cut) }      // (its rows as the page has them: pagedTableRows.ts)
        takeBack(old.takesBack)
        shareLineWith(item.html)
        standsAbove(item.html, old.element.firstElementChild as HTMLElement)
        columnsWrapper = paragraph = null
        columnsSection = -1
        previousBreakWaits = old.leaves.breakWaits
        previousParagraph = old.leaves.afterPt === null ? null : { afterPt: old.leaves.afterPt, element: old.element.firstElementChild as HTMLElement }
        previousEndsWithBreak = old.leaves.endsWithBreak
        previousIsBreakOnly = old.leaves.isBreakOnly
        isPageDue = false
        breaksAfterPrevious = old.leaves.breaksAfter
        reach = reachAfter(old.leaves.isOpen)
        made.push(old)
        continue
      }
    }
    const block = document.createElement('div')
    block.className = 'paged-block word-document'
    block.dataset.block = String(item.index)
    block.innerHTML = item.html
    if (item.html.includes('<table') && misplacesRows(document)) setRowsApart(block)
    markObjectsTooLow(block, item.html, pagePoints)
    const root = block.firstElementChild
    if (root) {
      if (root.hasAttribute('data-keep-next') || (root.tagName === 'TABLE' && keepsWhole(root as HTMLTableElement))) block.classList.add('paged-keep-next')
      if (root.hasAttribute('data-keep-lines')) block.classList.add('paged-keep-lines')
      if (root.hasAttribute('data-page-break-before') && item.index !== start.block) block.classList.add('paged-break-before')
    }
    // the breaks stand in the paragraph itself, beside its runs, before anything is put beside them
    const marks = [...block.querySelectorAll('.page-break, .column-break')]
    for (const mark of marks) liftBreak(mark, root)
    const takesWaitingBreak = previousBreakWaits
    previousBreakWaits = root !== null && joinWaitingBreaks(root, previousBreakWaits, isFirstOfSection(item.index))
    // a paragraph holding only a break: Word keeps its line before the break on the page (a page break right at a page's top
    // still leaves that page empty); Chromium drops a forced break at a column's start, so the line gets a sliver of height
    // an empty inline element right before a page / column break makes Chromium drop the break (tested in the paged view's
    // columns: <span></span> or a bookmark's <span class="bookmark"> before span.page-break keeps the next block in the same
    // column; after the break, or with no such element, the next block starts the next column); it shows nothing, so it moves
    // after the break and keeps its id (hon-yosef-libreoffice.docx: the cover page's break paragraph)
    for (const mark of marks) {
      const moved: Node[] = []
      for (let before = mark.previousSibling; before && isEmptyInline(before); before = before.previousSibling)
        if (!(before instanceof Element) || !before.matches(PLACE_MARKS)) moved.unshift(before)      // (a place of the text stays before the break; it has no box: PAGED_FLOW_CSS)
      mark.after(...moved)                                                  // in their order
    }
    if (isBreakOnly(block)) block.classList.add('paged-break-only')
    // an empty paragraph is one line (LibreOffice SwTextFrame::FormatEmpty, sw/source/core/text/porrst.cxx:422-426: the frame
    // gets EmptyHeight, the font's height), and pages break only between lines (SwTextFrameBreak::IsBreakNow, widorp.cxx:242-278:
    // a first line that does not fit moves the whole paragraph). Here it has no line box, only min-height (1lh), which Chromium
    // splits anywhere (tested: 11 px at a column's bottom, 9 px at the next one's top): kept whole, as a line is
    else if (root instanceof HTMLElement && isEmptyParagraph(root)) root.classList.add('paged-empty-line')
    // A paragraph whose text ends with a page / column break: Word draws its paragraph mark as a line on the next page
    // (word-pdf.yml paragraphInfo of test-data/paged-spacing/break-at-paragraph-end-v1.docx: the mark's line at the top of
    // page 5, the next paragraph a line below it) - an empty line after the break
    const rootEndsWithBreak = endsWithBreak(root)                         // before the mark line is added (it is text)
    // A page break in a section of columns begins a page, at its first column (LibreOffice flowfrm.cxx SwFlowFrame::CheckMoveFwd: IsPageBreak moves the frame on until it
    // stands on another page, IsColBreak to the next column only). Inside the columns' own box every forced break is a column's, so what comes after the break opens a new
    // box on a page of its own: the next block, or this one where the break is all it begins with. A break with text on both
    // sides is moved on once the columns stand (endPagesInColumns).
    const pageMarks = section.columnCount > 1 && root && !root.hasAttribute('data-paged-inline') ? marks.filter(mark => mark.matches('.page-break:not(.paged-break-joined)') && !mark.closest('td, th, .text-box')) : []
    const breaksAtEnd = rootEndsWithBreak && pageMarks.length > 0 && pageMarks[pageMarks.length - 1] === marks.filter(mark => mark.matches(BREAKING)).pop()
    const breaksAtStart = pageMarks.length > (breaksAtEnd ? 1 : 0) && !(isFirstOfSection(item.index) && (item.index === 0 || startsNewPage(section))) && beginsWith(root!, pageMarks[0]!)
    const breaksInside = pageMarks.slice(breaksAtStart ? 1 : 0, breaksAtEnd ? -1 : undefined)
    for (const mark of breaksInside) mark.classList.add('paged-break-inside')
    if (breaksAtStart) pageMarks[0]!.classList.add('paged-break-done')
    if (breaksAtEnd) pageMarks[pageMarks.length - 1]!.classList.add('paged-break-done')
    const breaksPageInColumns = isPageDue || (section.columnCount > 1 && item.index !== start.block && (breaksAtStart || root?.hasAttribute('data-page-break-before') === true))
    isPageDue = breaksAtEnd
    if (!block.classList.contains('paged-break-only') && root && root.tagName !== 'TABLE') {
      // by content only, so that the measurer and the page agree
      const beginsPage = item.index === 0 || previousIsBreakOnly || root.hasAttribute('data-page-break-before')
        || (sectionIndex > 0 && section.firstBlockIndex === item.index && startsNewPage(section))
      markBreaksWithoutText(root, beginsPage)
      if (rootEndsWithBreak && !breaksAtEnd) root.appendChild(markLine(root))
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
    previousEndsWithBreak = rootEndsWithBreak
    previousIsBreakOnly = block.classList.contains('paged-break-only')
    const isSectionStart = sectionIndex > 0 && section.firstBlockIndex === item.index && item.index !== start.block
    // a break after the block before (.odt fo:break-after) is this block's own break, as LibreOffice breaks before the frame
    // whose predecessor has PageAfter / ColumnAfter (SwFlowFrame::IsPageBreak, IsColBreak: sw/source/core/layout/flowfrm.cxx);
    // left as a mark after the paragraph it had no line on the next page: that page then started at the mark, which broke it again
    // (before a new set of columns the columns break, not the block inside them too)
    const opensColumns = section.columnCount > 1 && columnsSection !== sectionIndex
    const breaksPage = breaksPageInColumns || (isSectionStart && startsNewPage(section)) || (breaksAfterPrevious && opensColumns)
    if (breaksPageInColumns) { columnsWrapper?.classList.add('paged-columns-unbalanced'); columnsWrapper = null }     // full columns above it, as above a page's end
    if (breaksAfterPrevious && !breaksPage) block.classList.add('paged-break-before')
    breaksAfterPrevious = false
    const breakAfter = block.classList.contains('paged-break-only') ? null : block.querySelector(':scope > * + .page-break:last-child, :scope > * + .column-break:last-child')
    if (breakAfter) {
      breakAfter.classList.add('paged-break-after')
      // a column break where the page has one column breaks nothing (IsColBreak: only in a column frame)
      if (section.columnCount > 1 && breakAfter.matches('.page-break')) isPageDue = true
      else breaksAfterPrevious = breakAfter.matches('.page-break') || section.columnCount > 1
    }
    const inlineClasses = root?.getAttribute('data-paged-inline') ?? null
    const isInline = inlineClasses != null
    shareLineWith(item.html)
    standsAbove(item.html, root as HTMLElement)
    if (isInline) {
      // no y0: a page inside the paragraph starts it again at the cut
      block.classList.add('paged-inline')
      if (item.index === start.block && start.offset > 0 && isTextOffset(start.offset)) hideTextBefore(block, start.offset)
    }
    else if (item.index === start.block && start.repeatsHeader) { if (!leavesStart || section.columnCount > 1) repeatHeader(block, start) }
    else if (item.index === start.block && start.y0 > 0) block.style.marginTop = `${-start.y0}px`
    if (item.index === start.block && start.cut && (!leavesStart || section.columnCount > 1)) raiseCells(block, start.cut)
    if (item.index === start.block && start.y0 > 0 && section.columnCount > 1 && root?.tagName === 'TABLE') holdRowsAbove(block, start)
    // a page starting inside its block after a page / column break of that block: the break made the page before end there,
    // and it must not break again here (it pushed the page's text on to the next page, whose start was then the same: the
    // page repeated without end, ofz21385-1.doc). Whatever names the start: a text offset, or a place without text (placeOffset)
    if (item.index === start.block && start.offset > 0) { markBreaksDone(block, start.offset); if (!isInline) goOnFrom(block, start.offset, start.beginsAnew) }

    if (isOpen && block.querySelector(FLOATS)?.closest('.paged-cut-hidden')) isOpen = false                 // (on the page before)
    if (isReached || isOpen) {
      block.classList.add('paged-beside')
      if (root instanceof HTMLElement) { keepSpaceOnBlock(root); if (isReached && hasShortWords(item.html, pageGeometry(section).bodyWidth)) root.classList.add('paged-words-whole') }
    }
    if (endsReach) block.classList.add('paged-reach-ends')
    reach = reachAfter(isOpen)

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
        if (columns.hasSeparator) columnsWrapper.style.columnRule = '1px solid currentColor'
        columnsSection = sectionIndex
        if (endsReach) columnsWrapper.classList.add('paged-reach-ends')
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
        if (drawn) made.push({ index: item.index, html: item.html, under: under!, beside: beside!, nextTakes, takesBack, element: block,
          leaves: { breakWaits: previousBreakWaits, afterPt: previousParagraph?.afterPt ?? null, endsWithBreak: previousEndsWithBreak, isBreakOnly: previousIsBreakOnly, breaksAfter: breaksAfterPrevious, isOpen } })
      }
    }
  }
  while (rest) { const gone: ChildNode = rest; rest = gone.nextSibling; gone.remove() }
  return made
}

/**
 * A block as a page drew it: standing alone in the page's one column, from its text and what it stood under (`under`: what the block before leaves to it, its section, the page's
 * start in it, what its decoration goes by; `beside`: those but the page's start and height, `isPulledOnly`: a page that begins inside the block pulls it up and changes nothing else of it; `nextTakes`, `takesBack`: what the one after takes back of its space after, and it of the one before, pt). `leaves`: what the block after it takes from it. The same again, and the drawing is the same.
 */
export interface DrawnBlock {
  index: number
  html: string
  under: string
  beside: string
  isPulledOnly?: boolean
  nextTakes: number
  takesBack: number
  element: HTMLElement
  leaves: { breakWaits: boolean; afterPt: number | null; endsWithBreak: boolean; isBreakOnly: boolean; breaksAfter: boolean; isOpen: boolean }
}

/** Beside an object the spaces before and after a paragraph are the block's own (PAGED_FLOW_CSS). */
function keepSpaceOnBlock(root: HTMLElement): void {
  const block = root.parentElement
  if (block?.classList.contains('paged-beside')) { block.style.paddingTop = root.style.marginTop; block.style.marginBottom = root.style.marginBottom }
}

/** A page that begins inside `block` (its text: `html`) draws it whole, pulled up, whatever the page's height: a table with no breaks, shapes, floating objects or
 * spaces that go by it (buildFlow). A picture in a cell's text is part of its row. */
export const isPulledOnly = (block: HTMLElement, html: string): boolean => !html.includes('--paged-body-height') && block.className === 'paged-block word-document' && block.firstElementChild?.tagName === 'TABLE' && !block.firstElementChild.hasAttribute('data-page-break-before')
  && !block.querySelector(`.page-break, .column-break, .word-shape, .text-box, ${FLOATS}, ${OUT_OF_FLOW}`)

/** A page that begins after the header rows of a table's start draws them on top: at a whole row, or over one the page before cut. */
export function repeatHeader(block: HTMLElement, start: PageStart): void {
  if (start.y0 > 0) repeatHeaderOverCut(block, start); else repeatHeaderRows(block, start)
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
  const rowStart = rowStarts(block)
  const text = textBeforeStart(start.offset)      // (a row whose text is the block's first is named by a place: insideOffset)
  const first = rows.findIndex((row, i) => i >= headers && rowStart.get(row) === text)
  if (first < 0) return
  // hidden, not removed: their text stays in the block, so every offset on this page (and the next page's start found from
  // it) counts the whole block, as page starts and bookmarks do
  for (let i = headers; i < first; i++) rows[i]!.classList.add('paged-row-shown-before')
}

/**
 * In a section of columns the rows of the pages before are taken out of the page, but for those a cell of which reaches the page's row (LibreOffice has none of them on the page: tabfrm.cxx SwTabFrame::Split).
 * Above the top of the page they were places to end a column: where the rows below keep with one another, Chromium broke there, its best place of all, and the page began with rows shown before.
 * settleCutRow puts the page's row at its place.
 */
function holdRowsAbove(block: HTMLElement, { cut }: PageStart): void {
  if (!cut) return
  const rows = ownRows(block), rest = block.querySelector<HTMLElement>(':scope > .paged-cut-rest > *')
  // (up to a row no cell reaches into: without one that begins above them the cells of the rows left would stand a column aside)
  const from = firstJoined(rows, cut.row)
  for (const row of rows.slice(0, from)) row.classList.add('paged-row-shown-before')
  // (nor is a group left with no row: setRowsApart)
  for (const group of new Set(rows.slice(0, from).map(row => row.parentElement!))) if (group.lastElementChild!.classList.contains('paged-row-shown-before')) group.classList.add('paged-row-shown-before')
  if (from === cut.row) (rest ?? block).style.marginTop = `${-cut.into}px`
  // (nor before those left and what they begin: the table, and a group of rows, setRowsApart gives every row its own)
  for (const row of rows.slice(from, cut.row + 1)) for (const part of row.previousElementSibling ? [row] : [row, row.parentElement!]) part.classList.add('paged-row-hangs')
  for (let part: Element | null = rows[0]!.closest('table'); part && part !== block; part = part.parentElement) part.classList.add('paged-row-hangs')
}

/** The text offset where each row with text starts, in the block's text order. */
function rowStarts(block: HTMLElement): Map<HTMLTableRowElement, number> {
  let offset = 0
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT)
  const starts = new Map<HTMLTableRowElement, number>()
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    if (node.parentElement && (node.parentElement.tagName === 'STYLE' || node.parentElement.tagName === 'SCRIPT')) continue   // as the measurer counts
    const row = node.parentElement?.closest('tr')
    if (row && !starts.has(row as HTMLTableRowElement)) starts.set(row as HTMLTableRowElement, offset)
    offset += node.data.length
  }
  return starts
}

/** The row at or above `at` that no cell of a row before reaches into, by the cells that tie the rows between together. */
function firstJoined(rows: readonly HTMLTableRowElement[], at: number): number {
  let from = at
  for (let above = -1; above !== from;) { above = from; from = Math.min(from, ...spanningCells(rows[from]!).map(cell => rows.indexOf(cell.parentElement as HTMLTableRowElement))) }
  return from
}

/** The cells of rows before `row`, in its own row group, whose row span reaches `row` (a vertically merged cell crossing into it). */
export function spanningCells(row: HTMLTableRowElement): HTMLTableCellElement[] {
  // a row span stays inside its own row group (thead / tbody / tfoot; rowspan 0: to the group's end)
  const section = row.parentElement as HTMLTableSectionElement | null
  if (!section || !('rows' in section)) return []
  const rows = [...section.rows]
  const index = rows.indexOf(row)
  const cells: HTMLTableCellElement[] = []
  for (let r = 0; r < index; r++) for (const cell of rows[r]!.cells) if (cell.rowSpan === 0 || r + cell.rowSpan > index) cells.push(cell)
  return cells
}

/** Of a table's rows, by their place (one more for the end): 1 where no cell of a row before reaches into it. (rowspan 0: to the end of its rows) */
export function spanJoints(rows: readonly HTMLTableRowElement[]): Uint8Array {
  const joints = new Uint8Array(rows.length + 1).fill(1)
  let reach = 0
  rows.forEach((row, i) => { if (reach > i) joints[i] = 0; for (const cell of row.cells) reach = Math.max(reach, cell.rowSpan === 0 ? rows.length : i + cell.rowSpan) })
  return joints
}

const ROWS_APART = 'paged-rows-apart'
/**
 * For a browser that tells rows at a wrong place (misplacesRows): a `tbody` from each row that no cell of a row before reaches into. The gap a row leaves at a page's foot by moving whole then stands between the
 * parts of the table, where such a browser counts it. The table lays out the same. Not by CSS (`display: table-row-group` on the rows): of a row with a height Chromium 131 then tells only the pieces that height reaches to.
 */
function setRowsApart(block: HTMLElement): void {
  for (const table of block.querySelectorAll('table')) for (const section of [...table.tBodies]) {
    const rows = [...section.rows], joints = spanJoints(rows)
    let group = section
    for (const [i, row] of rows.entries()) {
      if (i > 0 && joints[i]) { const next = section.cloneNode(false) as HTMLTableSectionElement; next.classList.add(ROWS_APART); group.after(next); group = next }
      if (group !== section) group.append(row)
    }
  }
}

/** What can reach over the top of the row it stands in. */
const REACHES_OVER = '.word-shape, [style*="rotate("], [style*="top:-"], [style*="top: -"]'

/**
 * Whether a row keeps with the next one: LibreOffice tabfrm.cxx SwRowFrame::ShouldRowKeepWithNext, the first paragraph of its first cell (not of w:gridBefore's gap), and no row of a table in a cell. (Header rows are not asked:
 * SwTabFrame::Split counts them apart, nRepeat.)
 */
export const rowKeeps = (row: HTMLTableRowElement): boolean => [...row.cells].find(cell => !cell.classList.contains('grid-gap'))?.firstElementChild?.hasAttribute('data-keep-next') === true

/** Whether all rows of a table keep: then the table does, with what follows it (tabfrm.cxx SwTabFrame::MakeAll, bEmulateTableKeep), and its rows may be cut as if none did (bAllowSplitOfRow). */
function keepsWhole(table: HTMLTableElement): boolean {
  const { rows } = table
  let kept = 0
  for (let i = rows.length - 1; i >= 0; i--) if (!rows[i]!.hasAttribute('data-header-row')) { if (!rowKeeps(rows[i]!)) return false; kept++ }
  return kept > 0
}

/** Which of the table's rows, all of them in `rows`, is the last that does not keep with the next; -1: they all do. */
export function lastFreeRow(rows: readonly HTMLTableRowElement[]): number {
  let at = rows.length - 1
  while (at >= 0 && !rows[at]!.hasAttribute('data-header-row') && rowKeeps(rows[at]!)) at--
  return at >= 0 && rows[at]!.hasAttribute('data-header-row') ? -1 : at
}

/** A page as movedRow asks for it. `holds`: whether a piece of the row stands on it. `isAfterText`: text before the table does. `isCut`: whether the row, on this page and the next, has a line on this one. */
export interface PageOfRows {
  /** The leading header rows in `rows`; `hasHeader`: they, or their repetition, stand on the page. */
  headers: number
  hasHeader: boolean
  isAfterText: boolean
  /** Text that does not keep with the table stands before it on the page: the two can go to the next page together (flowfrm.cxx SwFlowFrame::IsKeepFwdMoveAllowed). */
  mayMove: boolean
  /** How many rows the whole table has. */
  count: number
  /** Whether the page has only rows that keep: the last row of the whole table that does not (lastFreeRow) stands before its first one. `row`: one of the page's. */
  isPastFree: (row: number) => boolean
  isJoint: (at: number) => boolean
  holds: (at: number) => boolean
  isCut: (at: number) => boolean
}

/** The most rows a table can have to keep as one (tabfrm.cxx SwTabFrame::MakeAll bLargeTable: "arbitrary value, virtually guaranteed to be larger than one page"). */
const MOST_KEPT_ROWS = 64

/**
 * Which row the next page begins with, where the first of a table's rows that does not end on this page is `at`; -1: that row, cut. LibreOffice tabfrm.cxx SwTabFrame::Split: a row that may not be
 * split or that keeps with the next moves whole (bSplitRowAllowed), so does one with no line on the page; then back over the rows that keep, but not to the page's first row ("loop prevention"):
 * there the table moves where text stands before it, or else the page is filled. The page's first row is cut, or, where it may not be split, goes on without the header rows (bOmitHeadline). Rows that
 * all keep are cut as if none did where the table begins its page (bAllowSplitOfRow), a small table also under a title that keeps with it (bEmulateTableKeepSplitAllowed). `at` past the last
 * row: the text after the table does not fit, and a last row that keeps goes with it (bLastRowHasToMoveToFollow). The browser decides none of it: it
 * would break after a row above the page's top, page after page the same, and Chromium 131 tells the place of a row it moved whole as if it had not.
 */
export function movedRow(rows: readonly HTMLTableRowElement[], at: number, page: PageOfRows): number {
  const isHeader = (row: HTMLTableRowElement) => row.hasAttribute('data-header-row')
  const isFirst = (i: number) => i <= page.headers || isHeader(rows[i - 1]!) || !page.holds(i - 1)
  // (asked only of a row that keeps)
  const isFree = () => page.isPastFree(Math.min(at, rows.length - 1)) && (!page.isAfterText || (page.count <= MOST_KEPT_ROWS && !page.mayMove))
  if (at < rows.length) {
    const isCut = page.holds(at), isWhole = rows[at]!.hasAttribute('data-cant-split')
    // (header rows that may not be split and do not fit under the text before them: the table moves with them)
    if (isHeader(rows[at]!) && isCut && page.isAfterText && isWhole) return 0
    if (isHeader(rows[at]!) || !page.isJoint(at)) return isCut && (isHeader(rows[at]!) || !isWhole || isFirst(at)) ? -1 : at
    if (isCut && !isWhole && page.isCut(at) && (!rowKeeps(rows[at]!) || isFree() || (isFirst(at) && !page.isAfterText))) return -1
    if (isFirst(at)) return isCut && !page.hasHeader && !page.isAfterText ? -1 : at
  }
  let from = at
  if (from > 0 && rowKeeps(rows[from - 1]!) && !isFree()) while (!isFirst(from) && rowKeeps(rows[from - 1]!) && page.isJoint(from - 1)) from--
  return from < at && isFirst(from) && !(from === page.headers && page.isAfterText) ? at : from
}

/**
 * A drawn page whose next one begins with a whole row of which the browser has a piece here (PageStart.handsOnRow, told where the page was ended): neither that row nor what comes after it is drawn. A row
 * the page only cuts is not told so and stays, whatever the next page goes on with. Only that row is looked at, not the table's.
 */
export function hideRowsHandedOn(body: HTMLElement, next: PageStart | null): void {
  for (const one of [...body.querySelectorAll('.paged-row-handed-on')]) {
    one.classList.remove('paged-row-handed-on')
    if (one.className === '') one.removeAttribute('class')
  }
  if (next?.handsOnRow === undefined) return
  const block = body.querySelector<HTMLElement>(`.paged-block[data-block="${next.block}"]`)
  if (block) ownTable(block)?.rows[next.handsOnRow]?.classList.add('paged-row-handed-on')
}

/** The block's own table: neither the copy of its header rows over it, nor a table in a cell of that copy. */
const ownTable = (block: HTMLElement) => block.querySelector<HTMLTableElement>('table:not(.paged-repeated-header, .paged-repeated-header *)')

/** The rows of a block's table, not those of a table in a cell. */
export function ownRows(block: HTMLElement): HTMLTableRowElement[] {
  const table = ownTable(block)
  return table ? [...table.querySelectorAll('tr')].filter(row => row.closest('table') === table) : []
}

/**
 * A drawn page that begins with a whole row of a table: nothing of the row is cut at the text's top, as nothing of a page's first paragraph is (.paged-page-body-open): a drawing turned
 * in it reaches into the margin. LibreOffice: the rows from there on are a table frame of their own on that page (tabfrm.cxx SwTabFrame::Split), and a drawing is cut at
 * the page's edge (vdraw.cxx SwViewShellImp::PaintLayer). The rows above, shown on the page before, stand in this flow over the text's top: those that reach the paper are moved off it. `paperTop`: the paper's edge on the screen.
 * Only for a row that holds what can reach over its top: a drawing (its lines run past its box), or an object turned or lifted.
 * A page that begins inside a row or a cell running on is cut there, and one whose table has a frame or a ground of its own.
 */
export function openAboveRow(body: HTMLElement, block: HTMLElement, paperTop: number, perPixel: number): void {
  const table = block.firstElementChild
  if (table?.tagName !== 'TABLE') return
  for (const marked of [...table.querySelectorAll('.paged-row-above')]) marked.classList.remove('paged-row-above', 'paged-row-above-last')
  const rows = (table as HTMLTableElement).rows, top = body.getBoundingClientRect().top, rectOf = (i: number) => rows[i]!.getBoundingClientRect()
  // (only what the pages before showed stands above the text's top)
  let first = 0
  for (let end = rows.length; first < end;) { const middle = (first + end) >> 1; if (rectOf(middle).bottom <= top + 0.5 * perPixel) first = middle + 1; else end = middle }
  if (first === 0 || first === rows.length || rectOf(first).top < top - perPixel || spanningCells(rows[first]!).length > 0) return
  if (!rows[first]!.querySelector(REACHES_OVER)) return                    // (the marks lay the whole table out once more)
  const style = table.ownerDocument.defaultView!.getComputedStyle(table)
  if ([style.borderLeftStyle, style.borderTopStyle, style.borderRightStyle].some(one => one !== 'none')) return
  if (style.backgroundImage !== 'none' || !/^(transparent|rgba\(.*, 0\))$/.test(style.backgroundColor)) return
  const above: HTMLTableRowElement[] = []
  for (let i = first - 1; i >= 0 && rectOf(i).bottom > paperTop - perPixel; i--) above.push(rows[i]!)
  for (const row of above) row.classList.add('paged-row-above')
  above[0]?.classList.add('paged-row-above-last')
  body.classList.add('paged-page-body-open')
}

/**
 * A page that starts inside a table row cut by the page before (or inside a merged cell running on): the table's header
 * rows are drawn on top, as LibreOffice repeats them over a follow flow row (SwTabFrame::Split, tabfrm.cxx:1470), and the
 * block goes on below them from y0 - its part above y0, shown on the page before, is clipped away.
 */
function repeatHeaderOverCut(block: HTMLElement, { y0, offset, cut }: PageStart): void {
  const table = block.querySelector('table')
  const rows = table ? [...table.rows].filter(r => r.closest('table') === table) : []
  let headers = 0
  while (headers < rows.length && rows[headers]!.hasAttribute('data-header-row')) headers++
  if (!table || headers === 0) { block.style.marginTop = `${-y0}px`; return }
  const header = repeatedHeader(table, rows.slice(0, headers)), text = textBeforeStart(offset)
  // (not a row that begins at the page's top, where only a cell over it goes on: one that may not be split and does not fit under the header rows gets a page without them, tabfrm.cxx bFollowOmitsHeadline)
  const whole = cut && cut.into < 0.5 ? rows[cut.row] : undefined
  for (const row of rowStarts(block)) if (row[1] <= text && row[0] !== whole) row[0].classList.add('paged-row-goes-on')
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

const STAYS = 'paged-row-stays', RAISED = 'paged-cell-raised', RAISED_BY = '--paged-raised', HELD_ROW = 'data-paged-own-height'
/** px a cell is raised by for nothing of it to take room. */
const NOTHING_LEFT = 1e5
/** Takes back what raiseCells did in `root`. */
export function lowerCells(root: ParentNode): void {
  for (const row of root.querySelectorAll('.paged-row-cut')) row.classList.remove('paged-row-cut')
  for (const row of root.querySelectorAll(`.${STAYS}`)) { row.classList.remove(STAYS); if (row.className === '') row.removeAttribute('class') }
  release(root.querySelectorAll(`.${GOES_ON_INSIDE}`))
  for (const cell of root.querySelectorAll<HTMLElement>(`.${RAISED}`)) {
    cell.classList.remove(RAISED)
    cell.style.removeProperty(RAISED_BY)
    for (const name of ['class', 'style']) if (cell.getAttribute(name) === '') cell.removeAttribute(name)
  }
  for (const row of root.querySelectorAll<HTMLElement>(`tr[${HELD_ROW}]`)) {
    row.style.height = row.getAttribute(HELD_ROW)!
    row.removeAttribute(HELD_ROW)
    if (row.getAttribute('style') === '') row.removeAttribute('style')
  }
}

/** Each cell of `cut` goes on from its own place; `rows`: the table's, those taken out too. */
export function raiseCells(block: HTMLElement, cut: CutCells | undefined, rows?: readonly HTMLTableRowElement[]): void {
  lowerCells(block)
  if (!cut) return
  const own = rows ?? ownRows(block)
  for (const [up, at, shown] of cut.cells) {
    const cell = own[cut.row - up]?.cells[at]
    if (!cell) continue
    cell.classList.add(RAISED)
    // (of a cell from a row above: until that row's place is known, settleCutRow)
    cell.style.setProperty(RAISED_BY, `${up === 0 ? shown - cut.into : shown}px`)
  }
}

/**
 * The row of `cut` stands at the page's top as it should, and each cell over it goes on there, though the rows above, no longer stretched by such a cell, are lower now. `top`: of the page's text, on the screen;
 * `rows`: the table's, those taken out too.
 */
export function settleCutRow(block: HTMLElement, cut: CutCells, top: number, perPixel: number, rows: readonly HTMLTableRowElement[] = ownRows(block)): void {
  const row = rows[cut.row], holdAgain = goOnInside(block, row, top)
  // What a cell over the row needs from there on is for that row and those below, as in LibreOffice: its last row is as high as what is left of the cell less the rows between (lcl_CalcMinRowHeight, -1 == nRowSpan).
  // The browser shares it out among all rows of the cell, those above the page too, and more to them the more it is pushed down: so each row has the height it has with nothing of these cells in it, and the last one
  // the rest besides.
  const over = cut.cells.flatMap(([up, at, shown]) => {
    const cell = up > 0 ? rows[cut.row - up]?.cells[at] : undefined, first = cut.row - up
    if (!cell) return []
    let last = first
    while (last + 1 < rows.length && rows[last + 1]!.parentElement === rows[first]!.parentElement && (cell.rowSpan === 0 || last + 1 < first + cell.rowSpan)) last++
    return [{ cell, shown, first, last }]
  }).sort((a, b) => a.last - b.last)
  if (over.length > 0) {
    // (from a row no cell reaches into: one that ends among them shares its height with those above them too)
    const from = firstJoined(rows, Math.min(...over.map(one => one.first))), end = Math.max(...over.map(one => one.last)) + 1, own = rows.slice(from, end)
    // (in the browser's own steps of 1/64 px: one a hair under a step, by the scale's last digit, it cuts down to the step below, and a page filled again lost one each time)
    const heightOf = (one: Element) => Math.round([...one.getClientRects()].reduce((sum, piece) => sum + piece.height, 0) / perPixel * 64) / 64
    const hold = (one: HTMLElement, height: number) => { if (!one.hasAttribute(HELD_ROW)) one.setAttribute(HELD_ROW, one.style.height); one.style.height = `${height}px` }
    const sumOf = (heights: readonly number[], first: number, past: number) => heights.slice(first - from, past - from).reduce((sum, height) => sum + height, 0)
    for (const { cell } of over) cell.style.setProperty(RAISED_BY, `${NOTHING_LEFT}px`)
    const heights = own.map(heightOf)
    // (also the page's own and those under it: with the last one higher, a row that shares another cell's height with it would give its part back, and the browser made up for it in rows above the page)
    own.forEach((one, i) => { if (from + i < end - 1) hold(one, heights[i]!) })
    // (stretched by such a cell on the page before, it may have shown more than all of its own)
    if (row && heights[cut.row - from]! < cut.into) hold(row, heights[cut.row - from] = cut.into)
    for (const { cell, shown, first, last } of over) {
      cell.style.setProperty(RAISED_BY, `${shown - sumOf(heights, first, cut.row) - cut.into}px`)
      const more = sumOf(own.map(heightOf), first, last + 1) - sumOf(heights, first, last + 1)
      if (more > 0.01) hold(own[last - from]!, heights[last - from]! += more)
    }
  }
  // (the row was begun on the page before: one kept whole and higher than the page went on to the next once more)
  row?.classList.add('paged-row-cut')
  // where the row stands, or would without a page's end above it: before it is in its place a row kept whole may have gone on to the next page, under the rows above it all the same
  // (not told by a row without height: Chromium 131 has that at the table's outer edge, beside its border, and at the top of the page, wherever its neighbours are)
  const piecesOf = (one: Element) => [...one.getClientRects()].filter(piece => piece.height > 0)
  const standing = rows.find(one => piecesOf(one).length > 0), left = standing ? piecesOf(standing)[0]!.left : 0
  const placeOfRow = (): number | undefined => {
    let below = 0
    for (let i = cut.row; i >= 0; i--) {
      const pieces = piecesOf(rows[i]!), here = pieces.filter(piece => Math.abs(piece.left - left) < 1)
      if (here.length > 0) return i === cut.row ? here[0]!.top : here.at(-1)!.bottom + pieces.reduce((sum, piece) => here.includes(piece) ? sum : sum + piece.height, below)
      if (i < cut.row) for (const piece of pieces) below += piece.height
    }
    return undefined
  }
  const rest = block.querySelector<HTMLElement>(':scope > .paged-cut-rest'), pulled = (rest?.firstElementChild as HTMLElement | null) ?? block
  const topOf = (element: Element) => element.getClientRects()[0]?.top
  const at = row && placeOfRow(), from = rest ? topOf(rest) : top
  if (at !== undefined && from !== undefined) {
    // (the table's rest may begin in another column than its first row is told in, pulled up out of it: Chromium 131 has what is above the rest's top at the foot of the column before)
    const flowTop = flowTopIn(block)
    const off = (rest ? flowTop({ left, top: at }) - flowTop(rest.getClientRects()[0]!) : at - from) / perPixel + cut.into
    if (Math.abs(off) > 0.01) pulled.style.marginTop = `${parseFloat(pulled.style.marginTop || '0') - off}px`
  }
  holdAgain()
  // Where little of the row fits, the browser ended the page before a row above it, over the page's top, and the next page began with that one again. (In columns those rows are not there: holdRowsAbove)
  const first = row && !block.closest('.paged-columns') ? (rest ?? block).getClientRects()[0] : undefined, begins = first && piecesOf(row!)[0]
  if (first && begins && (begins.left >= first.right || begins.right <= first.left)) for (let i = cut.row - 1; i >= 0 && rows[i]!.isConnected; i--) rows[i]!.classList.add(STAYS)
}

const GOES_ON_INSIDE = 'paged-goes-on-inside', ENDED_ABOVE = 'paged-ended-above'
function release(held: Iterable<Element>): void {
  for (const one of held) { one.classList.remove(GOES_ON_INSIDE, ENDED_ABOVE); if (one.className === '') one.removeAttribute('class') }
}
/**
 * What the page before cut though its lines keep together (higher than the room it had) goes on where that page ended: held whole, a column's end would send it on from its first line, and the table's rest with it. So
 * nothing in the cells the page goes on with, those of `row` and those over it, is held while the row is put at its place; what begins on this page is again, by the function returned. What ended above the page keeps
 * with nothing on it (its last line, shown already, went on to the next column with the paragraph after it).
 */
function goOnInside(block: HTMLElement, row: HTMLTableRowElement | undefined, top: number): () => void {
  const held = row ? [...row.cells, ...spanningCells(row)].flatMap(cell => [...cell.querySelectorAll<HTMLElement>('[data-keep-next]')]) : []
  for (const one of held) one.classList.add(GOES_ON_INSIDE)
  return () => {
    const flowTop = flowTopIn(block), rest = block.querySelector(':scope > .paged-cut-rest')?.getClientRects()[0], from = rest ? flowTop(rest) : top
    // (one with nothing after it in its cell says that its row keeps with the next one, rowKeeps: that stands)
    const ended = held.filter(one => { if (!one.nextElementSibling) return false; const last = [...one.getClientRects()].at(-1); return !!last && flowTop({ left: last.left, top: last.bottom }) <= from + 0.5 })
    release(held.filter(one => { const first = one.getClientRects()[0]; return !first || flowTop(first) >= from - 0.5 }))
    for (const one of ended) if (one.classList.contains(GOES_ON_INSIDE)) one.classList.add(ENDED_ABOVE)
  }
}

/** Down the columns `block` stands in, one after the other, how far below the first one's top a place is (on the screen; out of columns its top as it is). */
function flowTopIn(block: HTMLElement): (place: { left: number; top: number }) => number {
  const wrapper = block.closest<HTMLElement>('.paged-columns'), page = wrapper?.getClientRects()[0], count = Number(wrapper?.style.columnCount)
  if (!page || !(count > 1)) return ({ top }) => top
  const isRtl = getComputedStyle(wrapper!).direction === 'rtl'
  // (the middle of a column's share of the width, its gap with it, is in it whatever border a row stands beside)
  return ({ left, top }) => { const across = Math.floor((left - page.left) / page.width * count + 0.1); return top + (isRtl ? count - 1 - across : across) * page.height }
}

/** What holds the columns of a table, and its own style meanwhile (pagedTableRows.ts holdColumns). */
export const HELD_COLUMNS = 'paged-held-columns', HELD_STYLE = 'data-paged-held-style'

export function releaseColumns(table: Element): void {
  for (const group of table.querySelectorAll(`:scope > .${HELD_COLUMNS}`)) group.remove()
  const style = table.getAttribute(HELD_STYLE)
  if (style) table.setAttribute('style', style); else table.removeAttribute('style')
  table.removeAttribute(HELD_STYLE)
}

/** A copy of `table` with only its header rows, `rows`. `parentOf`: where a row belongs, also one left out of the table now. */
export function repeatedHeader(table: HTMLTableElement, rows: readonly HTMLTableRowElement[], parentOf = (row: HTMLTableRowElement): Node | null => row.parentNode): HTMLTableElement {
  const header = table.cloneNode(false) as HTMLTableElement
  for (const part of table.children) {
    const isRows = 'rows' in part
    if (isRows && !rows.some(row => parentOf(row) === part)) continue
    const copy = header.appendChild(part.cloneNode(!isRows))
    if (isRows) for (const row of rows) if (parentOf(row) === part) copy.appendChild(row.cloneNode(true))
  }
  header.classList.add('paged-repeated-header')
  // a copy: ids and anchor names stay with the original rows (bookmarks, links, lookups by id)
  for (const element of [header, ...header.querySelectorAll('[id], [name]')]) { element.removeAttribute('id'); element.removeAttribute('name') }
  return header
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
  for (const apart of copy.querySelectorAll(`.${ROWS_APART}`)) { apart.previousElementSibling!.append(...apart.children); apart.remove() }
  for (const kept of copy.querySelectorAll<HTMLTemplateElement>('template.paged-object-kept')) kept.replaceWith(kept.content.cloneNode(true))
  removeFloatDrawing(copy)
  // a table cut by the page before: its content is two boxes down (repeatHeaderOverCut)
  const cutRest = copy.querySelector(':scope > .paged-cut-rest')
  if (cutRest?.firstElementChild) cutRest.replaceWith(...cutRest.firstElementChild.childNodes)
  for (const table of copy.querySelectorAll(`[${HELD_STYLE}]`)) releaseColumns(table)
  lowerCells(copy)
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
const PAGE_CLASSES = ['paged-goes-on-inside', 'paged-ended-above', 'paged-row-handed-on', 'paged-break-done', 'paged-break-inside', 'paged-break-joined', 'paged-break-after', 'paged-empty-line', 'paged-row-shown-before', 'paged-row-cut', 'paged-row-hangs', 'paged-row-goes-on', 'paged-row-above', 'paged-row-above-last', 'paged-cut-hidden', 'paged-goes-on']

/** An element with nothing in it (no text, no children), or an empty text node: shows nothing in the line. */
function isEmptyInline(node: Node): boolean {
  if (node.nodeType === Node.TEXT_NODE) return (node as Text).data === ''
  return node.nodeType === Node.ELEMENT_NODE && node.childNodes.length === 0 && /^(SPAN|FDV-PLACE)$/.test((node as Element).tagName)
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
export function markBreaksDone(block: HTMLElement, offset: number): void {
  if (!block.querySelector('.page-break, .column-break')) return
  const isPlace = !isTextOffset(offset), before = textBeforeStart(offset)
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let seen = 0, hasLeaf = false                                              // a picture or a line break since the last character
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType === Node.TEXT_NODE) {
      const parent = node.parentElement
      if (parent && (parent.tagName === 'STYLE' || parent.tagName === 'SCRIPT' || parent.closest('.paged-repeated-header'))) continue
      const text = (node as Text).data, { length } = text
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
 * A page that begins at `offset` inside a paragraph with a floating object before that place begins the paragraph again there: what the pages before showed of it is hidden, the
 * objects with it. Pulled up by y0 alone, an object of the page before reached into this page and the text went around it, not as measured. LibreOffice goes on with a frame of
 * its own from that letter (frmform.cxx SwTextFrame::SplitFrame), an object belongs to the frame that holds its anchor (anchoredobject.cxx FindAnchorCharFrame), and a line goes
 * around the objects of its own page only (txtfly.cxx SwTextFly::InitAnchoredObjList). Returns whether it did; the breaks before the place are marked (markBreaksDone).
 * The measurer finds y0 in the block begun again the same way (pagedMeasurer goOnTop).
 */
export function goOnFrom(block: HTMLElement, offset: number, isAnew = false): boolean {
  if ((!isAnew && !block.querySelector(FLOATS)) || block.querySelector('.text-box-splits')) return false      // (an .odt frame that may split goes on itself)
  const cut = placeOfCut(block, offset)
  if (!cut || cut.node.parentElement!.closest('td, th')) return false
  const isBefore = (float: Element) => float === cut.node || (float.compareDocumentPosition(cut.node) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
  if (!isAnew && ![...block.querySelectorAll(FLOATS)].some(isBefore)) return false
  if (cut.node instanceof Text && cut.at < cut.node.data.length) cut.node.splitText(cut.at)
  const parent = cut.node.parentElement
  for (let around = parent; around && around !== block; around = around.parentElement) around.classList.add('paged-goes-on')
  hideNodesBefore(block, cut.node, true)
  // (a run with nothing left of it: its empty box would make the line it stands in as high as its letters were)
  const isEmpty = (run: Element) => [...run.childNodes].every(one => one instanceof Element ? one.classList.contains('paged-cut-hidden') : (one.textContent ?? '') === '')
  for (let run = parent; run && run !== block && run.matches('span, a, sup, sub') && isEmpty(run); run = run.parentElement) run.classList.add('paged-cut-hidden')
  return true
}

/**
 * The last thing of the page before in a block whose next page begins at `offset`: the last letter with the blanks and points that belong to it (`at`: its end in the text node), or a break
 * after it, or an object whose own text is before the offset. Null: nothing of the block. A line break, a picture and the blanks after either are the new page's. A page that begins with
 * an object's own text begins with every object since that last letter or break: they went there together.
 */
function placeOfCut(block: HTMLElement, offset: number): { node: ChildNode; at: number } | null {
  const before = textBeforeStart(offset), walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  let seen = 0
  let cut: { node: ChildNode; at: number } | null = null, line: { node: ChildNode; at: number } | null = null, takesBlanks = false, hasLeaf = false      // `line`: without the objects after it
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node instanceof Element) {
      if (node.matches('.paged-break-done')) {
        if (hasLeaf && !isTextOffset(offset)) break                         // (still to come, as markBreaksDone has it)
        cut = line = { node, at: 0 }; takesBlanks = false
      } else if (node.matches('br, img, svg, canvas, object, table') && !node.closest(OUT_OF_FLOW)) { takesBlanks = false; if (seen >= before) hasLeaf = true }
      continue
    }
    const text = node as Text, { data } = text, parent = text.parentElement!
    if (parent.matches('style, script') || parent.closest('.paged-repeated-header')) continue
    const own = Math.min(data.length, before - seen)                       // of the text before the start
    seen += data.length
    const outside = parent.closest<HTMLElement>(OUT_OF_FLOW)
    if (outside && block.contains(outside)) { if (own > 0 && SHOWN.test(data.slice(0, own))) cut = { node: outside, at: 0 }; if (own <= 0 && SHOWN.test(data)) return line; continue }
    let at = Math.max(0, own)
    while (at > 0 && !SHOWN.test(data[at - 1]!)) at--
    if (at > 0) takesBlanks = true
    if (!takesBlanks) { if (own < data.length && SHOWN.test(data.slice(Math.max(0, own)))) break; continue }
    const from = at
    while (at < data.length && TRAILING.test(data[at]!)) at++
    if (at > 0 && (at > from || from > 0)) cut = line = { node: text, at }
    if (at < data.length) { if (own < data.length) break; takesBlanks = false }
  }
  return cut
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
    if (parent.matches(PLACE_MARKS)) mark.setAttribute(OF_PLACE_ATTRIBUTE, '')
    // a note's mark or a field is counted by its place in the paragraph: it stays one, whole before the break
    if (mark.nextSibling && !parent.matches('.note-reference, .note-mark, [data-note-kind], [data-field]')) {
      const rest = root.ownerDocument.createElement(parent.matches('fdv-place') ? 'span' : parent.tagName)
      for (const name of ['class', 'style', 'lang', 'dir', 'href', 'title', 'data-app-link']) if (parent.hasAttribute(name)) rest.setAttribute(name, parent.getAttribute(name)!)
      if (parent.matches('a')) rest.setAttribute(LINK_GOES_ON_ATTRIBUTE, '')
      if (mark.hasAttribute(OF_PLACE_ATTRIBUTE)) rest.setAttribute(OF_PLACE_ATTRIBUTE, '')
      while (mark.nextSibling) rest.append(mark.nextSibling)
      // still one run: its border and the space of it stand at its two ends, not at the cut, as where an element breaks inside
      if (/border|padding|margin/.test(parent.getAttribute('style') ?? '')) {
        parent.setAttribute('style', `${parent.getAttribute('style')};border-inline-end:0;padding-inline-end:0;margin-inline-end:0`)
        rest.setAttribute('style', `${rest.getAttribute('style')};border-inline-start:0;padding-inline-start:0;margin-inline-start:0`)
      }
      parent.after(rest)
    }
    parent.after(mark)
    if (!parent.hasChildNodes() && !parent.id && !parent.matches(PLACE_MARKS)) parent.remove()
  }
}
/** The breaks that break: not one joined to another (it stays in the page, one character of the paragraph's text to the editor). */
export const BREAKING = '.page-break:not(.paged-break-joined), .column-break:not(.paged-break-joined)'
/** The inline elements the renderers write around text (.docx, .doc, .rtf, .odt: grepped; a <ruby> is never cut). */
const INLINE_ELEMENTS = 'span, a, sup, fdv-place'
/** Spans that are boxes of their own: a break in one breaks at its place. */
const LINE_BOXES = '.justified-lines, .after-justified-lines, .text-box'
/** On a break taken out of a link, and on the link's part after it: a reader of the page counts them as the one link they are. */
export const IN_LINK_ATTRIBUTE = 'data-paged-in-link', LINK_GOES_ON_ATTRIBUTE = 'data-paged-link-goes-on'
/** What the library marks in an edited paragraph: a place of the text without letters of it (DocxBlockHtmlRenderer.MarkPlace), whatever it draws. */
const PLACE_MARKS = 'fdv-place, [data-place]'
/** On a break taken out of one of those, and on its part after the break: neither is a place or a character of its own. */
export const OF_PLACE_ATTRIBUTE = 'data-paged-of-place'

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
    else if (isOfTextThrough(node)) continue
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
  for (const passed of container.querySelectorAll('.paged-column-passed')) passed.remove()             // (run again after lines before them moved)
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
function endsWithBreak(root: Element | null): boolean {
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
  const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  const marks: { at: Element; isAfter: boolean }[] = []
  /** The break the part begins after; null: the paragraph's first part. */
  let opening: Element | null = null
  let hasText = false                                                       // a letter of the part was met
  let isMarked = false
  let hasContent = !/[^\s\u200B]/u.test(root.textContent ?? '') && !root.querySelector('img, svg, canvas, object, table')
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (isOfTextThrough(node)) continue
    if (node.nodeType === Node.TEXT_NODE) {
      if (LETTER.test((node as Text).data)) hasText = true
      else if ((node as Text).data !== '') hasContent = true                 // a tab or a space alone: a line of the page too
      continue
    }
    const element = node as Element
    const isBreak = element.matches(BREAKING) && !element.closest('td, th, .text-box')
    if (!isBreak) {
      if (!element.matches('img, svg, canvas, object, table, br')) continue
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

/** Of an object the text runs through: it stands in no line, so a break beside it opens or ends its paragraph all the same. */
const isOfTextThrough = (node: Node) => (node instanceof Element ? node : node.parentElement!).closest('[style*="--text-through:"]') !== null

/**
 * The line of a paragraph mark after a break: a zero-width character in the paragraph's last run's style (its font and own
 * line-height - a paragraph without a strut gives a bare line no height).
 */
function markLine(root: Element): HTMLElement {
  const line = document.createElement('span')
  const runs = [...root.querySelectorAll('span[style]')].filter(run => !run.matches('.page-break, .column-break') && run.textContent?.trim())
  const last = runs[runs.length - 1]
  if (last) line.setAttribute('style', last.getAttribute('style')!)
  line.className = 'paged-mark-line'
  line.textContent = '\u200B'
  return line
}
