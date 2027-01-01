import { joinedSpans, mergeDirtyRanges, nextIdleRange, isOrderedPairs, pairsOf, renumberedRanges, takeDirty, type BlocksEdit, type BlockSpan, type DirtyRange } from './pagedDirtyRanges'
import type { PagedBorderSide, PagedDocumentSource, PagedEditReach, PagedSection } from './pagedDocumentSource'
import { PagedBlockCache, isSupersededFetchError } from './pagedBlockCache'
import { NOTE_SPACE_LIMIT, PagedMeasurer } from './pagedMeasurer'
import { textNodes } from './pagedText'
import { alignColumns } from './pagedTableRows'
import { FOOTNOTE_SEPARATOR_HEIGHT, PagedLayout, type PagedLayoutSnapshot, type PagedChange, type PagedPageNote, type PagedRun } from './pagedLayout'
import { sectionIndexAt, type PageGeometry } from './pagedGeometry'
import { formatPageNumber } from './pagedNumbers'
import { areasAcross, areasDown, placeAcross, placeStoryObjects, read, type PageKind } from './pagedHeaders'
import { PARAGRAPH_SELECTOR } from './tabs'
import { shareLinesWithin } from './pagedRowLines'
import { blockStart, buildFlow, endPagesInColumns, compareStarts, hideRowsHandedOn, isTextOffset, misplacesRows, objectKept, openAboveRow, pagedFlowCss, type DrawnBlock, type PageStart } from './pagedFlow'
import { settleCutRow, splitRowGoingOn } from './pagedCutRow'
import { isLongTable, layOutLongTables, type TableShape } from './pagedOwnRows'
import { drawCutLines, holdCutRow } from './pagedCutLines'
import { fitPage, hasFloatDrawing, holdsFloats, sendHangingLinesOn, sideOfStart, OUT_OF_FLOW, type LineBreak } from './pagedFloats'
import type { PagedPageList } from './pagedPageList'
import { LOOSE_WORD_GAP, widestWordGap } from './pagedWordGaps'
import { PagedStrip, PagedStripBuilder, STRIP_NONE } from './pagedStrip'
import { PagedRows, type PagedRowsChange } from './pagedRows'

/** The tooltip of a page field whose number may change. */
const ESTIMATED = 'estimated: the pages before are not measured'

/** Elements of a page beside its text and what they were made of: the same again, they stay. */
interface PagePart { of: string; html: readonly (string | undefined)[]; elements: HTMLElement[] }
const samePart = (before: PagePart | null, of: string, html: PagePart['html']): PagePart | null =>
  before?.of === of && before.html.length === html.length && html.every((one, i) => one === before.html[i]) ? before : null

/** Whether a picture is what comes next to `marker` in its block, `way` 1 after it, -1 before it (false: a letter does, or nothing). */
function isPictureNext(marker: Element, way: 1 | -1): boolean {
  const root = marker.closest('p, h1, h2, h3, h4, h5, h6, td, th') ?? marker.parentElement!, walker = marker.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  walker.currentNode = marker
  for (let node = way === 1 ? walker.nextNode() : walker.previousNode(); node; node = way === 1 ? walker.nextNode() : walker.previousNode()) {
    if (node.nodeType === Node.TEXT_NODE ? (node as Text).data !== '' && !marker.contains(node) : (node as Element).matches('img, svg, canvas, object')) return node.nodeType !== Node.TEXT_NODE
  }
  return false
}

/** A position saved before a place without text was a fraction (placeOffset; it was 500 million and up): its block is all it still says. */
const knownAnchor = (anchor: ReadingAnchor): ReadingAnchor => anchor.offset < 500_000_000 ? anchor : { block: anchor.block, offset: 0, delta: 0 }

/** How the zoom follows the window: the page's width, the whole page, the text column (the margins fall outside), 100 %, or the page's width up to 100 %. */
export type PagedFit = 'width' | 'page' | 'text' | 'actual' | 'auto'

/**
 * How the pages are laid out: one column, as many pages per row as fit, one column that snaps to the page tops, or one
 * row scrolled sideways, its first page at the right (`horizontal-rtl`) or at the left (`horizontal-ltr`).
 */
export type PagedScrollMode = 'vertical' | 'wrapped' | 'page' | 'horizontal-rtl' | 'horizontal-ltr'
/**
 * One page at a time, or two side by side: `pair-first` starts with a pair (pages 1-2, 3-4, ...); `single-first` starts with
 * a single page, as a book opens (page 1 alone, then 2-3, 4-5, ...).
 */
export type PagedSpreadMode = 'none' | 'pair-first' | 'single-first'

/**
 * The scroller the host shows the pages in. The view never scrolls by itself: it hands the host ROWS (a page, a pair of
 * pages, a row of pages - one leaf of the arrangement each, with its exact size: PagedView.rowCount / rowSizes()) and draws a
 * row into the element the host's scroller shows it in (PagedView.attachRow / detachRow); the host's scroller windows the
 * rows and tells the view where it is. Positions here are rows and CSS px into them; the view turns them into reading
 * positions.
 */
export interface PagedViewport {
  /** The first row showing at the viewport's start and how far (CSS px) the viewport's start lies past the row's start; null: nothing shown yet. */
  firstVisible(): { row: number; offset: number } | null
  /** The viewport's client size (CSS px). */
  size(): { width: number; height: number }
  /** Shows `row` at the viewport's start, `offset` px into it (a jump). Resolves true when shown; false when superseded. */
  showRow(row: number, offset: number): Promise<boolean>
  /** The row is one of those the scroller shows now or keeps drawn just beside the view; not one mounted away from it (the caret's, a selection's). */
  isRowShown(row: number): boolean
  /** Scrolls across the rows (a vertical arrangement's horizontal scroll: the column centred, the text column of a 'text' fit). */
  scrollAcross(left: number): void
  /**
   * The rows changed: `change` is the one contiguous run of rows that became others (none: only sizes
   * or drawings changed), and the sizes that changed (`change.sizes`, the only word of them). The host lists the new rows, keeping the others with their elements (only their numbers move), and draws the
   * rows it shows again (attachRow): a row's pages may have changed with its identity kept (a wrapped row gaining a page).
   * Resolves once it has them in place, in the same turn (before a frame is drawn).
   */
  rowsChanged(change: PagedRowsChange): void | Promise<void>
  /**
   * The text is edited from another view of the document and the focus is not in this one: the reader's text stays where it is
   * through those edits. None (or false): an edit moves what is after it, the caret shown is the host's.
   */
  holdsText?(): boolean
  /** The rows are a new list of these sizes (the arrangement changed: see arrangement()): the host shows them from `start`. */
  rowsReplaced(start: { row: number; offset: number }, sizes: number[]): void
}

export interface PagedViewOptions {
  /** Checks: every page start's y0 found without the probe is checked against the probe (state().y0Checks). Off in the app. */
  verifyY0?: boolean
  /** Checks: every flow laid out with kept heights is laid out whole after it and compared (state().keptChecks). Off in the app. */
  verifyKept?: boolean
  /** Checks: the background layout goes on this long after input or an edit (ms; default 1500). Unset in the app. */
  quietMs?: number
  /** Checks: the pages a layout pass aims at (default 6); page starts must be the same whatever it is. Unset in the app. */
  pagesPerPass?: number
  /** Initial zoom (1 = 96 dpi). */
  zoom?: number
  /** A zoom that follows the window (see PagedFit); null = the zoom is the reader's own. */
  fit?: PagedFit | null
  /** The pages' arrangement (default: one column). */
  scrollMode?: PagedScrollMode
  spread?: PagedSpreadMode
  /** Called when the view itself changes the zoom (a fit): the host shows it and keeps it with the tab. */
  onZoomChange?: (zoom: number) => void
  /** Space between pages and around the strip (CSS px at zoom 1). */
  pageGap?: number
  /** The scroller the pages are shown in (PagedViewport). None: a view that lays out and draws pages on request only (print, thumbnails). */
  viewport?: PagedViewport
  /**
   * Lays out what the host draws itself inside the rendered HTML (the app's tab stops, equations, shapes, Fontwork): called
   * on every flow the measurer lays out and on every page, note area and header / footer shown, so both see the same.
   */
  decorate?: (root: HTMLElement) => void
  /**
   * A snapshot of an earlier view of the same document (`PagedView.snapshot()`): the pages measured then are shown at once.
   * The document is laid out whole, page after page from the start, in the background (positions only: nothing is kept but
   * page starts): the pages are the same wherever the reader goes, a jump or a restored position never lands on pages that
   * later change, and the page count is exact. The rows grow as it goes; a jump past them waits for the layout.
   */
  snapshot?: PagedViewSnapshot
  /**
   * The layout's progress: 0-100 of the document laid out, NaN while it cannot be told (the index is still growing), null
   * once the whole document is laid out. The host shows its progress bar.
   */
  onLayoutProgress?: (percent: number | null) => void
  /** Called after a page's text is drawn (the host puts what is not part of the text on it: the current search match). */
  onPageFilled?: (page: HTMLElement) => void
  /** Called before a page's text is drawn, what it takes the place of still standing: what the reader selected in it is there for the last time. */
  onBeforePageFilled?: () => void
  /** The format of the view's own page-number marker (formatPageNumber) in a section that names none; null = decimal. */
  markerNumberFormat?: string | null
  /**
   * Columns that end a few lines apart on a drawn page are levelled: a short column gains a line (a paragraph's word spaces
   * open, or the column before hands one over), its gaps between paragraphs grow, then, a little, its line pitch - until its
   * last line sits level with the lowest. Drawing only - the page cuts stay as measured.
   */
  levelColumnEnds?: boolean
}

/** The paginator's version: bump it when the page cuts change, so a layout saved by an older version is never used. */
export const PAGED_LAYOUT_VERSION = 81   // 81: a page that begins at a paragraph's first letter leaves the objects before it on the page before (PageStart.leavesObjects), the words go round the objects raised over them in strips, and a line those leave no room goes there (pagedFloats.ts keepRoomInStrips); 80: body paragraphs of .rtf and .odt under contextual spacing, and .odt ones of the same borders, stand together as in the other formats; a paragraph of which nothing is seen (text and mark hidden) has no room; objects, frames and borders in headers and footers stand under the space of the paragraph above, which changes their height; 79: a page begun inside a high row with objects, whose next page goes on with an earlier letter, is followed by it (inOrder); a last row that states a height takes what a merged cell needs over its rows too, and each row under merged cells that begin or end in different rows has the height LibreOffice gives it; a cell of a .docx table takes the table's outer line at its sides alone, the inside one between cells; two spaces a document adds up are added in headers and footers too, and contextual spacing is read in .rtf and .odt; 78: a table's row with an object that has no room on the page goes to the next one whole, and is cut where it stands if it is higher than a page: nothing is sent on inside a row (keepRowsWhole); 77: objects and their own lines: an object goes to the next page with its line, and a paragraph that holds only one is a line, never cut (pagedFloats.ts fitFloats); in a table's cell too (keepRowsWhole); a paragraph whose objects have no room under the headings at the page's head begins the next page (breakLine); none is raised over the words of its own line, and the space under one that fits begins no page (isUnderWords, keepSpaceOnPage); one higher than its page, under a line of large letters, ends its page once (isShownAbove), and a document's closing section mark begins none (pagedMeasurer.ts measure); 75: an object that is a hair too low for its page does not fit it (pagedFloats.ts fitFloats); 74: an empty paragraph that ends a cell right after a table in it takes no room; 73: a page ends between two rows tied by a merged cell that may not be split, the cell with them; the last row of a merged cell takes the height the cell needs over its rows; two spaces a document adds up are added in cells too; empty paragraphs and list numbers of an .rtf have a line of their own size; 72: the plain paragraphs after an object stand beside it (pagedReach.ts); 71: the cells of a table in a cell go on each from its own place too (InnerCut); 70: tables ("auto" space of .doc and .rtf paragraphs; a .docx cell's first paragraph has no "auto" space before it, its last none after it, in a content control too; right-to-left rows of an .rtf and .doc stand at their own start side; a table that names no line has none, and one wider than the text area goes out on the side its place says; two rows of a .doc or .rtf table share the line between them; a cell has the margins its row and it state (.doc, .rtf), and none above and below where none is stated; a line that holds only a picture is as high as the picture; a cell's stated width holds its side margins, and a table without a width of its own is as wide as its columns, past the text area too); 69: a page that goes on in a row, or in a cell over several rows, goes on in each of its cells where the page before ended (PageStart.cut); 68: an object the text runs through takes no room in the text wherever it is placed from; 63: an object of an .odt or .rtf placed on the page takes no room in the text; 55: rows and cells of a table in a content control or custom XML are drawn, a merged cell goes over no deleted row, cell margins are the page's sides and a cell's own go over the table's side by side (.docx); 54: which row a page of a table begins with goes by LibreOffice's rules (rows that keep, that may not be split, header rows over rows without a letter and not over one that does not fit under them), and a page begins after the one before it (movedRow, measureOn); 53: a page with a footnote before a section that begins a page is not followed by the continuous section after that one (continuousSectionAfterNotes); 52: the pages of a table whose header rows repeat have the columns of the whole table (pagedTableRows.ts alignColumns); 51: a page has the body its own header and footer leave it, not the smaller of the odd and even pages' (bodyGeometry); 50: the flow view's line over a paragraph with a page break before takes no room on its page; a note is cut between two lines (noteLines), a page with notes ends where LibreOffice ends it (footnoteFixpoint: place), 43 and 44 with 45, a paragraph contextual spacing pulls up stands below the page's top, not half above it (spaceTakenBack), a page is drawn with its last line's gap (lastLineGapAt), objects sized in percent (WordRelativeSize), a floating object and its text stay on one page (pagedFloats.ts), a note's line is read from the text beside its mark (rowOf), no first line of a table row cut in two, and a page that starts in a cut row is laid out on its own (cutsRowsAnywhere, withTableCut); 49: the empty line after a line break that ends a paragraph; 48: a justified paragraph that begins with its only line break has that line's height; 46: a paragraph style that raises or lowers its text: its lines have their height (they were drawn at one place); 45: a theme font in a .docx without a theme part is Times New Roman (DocxStyleCascade.ThemelessFont): other line heights; 44: a page break in a section of columns begins a page; 43: a paragraph of a break alone leaves its space before on its own page; 42: the space over a page's first paragraph after a break is LibreOffice's (none in a .docx); what hangs into the margin counts to its own page (negative indents before a break lost text); a page after a break is named by what it starts with, blanks and points before the break or not; 41: a font's file is the one Windows finds by the name (another one for a family of many weights): other line heights; 40: an .odt's index titles are blocks, spaces past Word's limits as Word has them (29-39: branches); 28: measured without the host's CSS zoom; 27: an object a header's / footer's text runs through (a page background) takes no room in it; 26: a page starting inside a table cut by the page before is laid out on its own, as it is drawn; 25: an empty paragraph is one line, never split; a break-only paragraph leaves nothing past its break; 24: a page starting inside its block after a break of that block is not broken again by it; 23: a page start inside a block without text counts the block's pieces before it by the columns' own rule (their middle); 22: no block is laid out before its section is final (.docx while the index builds); 21: a page start inside a block without text where the page begins is named by its distance below the block top (the same whichever pass measures it); 20: a reference line orphan control moves on keeps its next line, its note cut shorter; 19: a footnote page's last line needs only its text above the notes (multiple spacing gap after the line); 18: line heights in em to 4 decimals; 17: the last footnote's space after counts again (14 undone); exact lines exactly high (runs line-height 0); 16: references in a cut block's part on the page before are not this page's; 15: a reference line stays and its note is cut or moved whole as in Word; 14: the last footnote's space after may pass the bottom margin; 13: a paragraph ending with a break keeps its mark's line on the next page; 12: no negative space before at the top of a column; 11: the footnote separator story's own height; 10: the larger of space after / before between paragraphs where Word takes it; 2: empty pages between page breaks; breaks inside table cells ignored; 3: merged cells crossing a page; 4: header rows over a cut row; 5: rows shown before are hidden, not removed (whole-block offsets); 6: objects placed on the page are out of the flow; 7: empty spans before a break removed (leaf indices); 8: auto line height from the text faces; 9: continuous sections after notes start a page
/** The key a host saves a layout under, and looks for one: of this paginator and of a screen with these `steps` (stepsIn; PagedLayoutSnapshot.steps). */
export const savedLayoutKey = (steps: number): string => `v${PAGED_LAYOUT_VERSION}-${Math.round(steps * 100)}`

/** An object the text runs through (WordPictureHtml.AppendPlacement). */
const TEXT_THROUGH = '[style*="--text-through:"]'
const isPoints = (value: string) => value !== '' && Number.isFinite(Number(value))

/**
 * The top of the object's paragraph on its page, or in its column: of the paragraph's pieces the one that holds the object's place. Where that is the first, the paragraph's own space before stands
 * under it, but for what the space after the paragraph before took of it (anchoredobjectposition.cxx GetTopForObjPos, flowfrm.cxx GetUpperSpaceAmountConsideredForPrevFrame; the page's
 * first block of each has that taken off its margin already: pagedFlow.ts). `scale`: pixels of the window for one of the page.
 */
function topOfPart(object: HTMLElement, { left, top }: DOMRect, scale: number): number {
  const paragraph = object.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li') ?? object.closest<HTMLElement>('.paged-block')!, parts = [...paragraph.getClientRects()]
  const far = (part: DOMRect) => Math.max(part.left - left, left - part.right, 0) * 1000 + Math.max(part.top - top, top - part.bottom, 0)
  const part = parts.reduce((best, part) => far(part) < far(best) ? part : best, parts[0] ?? paragraph.getBoundingClientRect())
  if (part !== parts[0]) return part.top
  const above = paragraph.previousElementSibling, after = above ? parseFloat(getComputedStyle(above).marginBottom) || 0 : 0
  return part.top - Math.max(0, (parseFloat(getComputedStyle(paragraph).marginTop) || 0) - Math.max(0, after)) * scale
}

/**
 * The box of the first thing after the break the object's paragraph begins with: a letter, a picture or a line end. LibreOffice moves such a paragraph whole, its objects with it, those before the break too
 * (pagedFlow.ts joinWaitingBreaks). Null: it begins with no break, or nothing stands after it.
 */
function textAfterBreak(object: HTMLElement): DOMRect | null {
  const paragraph = object.closest('p, h1, h2, h3, h4, h5, h6'), mark = paragraph?.querySelector('[data-break-waits]')
  if (!paragraph || !mark || (object.compareDocumentPosition(mark) & Node.DOCUMENT_POSITION_FOLLOWING) === 0) return null
  const walker = paragraph.ownerDocument.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT), range = paragraph.ownerDocument.createRange()
  let isPast = false
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node === mark) { isPast = true; continue }
    const element = node instanceof Element ? node : node.parentElement!
    if (element.closest(OUT_OF_FLOW)) continue
    if (node instanceof Text ? node.data === '' : !element.matches('img, svg, canvas, object, table, br, [data-field]')) continue
    if (!isPast) return null
    if (node instanceof Text) { range.setStart(node, 0); range.setEnd(node, 1) }
    const rect = (node instanceof Text ? range : element).getClientRects()[0]
    if (rect && (rect.width > 0 || rect.height > 0)) return rect
  }
  return null
}

/** The sides of the column the object's text stands in: a table cell's inside, else the block's. */
function columnOf(object: HTMLElement, cell: HTMLElement | null, { left, top }: DOMRect): [number, number] {
  const box = cell ?? object.closest<HTMLElement>('.paged-block')!, pieces = [...box.getClientRects()]
  const piece = pieces.find(one => left >= one.left - 1 && left <= one.right + 1 && top <= one.bottom + 1) ?? pieces[0] ?? box.getBoundingClientRect()
  if (!cell) return [piece.left, piece.right]
  const style = getComputedStyle(cell), perPixel = cell.offsetWidth > 0 ? piece.width / cell.offsetWidth : 1, inside = (side: 'Left' | 'Right') => ((parseFloat(style[`padding${side}`]) || 0) + (parseFloat(style[`border${side}Width`]) || 0)) * perPixel
  return [piece.left + inside('Left'), piece.right - inside('Right')]
}

/** Where the inside of the cell begins, of its part that holds the object. */
function insideTop(cell: HTMLElement, { top }: DOMRect): number {
  const pieces = [...cell.getClientRects()], piece = pieces.find(one => top >= one.top - 1 && top <= one.bottom + 1) ?? pieces[0] ?? cell.getBoundingClientRect(), style = getComputedStyle(cell)
  return piece.top + ((parseFloat(style.paddingTop) || 0) + (parseFloat(style.borderTopWidth) || 0)) * (cell.offsetWidth > 0 ? piece.width / cell.offsetWidth : 1)
}

/** A view's pages and its reading position, to open the same document again exactly where the reader was. */
export interface PagedViewSnapshot {
  layout: PagedLayoutSnapshot
  anchor: ReadingAnchor | null
}

/** A reading position: a page start plus a distance below it, or a block inside a gap. */
export interface ReadingAnchor { block: number; offset: number; delta: number }

export type { PagedRowsChange, PagedRowSizesChange } from './pagedRows'

/** Space kept at each side of the text column when the zoom fits the text (CSS px at zoom 1). */
const TEXT_FIT_PADDING = 12
/** An idle layout step is tried at the latest this long after it was asked (ms), idle or not; input since then still puts it off. */
const IDLE_STEP_TIMEOUT = 2000
/** Idle steps start only once no real edit was announced for this long (ms): a burst of edits is laid out first. */
const IDLE_QUIET_MS = 1500
/** How far below its top a drawn page has the rows of a long table laid out, in pages (of a column): the browser ends the page by what follows. */
const OWN_ROWS_PAGES = 2
/** The background layout, waiting for input to be quiet, looks again this often (ms): a jump asked meanwhile is not held back. */
const PUMP_INPUT_CHECK_MS = 100
/** The most blocks one idle step lays out again: a longer dirty range takes several steps. */
const IDLE_STEP_MAX_BLOCKS = 200
/** The fewest blocks an idle step lays out (it always gets on). */
const IDLE_STEP_MIN_BLOCKS = 8
/** The first idle step's blocks (about the budget at the cost measured on GitHub: 80-116 ms for 200 blocks). */
const IDLE_STEP_FIRST_BLOCKS = 40
/**
 * What one idle step may cost (ms): the next step's block count is fitted to it from the last step's time, so no idle step makes a
 * long frame (LibreOffice's SwLayIdle stops between frames when input waits; a step here cannot stop inside, so it is kept short).
 */
const IDLE_STEP_BUDGET_MS = 25
/** Without requestIdleCallback: the delay before an idle step (ms). */
const IDLE_STEP_FALLBACK_DELAY = 50
/** A place in the view is the same within this (rows start at whole pixels). */
const PLACE_TOLERANCE_PX = 1.5

const VIEW_CSS = `
.paged-view { position: relative; direction: ltr; }
/* a row narrower than the window stands in its middle */
.paged-row { position: relative; overflow: clip; margin-inline: auto; flex: none; }
.paged-view-layer { position: absolute; top: 0; left: 0; transform-origin: 0 0; direction: ltr; }
.paged-page { position: absolute; background: var(--paged-page-background, #fff); color: var(--paged-page-color, #000);
  box-shadow: 0 1px 3px rgba(0,0,0,.25); overflow: clip; }
.paged-page-body { position: absolute; overflow-x: visible; overflow-y: clip; column-fill: auto; direction: ltr; }
/* nothing of the page before stands above a page starting whole: its first line's letters, taller than an exact line, reach into the
   margin (LibreOffice draws them there whole, measured 24.2); below, and above a cut block's part, the body is cut */
.paged-page-body-open { overflow-y: visible; clip-path: inset(-9999px -9999px 0); }
.paged-page-notes { position: absolute; overflow: clip; }
.paged-notes-separator { height: ${FOOTNOTE_SEPARATOR_HEIGHT}px; position: relative; }
.paged-notes-separator::after { content: ''; position: absolute; top: 60%; inset-inline-start: 0; width: 144px; border-top: 1px solid currentColor; }
.paged-note { display: flow-root; }
/* the rest of a note begun on the page before: pulled up inside its part, not with it over the separator */
.paged-note-part { display: flow-root; }
/* the page number: sized with the text around it (the host's font size), centred on its spot */
.paged-page-number { position: absolute; left: 0; right: 0; text-align: center; unicode-bidi: isolate; font-size: .85em; line-height: 1; transform: translateY(-50%); opacity: .6; }
.paged-page-loading .paged-page-body { animation: paged-pending 1.4s ease-in-out infinite; }
@keyframes paged-pending { 0%, 100% { opacity: .35; } 50% { opacity: .7; } }
/* under the page's text, as Word draws them; a stacking context of its own, so an object behind the story's text stays on the paper */
.paged-page-header, .paged-page-footer { position: absolute; display: flow-root; isolation: isolate; }
.paged-page .field-page-placeholder.paged-field { border: 0; padding: 0; color: inherit; font-size: inherit; }
.paged-notes-continued::after { width: 100%; }
`

/** Two edits, `second` by the numbering `first` left, as one. */
function composedEdit(first: BlocksEdit, second: BlocksEdit): BlocksEdit {
  const last = Math.max(first.newLast, second.oldLast)                             // by the numbering between the two
  return {
    first: Math.min(first.first, second.first),
    oldLast: last - (first.newLast - first.oldLast),
    newLast: last + (second.newLast - second.oldLast),
  }
}

/** The view's place: its first row (null: that row is gone) and the CSS px into it; the input counted until then; scrolled away from since. */
interface ViewPlace { row: number | null; offset: number; inputs: number; isScrolled?: boolean }
/** What the reader sees first: a block (at `offset`) and where it starts, px from the view's top (null: only its page is held); the view's place then. */
interface ReaderText { block: number; offset: number; top: number | null; place: ViewPlace }

/** A reading position by the numbering after an edit of blocks [first, oldLast] into [first, newLast]; one the edit took: the last block that replaced it. */
const renumberedAnchor = (anchor: ReadingAnchor, first: number, oldLast: number, newLast: number): ReadingAnchor =>
  anchor.block < first ? anchor : anchor.block > oldLast ? { ...anchor, block: anchor.block + newLast - oldLast } : { block: Math.min(anchor.block, newLast), offset: 0, delta: 0 }

/**
 * A paged view of a windowed document. The document is laid out whole in the background (page starts only); only the
 * pages of the rows the host's scroller shows (PagedViewport) are in the DOM; blocks come through a bounded cache a window
 * at a time. Zoom is a transform: changing it lays out nothing.
 * docs/paged-view/PAGED-VIEW-DESIGN.md.
 */
export class PagedView {
  readonly layout: PagedLayout
  private readonly cache: PagedBlockCache
  private readonly measurer: PagedMeasurer
  private readonly root: HTMLElement
  private zoom: number
  private readonly pageGap: number
  private readonly decorate: (root: HTMLElement) => void
  private readonly levelColumnEnds: boolean
  private readonly document: Document
  private readonly viewport: PagedViewport | null
  /** The page strip: measured pages, blank pages and the gap of estimated pages with their y (zoom 1) (pagedStrip.ts); another one whenever the layout changed. */
  private strip: PagedStrip
  private readonly stripBuilder: PagedStripBuilder
  /** The rows the scroller shows: the laid-out strip's leaves (pagedRows.ts). */
  private readonly rowList = new PagedRows()
  /** The zoom the rows' sizes were published at. */
  private rowsZoom = -1
  /** The sideways strip runs from the right. */
  private stripIsRightToLeftRow = false
  private stripVersion = -1
  /** The headers and footers it was built with (PagedHeaderFooters.version). */
  private stripHeaders = -1
  /** The pages drawn now, by page key: each in the row element of the row showing it. */
  private readonly mounted = new Map<string, HTMLElement>()
  /** Per built page: the blocks it draws [from, end) and the blocks of its footnotes - pinned in the cache while it is mounted. */
  private readonly pageBlocks = new WeakMap<HTMLElement, { start: PageStart; from: number; end: number; notes: number[]; next: PageStart }>()

  /**
   * What stands on each built page that a later drawing of it may keep: its blocks (buildFlow; not those the page itself changed inside), and its header, footer, border and number
   * marker, and its notes, each with what it was made of.
   */
  private readonly drawnPages = new WeakMap<HTMLElement, { blocks: DrawnBlock[]; frame: PagePart | null; notes: PagePart | null }>()
  /** Blocks put on pages in the DOM, and blocks that stayed when their page was drawn again: what a test counts. */
  readonly blocksDrawn = { made: 0, kept: 0 }

  /** The pages in view first (their blocks are pinned before any other mounted page's, up to the cache's bound). */
  private *shownBlockRanges(): Iterable<readonly [number, number]> {
    const inView = this.visibleEntries().map(entry => this.mounted.get(this.pageKey(entry))).filter((element): element is HTMLElement => !!element)
    for (const element of new Set([...inView, ...this.mounted.values()])) {
      const blocks = this.pageBlocks.get(element)
      if (!blocks) continue
      yield [blocks.from, blocks.end]
      for (const block of blocks.notes) yield [block, block + 1]
    }
  }
  /** The row elements the host's scroller shows now, with their rows (only those: a few screens' worth). */
  private readonly attached = new Map<HTMLElement, number>()
  private isPumping = false
  private isStalled = false
  private isDisposed = false
  private resolveReady: () => void = () => {}
  private readonly onLayoutProgress: (percent: number | null) => void
  private readonly onPageFilled: (page: HTMLElement) => void
  private readonly onBeforePageFilled: () => void
  private fit: PagedFit | null
  private scrollMode: PagedScrollMode
  private spread: PagedSpreadMode
  /** What the strip was built for besides the layout: the arrangement and, wrapped, how many pages fit a row. */
  private stripSignature = ''
  /** The widest page of the last strip (wrapped rows are counted with it). */
  private maxPageWidth = 0
  private readonly onZoomChange: (zoom: number) => void
  /** The strip width the current fit was made for: a wider page found by the layout fits again. */
  private fittedStripWidth = -1
  private reportedProgress: number | null | undefined = undefined
  private readonly waiters: { isReady: () => boolean; resolve: () => void }[] = []
  private startAnchor: ReadingAnchor | null = null
  /** Resolves when the first pages are laid out (the index may still be building behind them). */
  readonly ready: Promise<void>
  /** The last error a measuring task or a block fetch hit (the view goes on; the next move retries). */
  lastError: unknown = null

  /**
   * `host`: an element of the document the pages are drawn in, inside the document's stylesheet scope: the view keeps its
   * stylesheet and its measurer there (nothing visible). The pages are drawn into the rows of `options.viewport`.
   */
  constructor(host: HTMLElement, private readonly source: PagedDocumentSource, options: PagedViewOptions = {}) {
    this.zoom = options.zoom ?? 1
    this.markerNumberFormat = options.markerNumberFormat ?? null
    this.pageGap = options.pageGap ?? 16
    this.viewport = options.viewport ?? null
    // the window the view is drawn in (an app may draw several windows from one page): never the global window / document
    this.document = host.ownerDocument
    this.root = this.document.createElement('div')
    this.root.className = 'paged-view'
    const style = this.document.createElement('style')
    style.textContent = source.stylesheet + '\n' + pagedFlowCss(this.document) + VIEW_CSS
    this.root.append(style)
    host.appendChild(this.root)
    // the blocks of the pages on screen (and their footnotes) stay while the layout reads on through the document
    this.cache = new PagedBlockCache(source, undefined, undefined, () => this.shownBlockRanges())
    this.decorate = options.decorate ?? (() => {})
    this.levelColumnEnds = options.levelColumnEnds ?? false
    this.measurer = new PagedMeasurer(this.root, this.decorate)
    this.measurer.verifyY0 = options.verifyY0 ?? false
    this.layout = new PagedLayout(source, this.cache, this.measurer, options.pagesPerPass)
    this.quietMs = options.quietMs ?? IDLE_QUIET_MS
    this.layout.verifyKept = options.verifyKept ?? false
    this.layout.inputCount = () => this.inputs
    this.stripBuilder = new PagedStripBuilder(this.layout, this.pageGap)
    this.strip = new PagedStrip([], this.pageGap)
    this.layout.numberOf = (run, page) => {
      this.rebuildStrip()
      const entry = this.strip.entryOfPage(this.layout.regions.findIndex(region => region.kind === 'run' && region.run === run), page)
      return entry < 0 ? 1 : this.strip.numberAt(entry)
    }
    this.layout.numberOfNext = run => this.layout.numberAfter(run.pages.length > 0 ? this.layout.numberOf(run, run.pages.length - 1) : 0, run.next!)
    this.layout.isBackground = () => this.isBackgroundLayout()
    this.onLayoutProgress = options.onLayoutProgress ?? (() => {})
    this.onPageFilled = options.onPageFilled ?? (() => {})
    this.onBeforePageFilled = options.onBeforePageFilled ?? (() => {})
    this.fit = options.fit ?? null
    this.scrollMode = options.scrollMode ?? 'vertical'
    this.spread = options.spread ?? 'none'
    this.onZoomChange = options.onZoomChange ?? (() => {})
    if (options.snapshot) { this.layout.restore(options.snapshot.layout); this.startAnchor = options.snapshot.anchor }
    this.ready = new Promise(resolve => { this.resolveReady = resolve })
    void this.document.fonts.ready.then(() => this.pump())
  }

  dispose(): void {
    this.isDisposed = true
    this.stopInputWatch?.()
    this.stopInputWatch = null
    this.endPumpWait?.()
    this.releaseWaiters()
    for (const element of this.mounted.values()) element.remove()
    this.mounted.clear()
    this.attached.clear()
    this.measurer.dispose()
    this.root.remove()
  }

  /** Zoom by transform: the pages are not laid out again, the rows only change size; the scroller holds the reading position. */
  setZoom(zoom: number): void {
    this.zoom = Math.min(5, Math.max(0.1, zoom))
    this.rebuildStrip()
    if (!this.isSideways()) this.centreColumn()      // a sideways row's position along the row is the reading position
  }

  /** One row of pages, scrolled sideways (either direction). */
  private isSideways(): boolean { return this.scrollMode === 'horizontal-rtl' || this.scrollMode === 'horizontal-ltr' }

  /**
   * How the host's scroller lists the rows: down, or sideways - starting at the right for `horizontal-rtl` (the scroller's
   * viewport reads right to left) and at the left for `horizontal-ltr`; `snap`: comes to rest at a page's top ('page').
   * Changes with setArrangement (the host then makes a new scroller: rowsChanged(null)).
   */
  arrangement(): { axis: 'vertical' | 'horizontal'; isRightToLeft: boolean; snap: boolean } {
    return { axis: this.isSideways() ? 'horizontal' : 'vertical', isRightToLeft: this.scrollMode === 'horizontal-rtl', snap: this.scrollMode === 'page' }
  }

  /** The column in the middle of the window, across the rows. */
  private centreColumn(): void {
    if (!this.viewport) return
    this.viewport.scrollAcross(Math.max(0, (this.rowCrossSize() - this.viewport.size().width) / 2))
  }

  getZoom(): number { return this.zoom }

  /** Makes the zoom follow the window (see PagedFit), now and on every resize; null leaves the zoom as it is. */
  setFit(fit: PagedFit | null): void {
    this.fit = fit
    this.fittedStripWidth = -1
    this.applyFit()
  }

  /** The zoom that fits the strip's first page to the window; null while no page is laid out. */
  private fitZoom(): number | null {
    this.rebuildStrip()
    const first = this.firstPageEntry()
    const { width, height } = this.viewport?.size() ?? { width: 0, height: 0 }
    if (first < 0 || !this.fit || width <= 0 || height <= 0) return null
    const geometry = this.entryPages(first).geometryAt(this.strip.pageIndexAt(first))
    // wrapped rows follow the zoom, so the fit counts one page across; a spread counts its two
    const widthFit = width / (this.isSideways() ? this.maxPageWidth + 2 * this.pageGap : this.scrollMode === 'wrapped' ?(this.spread === 'none' ? 1 : 2) * this.maxPageWidth + (this.spread === 'none' ? 0 : this.pageGap) + 2 * this.pageGap : this.strip.width)
    let zoom: number
    switch (this.fit) {
      case 'width': zoom = widthFit; break
      case 'auto': zoom = Math.min(widthFit, 1); break
      case 'actual': zoom = 1; break
      case 'page': zoom = Math.min(widthFit, height / (geometry.pageHeight + 2 * this.pageGap)); break
      case 'text': zoom = width / (geometry.bodyWidth + 2 * TEXT_FIT_PADDING); break
    }
    return Math.min(5, Math.max(0.1, zoom))
  }

  private applyFit(): void {
    if (!this.fit || this.isDisposed) return
    const zoom = this.fitZoom()
    // settled for this strip width even when nothing can be fitted yet (a hidden tab, no page laid out): rebuildStrip must not queue another fit for it
    this.fittedStripWidth = this.strip.width
    if (zoom === null) return
    if (Math.abs(zoom - this.zoom) > 0.0005) { this.setZoom(zoom); this.onZoomChange(zoom) }
    if (this.fit === 'text') this.centreText()
  }

  /** The text column in the middle of the window (the page's margins differ on the two sides). */
  private centreText(): void {
    const first = this.firstPageEntry()
    if (first < 0 || this.isSideways() || !this.viewport) return
    const geometry = this.sideGeometry(this.entryPages(first).geometryAt(this.strip.pageIndexAt(first)), this.entrySection(first), this.strip.numberAt(first))
    const width = this.viewport.size().width
    // a row narrower than the window stands in its middle
    const rowLeft = Math.max(0, (width - this.rowCrossSize()) / 2)
    this.viewport.scrollAcross(Math.max(0, rowLeft + (this.entryX(first) + geometry.bodyLeft + geometry.bodyWidth / 2) * this.zoom - width / 2))
  }

  /** The window the host shows the pages in changed size: wrapped rows may fit another number of pages, a fit zooms again. */
  viewportResized(): void {
    if (this.isDisposed) return
    this.rebuildStrip()
    this.applyFit()
  }

  /** The reader stopped moving: pages whose blocks could not be read are tried again. */
  viewportMoved(): void {
    if (this.isDisposed) return
    for (const [container, row] of this.attached) this.attachRow(row, container)
  }

  /** The pages measured so far and the reading position, to give to the next view of this document. */
  snapshot(): PagedViewSnapshot { return { layout: this.layout.snapshot(), anchor: this.captureAnchor() } }

  /**
   * Where the host's scroller opens: the row and the px into it of `anchor` (the top when null), once the layout has
   * reached it - the scroller is created only then, at that row (its start row is an argument, never a scroll afterwards).
   * A snapshot's own position, when it has one (hasSnapshotPosition), comes first.
   */
  async openingPosition(anchor: ReadingAnchor | null): Promise<{ row: number; offset: number }> {
    const target = this.startAnchor ?? (anchor && knownAnchor(anchor))
    if (target) await this.whenLaidOut(target.block)
    else await this.ready
    if (this.isDisposed || !target) return { row: 0, offset: 0 }
    return this.rowPositionOf(target)
  }

  /** The page at the top of the view and the page count (estimated until the whole document is laid out). */
  pageInfo(): { page: number; total: number; isExact: boolean } {
    this.rebuildStrip()
    const total = this.totalPages()
    if (this.strip.length === 0) return { page: 1, total: Math.max(1, total), isExact: false }
    const entry = this.entryAt(this.viewRange()[0])
    let page = this.strip.ordinalAt(entry) + 1
    const gap = this.strip.gapAt(entry)
    if (gap) {
      const fraction = Math.min(1, Math.max(0, (this.viewRange()[0] - this.strip.yAt(entry)) / this.entryHeight(entry)))
      page += Math.floor(fraction * this.layout.estimatedPages(gap))
    }
    // blocks changed and not laid out again yet (dirty): the count is the one known, not final until the idle steps end
    return { page: Math.min(page, Math.max(1, total)), total: Math.max(1, total), isExact: this.layout.isComplete && this.dirty.length === 0 }
  }

  /** Shows page `page` (1-based) at the top, once the layout has reached it. */
  async goToPage(page: number): Promise<void> {
    await this.whenEdited()
    this.rebuildStrip()
    const wanted = Math.max(1, Math.floor(page)) - 1
    const isLaidOut = () => {
      this.rebuildStrip()
      const end = this.strip.exactEnd
      return (end > 0 && this.strip.ordinalAt(end - 1) >= wanted) || this.layout.isComplete
    }
    // an estimate is not a page: wait until the page exists (the layout must reach it, and the pages an edit left get their numbers)
    await this.waitUntil(isLaidOut)
    if (this.isDisposed) return
    this.rebuildStrip()
    // the first with as many pages above it, else the last laid out
    const entry = Math.min(this.strip.firstEntry(i => this.strip.ordinalAt(i) >= wanted), this.strip.laidOutEnd - 1)
    // shown by its place in the strip: an empty page shares its start with the page after it (an anchor would find that one)
    if (entry < 0) return
    const anchor = this.strip.isBlank(entry) ? null : { block: this.entryBlock(entry), offset: this.entryOffset(entry), delta: 0 }
    await this.showY(this.strip.yAt(entry))
    this.holdShown(anchor)
  }

  /** Resolves once `block` is on a page and so is the one after it, or the whole document is laid out. */
  private whenLaidOut(block: number): Promise<void> {
    return this.waitUntil(() => this.layout.isComplete || this.layout.isLaidOutTo(block))
  }

  /** Resolves when `isReady` holds (checked after every layout pass); at once if it does now; also when the view ends or stalls. */
  private waitUntil(isReady: () => boolean): Promise<void> {
    if (isReady() || this.isDisposed) return Promise.resolve()
    // a layout that stalled earlier tries again for this jump (the loop releases the waiter when it stalls again)
    this.isStalled = false
    void this.pump()
    return new Promise(resolve => { this.waiters.push({ isReady, resolve }) })
  }

  /** Lets every waiting jump go on (the view ended, or the layout stalled and will not advance on its own). */
  private releaseWaiters(): void {
    for (const waiter of this.waiters.splice(0)) waiter.resolve()
  }

  /**
   * Reports the layout's progress to the host until the last page is the document's last (the passes after an edit are no wait: the
   * pages it left stand), and releases the jumps that wait for the layout.
   */
  private reportLayout(): void {
    for (let i = this.waiters.length - 1; i >= 0; i--) {
      if (this.waiters[i]!.isReady()) this.waiters.splice(i, 1)[0]!.resolve()
    }
    let percent: number | null
    if (this.layout.isLaidOutToEnd) percent = null
    else {
      const first = this.layout.regions[0]
      const count = this.layout.blockCount
      const done = first?.kind === 'run' && first.run.next ? first.run.next.block : 0
      const total = this.layout.weight(0, count)
      percent = !this.source.isIndexComplete() && total > 0 && done >= count - 1 ? Number.NaN
        : total > 0 ? Math.min(99, Math.floor(this.layout.weight(0, done) / total * 100)) : 0
    }
    if (Object.is(percent, this.reportedProgress)) return
    this.reportedProgress = percent
    this.onLayoutProgress(percent)
  }

  /** The block of the snapshot's reading position (null when none). */
  get snapshotPositionBlock(): number | null { return this.startAnchor?.block ?? null }

  /** Drops the snapshot's reading position (the host opens elsewhere); the snapshot's pages stay. */
  clearSnapshotPosition(): void { this.startAnchor = null }

  /** True when a snapshot was given, so its position, not the host's block, is where to open. */
  get hasSnapshotPosition(): boolean { return this.startAnchor !== null }

  /** Shows block `block` at the top, once it is on a page (after an edit that may be a page from before it: the reader stays at it as those above change). */
  async jumpToBlock(block: number): Promise<void> {
    await this.showAnchor({ block, offset: 0, delta: 0 })
  }

  /**
   * Turns to the next (`1`) or previous (`-1`) leaf: a page, or the pair of pages side by side, shown at the top as a book's
   * page is turned. Returns false at either end, or where the next pages are not laid out yet.
   */
  turnPage(step: 1 | -1): boolean {
    this.rebuildStrip()
    const strip = this.strip
    if (strip.rowCount === 0) return false
    // the row whose page top is at or above the view's top (a row starts one gap above its pages)
    const here = strip.rowAt(this.viewRange()[0] + 0.5)
    const target = here + step
    if (target < 0 || target >= strip.rowCount) return false
    void this.showY(strip.yAt(strip.rowStart(target)))
    return true
  }

  /** The block's HTML as drawn: what the host marks for display (search matches) on top of the measured HTML. */
  private markedHtml(block: number): string {
    const html = this.cache.peek(block)?.html ?? ''
    return html && this.source.markForDisplay ? this.source.markForDisplay(block, html) : html
  }

  /** Edits being applied (blocksChanged): the layout's own passes wait for them. */
  private editsPending = 0
  /** How many edits changed the block count (a pass measured before one is numbered the old way), and those not laid out yet. */
  private renumberingCount = 0
  private renumberings: BlocksEdit[] = []
  /** Edits a later one overtook before they were laid out, as one: that one lays them out with its own. */
  private overtaken: BlocksEdit | null = null
  private edits: Promise<void> = Promise.resolve()

  /**
   * An edit replaced blocks [first, oldLast] by [first, newLast] (the source already gives the new blocks and count). Only
   * the pages from the edited one on are measured again (PagedLayout.planBlocksChanged), and only the mounted pages that
   * show an edited or renumbered block are drawn again - except `keep`, the page the reader typed into, while its start
   * and size stay (the browser drew the typing there already; drawing it again would take the caret and the input method).
   * Edits run one after another, in their order. Several blocks changed in place keep their pages until they are laid out
   * again (blocksChangedInPlace); `keep` and `drawnHtml` are for the one block typed into. `reach`: what else the edit changed, as it was told.
   */
  blocksChanged(first: number, oldLast: number, newLast: number, reach: PagedEditReach, keep: HTMLElement | null = null, drawnHtml?: string): Promise<{ fromPage: number; toPage: number } | null> {
    if (newLast === oldLast && newLast > first) return this.blocksChangedInPlace([first, newLast], reach)
    return this.layOutBlocks(first, oldLast, newLast, keep, drawnHtml, 'edit', reach)
  }

  /**
   * Real edits announced (blocksChanged, blocksChangedInPlace): an idle step running when one comes gives way to it - LibreOffice's SwLayIdle stops
   * at input and every real action comes first (layact.cxx SwLayAction::IsInterrupt, SwLayIdle's SetInputType).
   */
  private realEdits = 0
  private realEditAnnounced(): void { this.realEdits++; this.lastRealEditAt = performance.now() }
  /** When the last real edit was announced (performance.now()): idle steps wait IDLE_QUIET_MS after it. */
  private lastRealEditAt = -Infinity
  private readonly quietMs: number
  /** When input last came in the view's window while idle steps were wanted: they wait IDLE_QUIET_MS after it too. */
  private lastInputAt = -Infinity

  /**
   * blocksChanged's work. `kind`: 'edit' - a real edit; 'dirty' - dirty blocks of the shown pages (their cache entries went when
   * they were marked: the cache is not touched, so a real edit's fetches are never dropped under it); 'idle' - an idle step:
   * as 'dirty', measured until its pages meet the kept ones (PagedLayout untilJoined), and given up for a real edit announced
   * after it (its blocks marked dirty again, an idle step later takes them).
   */
  private layOutBlocks(first: number, oldLast: number, newLast: number, keep: HTMLElement | null, drawnHtml: string | undefined,
                       kind: 'edit' | 'dirty' | 'idle', reach: PagedEditReach = {}): Promise<{ fromPage: number; toPage: number } | null> {
    // the cache follows the source at once (it gives the new numbering from now on); the layout follows in order
    if (this.isDisposed) return Promise.resolve(null)
    if (kind === 'edit') this.realEditAnnounced()
    const realEditsAtStart = this.realEdits
    const isGivenUp = () => kind === 'idle' && this.realEdits !== realEditsAtStart
    const typed = drawnHtml !== undefined && first === oldLast && first === newLast ? this.cache.peek(first) : undefined
    // dirty ranges follow the new numbering (the edited blocks themselves are measured by this edit)
    if (newLast !== oldLast) {
      this.dirty = renumberedRanges(this.dirty, { first, oldLast, newLast })
      this.renumberings.push({ first, oldLast, newLast })
      if (this.jump) this.jump.anchor = renumberedAnchor(this.jump.anchor, first, oldLast, newLast)
    }
    if (kind === 'edit') this.layout.blocksEdited(first, oldLast, newLast)
    // blocks elsewhere that read otherwise now: after an edit that changed the count the pages from it on are drawn again with it; the others are
    // laid out again as dirty ones are, the shown pages first
    let isElsewhere = false
    if (kind === 'edit') {
      // the drawn blocks have the numbers of the document at once, as the cache: a page drawn again, or a range told (blocksRefetched), before this edit is laid out goes by them
      this.renumberDrawn(first, oldLast, newLast - oldLast)
      this.bookmarksMoved(newLast - oldLast, reach)
      const reached = this.cache.splice(first, oldLast, newLast, reach).filter(block => newLast === oldLast || block < first)
      isElsewhere = reached.length > 0
      if (isElsewhere) this.dirty = mergeDirtyRanges(this.dirty, pairsOf(reached))
    }
    // typing not sent yet: the block measured as the page shows it (its notes as they were)
    if (drawnHtml !== undefined && first === oldLast && first === newLast) this.cache.store({ ...(typed ?? { index: first }), index: first, html: drawnHtml })
    const numbering = this.renumberingCount += newLast !== oldLast ? 1 : 0
    const own = { first, oldLast, newLast }
    // the layout's own passes wait from now on: they would measure the new blocks at the old page starts
    this.editsPending++
    this.layout.editStarted()
    let changed: { fromPage: number; toPage: number } | null = null
    let isOvertaken = false
    let readerAfter: ReaderText | null = null
    const run = async () => {
      try {
        if (this.isDisposed) return
        this.renumberings = this.renumberings.slice(this.renumberings.length - (this.renumberingCount - numbering))
        // the edits before this one that it overtook (they changed nothing in the layout): measured with it, as one
        // an idle step a real edit came after: given up before measuring anything (its blocks dirty again)
        if (isGivenUp()) { this.addDirty(own.first, own.oldLast); return }
        const overtaken = this.overtaken
        this.overtaken = null
        const { first, oldLast, newLast } = overtaken ? composedEdit(overtaken, own) : own
        const delta = newLast - oldLast
        const touches = (from: number, end: number, notes: number[]) => overtaken !== null || delta !== 0
          ? end > first || notes.some(block => block >= first)                  // renumbered from here on: every page after
          : (from <= oldLast && end > first) || notes.some(block => block >= first && block <= oldLast)
        // where the last page shown ends, by the new numbering: every page shown has its replacement before it is cut. Of the pages that follow
        // each other at the edit, or next after it: one kept in the DOM farther on (the caret's) is not laid out up to, its page stays
        let shownEnd: PageStart | null = null
        const shown = this.shownRuns().find(span => span.end > first)
        for (const element of this.mounted.values()) {
          const blocks = this.pageBlocks.get(element)
          if (blocks && shown && blocks.from < shown.end && (!shownEnd || compareStarts(blocks.next, shownEnd) > 0)) shownEnd = blocks.next
        }
        if (shownEnd && shownEnd.block >= first) {
          shownEnd = { ...shownEnd, block: shownEnd.block >= oldLast ? shownEnd.block + delta : Math.min(shownEnd.block, newLast) }
        }
        // the first page measured again (the page before the one where the block starts), numbered before the change
        this.rebuildStrip()
        const fromPage = this.strip.length > 0 ? Math.max(1, this.strip.ordinalAt(this.entryAt(this.anchorY({ block: first, offset: 0, delta: 0 })))) : 1
        // an idle step: measured until its pages meet the kept ones (PagedLayout.isEditReplaced), stopped when a real edit comes
        const change = await this.layout.planBlocksChanged(first, oldLast, newLast, shownEnd,
                                                           () => this.renumberingCount === numbering && !this.isDisposed && !isGivenUp(),
                                                           kind === 'idle' && overtaken === null)
        if (this.isDisposed) return
        if (change === null && isGivenUp() && this.renumberingCount === numbering) {
          // given up for a real edit (no count change meanwhile, else the branch below lays it out with that edit): dirty again
          if (overtaken !== null) this.overtaken = overtaken
          this.addDirty(own.first, own.oldLast)
          return
        }
        if (change === null) {
          // overtaken by a later edit that changed the block count (it is next in line, or after edits that are overtaken
          // too): the pages stay as they are until that one is laid out, with this one's blocks
          // - but blocks no page shows, their count unchanged, are only measured again when shown (a far edit would widen it)
          const isShown = () => [...this.mounted.values()].some(element => {
            const blocks = this.pageBlocks.get(element)
            return blocks !== undefined && touches(blocks.from, blocks.end, blocks.notes)
          })
          if (overtaken !== null || delta !== 0 || isShown()) this.overtaken = { first, oldLast, newLast }
          else for (const range of this.renumberings.reduce(renumberedRanges, [{ first, last: oldLast }])) this.addDirty(range.first, range.last)
          isOvertaken = true
          return
        }
        for (const [key, element] of [...this.mounted]) {
          const blocks = this.pageBlocks.get(element)
          if ((element === keep && overtaken === null) || (blocks && !touches(blocks.from, blocks.end, blocks.notes))) continue
          delete element.dataset.pageKey                       // drawn again, or taken out, with its row (attachRow)
          this.mounted.delete(key)
        }
        const pagesBefore = this.strip.length
        // the reader's text stays where it is in a view without the focus, when what is above it changes in another view
        // (held by its text, not by the page a jump showed: what was put in at that page's start would push the text down)
        const reader = this.viewport?.holdsText?.() ? this.readerText() : null
        if (reader) this.letGo()
        if (reader && reader.block > oldLast) readerAfter = { ...reader, block: reader.block + delta }
        // (blocks laid out again with their numbers kept: it has its own still)
        else if (reader && kind !== 'edit' && delta === 0 && overtaken === null) readerAfter = reader
        else if (reader) this.places.delete(reader.place)
        this.renumberHeld(first, oldLast, newLast)
        this.rowList.renumber(oldLast, newLast)
        this.apply(change)
        // a page more or less: every page after it has another number
        const pages = this.strip.length === pagesBefore ? this.layout.lastEditPages : null
        changed = { fromPage, toPage: pages === null ? Number.MAX_SAFE_INTEGER : fromPage + pages }
      } catch (error) {
        this.lastError = error
        console.error('PagedView: laying out an edit failed', { first, oldLast, newLast, error })
      } finally {
        this.editsPending--
      }
      if (this.isDisposed || this.overtaken !== null || this.renumberingCount !== numbering) return
      // a page drawn in one row may replace one of a row drawn after it (the rows got fewer): told again once all are drawn
      const drawn: HTMLElement[] = this.drawnByEdit = []
      try { for (const [container, row] of this.attached) this.attachRow(row, container) } finally { this.drawnByEdit = null }
      if (this.attached.size > 1 || this.rowsDetached) this.tellFilled(drawn)
      this.rowsDetached = false
      this.isStalled = false
      if (readerAfter) await this.showReaderText(readerAfter)
      else if (this.held && (newLast !== oldLast || kind !== 'edit')) await this.keepHeld()
      if (this.isDisposed) return
      void this.pump()
    }
    this.edits = this.edits.then(run, run)
    return this.edits.then(async () => {
      // overtaken: told once the edit that lays it out is in (until then the pages carry the numbers from before it)
      if (isOvertaken) do await this.edits; while (this.overtaken !== null && !this.isDisposed)
      if (isElsewhere && !this.isDisposed) {
        this.scheduleIdleLayout()
        await this.cleanShown()
      }
      return changed
    })
  }

  /**
   * Blocks [first, last] are to be read again, their count unchanged (the host found its drawing differs from the file):
   * nothing is measured now but the pages shown. The range is kept as dirty; a page is measured again (blocksChanged over
   * its own blocks) when it is shown - so a refetch over the whole document costs the shown pages, not every page in it.
   */
  blocksRefetched(first: number, last: number): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed || last < first) return Promise.resolve(null)
    // the old HTML out of the cache (a thumbnail or a page drawn later reads the new), the pages over the range told
    this.cache.dropRange(first, last)
    this.renumberDrawn(first, last, 0)
    this.addDirty(first, last)
    // the pages not shown are laid out when idle too (SwLayIdle): the page count is exact again once none is dirty
    this.scheduleIdleLayout()
    this.rebuildStrip()
    if (this.strip.length > 0) {
      const fromPage = Math.max(1, this.strip.ordinalAt(this.entryAt(this.anchorY({ block: first, offset: 0, delta: 0 }))))
      const toPage = Math.max(fromPage, this.strip.ordinalAt(this.entryAt(this.anchorY({ block: last, offset: 0, delta: 0 }))))
      this.onDirtyMeasured?.(Promise.resolve({ fromPage, toPage }))
    }
    return this.edits.then(() => this.cleanShown())
  }

  /** Blocks laid out as they were drawn while the index was building (PagedBlock.provisional) are read again once it is complete, as the flow view does. */
  private provisionalRefetched(): void {
    if (!this.source.isIndexComplete()) return
    for (const { first, last } of this.cache.takeProvisional())
      this.blocksRefetched(first, last).catch(error => { this.lastError = error })
  }

  /** Dirty block ranges (blocksRefetched, blocksChangedInPlace), sorted and disjoint: measured again when a page over them is shown, or when idle. */
  private dirty: DirtyRange[] = []

  private addDirty(first: number, last: number): void {
    this.dirty = mergeDirtyRanges(this.dirty, [first, last])
    this.scheduleIdleLayout()                                     // whoever left them: no page shown may come to them
  }

  /**
   * An edit changed blocks in place, their count kept (a Replace All): `pairs` = [first, last, ...] ascending, the blocks
   * really changed. As LibreOffice invalidates only the frames of the changed nodes (SwTextFrame::InvalidateRange_) and lays
   * out the visible area first (SwLayAction::InternalAction / IsShortCut), then the rest when idle (SwLayIdle): the changed
   * blocks are marked dirty - every other block keeps its pages -, the pages shown are laid out again now, the others in
   * idle steps a key press interrupts (idleLayoutStep), and a page shown before its turn is laid out when shown (shownBlocks).
   * The page count is right once no block is dirty. `reach`: what else the edit changed; the blocks it reaches are dirty too. No pairs: only what an
   * edit told before reaches, read later by a host that kept it back (the page typed into).
   */
  blocksChangedInPlace(pairs: readonly number[], reach: PagedEditReach): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed) return Promise.resolve(null)
    if (!isOrderedPairs(pairs)) throw new Error('PagedView.blocksChangedInPlace: the ranges are not ascending [first, last] pairs.')
    this.realEditAnnounced()
    this.bookmarksMoved(0, reach)
    for (let k = 0; k < pairs.length; k += 2) this.cache.dropRange(pairs[k]!, pairs[k + 1]!)
    this.layout.blocksChangedInPlace(pairs)
    const reached = this.cache.dropReached(reach)
    if (pairs.length === 0 && reached.length === 0) return Promise.resolve(null)
    this.dirty = mergeDirtyRanges(mergeDirtyRanges(this.dirty, pairs), pairsOf(reached))
    this.rebuildStrip()
    if (this.strip.length > 0 && pairs.length > 0) {
      const at = (block: number) => this.strip.ordinalAt(this.entryAt(this.anchorY({ block, offset: 0, delta: 0 })))
      const fromPage = Math.max(1, at(pairs[0]!))
      this.onDirtyMeasured?.(Promise.resolve({ fromPage, toPage: Math.max(fromPage, at(pairs[pairs.length - 1]!)) }))
    }
    this.scheduleIdleLayout()
    return this.edits.then(() => this.cleanShown())
  }

  /**
   * Headers and footers changed: `stories`, those whose text did, or null: any may have. `refresh`: which ones the sections show may be others too (a command, an undo); it reads the sections
   * again. The pages shown draw theirs again and keep their text. Only where one of another height leaves another body are pages laid out again: those shown first, the rest by the layout as it goes on
   * from the first of them (rebuildStrip). LibreOffice: a header frame gives the page's body its new height only when its own changed (hffrm.cxx SwHeadFootFrame::FormatSize -> GrowFrame /
   * ShrinkFrame), and the visible pages are formatted first (layact.cxx SwLayAction::InternalAction).
   */
  async headersChanged(stories: readonly number[] | null, refresh: (() => Promise<void>) | null = null): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed) return null
    const { headers } = this.layout
    await refresh?.()
    const take = await headers.readAgain(stories, this.layout.laidOutSections(), refresh !== null)
    if (this.isDisposed) return null
    take()
    this.rebuildStrip()
    this.redrawHeaders()
    if (this.strip.length > 0) this.onDirtyMeasured?.(Promise.resolve({ fromPage: 1, toPage: this.laidOutPageCount() }))     // a host's thumbnails show them too
    this.isStalled = false
    void this.pump()
    return this.edits.then(() => this.cleanShown())
  }

  /** PagedLayout.hasOwnHeaders as the pages in the DOM were last drawn by. */
  private drawnWithOwnHeaders = false

  /** The headers and footers of the pages in the DOM as they are now, the text under them left alone; a page whose body is another now is laid out again. */
  private redrawHeaders(): void {
    this.drawnWithOwnHeaders = this.layout.hasOwnHeaders
    for (const [container, row] of [...this.attached]) {
      if (row >= this.strip.rowCount) continue
      // (an empty page has nothing but its header and footer)
      for (const blank of container.querySelectorAll<HTMLElement>('.paged-page-blank')) { this.mounted.delete(blank.dataset.pageKey!); blank.remove() }
      this.attachRow(row, container)
      for (const entry of this.rowEntries(row)) {
        if (this.strip.isBlank(entry) || this.strip.isGap(entry)) continue
        const element = this.mounted.get(this.pageKey(entry)), drawn = element && this.drawnPages.get(element)
        if (!element || !drawn || element.classList.contains('paged-page-loading')) continue           // (drawn with them when its blocks are here)
        const pages = this.entryPages(entry), pageIndex = this.strip.pageIndexAt(entry), geometry = pages.geometryAt(pageIndex)
        if (this.relaidIfOther(entry)) continue
        const section = this.entrySection(entry), number = this.strip.numberAt(entry), isExact = this.strip.isExact(entry), before = drawn.frame
        drawn.frame = this.addHeaderFooter(element, section, number, isExact, this.layout.isSectionFirst(pages.startAt(pageIndex)), geometry, before, this.measurer.decorationKey(geometry.bodyWidth))
        if (drawn.frame === before) continue
        const { elements } = drawn.frame, filled = this.fillFields(element, number, isExact, section)
        for (const part of elements) this.decorate(part)
        this.decorateFilled(element, filled.filter(field => !elements.some(part => part.contains(field))))
      }
    }
  }

  /** The page's body is none its section's headers and footers leave now: its blocks are laid out again as dirty ones are. */
  private relaidIfOther(entry: number): boolean {
    const pages = this.entryPages(entry), pageIndex = this.strip.pageIndexAt(entry)
    const isOther = !this.layout.headers.isKnownBody(this.layout.sections[this.entrySection(entry)]!, this.layout.isSectionFirst(pages.startAt(pageIndex)), pages.geometryAt(pageIndex))
    if (isOther) { const { first, end } = this.pageContent(entry); this.addDirty(first, Math.max(first, end - 1)) }
    return isOther
  }

  /**
   * Lays out the dirty blocks of the pages in the DOM: the pages from the reader's place on first, then those before them, each run of pages
   * that follow each other on its own. Never all the blocks between the first and the last: a host keeps the caret's page in the DOM wherever
   * the reader is. LibreOffice does: only the pages in the visible area are formatted, one whose top is at or below its bottom ends it
   * (layact.cxx SwLayAction::InternalAction, IsShortCut), the rest when idle (SwLayIdle). Pages that come into the DOM by it take their own (shownBlocks).
   * Called when the edits in line are laid out: the shown pages' blocks are numbered as laid out, and an edit that changes the count renumbers
   * them only when it is applied (the dirty ranges follow the new numbering already).
   */
  private async cleanShown(): Promise<{ fromPage: number; toPage: number } | null> {
    if (this.isDisposed || this.dirty.length === 0) return null
    const top = this.topBlock(), shown = this.shownRuns()
    const inOrder = [...shown.filter(span => span.end > top), ...shown.filter(span => span.end <= top)]
    const changes = (await Promise.all(inOrder.map(span => this.cleanDirty(span.from, span.end - 1)))).filter(change => change !== null)
    return changes.length === 0 ? null : { fromPage: Math.min(...changes.map(one => one.fromPage)), toPage: Math.max(...changes.map(one => one.toPage)) }
  }

  /** The blocks of the pages in the DOM, those of pages that follow each other as one span, in order. */
  private shownRuns(): BlockSpan[] {
    const spans: BlockSpan[] = []
    for (const element of this.mounted.values()) {
      const blocks = this.pageBlocks.get(element)
      if (blocks) spans.push(blocks)
    }
    return joinedSpans(spans)
  }

  /** An idle step is asked for (requestIdleCallback of the view's own window), or running. */
  private idleAsked = false
  /** Input came since the idle step was asked: the step waits for the next idle time (SwLayAction::IsInterrupt). */
  private inputSince = false
  private stopInputWatch: (() => void) | null = null
  /** Idle steps run (each lays out one dirty range): for the host's log and the tests. */
  idleSteps = 0
  /** The blocks the next idle step lays out: fitted to IDLE_STEP_BUDGET_MS by the steps before. */
  private idleStepBlocks = IDLE_STEP_FIRST_BLOCKS

  /**
   * Asks for an idle step while blocks are dirty (SwLayIdle: the layout finished when the application is idle). Input in the
   * view's window stops a step from starting (SwLayAction::IsInterrupt via SetInputType(VCL_INPUT_ANY)): it waits for the
   * next idle time, so a key press is never queued behind the layout of pages nobody sees.
   */
  private scheduleIdleLayout(): void {
    if (this.idleAsked || this.isDisposed || this.dirty.length === 0) return
    const view = this.document.defaultView
    if (!view) return
    this.idleAsked = true
    this.watchInput()
    this.inputSince = false
    const step = () => { void this.idleLayoutStep() }
    if (typeof view.requestIdleCallback === 'function') view.requestIdleCallback(step, { timeout: IDLE_STEP_TIMEOUT })
    else view.setTimeout(step, IDLE_STEP_FALLBACK_DELAY)
  }

  /** Input events seen while the watch was on: the background layout's pass under way gives way to them (PagedLayout.inputCount). */
  private inputs = 0

  /**
   * Watches input in the view's window while idle steps are wanted or the background layout runs. Input starts the quiet time
   * as a real edit does: a key that sends an edit to the service (Replace All, undo) is answered while the page is idle, and no
   * idle step or background pass is running when the answer comes (run 50644762009: idle steps of 50-60 ms ran in the service's
   * wait and delayed the answer 65-92 ms in Replace All rounds 2-3). SwLayIdle stops at input the same way (layact.cxx
   * SwLayIdle::SwLayIdle: SetInputType(VCL_INPUT_ANY & ~TIMER); SwLayAction::CheckIdleEnd: Application::AnyInput).
   */
  private watchInput(): void {
    const view = this.document.defaultView
    if (this.stopInputWatch || !view) return
    const onInput = () => { this.inputSince = true; this.inputs++; this.lastInputAt = performance.now() }
    const options = { capture: true, passive: true } as const
    for (const type of ['keydown', 'pointerdown', 'wheel'] as const) view.addEventListener(type, onInput, options)
    this.stopInputWatch = () => { for (const type of ['keydown', 'pointerdown', 'wheel'] as const) view.removeEventListener(type, onInput, options) }
  }

  /** Ends the background layout's wait for quiet input at once (the view is disposed). */
  private endPumpWait: (() => void) | null = null

  /**
   * The layout is nobody's wait: no jump waits for pages and every block in view is on a page. Only then does it give way to
   * input - scrolling past the laid-out end or to blocks on no page yet (isGapShown), or a jump, keeps it going, so they are laid out at once.
   */
  private isBackgroundLayout(): boolean {
    return this.waiters.length === 0 && !this.isGapShown()
  }

  /** A gap (pages not laid out yet) is in view, or the place where an edit's pages have not met those after them, or nothing is laid out. */
  private isGapShown(): boolean {
    this.rebuildStrip()
    if (this.strip.length === 0 || this.shownSeam() >= 0) return true
    return this.entriesInView().some(entry => this.strip.isGap(entry))
  }

  /** The first page in view that follows another run (PagedStrip.seams): blocks before it are on no page yet; -1: none. */
  private shownSeam(): number {
    if (this.layout.regions.length < 2) return -1
    this.rebuildStrip()
    if (this.strip.seams.length === 0) return -1
    return this.entriesInView().find(entry => this.strip.isSeam(entry)) ?? -1
  }

  /** The watch ends once no idle step is wanted and the background layout is done. */
  private unwatchInputWhenDone(): void {
    if (this.dirty.length > 0 || this.isPumping) return
    this.stopInputWatch?.()
    this.stopInputWatch = null
  }

  /** One idle step: the next dirty range (from the reader's place on, then before it) laid out, then the next step asked. */
  private async idleLayoutStep(): Promise<void> {
    if (this.isDisposed) return
    const quietFor = performance.now() - Math.max(this.lastRealEditAt, this.lastInputAt)
    if (quietFor < this.quietMs) {
      // a real edit just now: the next one (an undo, a redo, the next key) is likely soon and its own layout comes first -
      // the step waits until edits have been quiet that long (measured on GitHub: an idle pass started between Replace All
      // and undo / redo cost them 100+ ms)
      const view = this.document.defaultView
      if (view) { view.setTimeout(() => { this.idleAsked = false; this.scheduleIdleLayout() }, this.quietMs - quietFor); return }
    }
    if (this.inputSince || this.editsPending > 0) {
      // interrupted: asked again (input or an edit in line first; the step waits for the next idle time)
      this.idleAsked = false
      this.scheduleIdleLayout()
      return
    }
    const range = nextIdleRange(this.dirty, this.topBlock())
    const last = range ? Math.min(range.last, range.first + this.idleStepBlocks - 1) : -1
    const began = performance.now()
    try {
      if (range) {
        this.idleSteps++
        // a bounded step: a long dirty range (a refetch to the document's end) is laid out a part at a time, the rest left dirty
        await this.cleanDirty(range.first, last, 'idle')
      }
    } catch (error) {
      this.lastError = error
      console.error('PagedView: an idle layout step failed', { range, error })
    } finally {
      this.idleAsked = false
      if (range) {
        const took = performance.now() - began
        // the next step sized to the budget by this one's cost per block (a step over few blocks tells little: it only grows)
        const blocks = last - range.first + 1
        const fitted = Math.floor(blocks * IDLE_STEP_BUDGET_MS / Math.max(took, 1))
        if (blocks >= this.idleStepBlocks || fitted < this.idleStepBlocks)
          this.idleStepBlocks = Math.max(IDLE_STEP_MIN_BLOCKS, Math.min(IDLE_STEP_MAX_BLOCKS, fitted))
        // the live test's frame log: what ran in a long frame (set by the test rig only)
        if ((globalThis as { __pagedViewTimings?: boolean }).__pagedViewTimings)
          performance.measure(`paged idle step ${range.first}-${last}`, { start: began, end: began + took })
      }
    }
    if (this.dirty.length > 0) this.scheduleIdleLayout()
    else this.unwatchInputWhenDone()
  }

  /** The dirty blocks inside [from, to] taken out and measured again (one blocksChanged over their span), or null. */
  private cleanDirty(from: number, to: number, kind: 'dirty' | 'idle' = 'dirty'): Promise<{ fromPage: number; toPage: number } | null> {
    const { span, kept } = takeDirty(this.dirty, from, to)
    if (!span) return Promise.resolve(null)
    this.dirty = kept
    const changed = this.layOutBlocks(span.first, span.last, span.last, null, undefined, kind)
    this.onDirtyMeasured?.(changed)
    return changed
  }

  /** Told when pages over dirty blocks were measured again on being shown (the host drops their thumbnails). */
  onDirtyMeasured: ((changed: Promise<{ fromPage: number; toPage: number } | null>) => void) | null = null

  /** A page over blocks [from, end) was shown: its dirty blocks are measured again (after this drawing pass). */
  private shownBlocks(from: number, end: number): void {
    if (!this.dirty.some(range => range.last >= from && range.first < end)) return
    // the pages drawn in one pass are laid out together where they follow each other: one blocksChanged a run of them, not one a page
    this.shownDirty.push({ from, end })
    if (this.shownDirty.length > 1) return
    queueMicrotask(() => {
      const taken = joinedSpans(this.shownDirty)
      this.shownDirty = []
      if (!this.isDisposed) for (const span of taken) void this.cleanDirty(span.from, span.end - 1)
    })
  }
  private shownDirty: BlockSpan[] = []

  /** Draws the shown pages again (the host's marks changed: a new search). Nothing is measured again. */
  redraw(): void {
    for (const element of this.mounted.values()) element.remove()
    this.mounted.clear()
    for (const [container, row] of this.attached) this.attachRow(row, container)
  }

  /**
   * The page of a place in the text (`offset`: in the block's text) brought in, for a caret that goes there: a page the scroller has already is
   * left where it is, and so is the view when it was scrolled since. The caret's own line is the host's to bring into view, once drawn.
   * LibreOffice: viewsh.cxx SwViewShell::MakeVisible scrolls only for a rectangle that is not in VisArea. VS Code: viewLines.ts
   * _computeMinimumScrolling: a box in the viewport keeps the scroll position.
   * `sideOf`: whether a drawn page shows the place (0, or null: not known), or a page before it (-1) or after it (1) does. A page in a row cut over pages is
   * named by the smallest offset one of its cells goes on from (pagedMeasurer.ts splitStart), so the place of another cell may be on any page of the block.
   */
  async revealBlock(block: number, offset = 0, sideOf?: (page: HTMLElement) => number | null): Promise<void> {
    this.letGo()
    const jump = this.jump = { anchor: { block, offset, delta: 0 } }, place = this.viewPlace()
    do {
      await this.whenEdited()
      await this.whenLaidOut(jump.anchor.block)
      await this.hostRows
      if (this.isDisposed || !this.viewport || this.jump !== jump) { if (place) this.places.delete(place); return }
    } while (this.editsPending > 0)
    const isLeft = place !== null && !this.isWhereLeft(place)
    if (isLeft) { this.jump = null; return }
    if (this.viewport.isRowShown(this.rowPositionOf(jump.anchor).row)) this.jump = null
    else await this.showAnchor(jump.anchor)
    if (sideOf) await this.revealSide(jump.anchor, sideOf)
  }

  /**
   * From the page of `anchor` to the one of its block's pages that shows the place (`sideOf`: revealBlock): the pages the scroller has are asked first,
   * nothing drawn for them, then by halves over those left.
   */
  private async revealSide(anchor: ReadingAnchor, sideOf: (page: HTMLElement) => number | null): Promise<void> {
    this.rebuildStrip()
    const inputs = this.inputs, numbering = this.renumberingCount, { block } = anchor
    let at = this.entryOf(anchor), low = this.entryOf({ block, offset: 0, delta: 0 }), high = this.entryOf({ block, offset: Infinity, delta: 0 })
    for (;;) {
      const page: (HTMLElement & { filled?: Promise<void> }) | undefined = this.mounted.get(this.pageKey(at))
      if (page?.classList.contains('paged-page-loading')) await page.filled?.catch(() => {})
      // the reader moved, another place was asked for, or an edit numbers the pages anew: that one brings its own caret
      if (!page?.isConnected || this.isDisposed || this.jump || this.inputs !== inputs || this.editsPending > 0 || this.renumberingCount !== numbering) return
      const side = sideOf(page), start = { block: this.entryBlock(at), offset: this.entryOffset(at), delta: 0 }
      if (side === 0 && !this.viewport!.isRowShown(this.rowPositionOf(start).row)) await this.showAnchor(start)
      if (!side) return
      if (side < 0) high = at - 1; else low = at + 1
      if (low > high) return
      this.rebuildStrip()
      const middle = at = (low + high) >> 1
      for (let entry = low; entry <= high; entry++) if (this.mounted.has(this.pageKey(entry)) && (!this.mounted.has(this.pageKey(at)) || Math.abs(entry - middle) < Math.abs(at - middle))) at = entry
      if (!this.mounted.has(this.pageKey(at))) await this.showAnchor({ block: this.entryBlock(at), offset: this.entryOffset(at), delta: 0 })
    }
  }

  /** The pages in the DOM now (the host looks for what it marked in them). */
  shownPages(): HTMLElement[] { return [...this.mounted.values()] }

  /** The exact reading position: the page start at the top and the distance below it. The host saves it; `jumpToPosition` returns to it. */
  position(): ReadingAnchor | null { return this.captureAnchor() }

  /** Returns to a saved reading position exactly (waits until it is on a page). */
  async jumpToPosition(anchor: ReadingAnchor): Promise<void> {
    await this.showAnchor(knownAnchor(anchor))
  }

  /** The block at the top of the view (the host saves it as the reading position, and switches views there). */
  topBlock(): number {
    return this.captureAnchor()?.block ?? 0
  }

  /** The layout as it stands (the last pages' starts of each run, the gaps), read without building anything: for the host's log. */
  regionsTrail() {
    return {
      arrangement: this.stripSignature,
      blocks: this.layout.blockCount,
      editRetries: this.layout.editRetries,
      regions: this.layout.regions.map(region => {
        if (region.kind === 'gap') return { gap: [region.gap.first, region.gap.end] }
        const pages = region.run.pages, starts: string[] = []
        for (let i = Math.max(0, pages.length - 4); i < pages.length; i++) starts.push(`${pages.blockAt(i)}:${pages.offsetAt(i)}`)
        return { pages: pages.length, starts, next: region.run.next && `${region.run.next.block}:${region.run.next.offset}` }
      }),
    }
  }

  /** Test / host state: pages measured, regions, timings. */
  state() {
    this.rebuildStrip()
    const runs = this.layout.regions.filter(region => region.kind === 'run') as { kind: 'run'; run: PagedRun }[]
    return {
      zoom: this.zoom,
      regions: this.layout.regions.map(region => region.kind === 'run'
        ? { kind: 'run', pages: region.run.pages.length, first: region.run.pages.length > 0 ? region.run.pages.startAt(0) : undefined, next: region.run.next }
        : { kind: 'gap', first: region.gap.first, end: region.gap.end, estimatedPages: this.layout.estimatedPages(region.gap) }),
      measuredPages: runs.reduce((sum, region) => sum + region.run.pages.length, 0),
      pagesWithNotes: runs.reduce((sum, region) => {
        let withNotes = 0
        for (let i = 0; i < region.run.pages.length; i++) if (region.run.pages.notesAt(i).length > 0) withNotes++
        return sum + withNotes
      }, 0),
      estimatedTotalPages: this.totalPages(),
      isComplete: this.layout.isComplete,
      isIndexComplete: this.source.isIndexComplete(),
      weightPerPage: Math.round(this.layout.weightPerPage),
      measureMilliseconds: Math.round(this.layout.measureMilliseconds * 10) / 10,
      passes: this.layout.passes,
      keptBodyHeight: Math.round(this.layout.keptBodyHeight),
      // flows laid out with kept heights: compared with the whole flow, different (verifyKept), and how many there were
      keptChecks: { checked: this.layout.keptChecks[0], different: this.layout.keptChecks[1], ...this.layout.keptCounts },
      // pages that took nothing, ended by the layout itself: none where all is right
      endlessAt: this.layout.endlessAt,
      // page starts whose y0 was found without the probe and checked against it (verifyY0), and how many differed
      y0Checks: { checked: this.measurer.y0Checks[0], different: this.measurer.y0Checks[1] },
      // content laid out per page kept (1 = once), by cause: pass, fixpoint, lastLineGap, sectionCut, splitProbe, note; and with
      // every pass's last column counted whole
      measurementsPerPage: (({ total, byKind, columns }) => ({ total: Math.round(total * 1000) / 1000, byKind: byKind.map(v => Math.round(v * 1000) / 1000),
        columns: Math.round(columns * 1000) / 1000 }))(this.layout.measurementsPerPage()),
      mountedPages: this.mounted.size,
      blocksDrawn: { ...this.blocksDrawn },
      /** Layout passes measured for edits and refetches (planBlocksChanged), not the background layout's own. */
      editPasses: this.layout.editPasses,
      /** Blocks read again and not yet laid out again (blocksRefetched): laid out when a page over them is shown. */
      dirtyBlocks: this.dirty.reduce((sum, range) => sum + range.last - range.first + 1, 0),
      /** Edits and blocks read again that are being laid out now: no more dirty, and not in the pages yet. */
      editsPending: this.editsPending,
      hasLayoutWork: !this.isStalled && this.nextTask() !== null,
      nextTask: this.nextTask()?.label ?? null,
      isStalled: this.isStalled,
      lastError: this.lastError ? String(this.lastError) : null,
      visiblePages: this.visibleEntries().filter(entry => this.strip.isPage(entry)).map(entry => ({
        ordinal: this.strip.ordinalAt(entry) + 1, isExact: this.strip.isExact(entry), start: this.entryStart(entry),
        notes: this.entryPages(entry).notesAt(this.strip.pageIndexAt(entry)).length,
      })),
    }
  }

  /** Estimated total pages (exact once everything is measured). */
  totalPages(): number {
    this.rebuildStrip()
    const last = this.strip.length - 1
    if (last < 0) return 0
    const gap = this.strip.gapAt(last)
    return this.strip.ordinalAt(last) + (gap ? this.layout.estimatedPages(gap) : 1)
  }

  /**
   * Checks the pages in the DOM show what was measured: on each, the next page's first character is cut off (past the first
   * column, or below the body). Returns the pages that do not (empty = all consistent). For tests.
   */
  verifyMountedPages(): { block: number; offset: number; problem: string }[] {
    const problems: { block: number; offset: number; problem: string }[] = []
    const range = this.document.createRange()
    for (let entry = 0; entry < this.strip.length; entry++) {
      const run = this.strip.run(entry)
      if (!run) continue
      const pageIndex = this.strip.pageIndexAt(entry)
      const element = this.mounted.get(this.pageKey(entry))
      if (!element || element.classList.contains('paged-page-loading')) continue
      const next = pageIndex + 1 < run.pages.length ? run.pages.startAt(pageIndex + 1) : run.next
      if (!next || !isTextOffset(next.offset)) continue            // a place without text: nothing to check
      const body = element.querySelector<HTMLElement>('.paged-page-body')!
      const bodyRect = body.getBoundingClientRect()
      const block = body.querySelector<HTMLElement>(`.paged-block[data-block="${next.block}"]`)
      if (!block) continue
      let first: DOMRect | null = null
      for (const run of textNodes(block)) {
        if (next.offset < run.start || next.offset >= run.end || first) continue
        for (let i = next.offset - run.start; i < run.node.data.length && i < next.offset - run.start + 16; i++) {
          if (/[\s\p{M}]/u.test(run.node.data[i]!)) continue
          range.setStart(run.node, i); range.setEnd(run.node, i + 1)
          const rect = range.getBoundingClientRect()
          if (rect.width > 0 || rect.height > 0) { first = rect; break }
        }
      }
      if (first && first.left + first.width / 2 < bodyRect.right && first.top < bodyRect.bottom - 1) {
        problems.push({ ...run.pages.startAt(pageIndex), problem: `next page's first character (block ${next.block} offset ${next.offset}) is shown on this page` })
      }
    }
    return problems
  }

  // ── the work loop: the document is laid out whole, page after page from the start, one pass at a time ─────────

  private async pump(): Promise<void> {
    if (this.isPumping || this.isDisposed) return
    this.isPumping = true
    this.watchInput()
    try {
      for (;;) {
        // input just now: the next pass waits until input has been quiet IDLE_QUIET_MS, as the idle steps do (SwLayIdle stops at
        // input; a pass under way when it comes is given up once its blocks are read, PagedLayout.measurePass isInterrupted)
        // (a jump waiting for the layout is never held back: it asked for these pages)
        // an edit is input too: the key that made it came before the loop looked for input, and the passes over the rest of the document then ran in
        // front of the second key (live run 51730960776: 700 blocks, 41 ms, between the first two Enters)
        const quietFor = performance.now() - Math.max(this.lastInputAt, this.lastRealEditAt)
        const view = this.document.defaultView
        if (quietFor < this.quietMs && view && this.isBackgroundLayout()) {
          await new Promise<void>(resolve => {
            const timer = view.setTimeout(() => { this.endPumpWait = null; resolve() }, Math.min(this.quietMs - quietFor, PUMP_INPUT_CHECK_MS))
            this.endPumpWait = () => { view.clearTimeout(timer); this.endPumpWait = null; resolve() }
          })
          if (this.isDisposed) return
          continue
        }
        this.rebuildStrip()
        // (the growing index came to the document's first header: the pages shown lose the view's own numbers)
        if (this.drawnWithOwnHeaders !== this.layout.hasOwnHeaders) this.redrawHeaders()
        const task = this.isStalled ? null : this.nextTask()
        this.reportLayout()
        if (this.layout.regions[0]?.kind === 'run') this.resolveReady()
        if (!task) {
          // a stalled layout will not advance on its own: the jumps waiting for it go on with what is laid out
          if (this.isStalled) this.releaseWaiters()
          this.resolveReady()
          if (this.source.isIndexComplete()) break
          // an on-demand index still building: extend it (positions only - nothing is read for display), so the layout
          // and the progress grow to the whole document
          try { await this.source.scan(20000) } catch (error) { this.lastError = error; this.releaseWaiters(); break }
          if (this.isDisposed) return
          this.apply(() => { this.layout.refreshBlockCount(); return true })
          continue
        }
        let change: PagedChange | null = null, isOvertaken = false
        const { realEdits } = this
        try { change = await task() } catch (error) {
          // the pass's blocks changed while they were read (the host's staleFetch, or a real edit's splice): no failure, the pass is
          // made again (as planBlocksChanged does; layact.cxx SwLayIdle::SwLayIdle goes on until no page is invalid)
          isOvertaken = (error as { staleFetch?: unknown } | null)?.staleFetch === true || (isSupersededFetchError(error) && realEdits !== this.realEdits)
          if (!isOvertaken) this.lastError = error
        }
        if (this.isDisposed) return
        // (before the pass is in: the layout is not told as whole while they wait)
        this.provisionalRefetched()
        // the passes after an edit in another view take the place of pages it left, which the reader may be on: their text stays
        // (a pass before the gap only adds pages after all there are)
        const [first, following] = this.layout.regions
        const from = first?.kind === 'run' && following?.kind === 'run' ? first.run.next : null
        const reader = change && from && !this.held && this.viewport?.holdsText?.() ? this.readerText() : null
        // a task that changes nothing stalls the loop until a jump asks again (never spin on the same task)
        if (!isOvertaken && (!change || !this.apply(change))) {
          // (while the index builds it is asked again: a slow one did not grow while the pass waited for it. The jumps do not wait for that)
          if (this.source.isIndexComplete() || this.lastError) this.isStalled = true
          else this.releaseWaiters()
        }
        if (reader && from && reader.block >= from.block) await this.showReaderText(reader)
        else if (reader) this.places.delete(reader.place)
        await this.keepHeld()
        await new Promise(resolve => this.document.defaultView!.requestAnimationFrame(resolve))
        if (this.isDisposed) return
      }
    } finally {
      this.isPumping = false
      this.unwatchInputWhenDone()
    }
  }

  /**
   * Applies a measured change in one synchronous step. The pages before it never move (pages after them are added, or replace
   * those an edit left): the rows are published again and the host's scroller keeps the reader where they were.
   */
  private apply(change: PagedChange): boolean {
    const changed = change()
    if (changed) this.rebuildStrip()
    return changed
  }

  /**
   * The next pass of the run that starts at block 0 (the canonical page cuts) - or, while the place of blocks on no page yet is in
   * view, of the run that reaches them (as SwLayAction::InternalAction starts at the first visible page); null when the layout is done or
   * waits for the index.
   */
  private nextTask(): ((() => Promise<PagedChange | null>) & { label?: string }) | null {
    const first = this.layout.regions[0]
    if (!first || this.editsPending > 0) return null
    if (first.kind === 'gap') return Object.assign(() => this.layout.planStart(), { label: 'start' })
    const seam = this.shownSeam()
    const before = seam < 0 ? first : this.layout.regions[this.strip.regionAt(seam) - 1]!
    const run = before.kind === 'run' ? before.run : first.run
    if (run.next === null) return null
    // the index is still growing and the layout caught up with it: wait for more blocks (the loop scans)
    if (run.next.block >= this.layout.blockCount && !this.source.isIndexComplete()) return null
    return Object.assign(() => this.layout.planExtend(run), { label: `layout ${run.next.block}` })
  }

  // ── the strip: entries with their y (zoom 1); rebuilt only when the layout changed ─────────────────────────

  /** Pages per row for the current arrangement (one column: 1). */
  private pagesPerRow(): number {
    const perSpread = this.spread === 'none' ? 1 : 2
    if (this.isSideways()) return 1          // one row: the spread is just the next page along it
    if (this.scrollMode !== 'wrapped') return perSpread
    const room = (this.viewport?.size().width ?? 0) / this.zoom - this.pageGap
    const fits = Math.max(1, Math.floor(room / (Math.max(1, this.maxPageWidth) + this.pageGap)))
    return perSpread === 2 ? Math.max(2, fits - (fits % 2)) : fits
  }

  /** The arrangement a strip was built for: changes when the mode, the spread or (wrapped) the pages per row change. */
  private arrangementSignature(): string {
    return `${this.scrollMode}|${this.spread}|${this.scrollMode === 'wrapped' ? this.pagesPerRow() : 0}`
  }

  /** A blank page's paper: the block whose page geometry it takes (its page's start for the parity blank). */
  private blankPaper(entry: number): number {
    const block = this.entryBlock(entry)
    return this.strip.blankIndex(entry) === STRIP_NONE ? block : this.stripBuilder.blankPaperAt(block, this.entryOffset(entry))
  }

  /** The page list of a page or blank entry (a blank's is the run of the page it stands before). */
  private entryPages(entry: number): PagedPageList {
    return (this.strip.regions[this.strip.regionAt(entry)] as { kind: 'run'; run: PagedRun }).run.pages
  }

  /** The block an entry starts in: a page's (or its blank's) start block, or a gap's first block. */
  private entryBlock(entry: number): number { return this.strip.blockAt(entry) }

  /** The offset an entry starts at in its block (0 for a gap). */
  private entryOffset(entry: number): number { return this.strip.offsetAt(entry) }

  /** The section of an entry (an empty page before a section's first page: the section before). */
  private entrySection(entry: number): number {
    const block = this.entryBlock(entry)
    if (this.strip.blankIndex(entry) !== STRIP_NONE) return this.stripBuilder.blankSectionAt(block, this.entryOffset(entry))
    return sectionIndexAt(this.layout.sections, block)
  }

  /** An entry's extent along the scrolling axis (zoom 1). */
  private entryHeight(entry: number): number { return this.strip.extentAt(entry) }

  private entryWidth(entry: number): number { return this.strip.widthAt(entry) }

  /** An entry's left edge in the strip (zoom 1): centred in one column; in rows, from its row, the first page at the right in a right-to-left document. */
  private entryX(entry: number): number {
    const strip = this.strip
    const { arrangement, width } = strip
    if (arrangement.isSideways) return 0
    if (arrangement.perRow === 1 || strip.isGap(entry)) return (width - this.entryWidth(entry)) / 2
    const row = strip.rowOf(entry), first = strip.rowStart(row), end = strip.rowEnd(row)
    const gap = this.pageGap
    const lone = arrangement.isFirstLone && row === 0            // the other slot stays empty, as a book opened at its first page
    const full = this.rowWidth(first, end, lone)
    let x = (width - full) / 2
    if (lone) return this.source.isRightToLeft ? x : x + this.entryWidth(first) + gap
    if (this.source.isRightToLeft) {
      let right = x + full
      for (let i = first; i < end; i++) { const w = this.entryWidth(i); if (i === entry) return right - w; right -= w + gap }
    } else {
      for (let i = first; i < end; i++) { if (i === entry) return x; x += this.entryWidth(i) + gap }
    }
    return x
  }

  /** The width of row [first, end): its entries and the gaps between them; a lone first page keeps its partner's slot. */
  private rowWidth(first: number, end: number, loneSlot: boolean): number {
    let sum = 0
    for (let i = first; i < end; i++) sum += this.entryWidth(i)
    return sum + this.pageGap * (end - first - 1 + (loneSlot ? 1 : 0)) + (loneSlot ? this.entryWidth(first) : 0)
  }

  /** Where an entry starts in the document, as a fresh object: a page's (or its blank's) start, or a gap's first block. */
  private entryStart(entry: number): PageStart {
    return this.strip.isGap(entry) ? blockStart(this.entryBlock(entry)) : this.entryPages(entry).startAt(this.strip.pageIndexAt(entry))
  }

  /** True when an entry starts inside a table at a row boundary after its repeated header rows. */
  private entryRepeatsHeader(entry: number): boolean {
    return !this.strip.isGap(entry) && this.entryPages(entry).repeatsHeaderAt(this.strip.pageIndexAt(entry))
  }

  /** The first measured page (not a blank) in the strip, or -1. */
  private firstPageEntry(): number {
    for (let i = 0; i < this.strip.length; i++) if (this.strip.isPage(i)) return i
    return -1
  }

  /**
   * Changes how the pages are arranged (one column / wrapped / snapping / sideways; one page or two side by side): the rows
   * are a new list (PagedViewport.rowsReplaced, from the reading position), and arrangement() tells the host's scroller how
   * to list them.
   */
  setArrangement(scrollMode: PagedScrollMode, spread: PagedSpreadMode): void {
    if (scrollMode === this.scrollMode && spread === this.spread) return
    this.rebuildStrip()                                         // the strip the reader is looking at: the position is read from it
    this.scrollMode = scrollMode
    this.spread = spread
    this.rebuildStrip()
    if (!this.isSideways()) this.centreColumn()
    this.fittedStripWidth = -1
    this.applyFit()
  }

  /** Builds the strip again when the layout or the arrangement changed, and publishes the rows (publishRows). */
  private rebuildStrip(): void {
    this.layout.refreshBlockCount()
    const signature = this.arrangementSignature()
    const isNewArrangement = this.stripSignature !== signature
    if (this.stripVersion === this.layout.version && (this.stripHeaders === this.layout.headers.version || this.layout.headers.isReading) && !isNewArrangement) {
      if (this.rowsZoom !== this.zoom) this.publishRows(false, null)     // a zoom: the same rows, other sizes
      return
    }
    // a new arrangement keeps the reading position: read from the rows the reader is looking at, before they change
    const anchor = isNewArrangement && this.rowList.count > 0 ? this.captureAnchor(false) : null
    this.stripSignature = signature
    const { headers } = this.layout
    let strip = this.stripBuilder.build()
    // a page that came to the other side of the sheet, or whose header or footer changed its height: laid out again from there on
    const wrong = headers.isReading ? -1 : this.stripBuilder.firstWrongBody(strip, headers.version)
    this.stripHeaders = headers.isReading ? -1 : headers.version
    if (wrong >= 0) {
      this.layout.cutBefore(strip.run(wrong)!, strip.pageIndexAt(wrong))
      strip = this.stripBuilder.build()
    }
    this.stripVersion = this.layout.version
    this.maxPageWidth = strip.widest                            // wrapped rows are counted with it
    const perRow = this.pagesPerRow()
    this.stripIsRightToLeftRow = this.scrollMode === 'horizontal-rtl'
    strip.arrange({ isSideways: this.isSideways(), perRow, isFirstLone: this.spread === 'single-first' && perRow > 1 }, this.layout.isLaidOutToEnd)
    this.strip = strip
    this.stripSignature = this.arrangementSignature()
    this.publishRows(isNewArrangement, anchor)
    // a wider page found by the layout, or the first page laid out: the fit is made again (after this rebuild, not inside it)
    if (this.fit && this.fittedStripWidth !== this.strip.width && strip.length > 0) queueMicrotask(() => this.applyFit())
  }

  /** The estimated number of the page that will hold `block`, one of the blocks [first, end) on no page yet, when a section up to it numbers its pages anew; null: none does. */
  private numberSinceRestart(first: number, end: number, block: number): number | null {
    const restart = this.stripBuilder.lastRestart(first, block + 1)
    if (restart < 0) return null
    const { firstBlockIndex, pageNumberStart } = this.layout.sections[restart]!
    return pageNumberStart + Math.min(Math.max(0, this.layout.pagesBetween(firstBlockIndex, end) - 1), Math.floor(this.layout.weight(firstBlockIndex, block) / this.layout.weightPerPage))
  }

  /** The estimated number of the page that will hold `start`, when it is between two runs, on no page yet (PagedStrip.seams). */
  private numberInSeam(start: PageStart): { number: number; isExact: boolean; section: number } | null {
    const seam = this.strip.seamAt(start)
    if (!seam) return null
    return { number: this.numberSinceRestart(seam.from.block, seam.to.block, start.block)
        ?? seam.number + Math.min(Math.max(0, seam.pages - 1), Math.floor(this.layout.weight(seam.from.block, start.block) / this.layout.weightPerPage)),
      isExact: false, section: sectionIndexAt(this.layout.sections, start.block) }
  }

  /** The printed page number of the page holding `block` (estimated where it is on no page yet). */
  private numberAtBlock(block: number): { number: number; isExact: boolean; section: number } {
    this.rebuildStrip()
    const strip = this.strip
    const unlaid = this.numberInSeam(blockStart(block))
    if (unlaid) return unlaid
    let low = 0, high = strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      // the page where the block starts: a page that starts inside it (offset > 0, or a table page repeating its header rows,
      // whose offset can be 0) holds its continuation, not its start
      const startBlock = this.entryBlock(middle)
      if (startBlock < block || (startBlock === block && this.entryOffset(middle) === 0 && !this.entryRepeatsHeader(middle))) { found = middle; low = middle + 1 } else high = middle - 1
    }
    if (strip.length === 0) return { number: 1, isExact: false, section: 0 }
    const gap = strip.gapAt(found)
    if (gap) {
      const fraction = this.layout.weight(gap.first, block) / Math.max(1, this.layout.weight(gap.first, gap.end))
      return { number: this.numberSinceRestart(gap.first, gap.end, block) ?? strip.numberAt(found) + Math.floor(fraction * this.layout.estimatedPages(gap)),
        isExact: false, section: this.entrySection(found) }
    }
    return { number: strip.numberAt(found), isExact: strip.isExact(found), section: this.entrySection(found) }
  }

  /**
   * The printed page number of the page holding bookmark `name` in block `block`: the bookmark's place in the block's text
   * (its span.bookmark marker, as every reader writes it) when the block is at hand, so a bookmark in a paragraph's later
   * part on the next page gives that page (Word's PAGEREF: the page of the bookmark); else the page where the block starts.
   */
  /** A bookmark's offset in its block's text (0 = none or at the start), parsed once per block HTML (each page build asks again). */
  private readonly bookmarkOffsets = new Map<string, { html: string; offset: number }>()
  private bookmarkOffset(block: number, name: string, html: string): number {
    const key = `${block}|${name}`
    const known = this.bookmarkOffsets.get(key)
    if (known && known.html === html) return known.offset
    const holder = this.document.createElement('div')
    holder.innerHTML = html
    // ids are "bookmark-" + the name percent-escaped by .NET (Uri.EscapeDataString), compared decoded
    const decoded = (id: string) => { try { return decodeURIComponent(id.slice('bookmark-'.length)) } catch { return null } }
    const marker = [...holder.querySelectorAll<HTMLElement>('span.bookmark[id^="bookmark-"]')].find(span => decoded(span.id) === name)
    // the marker's offset: the text before it, counted as the measurer counts a page's start offset
    const before = marker ? textNodes(holder).filter(run => run.node.compareDocumentPosition(marker) & Node.DOCUMENT_POSITION_FOLLOWING) : []
    const text = before.length === 0 ? 0 : before[before.length - 1]!.end
    // a page can begin with a picture beside the text before it (placeOffset): a bookmark right after that text and before the picture stands on the page before
    const isBeforePicture = marker !== undefined && text > 0 && isPictureNext(marker, 1) && !isPictureNext(marker, -1)
    const offset = isBeforePicture ? text - 0.5 : text
    if (this.bookmarkOffsets.size >= 2000) this.bookmarkOffsets.clear()
    this.bookmarkOffsets.set(key, { html, offset })
    return offset
  }

  private numberAtBookmark(block: number, name: string): { number: number; isExact: boolean; section: number } {
    const html = this.cache.peek(block)?.html
    if (!html) return this.numberAtBlock(block)
    const offset = this.bookmarkOffset(block, name, html)
    if (offset === 0) return this.numberAtBlock(block)
    this.rebuildStrip()
    const strip = this.strip
    const unlaid = this.numberInSeam({ block, offset, y0: 0 })
    if (unlaid) return unlaid
    let low = 0, high = strip.length - 1, found = -1
    while (low <= high) {
      const middle = (low + high) >> 1
      const startBlock = this.entryBlock(middle), startOffset = this.entryOffset(middle)
      const isBefore = startBlock < block || (startBlock === block && startOffset <= offset)
      if (isBefore) { found = middle; low = middle + 1 } else high = middle - 1
    }
    // the bookmark is inside a gap (not measured) or before any page: the block's page, estimated as before
    if (found < 0 || strip.isGap(found) || this.entryBlock(found) !== block) return this.numberAtBlock(block)
    return { number: strip.numberAt(found), isExact: strip.isExact(found), section: this.entrySection(found) }
  }

  /** Pages of section `section` (estimated where it is not measured). */
  private sectionPages(section: number): number {
    const sections = this.layout.sections
    const sectionStart = sections[section]!.firstBlockIndex, sectionEnd = sections[section + 1]?.firstBlockIndex ?? Number.MAX_SAFE_INTEGER
    let pages = 0
    const { strip } = this, end = strip.laidOutEnd, gap = strip.gapAt(end)
    if (gap) pages += this.layout.estimatedPages({ first: Math.max(gap.first, sectionStart), end: Math.min(gap.end, sectionEnd) })
    // the entries are in the sections' order
    const before = (next: number) => Math.min(end, strip.firstEntry(entry => this.entrySection(entry) >= next))
    pages += before(section + 1) - before(section)
    for (const { from, to } of this.strip.seams) pages += Math.max(0, this.layout.pagesBetween(Math.max(from.block, sectionStart), Math.min(to.block, sectionEnd)))
    return Math.max(1, pages)
  }

  /** The part of the strip in view (strip y, zoom 1): from the host's scroller's first row shown. */
  private viewRange(): [number, number] {
    const size = this.viewport?.size() ?? { width: 0, height: 0 }
    const length = (this.isSideways() ? size.width : size.height) / this.zoom
    const at = this.viewport?.firstVisible() ?? null
    const { strip } = this
    if (!at || strip.rowCount === 0) return [0, length]
    const row = Math.min(at.row, strip.rowCount - 1)
    const top = strip.rowTop(row) + at.offset / this.zoom
    return [top, top + length]
  }

  /** The last entry starting at or above `y`; of pages side by side the row's first. */
  private entryAt(y: number): number {
    const { strip } = this
    const found = Math.max(0, strip.firstEntry(entry => strip.yAt(entry) > y) - 1)
    return strip.length === 0 ? 0 : strip.rowStart(strip.rowOf(found))
  }

  /** The entries of the rows in view, every page of a row (they share its y). */
  private entriesInView(): number[] {
    const [top, bottom] = this.viewRange()
    const result: number[] = []
    for (let i = this.entryAt(top); i < this.strip.length && (result.length === 0 || this.strip.yAt(i) <= bottom); i++) result.push(i)
    return result
  }

  /** The entries in view (their indices). */
  private visibleEntries(): number[] {
    const [top, bottom] = this.viewRange()
    return this.entriesInView().filter(i => this.strip.yAt(i) <= bottom && this.strip.yAt(i) + this.entryHeight(i) >= top)
  }

  /** The reading position at the top of the view; `rebuild: false` reads it from the strip as it is (a resize changed what the strip would be). */
  private captureAnchor(rebuild = true): ReadingAnchor | null {
    if (rebuild) this.rebuildStrip()
    if (this.strip.length === 0) return null
    const [top] = this.viewRange()
    const entry = this.entryAt(top)
    const strip = this.strip
    const gap = strip.gapAt(entry)
    if (!gap) return { block: this.entryBlock(entry), offset: this.entryOffset(entry), delta: strip.isBlank(entry) ? 0 : top - strip.yAt(entry) }
    const fraction = Math.min(1, Math.max(0, (top - strip.yAt(entry)) / this.entryHeight(entry)))
    return { block: this.layout.blockAtFraction(gap, fraction), offset: 0, delta: 0 }
  }

  /** The strip entry (a page, a blank one, a gap) `anchor` is on, the last one that begins at or before it: binary search by document position. */
  private entryOf(anchor: ReadingAnchor): number {
    let low = 0, high = this.strip.length - 1, found = 0
    while (low <= high) {
      const middle = (low + high) >> 1
      const startBlock = this.entryBlock(middle)
      const order = startBlock !== anchor.block ? startBlock - anchor.block : this.entryOffset(middle) - anchor.offset
      if (order <= 0) { found = middle; low = middle + 1 } else high = middle - 1
    }
    return found
  }

  /** The strip y (zoom 1) of a reading anchor. */
  private anchorY(anchor: ReadingAnchor): number {
    if (this.strip.length === 0) return 0
    const strip = this.strip, found = this.entryOf(anchor)
    const y = strip.yAt(found), height = this.entryHeight(found)
    const gap = strip.gapAt(found)
    if (gap) {
      const block = Math.min(Math.max(anchor.block, gap.first), gap.end)
      const fraction = this.layout.weight(gap.first, block) / Math.max(1, this.layout.weight(gap.first, gap.end))
      return y + Math.min(1, fraction) * height
    }
    const isSame = this.entryBlock(found) === anchor.block && this.entryOffset(found) === anchor.offset
    return y + (isSame ? Math.min(Math.max(0, anchor.delta), height) : 0)
  }

  // ── the rows the host's scroller shows: the laid-out strip's leaves ───────────────────────────────────────

  /** How many rows there are (the laid-out pages' rows: they grow as the layout goes). */
  get rowCount(): number { this.rebuildStrip(); return this.rowList.count }

  /** The sizes of rows [first, end) along the scrolling axis at the zoom (CSS px, whole pixels). A host lists them once: what changes after is told (PagedViewport.rowsChanged). */
  rowSizes(first = 0, end = this.rowCount): number[] { this.rebuildStrip(); return this.rowList.sizes(first, end) }

  /** A row's size across the scrolling axis at the zoom (CSS px): every row is as wide (as tall, sideways) as the strip. */
  rowCrossSize(): number {
    this.rebuildStrip()
    return Math.ceil((this.strip.arrangement.isSideways ? this.strip.height : this.strip.width) * this.zoom)
  }

  /** How far into a row its pages start (CSS px at the zoom): a page-at-a-time scroller comes to rest there, not at the gap above. */
  rowLead(): number { return Math.round(this.pageGap * this.zoom) }

  /**
   * Lists the rows of the strip just built and tells the host: a new list (`isNewArrangement`, at `anchor`), else the one
   * run of rows that changed. Only pages laid out are rows (the estimate of the rest is not shown: the rows grow).
   */
  private publishRows(isNewArrangement: boolean, anchor: ReadingAnchor | null): void {
    const change = this.rowList.publish(this.strip, this.zoom)
    this.rowsZoom = this.zoom
    if (!this.viewport) return
    if (isNewArrangement) this.viewport.rowsReplaced(anchor ? this.rowPositionOf(anchor) : { row: 0, offset: 0 }, this.rowList.sizes(0, this.rowList.count))
    else {
      // the host keeps the elements of the rows after the change and moves only their numbers (rowsChanged): so do the ones drawn here
      const delta = change.inserted - change.removed, changeEnd = change.at + change.removed
      if (change.removed > 0 || change.inserted > 0) for (const [container, row] of [...this.attached]) {
        if (row >= changeEnd) this.attached.set(container, row + delta)
        else if (row >= change.at) this.attached.delete(container)
      }
      // a place whose row goes: looked at before the host moves, and taken again where the host held the view instead
      const lost: ViewPlace[] = []
      for (const place of this.places) if (place.row !== null && place.row >= change.at) {
        if (place.row < changeEnd) {
          const shown = this.viewport.firstVisible()
          if (!shown || shown.row !== place.row || Math.abs(shown.offset - place.offset) > PLACE_TOLERANCE_PX) place.isScrolled = true
          lost.push(place)
        }
        place.row = place.row >= changeEnd ? place.row + delta : null
      }
      this.hostRows = this.viewport.rowsChanged(change)
      if (lost.length > 0) void Promise.resolve(this.hostRows).then(() => {
        for (const place of lost) if (place.row === null && this.places.has(place)) Object.assign(place, this.viewport!.firstVisible())
      })
    }
  }

  /** Where strip y `y` (zoom 1) is in the rows: the row holding it and the CSS px into it (the strip's top: row 0, 0). */
  private rowPositionAt(y: number): { row: number; offset: number } {
    const { strip } = this
    if (strip.rowCount === 0 || y <= this.pageGap) return { row: 0, offset: 0 }
    const row = strip.rowAt(y)
    const offset = Math.round((y - strip.rowTop(row)) * this.zoom)
    return { row, offset: Math.max(0, Math.min(offset, this.rowList.sizeOf(row) - 1)) }
  }

  /** The row and the px into it of a reading position (the document's start: the strip's top). */
  private rowPositionOf(anchor: ReadingAnchor): { row: number; offset: number } {
    this.rebuildStrip()
    if (anchor.block === 0 && anchor.offset === 0 && anchor.delta === 0) return { row: 0, offset: 0 }
    return this.rowPositionAt(this.anchorY(anchor))
  }

  /** Shows strip y `y` (zoom 1) at the top of the view. */
  private async showY(y: number): Promise<void> {
    if (!this.viewport || this.isDisposed) return
    const { row, offset } = this.rowPositionAt(y)
    this.jump = null
    this.letGo()
    await this.viewport.showRow(row, offset)
  }

  /** The edits announced are in the layout: until then its pages carry the numbers from before them. */
  private async whenEdited(): Promise<void> {
    while (this.editsPending > 0 && !this.isDisposed) await this.edits
  }

  /** The jump under way: a place in the text (its block moves with the numbering), not a row. The newest one counts. */
  private jump: { anchor: ReadingAnchor } | null = null

  /**
   * Shows a reading position at the top of the view, once it is on a page (whenLaidOut: after an edit pages before it may still be laid out). The rows can change while the host brings the
   * row in: then the place is another row now, and that one is shown, until the place is at the top or the reader gives input. VS Code:
   * viewLines.ts onRevealRangeRequest works the scroll position out at once, its lines being at hand; what must wait for a render keeps the
   * model range, not a pixel (_horizontalRevealRequest), and a scroll drops it (onScrollChanged). LibreOffice: the view goes to the
   * cursor, a place in the text (crsrsh.cxx SwCursorShell::MakeSelVisible).
   */
  private async showAnchor(anchor: ReadingAnchor): Promise<void> {
    const jump = this.jump = { anchor }
    for (;;) {
      await this.whenEdited()
      await this.whenLaidOut(jump.anchor.block)
      if (this.isDisposed || !this.viewport || this.jump !== jump) return
      const { row, offset } = this.rowPositionOf(jump.anchor), inputs = this.inputs
      this.letGo()
      await this.viewport.showRow(row, offset)
      await this.hostRows
      if (this.isDisposed || this.jump !== jump) return
      if (this.editsPending > 0) continue
      const now = this.rowPositionOf(jump.anchor)
      // where it was asked for (shown there, or a later landing of the host's took its place), or the reader moved on
      if ((now.row === row && now.offset === offset) || this.inputs !== inputs) break
    }
    this.jump = null
    this.holdShown(jump.anchor)
  }

  /** Places in the view held across changes of the rows: their row numbers move with them (publishRows). */
  private readonly places = new Set<ViewPlace>()
  /** Until the host has the rows last told in place (PagedViewport.rowsChanged). */
  private hostRows: void | Promise<void> = undefined

  /** Where the view is now, watched until isWhereLeft is asked. */
  private viewPlace(): ViewPlace | null {
    const shown = this.viewport?.firstVisible()
    if (!shown) return null
    const place = { row: shown.row, offset: shown.offset, inputs: this.inputs }
    this.places.add(place)
    return place
  }

  /**
   * The view is where it was at `place`, the rows come and gone meanwhile counted: nobody scrolled it - no wheel, no scroll bar held
   * down, no touch gone on, not the host. VS Code: viewModelImpl.ts viewLayout.onDidScroll drops the viewport start it held
   * (_viewportStart.invalidate) at any scroll, whoever made it.
   */
  private isWhereLeft(place: ViewPlace): boolean {
    this.places.delete(place)
    const shown = this.viewport?.firstVisible()
    if (!shown || place.isScrolled) return false
    if (place.row === null) return this.inputs === place.inputs       // its row gone in this very tick: input is all that is known
    const { strip } = this
    const start = (row: number) => strip.rowCount === 0 ? 0 : strip.rowTop(Math.min(row, strip.rowCount - 1)) * this.zoom
    return Math.abs(start(shown.row) + shown.offset - start(place.row) - place.offset) <= PLACE_TOLERANCE_PX
  }

  /**
   * The first block that starts in view, and where: px from the view's top. None does (a paragraph longer than the window), or the
   * rows run sideways: the start of the first page in view, whose page is held.
   */
  private readerText(): ReaderText | null {
    const place = this.viewPlace()
    const container = place && [...this.attached].find(([, row]) => row === place.row)?.[0]
    if (!place || !container) { if (place) this.places.delete(place); return null }
    const top = container.getBoundingClientRect().top + place.offset, bottom = top + this.viewport!.size().height
    if (!this.strip.arrangement.isSideways) {
      let found: { block: number; top: number } | null = null
      for (const [element] of [...this.attached].sort((a, b) => a[1] - b[1])) {
        if (element.getBoundingClientRect().bottom <= top) continue
        for (const block of element.querySelectorAll<HTMLElement>('.paged-block[data-block]')) {
          const at = this.blockTop(block)
          if (at !== null && at >= top - 1 && at < bottom && (!found || at - top < found.top)) found = { block: Number(block.dataset.block), top: at - top }
        }
        if (found) return { ...found, offset: 0, place }
      }
    }
    const start = this.pageBlocks.get(container.querySelector<HTMLElement>('.paged-page')!)?.start
    if (!start) this.places.delete(place)
    return start ? { block: start.block, offset: start.offset, top: null, place } : null
  }

  /** Where a drawn block starts on the screen; null when that is on another page (the page's flow goes on past its column). */
  private blockTop(block: HTMLElement): number | null {
    const body = block.closest<HTMLElement>('.paged-page-body')?.getBoundingClientRect()
    const rect = block.getClientRects()[0]
    return !body || !rect || rect.left >= body.right || rect.right <= body.left || rect.top < body.top - 1 || rect.top >= body.bottom ? null : rect.top
  }

  /**
   * `reader` where it was in the view, in the turn its page is drawn (no frame shows it elsewhere), unless the view was scrolled
   * since. Only pages of the layout as it is now count: one still shown until its replacement is filled has the numbers from before.
   */
  private async showReaderText(reader: ReaderText): Promise<void> {
    const viewport = this.viewport
    await this.hostRows
    if (this.isDisposed || !viewport || !this.isWhereLeft(reader.place)) return
    const anchor = { block: reader.block, offset: reader.offset, delta: 0 }
    if (reader.top === null) {
      const { row } = this.rowPositionOf(anchor), shown = viewport.firstVisible()
      if (shown && shown.row !== row) { this.letGo(); await viewport.showRow(row, shown.offset) }
      return
    }
    for (let tries = 0; tries < 3; tries++) {
      const shown = viewport.firstVisible()
      const container = shown && [...this.attached].find(([, row]) => row === shown.row)?.[0]
      if (this.isDisposed || !shown || !container) return
      const page = [...this.mounted.values()].find((element: HTMLElement & { filled?: Promise<void> }) => {
        const blocks = this.pageBlocks.get(element)
        return blocks && reader.block < blocks.end && (reader.block > blocks.start.block || (reader.block === blocks.start.block && blocks.start.offset === 0))
          && (blocks.next.block > reader.block || (blocks.next.block === reader.block && blocks.next.offset > 0))
      }) as (HTMLElement & { filled?: Promise<void> }) | undefined
      // its page is not among the rows drawn: that row first
      if (!page) { await this.showY(this.anchorY(anchor)); await this.hostRows; continue }
      if (page.classList.contains('paged-page-loading')) await page.filled?.catch(() => {})
      const at = [...page.querySelectorAll<HTMLElement>(`.paged-block[data-block="${reader.block}"]`)].map(block => this.blockTop(block)).find(at => at !== null)
      if (at === undefined || at === null) return
      const moved = at - container.getBoundingClientRect().top - shown.offset - reader.top
      if (Math.abs(moved) > 1) await this.showY(Math.max(0, this.strip.rowTop(shown.row) + (shown.offset + moved) / this.zoom))
      return
    }
  }

  /** The position a jump showed while the layout goes on (after an edit): shown again when a pass or an idle step moves it, until the view is scrolled or the layout is done. */
  private held: { anchor: ReadingAnchor; place: ViewPlace } | null = null
  private holdShown(anchor: ReadingAnchor | null): void {
    this.letGo()
    const place = !anchor || this.isDisposed || (this.layout.isComplete && this.dirty.length === 0) ? null : this.viewPlace()
    this.held = anchor && place ? { anchor, place } : null
  }

  private letGo(): void {
    if (this.held) this.places.delete(this.held.place)
    this.held = null
  }

  /** The held position's block by the numbering after an edit (one the edit took: the last that replaced it). */
  private renumberHeld(first: number, oldLast: number, newLast: number): void {
    const held = this.held
    if (!held) return
    held.anchor = renumberedAnchor(held.anchor, first, oldLast, newLast)
  }

  /** After a pass was applied and drawn: the held position back at the top if it moved. */
  private async keepHeld(): Promise<void> {
    const viewport = this.viewport
    if (!this.held || !viewport) return
    await this.hostRows
    const held = this.held
    if (!held || this.isDisposed) return
    if (!this.isWhereLeft(held.place)) { this.letGo(); return }
    const wanted = this.rowPositionOf(held.anchor), shown = viewport.firstVisible()
    if (!shown || shown.row !== wanted.row || Math.abs(shown.offset - wanted.offset) > 1) await viewport.showRow(wanted.row, wanted.offset)
    // another jump meanwhile holds its own
    if (this.held === held) this.holdShown(held.anchor)
  }

  /** Resolves once there are `end` rows, or no more are to come (the host's scroller asks for rows past the last). */
  whenRows(end: number): Promise<void> {
    return this.waitUntil(() => { this.rebuildStrip(); return this.rowList.count >= end || this.layout.isLaidOutToEnd })
  }

  // ── pages: only the pages of the rows the host shows are in the DOM ──────────────────────────────────────

  private pageKey(entry: number): string {
    const pages = this.entryPages(entry), pageIndex = this.strip.pageIndexAt(entry)
    // mirrored margins, headers of odd and even pages: a page whose number changes parity (an estimate made exact, a page more before it) is drawn again, on its other side and
    // with its other header (its blocks stand where they still fit: pagesDrawnAgain)
    const section = this.layout.sections[this.entrySection(entry)], number = this.strip.numberAt(entry)
    const side = (section?.hasMirrorMargins ? `:${number % 2}` : '')
      + (section?.hasEvenAndOddHeaders ? this.layout.headers.isEvenPage(section, number, pages.geometryAt(pageIndex)) ? ':even' : ':odd' : '')
    return `page:${pages.blockAt(pageIndex)}:${pages.offsetAt(pageIndex)}:${pages.bodyHeightAt(pageIndex) + pages.lastLineGapAt(pageIndex)}:${pages.geometryAt(pageIndex).key}${side}${pages.endsAtNextAt(pageIndex) ? ':ends' : ''}${pages.beginsAnewAt(pageIndex) ? ':anew' : ''}${pages.leavesObjectsAt(pageIndex) ? ':under' : ''}`
  }

  /** The block a drawn page ends before (pageContent drawnEnd), -1 where it ends inside one by its height, the place where it ends there before a floating object's line. */
  private readonly drawnTo = new WeakMap<HTMLElement, number | string>()
  private endsBefore(entry: number): number | string {
    const pages = this.entryPages(entry), pageIndex = this.strip.pageIndexAt(entry), next = pageIndex + 1 < pages.length ? pages.startAt(pageIndex + 1) : this.strip.run(entry)?.next
    return next?.offset === 0 ? next.block : next && (pages.endsAtNextAt(pageIndex) || next.handsOnRow !== undefined) ? `${next.block}:${next.offset}:${next.handsOnRow ?? ''}${next.leavesObjects ? ':under' : ''}` : -1
  }

  /**
   * The page's geometry on its side: with mirrored margins an even page (a left page) has the left and right margins swapped
   * (LibreOffice PageStyleLayout_MIRRORED from w:mirrorMargins, writerfilter PropertyMap.cxx:1919-1921 and 1558-1571), so the
   * text area moves; its width, and so the layout, stay the same.
   */
  private sideGeometry(geometry: PageGeometry, section: number, number: number): PageGeometry {
    if (!this.layout.sections[section]?.hasMirrorMargins || number % 2 !== 0) return geometry
    return { ...geometry, bodyLeft: geometry.pageWidth - geometry.bodyLeft - geometry.bodyWidth }
  }

  // ── drawing: the host's scroller shows a few rows; the view draws their pages into them ────────────────────

  /**
   * Draws row `row` into `container`, the element the host's scroller shows it in: sizes it (along the axis: the row's size,
   * across: the strip's) and puts the row's pages in it, drawn at zoom 1 and scaled. Called again for the same element when
   * it shows another row, after rowsChanged, and to retry pages whose blocks could not be read; cheap when nothing changed.
   */
  attachRow(row: number, container: HTMLElement): void {
    if (this.isDisposed) return
    this.rebuildStrip()
    const { strip } = this
    if (row < 0 || row >= strip.rowCount) { this.detachRow(container); return }
    this.attached.set(container, row)
    container.classList.add('paged-row')
    const size = this.rowList.sizeOf(row), along = `${size}px`, across = `${this.rowCrossSize()}px`
    const sideways = this.strip.arrangement.isSideways
    container.style.width = sideways ? along : across
    container.style.height = sideways ? across : along
    let layer = container.firstElementChild as HTMLElement | null
    if (!layer?.classList.contains('paged-view-layer')) {
      layer = this.document.createElement('div')
      layer.className = 'paged-view-layer'
      container.replaceChildren(layer)
    }
    layer.style.transform = `scale(${this.zoom})`
    const first = strip.rowStart(row), end = strip.rowStart(row + 1)
    const rowStart = strip.rowTop(row), rowLength = size / this.zoom
    const wanted = new Set<string>()
    // pages of the row whose blocks are still being read (mounted now or by a call before): the pages they replace stay
    // drawn until they are filled
    const loading: Promise<void>[] = [], loadingPages: HTMLElement[] = []
    // pages filled at once from the cache, and pages moved here from another row: the host is told of them below
    const placed: HTMLElement[] = []
    let isMoved = false
    // fields that read other pages (NUMPAGES, SECTIONPAGES, PAGEREF): filled again whenever the layout changed
    const again = this.pagesDrawnAgain(layer, first, end)
    const fieldsVersion = `${this.layout.passes}:${this.totalPages()}:${this.layout.isComplete}`
    for (let i = first; i < end; i++) {
      const isBlank = strip.isBlank(i), blankIndex = strip.blankIndex(i)
      const key = isBlank ? `blank:${this.entryBlock(i)}:${this.entryOffset(i)}:${blankIndex !== STRIP_NONE ? blankIndex : 'side'}` : this.pageKey(i)
      wanted.add(key)
      let element = this.mounted.get(key)
      if (!element) {
        element = isBlank ? this.mountBlank(i, layer) : this.mountPage(key, i, layer, again.get(i))
        element.dataset.pageKey = key
        this.mounted.set(key, element)
        if (!isBlank) placed.push(element)
      } else if (element.parentElement !== layer) {
        layer.appendChild(element)
        if (!isBlank) { placed.push(element); isMoved = true }
      }
      if (!isBlank && again.get(i) === element && this.drawnTo.get(element) !== this.endsBefore(i)) this.mountPage(key, i, layer, element)
      const filled = (element as HTMLElement & { filled?: Promise<void> }).filled
      if (filled && element.classList.contains('paged-page-loading')) {
        loadingPages.push(element)
        loading.push(filled.catch(() => {}))
      } else element.style.visibility = ''                   // hidden by a call before until it was filled
      // in the row, at zoom 1: down the column, or along a sideways row from its start (the right, right to left)
      const distance = strip.yAt(i) - rowStart
      if (!sideways) { element.style.left = `${this.entryX(i)}px`; element.style.top = `${distance}px` }
      else {
        element.style.top = `${this.pageGap}px`
        element.style.left = `${this.stripIsRightToLeftRow ? rowLength - distance - this.entryHeight(i) : distance}px`
      }
      const number = strip.numberAt(i), isExact = strip.isExact(i), section = this.entrySection(i)
      if (isBlank && blankIndex === STRIP_NONE) continue        // bare paper: no number, no fields
      if (element.dataset.number !== String(number) + isExact) {
        element.dataset.number = String(number) + isExact
        this.updateNumber(element, number, isExact, section)
        if (!element.classList.contains('paged-page-loading')) this.decorateFilled(element, this.fillFields(element, number, isExact, section))
        element.dataset.fields = fieldsVersion
      } else if (element.dataset.fields !== fieldsVersion && !element.classList.contains('paged-page-loading')) {
        element.dataset.fields = fieldsVersion
        this.decorateFilled(element, this.fillFields(element, number, isExact, section))
      }
    }
    // VS Code's view layer never takes a visible line out before its replacement is drawn: an invalid line's new DOM is
    // built first and swapped in with replaceWith in the same step (viewLayer.ts ViewLayerRenderer._finishRenderingInvalidLines).
    // Here a page a relayout replaced stays in the row (its text keeps the caret and the keys typed meanwhile) until the
    // pages mounted for it are filled; then it goes in the same task as they are shown - no frame without the text.
    const retiring: HTMLElement[] = []
    let isRemoved = false
    for (const element of [...layer.children] as HTMLElement[]) {
      const key = element.dataset.pageKey
      // kept by a call before for pages it waited for: those may be replaced themselves by now - it waits for this call's
      if (element.dataset.retiring) {
        if (loading.length > 0) retiring.push(element)
        else { element.remove(); isRemoved = true }
        continue
      }
      if (key && wanted.has(key) && this.mounted.get(key) === element) continue
      if (key && this.mounted.get(key) === element) this.mounted.delete(key)
      if (loading.length > 0 && !element.classList.contains('paged-page-loading')) {
        element.dataset.retiring = '1'
        retiring.push(element)
      } else { element.remove(); isRemoved = true }
    }
    const batch = (this.retireBatches.get(layer) ?? 0) + 1
    this.retireBatches.set(layer, batch)
    this.drawnByEdit?.push(...placed)
    // a page filled from the cache was told of while the page it replaces was still there, holding the caret and the keys
    // typed into it: told again now that one is gone. A moved page: the DOM dropped the caret in it
    if (isRemoved || isMoved) this.tellFilled(placed)
    // the new pages are laid out (the host's decorate measures them) but not seen over the old ones until they are filled
    for (const page of loadingPages) page.style.visibility = retiring.length > 0 ? 'hidden' : ''
    if (retiring.length > 0) {
      void Promise.all(loading).then(() => {
        if (this.retireBatches.get(layer) !== batch) return                        // a later call waits for them now
        for (const element of retiring) element.remove()
        for (const page of loadingPages) page.style.visibility = ''
        // told again now the pages they replaced are gone (a caret in a replaced page is put back in its replacement)
        this.tellFilled([...placed.filter(page => !loadingPages.includes(page)), ...loadingPages])
      })
    }
  }

  /** The host's scroller no longer shows `container`: its pages are taken out. */
  detachRow(container: HTMLElement): void {
    this.attached.delete(container)
    if (this.drawnByEdit) this.rowsDetached = true
    const layer = container.firstElementChild as HTMLElement | null
    if (!layer?.classList.contains('paged-view-layer')) return
    for (const element of [...layer.children] as HTMLElement[]) {
      const key = element.dataset.pageKey
      if (key && this.mounted.get(key) === element) this.mounted.delete(key)
    }
    layer.replaceChildren()
  }

  /** The pages an edit's drawing put in the rows so far (null: no edit is drawing), and whether it emptied a row. */
  private drawnByEdit: HTMLElement[] | null = null
  private rowsDetached = false

  /** Tells the host of pages whose text is in (again, where what they replace went after they were filled). */
  private tellFilled(pages: HTMLElement[]): void {
    for (const page of pages) if (page.isConnected && !page.classList.contains('paged-page-loading') && !this.isDisposed) this.onPageFilled(page)
  }

  /** The attachRow calls of each row's layer, by number: the last one takes the replaced pages out. */
  private readonly retireBatches = new WeakMap<HTMLElement, number>()

  /**
   * The pages of row entries [first, end) that are drawn into a page standing in `layer` whose place in the text they take: the one with the most blocks in common. Its element stays with
   * every block that is drawn the same (buildFlow); only the ends of the page change. A page standing for another row's sake is left to it.
   */
  private pagesDrawnAgain(layer: HTMLElement, first: number, end: number): Map<number, HTMLElement> {
    const again = new Map<number, HTMLElement>(), missing: number[] = [], keys = new Set<string>()
    for (let i = first; i < end; i++) {
      if (this.strip.isBlank(i)) continue
      const key = this.pageKey(i)
      keys.add(key)
      const element = this.mounted.get(key)
      if (!element) missing.push(i)
      // the same page ending before another block: drawn up to there
      else if (this.drawnTo.get(element) !== this.endsBefore(i) && this.pageContent(i).isHere()) again.set(i, element)
    }
    if (missing.length === 0) return again
    const isWantedBeside = (key: string) => keys.has(key) || [...this.attached].some(([container, row]) => container.firstElementChild !== layer && row < this.strip.rowCount
      && this.rowEntries(row).some(entry => !this.strip.isBlank(entry) && this.pageKey(entry) === key))
    const pairs: { entry: number; element: HTMLElement; common: number }[] = []
    for (const element of [...layer.children] as HTMLElement[]) {
      const blocks = this.drawnPages.get(element)?.blocks, key = element.dataset.pageKey
      if (!blocks?.length || element.dataset.retiring || (key && this.mounted.get(key) === element && isWantedBeside(key))) continue
      for (const entry of missing) {
        const { from, end } = this.pageContent(entry), common = Math.min(end - 1, blocks.at(-1)!.index) - Math.max(from, blocks[0]!.index) + 1
        if (common > 0) pairs.push({ entry, element, common })
      }
    }
    const taken = new Set<HTMLElement>()
    for (const { entry, element } of pairs.sort((a, b) => b.common - a.common)) {
      if (again.has(entry) || taken.has(element) || !this.pageContent(entry).isHere()) continue
      again.set(entry, element)
      taken.add(element)
    }
    return again
  }

  private rowEntries(row: number): number[] {
    const first = this.strip.rowStart(row)
    return Array.from({ length: this.strip.rowStart(row + 1) - first }, (_, i) => first + i)
  }

  /** The blocks an edit's numbers move, on the pages in the DOM: those edited are drawn anew whatever they read now, the others under their new number. */
  private renumberDrawn(first: number, oldLast: number, added: number): void {
    for (const element of this.mounted.values()) {
      const drawn = this.drawnPages.get(element)
      if (!drawn) continue
      drawn.blocks = drawn.blocks.filter(({ index }) => index < first || index > oldLast)
      if (added !== 0) for (const block of drawn.blocks) if (block.index > oldLast) block.index += added
    }
  }

  /** The browser changed a drawn block itself (`node`: in it; typing): it is no more what its text drew, and is drawn anew with its page. */
  typedInto(node: Node): void {
    const block = (node instanceof Element ? node : node.parentElement)?.closest('.paged-block'), drawn = block && this.drawnPages.get(block.closest<HTMLElement>('.paged-page')!)
    if (drawn) drawn.blocks = drawn.blocks.filter(({ element }) => element !== block)
  }

  /** `again`: the page in `layer` this one is drawn into (its blocks are here: pagesDrawnAgain). */
  private mountPage(key: string, entry: number, layer: HTMLElement, again?: HTMLElement): HTMLElement {
    if (again) {
      const was = again.dataset.pageKey
      if (was && this.mounted.get(was) === again) this.mounted.delete(was)
      again.dataset.pageKey = key
      this.mounted.set(key, again)
      return this.buildPage(entry, () => !this.isDisposed, () => {}, false, undefined, again)
    }
    let element: (HTMLElement & { filled?: Promise<void> }) | null = null
    // a page whose blocks are cached fills at once, before it is registered (element still null): wanted then too
    element = this.buildPage(entry, () => !this.isDisposed && (element === null || this.mounted.get(key) === element), () => {
      if (element && this.mounted.get(key) === element) { element.remove(); this.mounted.delete(key) }    // drawn again when the reader stops (viewportMoved)
    }, false, page => { page.dataset.pageKey = key; layer.appendChild(page) })
    this.mounted.set(key, element)
    element.filled?.catch(() => {})                                                 // logged where it failed; viewportMoved retries
    return element
  }

  /**
   * A page element drawn from its start (the same drawing as the strip's): its blocks from the bounded cache (fetched in a
   * window where missing), notes, header / footer, fields. `isWanted` is asked before filling (a page scrolled away in the
   * meantime is not filled); `onFailed` runs when its blocks could not be read. A thumbnail is drawn without the host's
   * page-filled hook (search marks) - `filled` resolves when its text is in.
   */
  private buildPage(entry: number, isWanted: () => boolean, onFailed: () => void, isThumbnail: boolean,
                    place?: (element: HTMLElement) => void, again?: HTMLElement): HTMLElement & { filled?: Promise<void> } {
    // what the page needs later (it fills when its blocks arrive, after the strip may have been rebuilt): read now
    const { run, pageIndex, page, next, first, end, drawnEnd, from, noteBlocks, isHere } = this.pageContent(entry)
    const sectionIndex = this.entrySection(entry), number = this.strip.numberAt(entry), isExact = this.strip.isExact(entry)
    const geometry = this.sideGeometry(page.geometry, sectionIndex, number)
    const section = this.layout.sections[sectionIndex]!
    const element = again ?? this.document.createElement('div')
    if (!again) element.className = 'paged-page paged-page-loading'
    Object.assign(element.style, { left: `${(this.strip.width - geometry.pageWidth) / 2}px`, width: `${geometry.pageWidth}px`, height: `${geometry.pageHeight}px` })
    const body = again?.querySelector<HTMLElement>(':scope > .paged-page-body') ?? this.document.createElement('div')
    body.className = 'paged-page-body'
    Object.assign(body.style, {
      left: `${geometry.bodyLeft}px`, top: `${geometry.bodyTop}px`, width: `${geometry.bodyWidth}px`, height: `${page.bodyHeight + page.lastLineGap}px`,
      // the next page's column sits far off the page (the page box hides it); vertically the body is cut where the page
      // ends, sideways content wider than the text (a wide table) runs into the margin as in Word
      columnWidth: `${geometry.bodyWidth}px`, columnGap: `${Math.ceil(geometry.pageWidth * 2)}px`,
    })
    body.classList.toggle('paged-page-body-open', page.start.y0 === 0)
    element.style.setProperty('--paged-body-height', `${geometry.pageHeight / 2}px`)      // its header and footer (storyHeight)
    body.style.setProperty('--paged-body-height', `${geometry.bodyHeight}px`)
    if (!again) element.append(body)
    if (!isThumbnail) this.drawnTo.set(element, this.endsBefore(entry))
    element.dataset.block = String(page.start.block)
    element.dataset.offset = String(page.start.offset)
    const fill = () => {
      if (!isWanted()) return
      if (!isThumbnail) this.onBeforePageFilled()
      const items = []
      // a thumbnail is drawn once and kept: no search marks (they change with the query)
      for (let i = first, last = drawnEnd(); i < last; i++) {
        const own = this.cache.peek(i)?.html ?? ''
        items.push(this.measurer.withRowHeights({ index: i, html: isThumbnail ? own : this.markedHtml(i) }, this.layout.sections, page.geometry, own))
      }
      const before = this.drawnPages.get(element), stood = new Set(before?.blocks)
      // what the text's blocks put on the page itself (placeOnPage): put there again by them
      for (const object of element.querySelectorAll(':scope > .paged-on-page')) object.remove()
      const decoratedBy = this.measurer.decorationKey(geometry.bodyWidth)
      const blocks = buildFlow(body, items, this.layout.sections, page.start, first > 0 ? this.cache.peek(first - 1)?.html : undefined, isThumbnail ? undefined : before?.blocks ?? [], isThumbnail ? undefined : decoratedBy)
      // (before the decoration: a tab's width goes by its cell's)
      if (page.start.repeatsHeader || page.start.cut) {
        const key = this.measurer.columnsKey(geometry.bodyWidth, this.layout.sections[sectionIndex]!), known = this.cache.columnsOf(first, key)
        const columns = alignColumns(body.querySelector<HTMLElement>('.paged-block')!, () => body.getBoundingClientRect().height / (page.bodyHeight + page.lastLineGap), known)
        if (columns) this.cache.keepColumns(first, { key, ...columns })
      }
      const own = layOutLongTables(body, page.start, OWN_ROWS_PAGES * geometry.bodyHeight, index => this.shapeOf(index, page.start, next, geometry))
      const notes = this.notesArea(body, page.notes, geometry, page.bodyHeight, before?.notes ?? null, section, decoratedBy)
      const frame = this.addHeaderFooter(element, sectionIndex, number, isExact, this.layout.isSectionFirst(page.start), page.geometry, before?.frame ?? null, decoratedBy)
      this.numberFootnotesByPage(element, body, run, pageIndex, sectionIndex)
      // before the decoration: a tab's width goes by the number after it
      const refilled = this.fillFields(element, number, isExact, sectionIndex)
      if (!before) this.decorate(element)
      else {
        const isNew = (part: PagePart | null, old: PagePart | null) => part !== old ? part?.elements ?? [] : []
        const stay = new Set(blocks.filter(block => stood.has(block)).map(block => block.element))
        const anew = [...([...body.children] as HTMLElement[]).filter(child => !stay.has(child)), ...isNew(notes, before.notes), ...isNew(frame, before.frame)]
        for (const part of [...anew, ...own.anew.filter(row => !anew.some(part => part.contains(row)))]) this.decorate(part)
        this.decorateFilled(element, refilled.filter(field => !anew.some(part => part.contains(field))))
      }
      // (the scale by the height the browser gave the body, rounded as its rectangle is: by the page's own height it is off by some 1/60,000, and a row far down its table stood 0.14 px lower than measured)
      if (page.start.cut || own.isAny) {
        const area = body.getBoundingClientRect(), scale = area.height / parseFloat(getComputedStyle(body).height)
        own.settle(scale)
        if (page.start.cut) settleCutRow(body.querySelector<HTMLElement>('.paged-block')!, page.start.cut, area.top, scale)
      }
      splitRowGoingOn(body, next)
      endPagesInColumns(body)
      hideRowsHandedOn(body, next)
      // in a section of columns also a page that ends between two blocks: what follows is here for the columns' height (pageContent drawnEnd), and headings that keep with a text further
      // than that stayed on this page
      const following = next !== null && next.block < drawnEnd() ? body.querySelector<HTMLElement>(`:scope > .paged-block[data-block="${next.block}"], :scope > .paged-columns > .paged-block[data-block="${next.block}"]`) : null
      const cut = page.endsAtNext || (next?.offset === 0 && following?.previousElementSibling && following.parentElement !== body) ? following : null
      this.fitFloats(body, page.bodyHeight + page.lastLineGap, cut && { block: cut, offset: next!.offset, leavesObjects: next!.leavesObjects }, next)
      if (page.start.y0 > 0 && !page.start.repeatsHeader) {
        const startBlock = body.querySelector<HTMLElement>('.paged-block'), perPixel = body.getBoundingClientRect().height / (page.bodyHeight + page.lastLineGap)
        if (startBlock && perPixel > 0) openAboveRow(body, startBlock, element.getBoundingClientRect().top, perPixel)
      }
      // after the host's decoration: it can change the text's height
      this.alignVertically(body, geometry, page.bodyHeight, section)
      if (this.levelColumnEnds) this.levelColumns(body)
      drawCutLines(element, body, page.bodyHeight + page.lastLineGap, page.start, next)
      if (next && misplacesRows(this.document)) holdCutRow(body, next, page.bodyHeight + page.lastLineGap)
      placeAcross(element, body, geometry, number % 2 === 0)
      this.placeOnPage(element, body, geometry, number % 2 === 0, page.start, next)
      if (!isThumbnail) {
        // not to be kept: a block the page changed inside (moved down, an object taken out of it, its notes numbered by the page)
        const isOwn = ({ element }: DrawnBlock) => !element.querySelector('template.paged-object-kept') && !hasFloatDrawing(element) && !(section.pageFootnotes && element.querySelector('.note-reference'))
        const kept = blocks.filter(block => stood.has(block)).length
        this.blocksDrawn.kept += kept
        this.blocksDrawn.made += items.length - kept
        this.drawnPages.set(element, { blocks: section.verticalAlignment === 'Justified' ? [] : blocks.filter(isOwn), frame, notes })
      }
      element.classList.remove('paged-page-loading')
      if (!isThumbnail) this.onPageFilled(element)
    }
    // placed in the document before it is filled: the host's decorate (tab stops, equations) measures what is on screen
    place?.(element)
    this.pageBlocks.set(element, { start: page.start, from, end, notes: noteBlocks, next: next ?? blockStart(this.layout.blockCount) })
    if (!isThumbnail) { this.relaidIfOther(entry); this.shownBlocks(from, end) }
    const result = element as HTMLElement & { filled?: Promise<void> }
    if (isHere()) { fill(); result.filled = Promise.resolve() }
    // (a page of the text before an edit that took its blocks away, asked for before the layout has taken the edit in: no page of this document. VS Code's view never asks for a line past the model's end)
    else if (first >= this.layout.blockCount) result.filled = Promise.resolve().then(onFailed)
    else {
      result.filled = Promise.all([this.cache.get(from, end - from), ...noteBlocks.map(block => this.cache.get(block, 1)), this.layout.headers.prepare(section), this.layout.prepareSeparator()]).then(fill, error => {
        onFailed()
        // a fetch the host superseded (its document replaced, a later edit's splice): tried again, not an error
        if (isSupersededFetchError(error)) return
        this.lastError = error
        console.error('PagedView: a page\'s blocks could not be read', { page: page.start, error })
        throw error
      })
    }
    return result
  }

  /**
   * The page's floating objects as the measurer left them, and the line it ends before where one of them does not fit (pagedFloats.ts). `goesOn`: the block the next page goes on
   * with; of a table, where the browser cuts tied rows anywhere (misplacesRows), the lines that do not fit go there.
   */
  private fitFloats(body: HTMLElement, height: number, end: LineBreak | null, next: PageStart | null): void {
    const goesOn = next !== null && next.offset > 0 ? next.block : null
    const table = goesOn !== null && misplacesRows(this.document) ? body.querySelector(`.paged-block[data-block="${goesOn}"] tr`)?.closest<HTMLElement>('.paged-block') : null
    const hasFloats = end !== null || holdsFloats(body)
    if (!hasFloats && !table) return
    const { left, right, height: drawn } = body.getBoundingClientRect(), perPixel = drawn / height
    if (!(perPixel > 0)) return
    const pitch = right - left + (parseFloat(body.style.columnGap) || 0) * perPixel
    // (the next column is two pages off: what hangs out to either side is still this one's)
    const columns = { of: (rect: DOMRect) => Math.max(0, Math.floor((rect.left + Math.min(rect.width / 2, pitch / 4) - left + pitch / 4) / pitch)), perPixel }
    if (hasFloats) fitPage(body, height, columns, end, next)
    if (table) sendHangingLinesOn(body, table, height, columns)
  }

  /** Of table `index` on a page from `start` to `next` (PagedBlockCache.shapeOf); one cut by the page whose shape went with its block is laid out for it once more. */
  private shapeOf(index: number, start: PageStart, next: PageStart | null, geometry: PageGeometry): TableShape | undefined {
    const { sections } = this.layout, key = this.measurer.columnsKey(geometry.bodyWidth, sections[sectionIndexAt(sections, index)]!), known = this.cache.shapeOf(index, key), html = known ? undefined : this.cache.peek(index)?.html
    if (known || !html || !isLongTable(html) || !((start.block === index && (start.y0 > 0 || start.repeatsHeader)) || (next?.block === index && next.offset > 0))) return known
    const shape = this.measurer.shapeOf({ index, html }, sections, geometry)
    if (shape) this.cache.keepShape(index, shape)
    return shape ?? undefined
  }

  /** The page at strip entry `entry`: where it is laid out, and the blocks its drawing takes, [from, end) and those of its notes. `isHere`: they are all in the cache now. */
  private pageContent(entry: number) {
    const run = this.strip.run(entry)!, pageIndex = this.strip.pageIndexAt(entry)
    const page = { start: run.pages.startAt(pageIndex), geometry: run.pages.geometryAt(pageIndex), bodyHeight: run.pages.bodyHeightAt(pageIndex), lastLineGap: run.pages.lastLineGapAt(pageIndex), endsAtNext: run.pages.endsAtNextAt(pageIndex), notes: run.pages.notesAt(pageIndex) }
    // the blocks from the page's start to the next page's start, plus two (keep-with-next and widows look ahead)
    const next = pageIndex + 1 < run.pages.length ? run.pages.startAt(pageIndex + 1) : run.next
    const count = this.layout.blockCount
    const lastNeeded = next === null ? count : next.offset > 0 ? next.block + 1 : next.block
    const first = page.start.block
    // a page that ends where a continuous section starts (the layout started it on the next page: footnotes from before it on
    // this page, pagedLayout.continuousSectionAfterNotes): drawn up to that block, with nothing of the section after it
    const endsAtContinuousSection = next !== null && next.offset === 0 && this.layout.sections.some(section => section.firstBlockIndex === next.block && section.start === 'Continuous')
    const end = endsAtContinuousSection ? next!.block : Math.min(count, Math.max(lastNeeded, first + 1) + 2)
    // a page that ends between two blocks is drawn without the next page's: headings that keep with a text two blocks further, which is not here, stayed on this page too
    // (parentinvguid.doc; LibreOffice paints the frames its layout put on the page, paintfrm.cxx SwLayoutFrame::PaintSwFrame). Not known before the blocks are here: one of a paragraph
    // of inline blocks runs on, and columns take their height from what follows.
    const drawnEnd = () => next !== null && next.offset === 0 && next.block > first && this.layout.sections[sectionIndexAt(this.layout.sections, next.block - 1)]!.columnCount <= 1
      && !/^\s*<[^>]*\bdata-paged-inline\b/.test(this.cache.peek(next.block)?.html ?? '') ? next.block : end
    const noteBlocks = [...new Set(page.notes.map(note => note.block))]
    const from = Math.max(0, first - 1)                                    // with the block before: its space after spaces the first (buildFlow previousHtml)
    const isHere = () => first < this.layout.blockCount && this.cache.has(from, end - from) && noteBlocks.every(block => this.cache.has(block, 1)) && (noteBlocks.length === 0 || this.layout.isSeparatorReady())
    return { run, pageIndex, page, next, first, end, drawnEnd, from, noteBlocks, isHere }
  }

  // ── thumbnails: the pages drawn small, for a host's page list ──────────────────────────────────────────────

  /** Pages laid out so far, from the first page on (exact pages, blank pages included); the numbers of those after are estimates. */
  laidOutPageCount(): number {
    this.rebuildStrip()
    return this.strip.exactEnd                                  // one page an entry, from page 1, up to there
  }

  /** Width / height of page `page` (1-based) when it is laid out, else of the first page's paper. */
  pageAspect(page: number): number {
    const entry = this.pageEntry(page)
    const geometry = entry >= 0 && this.strip.isPage(entry) ? this.entryPages(entry).geometryAt(this.strip.pageIndexAt(entry))
      : this.layout.geometryAt(entry >= 0 ? this.entryBlock(entry) : 0)
    return geometry.pageWidth / geometry.pageHeight
  }

  /** The printed number of page `page` (1-based, section restarts and formats applied) when it is laid out. */
  pageLabel(page: number): string | null {
    const entry = this.pageEntry(page)
    if (entry < 0) return null
    return formatPageNumber(this.strip.numberAt(entry), this.layout.sections[this.entrySection(entry)]?.pageNumberFormat ?? null)
  }

  /**
   * Draws page `page` (1-based) into `container`, `width` CSS px wide: the page's own drawing, scaled by a transform (nothing
   * is laid out again). Resolves true once its text and page numbers are in; false when the page is not laid out yet. The container is
   * emptied first. The page's text comes from the bounded block cache (a window is fetched where missing).
   * A container that is not shown (a print's pages, display:none until the print) has no layout, and a page is finished by reading where things stand (floating objects, columns, objects
   * placed on the page, vertical alignment): it is drawn beside the measurer, where every page was laid out, and goes into the container when its text is in.
   */
  async drawThumbnail(page: number, container: HTMLElement, width: number): Promise<boolean> {
    const entry = this.pageEntry(page)
    if (entry < 0 || this.isDisposed) return false
    const isBlank = this.strip.isBlank(entry)
    const geometry = isBlank ? this.layout.geometryAt(this.blankPaper(entry)) : this.entryPages(entry).geometryAt(this.strip.pageIndexAt(entry))
    const scale = width / geometry.pageWidth
    const frame = this.document.createElement('div')
    frame.className = 'paged-thumbnail'
    frame.dir = this.source.isRightToLeft ? 'rtl' : 'ltr'                            // the document's direction, not the panel's
    Object.assign(frame.style, { position: 'relative', width: `${width}px`, height: `${geometry.pageHeight * scale}px`, overflow: 'hidden' })
    // in the container before the page is built: a page whose blocks are cached fills at once and asks whether it is wanted
    container.replaceChildren(frame)
    const stage = frame.getClientRects().length === 0 ? this.document.createElement('div') : null
    if (stage) {
      // (not far off: places read there are coarser, and a tab's width would differ by a hundredth of a point. A box without a size that clips: nothing of it is seen, scrolled to or found, whatever a document's own style says)
      stage.setAttribute('aria-hidden', 'true')
      Object.assign(stage.style, { position: 'fixed', left: '0', top: '0', width: '0', height: '0', overflow: 'clip', visibility: 'hidden', pointerEvents: 'none', contain: 'layout style' })
      stage.dir = frame.dir
      this.root.append(stage)
    }
    const place = (element: HTMLElement) => {
      Object.assign(element.style, { left: '0', top: '0', transform: `scale(${scale})`, transformOrigin: '0 0', boxShadow: 'none', pointerEvents: 'none' })
      ;(stage ?? frame).appendChild(element)
    }
    let element: HTMLElement & { filled?: Promise<void> }
    if (isBlank) { element = this.mountBlank(entry); place(element) }
    else element = this.buildPage(entry, () => !this.isDisposed && frame.isConnected, () => {}, true, place)
    try {
      await element.filled
      // the page numbers of its references too (fillFields writes them when the source has told where their bookmarks are): a print is not drawn again
      await this.referencesFilled.get(element)
    } catch { return false }                                                        // logged where it failed
    finally { if (stage) { frame.appendChild(element); stage.remove() } }
    return !element.classList.contains('paged-page-loading')
  }

  /** The strip entry of page `page` (1-based) when it is laid out (not inside a gap): binary search by ordinal. */
  private pageEntry(page: number): number {
    this.rebuildStrip()
    const ordinal = Math.floor(page) - 1
    let low = 0, high = this.strip.length - 1
    while (low <= high) {
      const middle = (low + high) >> 1
      const entryOrdinal = this.strip.ordinalAt(middle)
      if (entryOrdinal === ordinal && !this.strip.isGap(middle)) return middle
      if (entryOrdinal <= ordinal) low = middle + 1; else high = middle - 1
    }
    return -1
  }

  /** A blank page (an odd / even section start): paper only; put in `layer` when given. */
  private mountBlank(entry: number, layer?: HTMLElement): HTMLElement {
    // read now: the header loads later, after the strip may have been rebuilt
    const sectionIndex = this.entrySection(entry), number = this.strip.numberAt(entry), isExact = this.strip.isExact(entry)
    const blankIndex = this.strip.blankIndex(entry), start = this.entryStart(entry)
    const geometry = this.layout.geometryAt(this.blankPaper(entry))
    const element = this.document.createElement('div')
    element.className = 'paged-page paged-page-blank'
    Object.assign(element.style, { left: `${(this.strip.width - geometry.pageWidth) / 2}px`, width: `${geometry.pageWidth}px`, height: `${geometry.pageHeight}px` })
    if (blankIndex !== STRIP_NONE) {
      // an empty page left by page breaks is an ordinary page in Word (it holds an empty paragraph): its section's header,
      // footer and page number. A blank page an odd / even section start adds stays bare paper (LibreOffice prints none).
      const section = this.layout.sections[sectionIndex]!
      void this.layout.headers.prepare(section).then(() => {
        if (this.isDisposed) return
        this.addHeaderFooter(element, sectionIndex, number, isExact, false, geometry)
        this.fillFields(element, number, isExact, sectionIndex)
        this.decorate(element)
        delete element.dataset.number          // the next attachRow refreshes the number if it changed while the header loaded
      }, error => console.error('PagedView: an empty page\'s header / footer could not be read', { page: start, error }))
    }
    layer?.appendChild(element)
    return element
  }

  /**
   * The objects the text runs through (--text-through: Word's "behind text" and "in front of text", LibreOffice WrapTextMode_THROUGH), at their place on the page: out of the flow (PAGED_FLOW_CSS), so the page's
   * text is laid out as if they were not there, and drawn on the page that shows their anchor. Across from the page's areas or the column of their text; down from the page's areas or the top of their paragraph
   * (tocntntanchoredobjectposition.cxx SwToContentAnchoredObjectPosition::CalcPosition; of the paragraph's part on this page: Word). Where the reader does not know the area: at the anchor itself.
   */
  private placeOnPage(element: HTMLElement, body: HTMLElement, geometry: PageGeometry, isEvenPage: boolean, start: PageStart, next: PageStart | null, isRetry = false): void {
    const objects = [...body.querySelectorAll<HTMLElement>(TEXT_THROUGH)].filter(object => !object.parentElement!.closest(TEXT_THROUGH))
    if (objects.length === 0) return
    if (!body.isConnected) {
      if (!isRetry) this.document.defaultView?.requestAnimationFrame(() => { if (!this.isDisposed) this.placeOnPage(element, body, geometry, isEvenPage, start, next, true) })
      return
    }
    const bodyRect = body.getBoundingClientRect(), paper = element.getBoundingClientRect()
    const scale = bodyRect.width / geometry.bodyWidth
    if (!(scale > 0)) return
    const acrossPage = areasAcross(geometry, isEvenPage), downPage = areasDown(geometry)
    // all is read before any is taken out: by the letters where a page begins inside their block, else by the anchor's place, in this page's column or a later page's
    const places = objects.map(object => {
      const text = textAfterBreak(object)
      const atStart = text ? null : sideOfStart(object, start), atEnd = text ? null : next && sideOfStart(object, next), rect = text ?? object.getBoundingClientRect()
      if (atStart === 'before' || atEnd === 'after') return null
      // (an upright line at the text's edge is 0 wide)
      if (!text && object.getClientRects().length === 0) return null
      if (atStart === null && atEnd === null && (rect.left >= bodyRect.left + geometry.bodyWidth * scale || rect.right < bodyRect.left
        // anchored in the part of a block the page before showed (shifted above this page's body): drawn there, not here
        // (of a letter its middle: the first line's may be taller than the line)
        || (text ? (rect.top + rect.bottom) / 2 : rect.top) < bodyRect.top - 0.5)) return null
      const [originX = '', x = ''] = read(object, '--story-left'), [originY = '', y = ''] = read(object, '--story-top')
      // in a cell from the cell, unless it is told otherwise; down from the cell's inside, and aligned there it stands at its top (LibreOffice ww8graf.cxx ProcessEscherAlign, for what Word does)
      const cell = object.closest<HTMLElement>('td, th'), inCell = cell ? object.style.getPropertyValue('--in-cell').trim() : '', isOfCell = cell !== null && inCell === ''
      const column = originX === 'column' && inCell !== 'page' || isOfCell && (originX === 'page' || originX === 'margin') ? columnOf(object, cell, rect) : null
      const ofPaper = (from: number, edge: number) => (from - edge) / scale
      const across = column ? [ofPaper(column[0], paper.left), ofPaper(column[1], paper.left)] as const : acrossPage[originX === 'column' ? 'margin' : originX]
      const isFromCell = isOfCell && (originY === 'page' || originY === 'margin')
      const down = isFromCell ? [ofPaper(Math.max(bodyRect.top, insideTop(cell!, rect)), paper.top), 0] as const
        : originY === 'paragraph' ? [ofPaper(Math.max(bodyRect.top, topOfPart(object, rect, scale)), paper.top), 0] as const : downPage[originY]
      return { across, down, x, y: isFromCell && !isPoints(y) ? 'top' : y, isKept: object.style.getPropertyValue('--kept-on-page').trim() === '1', left: ofPaper(rect.left, paper.left), top: ofPaper(rect.top, paper.top) }
    })
    const placed: { object: HTMLElement; place: NonNullable<typeof places[number]> }[] = []
    for (const [i, object] of objects.entries()) {
      const place = places[i]
      // (of another page: put aside all the same, so that the block's text is one on every page it stands on)
      if (!place) { object.replaceWith(objectKept(object)); continue }
      // the block keeps the object as it was, not drawn: its drawing may be stored (removePageDrawing)
      object.before(objectKept(object))
      // (behind the text: painted before it)
      if (/--text-through: *behind/.test(object.getAttribute('style') ?? '')) body.before(object)
      else element.appendChild(object)
      object.classList.add('paged-on-page')
      Object.assign(object.style, { position: 'absolute', left: `${place.left}px`, top: `${place.top}px`, ...(place.across ? { marginLeft: '0', marginRight: '0' } : {}), ...(place.down ? { marginTop: '0', marginBottom: '0' } : {}) })
      placed.push({ object, place })
    }
    // aligned in its area: by its size, once all stand on the page
    const sizes = placed.map(({ object, place }) => place.isKept || place.across && !isPoints(place.x) || place.down && !isPoints(place.y) ? object.getBoundingClientRect() : null)
    for (const [i, { object, place }] of placed.entries()) {
      const { across, down, x, y } = place, size = sizes[i]
      const at = (area: readonly [number, number], value: string, length: number, isEnd: boolean) => isPoints(value) ? area[0] + parseFloat(value) * 4 / 3 : value === 'center' ? (area[0] + area[1] - length) / 2 : isEnd ? area[1] - length : area[0]
      const width = (size?.width ?? 0) / scale, height = (size?.height ?? 0) / scale
      // moved onto the page where the format's reader says so (anchoredobjectposition.cxx ImplAdjustHoriRelPos, ImplAdjustVertRelPos: the right and the foot first)
      const kept = (from: number, length: number, page: number) => place.isKept ? Math.max(0, Math.min(from, page - length)) : from
      if (across) object.style.left = `${kept(at(across, x, width, x === 'right' || x === (isEvenPage ? 'inside' : 'outside')), width, geometry.pageWidth)}px`
      if (down) object.style.top = `${kept(at(down, y, height, y === 'bottom' || y === 'outside'), height, geometry.pageHeight)}px`
    }
  }

  /**
   * A block with nothing of its own in the text: no text, and no picture or table in the flow - an empty paragraph holding the
   * section's settings (hr.section-break; Word aligns the page without it) or only objects placed on the page (drawn there,
   * placeOnPage).
   */
  private static holdsNothingShown(block: HTMLElement): boolean {
    if ((block.textContent ?? '').trim() !== '') return false
    const inFlow = [...block.querySelectorAll('img, svg, canvas, object, table')].some(element => !element.closest(TEXT_THROUGH))
    return !inFlow && (block.querySelector('hr.section-break') !== null || block.querySelector(TEXT_THROUGH) !== null)
  }

  /**
   * levelColumnEnds: a column is a page of its own - each column of a column wrapper on this page ends where the lowest one
   * does. The means, mildest first: the space between paragraphs grows, word spaces open, the line pitch grows a few percent.
   * - A short column whose own paragraph gaps and line pitch can take what it lacks: they grow, nothing else moves.
   * - Otherwise a line is gained: the column before lends its last line (its own gaps, then its line pitch, grow until that
   *   line moves over), or the word spaces of one paragraph - in this column or one before - open until its text takes one
   *   line more (the least opening that does it, never one that leaves a line's words spread apart). What is still missing goes to the short column's gaps and line pitch.
   * - Before that line is gained, the paragraph that starts the next column, if kept whole, is freed to be cut (the short column fills).
   * Nothing is kept if a line would leave the page or (a line gained) a paragraph's line would come to stand alone.
   */
  private levelColumns(body: HTMLElement, isRetry = false): void {
    if (!body.isConnected) {
      if (!isRetry) this.document.defaultView?.requestAnimationFrame(() => { if (!this.isDisposed) this.levelColumns(body, true) })
      return
    }
    const view = this.document.defaultView
    if (!view) return
    const page = body.getBoundingClientRect()
    const scale = page.width / body.offsetWidth || 1
    const range = this.document.createRange()
    type Line = { column: number; top: number; bottom: number; width: number; node: Node }
    /** The lines on the page, and how many text boxes of the wrapper lie off it (the same after a change, or a line left the page). */
    type Lines = Line[] & { off: number }
    type Property = 'height' | 'columnFill' | 'marginBottom' | 'lineHeight' | 'wordSpacing' | 'breakInside' | 'orphans' | 'widows'
    const MAX_GAP_GROWTH = 0.75, MAX_PITCH_GROWTH = 0.06, WORD_SPACE_STEPS = 5, WORD_SPACE_STEP = 0.03
    const unitOf = (node: Node) => node.parentElement?.closest<HTMLElement>('.paged-paragraph') ?? node.parentElement?.closest<HTMLElement>('.paged-block') ?? null
    const unitsIn = (list: Line[]) => [...new Set(list.map(l => unitOf(l.node)).filter((u): u is HTMLElement => u !== null))]
    const linesOf = (list: Line[], unit: HTMLElement) => list.filter(l => unitOf(l.node) === unit)
    const rowsOf = (list: Line[]) => new Set(list.map(l => Math.round(l.top))).size
    for (const wrapper of body.querySelectorAll<HTMLElement>('.paged-columns')) {
      const count = Number(wrapper.style.columnCount) || 1
      if (count < 2) continue
      // the text lines of this page only (the wrapper's later pages lie far to the side), by column
      const columnWidth = page.width / count
      // columns in reading order: the first is the right one in a right-to-left wrapper
      const isRightToLeft = wrapper.dir === 'rtl'
      const readLines = () => {
        const found: Lines = Object.assign([] as Line[], { off: 0 })
        const walker = this.document.createTreeWalker(wrapper, NodeFilter.SHOW_TEXT)
        for (let text = walker.nextNode(); text; text = walker.nextNode()) {
          if (!(text as Text).data.trim()) continue
          range.selectNodeContents(text)
          for (const r of range.getClientRects()) {
            const centre = (r.left + r.right) / 2
            if (r.height < 2) continue
            if (centre < page.left || centre > page.right || r.bottom > page.bottom + 1) { found.off++; continue }
            const across = Math.min(count - 1, Math.floor((centre - page.left) / columnWidth))
            found.push({ column: isRightToLeft ? count - 1 - across : across, top: r.top, bottom: r.bottom, width: r.width, node: text })
          }
        }
        return found
      }
      const bottomsOf = (list: Line[]) => Array.from({ length: count }, (_, c) => Math.max(-Infinity, ...list.filter(l => l.column === c).map(l => l.bottom)))
      /** How far apart the columns end (the columns that hold text). */
      const spreadOf = (list: Line[]) => {
        const ends = bottomsOf(list).filter(Number.isFinite)
        return ends.length === 0 ? 0 : Math.max(...ends) - Math.min(...ends)
      }
      const totalRows = (list: Line[]) => Array.from({ length: count }, (_, c) => rowsOf(list.filter(l => l.column === c))).reduce((a, b) => a + b, 0)
      /** How many paragraphs cut between two columns have one line alone in one of them. */
      const loneLines = (list: Line[]) => {
        let lone = 0
        for (const unit of unitsIn(list)) {
          const mine = linesOf(list, unit)
          const columns = [...new Set(mine.map(l => l.column))]
          if (columns.length > 1 && columns.some(column => rowsOf(mine.filter(l => l.column === column)) === 1)) lone++
        }
        return lone
      }
      let lines = readLines()
      if (lines.length === 0) continue
      let bottoms = bottomsOf(lines)
      let lowest = Math.max(...bottoms)
      const adopt = (moved: Lines) => { lines = moved; bottoms = bottomsOf(lines); lowest = Math.max(...bottoms) }
      // every style set here, with what it was: taken back if a line left its column (see the end)
      const changed: { element: HTMLElement; property: Property; was: string }[] = []
      const set = (element: HTMLElement, property: Property, value: string) => {
        changed.push({ element, property, was: element.style[property] })
        element.style[property] = value
      }
      const takeBack = (from: number) => {
        for (const change of changed.splice(from).reverse()) change.element.style[change.property] = change.was
      }
      // the line pitch: the usual step from one line's top to the next
      const steps: number[] = []
      for (let c = 0; c < count; c++) {
        const tops = [...new Set(lines.filter(l => l.column === c).map(l => Math.round(l.top)))].sort((a, b) => a - b)
        for (let i = 1; i < tops.length; i++) steps.push(tops[i]! - tops[i - 1]!)
      }
      steps.sort((a, b) => a - b)
      const pitch = (steps[steps.length >> 1] ?? 0) / scale
      if (!(pitch > 0)) continue
      // a balanced wrapper wholly on this page: fixed at its height and filled column after column, so the added space stays
      // in its column (balancing again would move lines)
      if (!wrapper.classList.contains('paged-columns-unbalanced') && wrapper.getClientRects().length === 1) {
        // its exact height (a rounded one can be a fraction short: the last line would start a column too many)
        set(wrapper, 'height', `${wrapper.getBoundingClientRect().height / scale}px`)
        set(wrapper, 'columnFill', 'auto')
      }
      const inColumn = (column: number) => lines.filter(l => l.column === column)
      /** The paragraphs that end in a column above its last line: the space after each can grow. */
      const endsIn = (column: number) => {
        const own = inColumn(column)
        return unitsIn(own).filter(unit => Math.max(...linesOf(own, unit).map(l => l.bottom)) < bottoms[column]! - 1)
      }
      /** The boxes of the paragraphs wholly in a column (their line pitch can grow), and how many lines they hold. */
      const pitchBoxes = (column: number) => {
        const own = inColumn(column)
        const boxes = new Set<HTMLElement>()
        let rows = 0
        for (const unit of unitsIn(own)) {
          if (lines.some(l => l.column !== column && unitOf(l.node) === unit)) continue
          const mine = linesOf(own, unit)
          for (const l of mine) {
            let box = l.node.parentElement
            while (box && box !== unit && view.getComputedStyle(box).display.startsWith('inline')) box = box.parentElement
            if (box) boxes.add(box)
          }
          rows += rowsOf(mine)
        }
        return { boxes, rows }
      }
      /** What a column's own gaps and line pitch can take. */
      const capacity = (column: number) => endsIn(column).length * pitch * MAX_GAP_GROWTH + pitchBoxes(column).rows * pitch * MAX_PITCH_GROWTH
      /** The space after a column's paragraphs grows by `amount` in all (each up to its limit); returns what was added. */
      const growGaps = (column: number, amount: number) => {
        const ends = endsIn(column)
        if (ends.length === 0) return 0
        const each = Math.min(amount / ends.length, pitch * MAX_GAP_GROWTH)
        for (const unit of ends) set(unit, 'marginBottom', `${(parseFloat(view.getComputedStyle(unit).marginBottom) || 0) + each}px`)
        return each * ends.length
      }
      /** A column's lines sit further apart, by `amount` in all (each up to its limit); returns what was added. */
      const growPitch = (column: number, amount: number) => {
        const { boxes, rows } = pitchBoxes(column)
        if (rows === 0) return 0
        const extra = Math.min(amount / rows, pitch * MAX_PITCH_GROWTH)
        for (const box of boxes) {
          const own = parseFloat(view.getComputedStyle(box).lineHeight)
          if (own > 0) set(box, 'lineHeight', `${own + extra}px`)
        }
        return extra * rows
      }
      /** Column `c` gains a line from outside its own gaps (see the method's summary); true when the columns came closer. */
      const gainLine = (c: number, gap: number): boolean => {
        const spread = spreadOf(lines)
        const isBetter = (moved: Lines) => moved.off === lines.off && spreadOf(moved) < spread - pitch * scale * 0.5 && loneLines(moved) <= loneLines(lines)
        // the column before, full to the foot, lends its last line: it opens by what makes both end level
        if (c > 0 && bottoms[c - 1]! > lowest - 2 * scale && gap < pitch * 2.2) {
          const mark = changed.length
          const wanted = Math.max(2, pitch * 2 - gap)
          let added = growGaps(c - 1, wanted)
          if (added < wanted - 1) added += growPitch(c - 1, wanted - added)
          const moved = added >= wanted - 1 ? readLines() : null
          if (moved && isBetter(moved)) { adopt(moved); return true }
          takeBack(mark)
        }
        // word spaces: the least opening, in the paragraph that takes it - first those whose last line is fullest
        const lastLineWidth = (unit: HTMLElement) => {
          const mine = linesOf(lines, unit)
          const last = Math.max(...mine.map(l => l.bottom))
          return mine.filter(l => l.bottom > last - 2).reduce((sum, l) => sum + l.width, 0)
        }
        const candidates = unitsIn(lines.filter(l => l.column <= c)).filter(unit => rowsOf(linesOf(lines, unit)) >= 2)
          .map(unit => ({ unit, width: lastLineWidth(unit) })).sort((a, b) => b.width - a.width).slice(0, 6).map(entry => entry.unit)
        const rows = totalRows(lines)
        // a line left with a few words spread across the column is worse than uneven columns: such an opening is not taken
        const columnOf = (rect: DOMRect) => Math.floor(((rect.left + rect.right) / 2 - page.left) / columnWidth)
        const looseBefore = new Map(candidates.map(unit => [unit, widestWordGap(unit, columnOf)]))
        const isTooLoose = (unit: HTMLElement) => {
          const gap = widestWordGap(unit, columnOf)
          return gap > LOOSE_WORD_GAP && gap > looseBefore.get(unit)! + 0.1
        }
        for (let step = 1; step <= WORD_SPACE_STEPS; step++) {
          for (const unit of candidates) {
            const was = unit.style.wordSpacing
            unit.style.wordSpacing = `${(pitch * WORD_SPACE_STEP * step).toFixed(2)}px`
            const moved = readLines()
            if (totalRows(moved) - rows === 1 && isBetter(moved) && !isTooLoose(unit)) {
              changed.push({ element: unit, property: 'wordSpacing', was })
              adopt(moved)
              return true
            }
            unit.style.wordSpacing = was
          }
        }
        return false
      }
      /**
       * A paragraph kept whole (break-inside: avoid) that starts column c + 1 may be cut with one line alone: column c fills up
       * (level columns come before a line standing alone). Only a paragraph this page holds whole, and only when the columns
       * end closer for it; the text on the page does not change, so the page's start and end stay where the layout put them.
       */
      const freed = new Set<HTMLElement>()
      const freeBesideShort = (c: number): boolean => {
        const next = lines.filter(l => l.column === c + 1)
        if (next.length === 0) return false
        const node = next.reduce((first, l) => (l.top < first.top ? l : first)).node
        let kept: HTMLElement | null = null
        for (let box = node.parentElement; box && box !== wrapper; box = box.parentElement) {
          if (view.getComputedStyle(box).breakInside === 'avoid') { kept = box; break }
        }
        if (!kept || freed.has(kept)) return false
        freed.add(kept)
        // a paragraph the page starts inside has only its tail here: not decided from this page
        if (kept.querySelector('.paged-cut-hidden') || parseFloat(kept.closest<HTMLElement>('.paged-block')?.style.marginTop ?? '') < 0) return false
        const mark = changed.length
        const spread = spreadOf(lines)
        set(kept, 'breakInside', 'auto'); set(kept, 'orphans', '1'); set(kept, 'widows', '1')
        const moved = readLines()
        if (moved.off === lines.off && spreadOf(moved) < spread - pitch * scale * 0.5) { adopt(moved); return true }
        takeBack(mark)
        return false
      }
      // in passes: a line gained in one column can leave another a line short - the next pass levels that one
      for (let pass = 0; pass < 3; pass++) {
        const passMark = pass === 0 ? 0 : changed.length
        const spreadBefore = spreadOf(lines), loneBefore = loneLines(lines), offBefore = lines.off
        for (let c = 0; c < count; c++) {
          if (inColumn(c).length === 0) continue
          let gap = (lowest - bottoms[c]!) / scale - 0.5
          // more than a few lines short: the column ends there (the text's end), left as it is
          if (!(gap > 1) || gap > pitch * 3.5) continue
          // a line or more short, and more than its own gaps and line pitch can take: a line is gained
          if (gap > pitch * 0.8 && gap > capacity(c) && (freeBesideShort(c) || gainLine(c, gap))) gap = (lowest - bottoms[c]!) / scale - 0.5
          if (!(gap > 0.5)) continue
          gap -= growGaps(c, gap)
          if (gap > 0.5) growPitch(c, gap)
        }
        if (changed.length === passMark) break
        // a line may change column (that is how a line is lent); the pass is not kept only when a line left the page, a
        // paragraph's line came to stand alone, or the columns ended further apart
        const settled = readLines()
        if (settled.off !== offBefore || loneLines(settled) > loneBefore || spreadOf(settled) > spreadBefore + 1) { takeBack(passMark); break }
        adopt(settled)
        if (spreadOf(lines) <= 3 * scale) break
      }
      // nothing levelled: the wrapper is left as it was (not fixed at a height its text may yet outgrow)
      if (changed.every(change => change.element === wrapper)) takeBack(0)
    }
  }

  /**
   * A section aligned to the centre or the bottom of the page (w:vAlign, ECMA-376 17.6.23): the page's text moves down by the
   * room left under it (half of it to centre), as Word prints it (test-data/paged-sides/vertical-alignment-v2.docx, Word's PDF).
   * The text's height is what the page's first column holds; a full page keeps its place. Justified shares the room out between
   * the page's paragraphs.
   */
  private alignVertically(body: HTMLElement, geometry: PageGeometry, bodyHeight: number, section: PagedSection, isRetry = false): void {
    const alignment = section.verticalAlignment
    if (alignment !== 'Center' && alignment !== 'Bottom' && alignment !== 'Justified') return
    // a page is filled before it is put in the strip: measured on the next frame, once it is there (a thumbnail drawn off the
    // document stays at the top)
    if (!body.isConnected) {
      if (!isRetry) this.document.defaultView?.requestAnimationFrame(() => { if (!this.isDisposed) this.alignVertically(body, geometry, bodyHeight, section, true) })
      return
    }
    const bodyRect = body.getBoundingClientRect()
    const scale = bodyRect.width / geometry.bodyWidth
    if (!(scale > 0)) return
    const range = this.document.createRange()
    let bottom = 0
    // the lines and boxes of the page's own column (the next pages' columns lie far to the side); an empty paragraph that only
    // holds the section's settings (its hr.section-break) does not count, as Word centres the page without it
    // (vertical-alignment-v2.docx, Word's PDF: "Bottom text" ends at the bottom margin with the section's mark paragraph after it)
    const rects: DOMRect[] = []
    for (const block of body.querySelectorAll<HTMLElement>('.paged-block')) {
      if (PagedView.holdsNothingShown(block)) continue
      range.selectNodeContents(block)
      rects.push(...range.getClientRects(), ...[...block.querySelectorAll('img, svg, table, hr:not(.section-break)')].map(e => e.getBoundingClientRect()))
      // the paragraph's space after counts too (Word's PDF: the last line ends that far above the bottom margin)
      const root = block.firstElementChild as HTMLElement | null
      if (root) {
        const after = ((parseFloat(getComputedStyle(root).marginBottom) || 0) + (block.classList.contains('paged-beside') ? parseFloat(getComputedStyle(block).marginBottom) || 0 : 0)) * scale
        for (const piece of root.getClientRects()) rects.push(new DOMRect(piece.left, piece.top, piece.width, piece.height + after))
      }
    }
    for (const rect of rects) {
      if (rect.height === 0 || rect.left >= bodyRect.left + geometry.bodyWidth * scale || rect.right <= bodyRect.left) continue
      bottom = Math.max(bottom, (rect.bottom - bodyRect.top) / scale)
    }
    const room = bodyHeight - Math.min(bottom, bodyHeight)
    if (room <= 0.5) return
    if (alignment === 'Justified') {
      // the room is shared out between the page's paragraphs: the first stays at the top, the last ends at the bottom margin,
      // the lines inside a paragraph keep their spacing (Word's PDF of vertical-justified-v1.docx: four paragraphs at 72.1 /
      // 279.8 / 487.6 / 695.3 pt, equal gaps; one paragraph stays at the top). Moved, not laid out again.
      // a page with text columns: not spread (no Word fact for it yet)
      if ([...body.querySelectorAll<HTMLElement>(':scope > .paged-columns')].some(columns => { const rect = columns.getBoundingClientRect(); return rect.height > 0 && rect.left < bodyRect.left + geometry.bodyWidth * scale && rect.right > bodyRect.left })) return
      const shown = [...body.querySelectorAll<HTMLElement>(':scope > .paged-block')].filter(block => {
        if (PagedView.holdsNothingShown(block)) return false
        const rect = block.getBoundingClientRect()
        return rect.height > 0 && rect.left < bodyRect.left + geometry.bodyWidth * scale && rect.right > bodyRect.left && rect.bottom > bodyRect.top
      })
      if (shown.length < 2) return
      const gap = room / (shown.length - 1)
      shown.forEach((block, i) => { if (i > 0) Object.assign(block.style, { position: 'relative', top: `${gap * i}px` }) })
      return
    }
    body.style.top = `${geometry.bodyTop + (alignment === 'Center' ? room / 2 : room)}px`
  }

  /**
   * The section's page border, behind the text, as Word draws it (Word's PDF of test-data/paged-borders/page-borders-v1.docx):
   * from the page edge a line's outer edge is its distance from the edge; from the text its inner edge is its distance outside
   * the text (the margins); a double line of width w is drawn three times as wide (two lines of w with a gap of w).
   */
  private addPageBorder(element: HTMLElement, section: PagedSection, geometry: PageGeometry, isSectionFirst: boolean): HTMLElement | null {
    const borders = section.pageBorders
    if (!borders) return null
    // w:display: on every page of the section, its first page only, or all but its first
    if ((borders.display === 'FirstPage' && !isSectionFirst) || (borders.display === 'NotFirstPage' && isSectionFirst)) return null
    const px = (points: number) => points * 4 / 3
    const sides = { top: borders.top, left: borders.left, bottom: borders.bottom, right: borders.right }
    const width = (side?: PagedBorderSide | null) => side ? px(side.widthEighths / 8) * (side.style === 'double' ? 3 : 1) : 0
    const box = this.document.createElement('div')
    box.className = 'paged-page-border'
    const style: Record<string, string> = { position: 'absolute', boxSizing: 'border-box', pointerEvents: 'none' }
    // the box's outer edges: from the page edge at each side's distance; from the text, the margin less distance and width
    const edge = (name: 'top' | 'left' | 'bottom' | 'right', textEdge: number) => {
      const side = sides[name]
      const distance = side ? px(side.spacePoints) : 0
      return borders.isFromPageEdge ? distance : Math.max(0, textEdge - distance - width(side))
    }
    style.left = `${edge('left', geometry.bodyLeft)}px`
    style.top = `${edge('top', geometry.bodyTop)}px`
    style.right = `${edge('right', geometry.pageWidth - geometry.bodyLeft - geometry.bodyWidth)}px`
    style.bottom = `${edge('bottom', geometry.pageHeight - geometry.bodyTop - geometry.bodyHeight)}px`
    for (const name of ['top', 'left', 'bottom', 'right'] as const) {
      const side = sides[name]
      if (!side || side.widthEighths <= 0) continue
      const line = side.style === 'double' ? 'double' : side.style === 'dotted' ? 'dotted' : side.style.startsWith('dash') ? 'dashed' : 'solid'
      style[`border${name[0]!.toUpperCase()}${name.slice(1)}`] = `${width(side)}px ${line} ${side.color ? '#' + side.color : 'currentColor'}`
    }
    Object.assign(box.style, style)
    element.prepend(box)
    return box
  }

  /**
   * `isFirst`: the page begins its section (an empty page from page breaks never does); `paper`: the page's geometry (an
   * empty page's: its section's paper), before the mirrored-margins side is applied.
   */
  /** The page's header and footer: the section's story for the page's kind (first / even / default), page fields filled. */
  private addHeaderFooter(element: HTMLElement, sectionIndex: number, number: number, isExact: boolean, isFirst: boolean, paper: PageGeometry, before: PagePart | null = null, decoratedBy = ''): PagePart {
    const section = this.layout.sections[sectionIndex]!
    const kind: PageKind = isFirst && section.hasTitlePage ? 'first' : section.hasEvenAndOddHeaders && this.layout.headers.isEvenPage(section, number, paper) ? 'even' : 'default'
    // which one the page shows, or would: a host names it (HeaderFooterWin.cxx SwHeaderFooterWin::SetOffset)
    element.dataset.headerKind = kind === 'default' && section.hasEvenAndOddHeaders ? 'odd' : kind
    const stories = this.layout.headers.stories(section, kind)
    const placement = this.layout.headers.placement(section)
    const geometry = this.sideGeometry(paper, sectionIndex, number)
    const { pageWidth, pageHeight, bodyLeft, bodyTop, bodyWidth, bodyHeight } = geometry
    // (the marker's number, and the fields' texts, are filled again without it)
    const html = [this.layout.headers.storyHtml(stories.header), this.layout.headers.storyHtml(stories.footer)]
    const of = JSON.stringify([decoratedBy, pageWidth, pageHeight, bodyLeft, bodyTop, bodyWidth, bodyHeight, isFirst, number % 2, this.layout.hasOwnHeaders, section.pageBorders ?? null, placement.headerTop, placement.footerBottom, stories.header, stories.footer,
      stories.footer ? this.layout.headers.height(stories.footer, bodyWidth, pageHeight) : 0])
    const same = samePart(before, of, html)
    if (same) return same
    for (const old of before?.elements ?? []) old.remove()
    const elements: HTMLElement[] = []
    const border = this.addPageBorder(element, section, geometry, isFirst)
    if (border) elements.push(border)
    const body = element.querySelector<HTMLElement>(':scope > .paged-page-body')
    const make = (id: number, className: string, style: Partial<CSSStyleDeclaration>, top: () => number) => {
      const html = this.layout.headers.storyHtml(id)
      if (!html) return
      const story = this.document.createElement('div')
      story.className = `${className} paged-story word-document`
      story.dataset.story = String(id)
      Object.assign(story.style, { left: `${geometry.bodyLeft}px`, width: `${geometry.bodyWidth}px`, ...style })
      story.innerHTML = html
      shareLinesWithin(story)
      placeStoryObjects(story, geometry, top(), number % 2 === 0)
      element.insertBefore(story, body)
      elements.push(story)
    }
    make(stories.header, 'paged-page-header', { top: `${placement.headerTop}px` }, () => placement.headerTop)
    make(stories.footer, 'paged-page-footer', { bottom: `${placement.footerBottom}px` },
      () => geometry.pageHeight - placement.footerBottom - this.layout.headers.height(stories.footer, geometry.bodyWidth, geometry.pageHeight))
    if (!this.layout.hasOwnHeaders) {
      // a document without any header or footer: the page number under the body, as the view's own marker (one that has them leaves a page bare on purpose)
      const marker = this.document.createElement('div')
      marker.className = 'paged-page-number'
      // the footer spot by default; the host's CSS may move it to the header (--paged-number-header-top) and to either
      // edge of the text (--paged-number-left / --paged-number-right, the body's insets), by data-parity
      const bodyBottom = geometry.bodyTop + geometry.bodyHeight
      const footerTop = bodyBottom + (geometry.pageHeight - bodyBottom) / 2 // the middle of the bottom margin
      marker.style.top = `var(--paged-number-top, ${footerTop}px)`
      marker.style.setProperty('--paged-number-footer-top', `${footerTop}px`)
      marker.style.setProperty('--paged-number-header-top', `${geometry.bodyTop / 2}px`)
      marker.style.setProperty('--paged-number-left', `${geometry.bodyLeft}px`)
      marker.style.setProperty('--paged-number-right', `${geometry.pageWidth - geometry.bodyLeft - geometry.bodyWidth}px`)
      element.appendChild(marker)
      elements.push(marker)
      this.updateNumber(element, number, isExact, sectionIndex)
    }
    return { of, html, elements }
  }

  /** When the page numbers of a page's references are written: a print waits for them. */
  private readonly referencesFilled = new WeakMap<HTMLElement, Promise<void>>()

  /**
   * The host's decoration again where a page field's text changed: the tab before a number is as much narrower as the number is wider (LibreOffice lays the field's line out anew,
   * txtfrm.cxx SwTextFrame::SwClientNotify, RES_TXTATR_FIELD). Of one paragraph alone; of more in one part of the page (its text,
   * notes, header or footer), that part in one layout (44 lines of contents: 5 ms, 28 ms one by one).
   */
  private decorateFilled(element: HTMLElement, fields: readonly HTMLElement[]): void {
    for (const part of [...element.children] as HTMLElement[]) {
      const around = new Set(fields.filter(field => part.contains(field)).map(field => field.closest(PARAGRAPH_SELECTOR)?.parentElement ?? field.parentElement!))
      if (around.size > 0) this.decorate(around.size === 1 ? [...around][0]! : part)
    }
  }

  /** Fills the page fields of a page (body, notes, header, footer) from the page index (PAGINATION-CONTRACT.md §5). Returns those whose text changed; the references' follow, decorated here. */
  private fillFields(element: HTMLElement, number: number, isExact: boolean, sectionIndex: number): HTMLElement[] {
    const changed: HTMLElement[] = [], references: Promise<() => HTMLElement | null>[] = []
    const entry = { number, isExact, section: sectionIndex }
    const sections = this.layout.sections
    const section = sections[entry.section]!
    for (const field of element.querySelectorAll<HTMLElement>('.field-page-placeholder[data-field]')) {
      const format = field.dataset.format ?? section.pageNumberFormat ?? null
      const name = field.dataset.field
      let text: string | null = null
      if (name === 'PAGE' && field.dataset.block === undefined) text = formatPageNumber(entry.number, format)
      else if (name === 'NUMPAGES') text = formatPageNumber(this.totalPages(), format)
      else if (name === 'SECTIONPAGES') text = formatPageNumber(this.sectionPages(entry.section), format)
      else if (name === 'SECTION') text = formatPageNumber(entry.section + 1, format)
      else if (field.dataset.block !== undefined) {
        const target = this.numberAtBlock(Number(field.dataset.block))
        text = formatPageNumber(target.number, field.dataset.format ?? sections[target.section]!.pageNumberFormat ?? null)
      } else if (name === 'PAGEREF' && field.dataset.bookmark && this.source.findBookmark) {
        const bookmark = field.dataset.bookmark, request = this.bookmarkBlock(bookmark)
        references.push(request.then(block => () => {
          if (block === null || this.bookmarks.get(bookmark) !== request) return null       // (asked before an edit that moved it: the fields are filled again with that one)
          const target = this.numberAtBookmark(block, bookmark)
          const text = field.dataset.relative !== undefined ? (target.number < entry.number ? 'above' : 'below')
            : formatPageNumber(target.number, field.dataset.format ?? sections[target.section]!.pageNumberFormat ?? null)
          field.classList.add('paged-field')
          if (field.textContent === text) return null
          field.textContent = text
          return field
        }))
        continue
      }
      if (text === null) continue
      if (field.textContent !== text) { field.textContent = text; changed.push(field) }
      field.classList.add('paged-field')
      if (!entry.isExact) field.title = ESTIMATED
      else if (field.title === ESTIMATED) field.removeAttribute('title')
    }
    // written together and decorated once
    if (references.length > 0) this.referencesFilled.set(element, Promise.all(references).then(writes => {
      if (!this.isDisposed) this.decorateFilled(element, writes.map(write => write()).filter(field => field !== null))
    }))
    return changed
  }

  /** The blocks bookmarks are in, as asked for since the last edit that may have moved one (bookmarksMoved). */
  private readonly bookmarks = new Map<string, Promise<number | null>>()
  private bookmarksMoved(added: number, reach: PagedEditReach): void { if (added !== 0 || reach.isReadElsewhere) this.bookmarks.clear() }
  private bookmarkBlock(name: string): Promise<number | null> {
    let request = this.bookmarks.get(name)
    if (!request) { request = this.source.findBookmark!(name).catch(() => null); this.bookmarks.set(name, request) }
    return request
  }

  /** A page's footnotes at the foot of its body: Word's separator, then each note (or the part of it on this page). */
  private notesArea(text: HTMLElement, notes: readonly PagedPageNote[], geometry: { bodyLeft: number; bodyTop: number; bodyWidth: number; bodyHeight: number; pageHeight: number },
                    textHeight: number, before: PagePart | null, section: PagedSection, decoratedBy: string): PagePart | null {
    const htmlOf = (note: PagedPageNote) => this.cache.peek(note.block)?.notes?.filter(n => n.kind === 'footnote')[note.ordinal]?.html
    // (notes a page numbers itself are drawn anew: numberFootnotesByPage writes in them)
    const html = section.pageFootnotes ? [] : notes.map(htmlOf)
    const of = section.pageFootnotes ? '' : JSON.stringify([decoratedBy, geometry.bodyLeft, geometry.bodyTop, geometry.bodyWidth, geometry.bodyHeight, geometry.pageHeight, textHeight,
      this.layout.separatorHeight(geometry), notes.map(note => [note.ordinal, note.from ?? 0, note.to ?? null])])
    const same = notes.length > 0 && of !== '' ? samePart(before, of, html) : null
    if (same) {
      const shown = notes.filter(note => htmlOf(note) !== undefined)
      same.elements[0]!.querySelectorAll<HTMLElement>('.paged-note').forEach((note, i) => { note.dataset.noteBlock = String(shown[i]!.block) })
      return same
    }
    for (const old of before?.elements ?? []) old.remove()
    if (notes.length === 0) return null
    const area = this.document.createElement('div')
    area.className = 'paged-page-notes'
    area.dir = this.source.isRightToLeft ? 'rtl' : 'ltr'
    area.style.setProperty('--paged-body-height', NOTE_SPACE_LIMIT)     // as measured (PagedMeasurer.noteHeight)
    Object.assign(area.style, {
      left: `${geometry.bodyLeft}px`, width: `${geometry.bodyWidth}px`,
      bottom: `${geometry.pageHeight - geometry.bodyTop - geometry.bodyHeight}px`, maxHeight: `${Math.max(0, geometry.bodyHeight - textHeight)}px`,
    })
    const separator = this.document.createElement('div')
    separator.className = 'paged-notes-separator' + ((notes[0]?.from ?? 0) > 0 ? ' paged-notes-continued' : '')
    separator.style.height = `${this.layout.separatorHeight(geometry)}px`
    area.appendChild(separator)
    for (const note of notes) {
      const body = this.cache.peek(note.block)?.notes?.filter(n => n.kind === 'footnote')[note.ordinal]
      if (!body) continue
      const element = this.document.createElement('div')
      element.className = 'paged-note word-document'
      // which footnote this is (the reference in the text carries the same block and position): the host links the two
      element.dataset.noteBlock = String(note.block)
      element.dataset.noteOrdinal = String(note.ordinal)
      element.innerHTML = body.html
      if ((note.from ?? 0) > 0 || note.to !== undefined) {
        // the part of a note this page shows: the rest is on the page before or after
        const clip = this.document.createElement('div')
        clip.className = 'paged-note-part'
        clip.style.overflow = 'clip'
        if (note.to !== undefined) clip.style.height = `${note.to - (note.from ?? 0)}px`
        element.style.marginTop = `${-(note.from ?? 0)}px`
        clip.appendChild(element)
        area.appendChild(clip)
      } else area.appendChild(element)
    }
    text.after(area)
    return { of, html, elements: [area] }
  }

  /**
   * Footnotes numbered again on every page (the section's pageFootnotes): the footnote references on this page and their
   * note bodies get the page's own numbers from the section's start, in reference order - the notes shown here whose
   * reference is here, then the ones pushed whole to the next page. A note continued from an earlier page keeps the number
   * of the page holding its reference. Custom marks take no number (Word does not count them). The library drew
   * per-section numbers; only the paged view knows the pages.
   */
  private numberFootnotesByPage(element: HTMLElement, body: HTMLElement, run: PagedRun, pageIndex: number, section: number): void {
    const rule = this.layout.sections[section]?.pageFootnotes
    if (!rule) return
    const pages = run.pages
    const nextCarry = (k: number) => k + 1 < pages.length ? pages.carryAt(k + 1) : run.next?.carry
    const key = (note: { block: number; ordinal: number }) => `${note.block}:${note.ordinal}`
    const isAutoNumbered = (note: { block: number; ordinal: number }) =>
      (this.cache.peek(note.block)?.notes?.filter(n => n.kind === 'footnote')[note.ordinal]?.number ?? 1) > 0
    // the footnotes whose reference is on page k, in order (shown there, then carried whole to the next page)
    const referencedOn = (k: number): string[] => {
      const carriedIn = new Set((pages.carryAt(k) ?? []).map(key))
      const notes = [...pages.notesAt(k), ...(nextCarry(k) ?? [])].filter(note => !carriedIn.has(key(note)) && isAutoNumbered(note)).map(key)
      return [...new Set(notes)]
    }
    const labels = new Map<string, string>()
    referencedOn(pageIndex).forEach((note, i) => labels.set(note, formatPageNumber(rule.start + i, rule.format)))
    // continued notes: the page holding the reference (a note can run over several pages)
    for (const carried of pages.carryAt(pageIndex) ?? []) {
      for (let k = pageIndex - 1; k >= 0; k--) {
        const position = referencedOn(k).indexOf(key(carried))
        if (position >= 0) { labels.set(key(carried), formatPageNumber(rule.start + position, rule.format)); break }
        if (!(pages.carryAt(k) ?? []).some(c => key(c) === key(carried))) break      // not here, not carried in: lost
      }
    }
    const carriedIn = new Set((pages.carryAt(pageIndex) ?? []).map(key))
    for (const note of pages.notesAt(pageIndex)) {
      const label = labels.get(key(note))
      if (label === undefined) continue                     // a custom mark, or continued from another run: kept as drawn
      if (!carriedIn.has(key(note))) {
        const reference = body.querySelector(`.paged-block[data-block="${note.block}"]`)
          ?.querySelectorAll('.note-reference[data-note-kind="footnote"]:not(.paged-repeated-header *)')[note.ordinal]
        if (reference && (reference.textContent ?? '').trim() !== '') reference.textContent = label
      }
      const mark = element.querySelector(`.paged-note[data-note-block="${note.block}"][data-note-ordinal="${note.ordinal}"] .note-mark`)
      if (mark && (mark.textContent ?? '').trim() !== '') mark.textContent = label
    }
    // references here whose notes were pushed whole to the next page: numbered here too
    for (const note of nextCarry(pageIndex) ?? []) {
      const label = labels.get(key(note))
      if (label === undefined || carriedIn.has(key(note))) continue
      const reference = body.querySelector(`.paged-block[data-block="${note.block}"]`)
        ?.querySelectorAll('.note-reference[data-note-kind="footnote"]:not(.paged-repeated-header *)')[note.ordinal]
      if (reference && (reference.textContent ?? '').trim() !== '') reference.textContent = label
    }
  }

  private readonly markerNumberFormat: string | null

  private updateNumber(element: HTMLElement, number: number, isExact: boolean, sectionIndex: number): void {
    const section = this.layout.sections[sectionIndex]
    const text = formatPageNumber(number, section?.pageNumberFormat ?? this.markerNumberFormat)
    // the number in its own bidi isolate (FSI…PDI), so a Hebrew number's geresh and the ≈ do not reorder around it
    const label = isExact ? text : `≈⁨${text}⁩`
    const marker = element.querySelector<HTMLElement>('.paged-page-number')
    if (marker && marker.textContent !== label) marker.textContent = label
    const parity = number % 2 === 0 ? 'even' : 'odd'
    if (marker && marker.dataset.parity !== parity) marker.dataset.parity = parity
  }
}
