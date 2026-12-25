# Tables drawn and paged by rows (design, no code yet)

Written 2026-12-25 on FastDocView `0a823f1e` and the app's `undo-next-app` `ef0c5d7fd`. The third step for big tables: the first two
made an edit read and write only its rows (`DocxWindowedDocument.Tables.cs`); drawing, sending and paging still take the whole table.

- **[LO]** LibreOffice core master, `sw/source/core/layout/tabfrm.cxx` unless another file is named. **[VS]** VS Code main. **[US]** this repo; **[APP]** the app
  (`vue-frontend/src/features/fast-doc-view`, `CSharpBackend/KitveiHakodesh.Core/FastDocView`). Line numbers are those of the copies read on 2026-12-24/25.
- **Decision** = chosen here. **Ask** = the user's to decide (§13). **Not verified** = not read or not measured; nothing may be built on it before it is (§14).
- A second reader opens the citations before any code (root CLAUDE.md, "Two sources of truth").

## 1. What happens today

| Step | Today | Work follows |
|---|---|---|
| Draw a table block | `DocxBlockHtmlRenderer.RenderTable` :1616 reads all its `w:tr` and draws them all; `RenderBlocksLocked` (DocxWindowedDocument.cs:393) reads the block's whole XML first | the table |
| Send it | `FastDocViewOpenDocuments.Blocks`: one `Html` string a block [APP] | the table |
| A key in a cell | the edit reads one row (`RowsOfRangeLocked`), but tells only the block: `TellLettersLocked` (UndoRange.cs:173) makes `DocxBlocksChange(block, last, last)`. The view that typed marks the block stale (`followContentChange`, useFastDocViewDocument.ts), so the table is read, drawn and sent again when next asked for | the table |
| The Pages view while typing | `drawnHtmlOf` (useFastDocViewPagedEditing.ts:212) clones and serialises the whole drawn block, at most every 120 ms | the table |
| Continuous view | one scroller row = one block (FastDocViewPage.vue, `:count="fastDocument.blockCount.value"`) | the table's whole DOM |
| Measure pages | `measurePass` (pagedLayout.ts:611) fetches whole blocks; a page that `repeatsHeader` or `cutsTable` ends the pass, and the next pass builds the whole table again | pages × the table |
| Find a page's start | `splitStart` (pagedMeasurer.ts:415) lists all `tr` and goes through them from the first; `probeTop` :612 lays a clone of the whole block out | the table |
| Repeat headers | `repeatHeaderRows` (pagedFlow.ts:330) hides the rows shown before; `repeatHeaderOverCut` :358 clones the whole table and removes all but the headers | the table |

PAGED-VIEW-DESIGN.md §2.9 already says that a very tall table must be renderable by row range, and §2.2 sketches `row` in the page start.

## 2. What the sources do

### 2.1 LibreOffice

- **A row is the layout unit.** A table on several pages is a master and follows (`SwTabFrame::Split` :1171); a follow holds copies of the
  headlines (:1475-1488) and the rows moved to it (:1550-1588).
- **The change's own row.** `lcl_RecalcRow` :2050 formats one row and the rows after it down to `nBottom` through `lcl_InnerCalcLayout` :1996: a
  valid frame costs a visit, no format. `SwRowFrame::AdjustCells` :5638 touches that row's cells and the master of a merged one. A row that grows
  grows the table by the difference (`SwTabFrame::GrowFrame` :4130), and what follows gets a new position.
- **But not everywhere.** `Split` starts with `lcl_InnerCalcLayout(Lower(), LONG_MAX, true)` (:1183) and walks from the table piece's first row to the
  one that does not fit; `lcl_RecalcTable` :2132 without a first row starts at the first. That is the rows of one page piece (a new table: all of them).
- **Rows move page by page.** Too low: `Split` moves the rows after the cut to the follow, then only the follow's first row is formatted, down to the
  page's bottom (`MakeAll` :3355-3364). Room again: rows are taken back from the follow (`MakeAll` :2796-2927).
- **Painting.** `SwLayoutFrame::PaintSwFrame` (core/layout/paintfrm.cxx:3756) goes through the lowers, paints those that overlap the rectangle and ends
  at `aShortCut.Stop`.
- **Widths never come from the text.** On import the separators come from `w:tblGrid` when its columns are as many as the row's spans add up to
  (writerfilter DomainMapperTableManager.cxx:706), else from the row's own cell widths (`shouldInsertRow` :572, used at :793).

### 2.2 VS Code

`RenderedLinesCollection` (src/vs/editor/browser/view/viewLayer.ts): `onLinesChanged` :156 marks the changed line alone; `onLinesInserted` :179 and
`onLinesDeleted` :98 before the window only move its first line number, inside it they splice; the other line objects are kept.
A table row is our line.

## 3. The unit: a part

**Decision.** The block stays the address in the file, the service and the editor (`block`, `offset` in the table's text). What is drawn, sent, kept,
mounted and measured is a **part**: one `w:tr` of a body table, or the rows that a vertical merge joins, at most 64.

- `.doc` already works so: an outer row is its own `<table class="table-row" style="table-layout:fixed">` (`DocBinaryParagraphHtmlRenderer.RenderRow` :563).
- Rows joined by a merge stay together because their heights depend on each other: the last row takes what the merged cell needs over the
  rows above it (`lcl_CalcMinRowHeight`, case `-1 == nRowSpan`, :5296-5309).
- **A merge longer than 64 rows** is cut every 64: its first part holds the cell's content, a later part starts with an empty cell going on. LibreOffice
  has the same shape at a page break: the covered cell in the follow's first row becomes a master there (`GetLayoutRowSpan` :6676). *Difference:* there
  the text flows on into it; here text taller than the first part makes that part taller. 64 is the group size of `DocxTableRowIndex`.
- One path for every body table, small or big: no size switch and no old path for small ones.

### 3.1 What must be known without reading the table

| Fact | For | Where it comes from |
|---|---|---|
| parts of each table | scroller count, page end, scroll bar | the index pass, a number a table |
| start of every 64th row: bytes, text, parts, footnotes before it, field state | reading a window without the rows before it | the index pass, an anchor per 64 rows |
| a row's bytes, text, flags | edits, places | `DocxTableRowIndex`, filled a group at a time from the anchor |
| header rows (`HeaderRowEnd` :1726) | repeated headers | the leading rows, read with the head |

`DocxTableRowIndex` gains the flag "joined to the row above" and the number of parts in its group sums. Today it is made by reading the table whole
(`TableRowsLocked`, Tables.cs:261) and is held for one edited table. **Decision:** it becomes sparse: group sums from the anchors, a group's rows read when
first touched. Then the caret entering a big table no longer reads all of it either.

Cost: an anchor of about 32 bytes per 64 rows (computed, not measured). It is index data written with the lines index beside the app (`FormatVersion` goes
up), no HTML and no XML. **Ask 1.**

Two facts from the code that shape this:
- `DocxCompactBlockTable` finds a block by rescanning its span, and a span holds a table whole. A window of rows in a huge table must therefore start its
  read at the row anchor, not at the block's span.
- The scanner's block text length counts the `w:t` text (`DocxBodyBlockScanner` :403-404); a place in a table is counted by `DocxTableText`, with a mark
  after each paragraph. The anchors need the **second** count, so the index pass must learn it, with a test that both agree on every table of the corpus.

## 4. The service

New call, .docx first: `TableParts(documentId, block, firstPart, count)`:

```
{ version, rowCount, partCount, headerParts,
  head,                      // the <table ...><colgroup>...</colgroup> opening, the same for every part
  parts: [{ part, row, rows, textStart, textLength, firstNote, html /* <tr>... */, notes }] }
```

- `Blocks` answers a body table with its head facts (rows, parts, header rows) and **no** row HTML.
- The renderer gets `RenderTableRows(head, rows, rowIndex, rowCount, ...)`; `RenderTable` stays only for a table inside a cell or a text box, on the same
  row-drawing function. `ReadBlocks` of a whole table is no longer called to draw it.
- What a row needs beyond itself, and what is read for it:

| Drawn thing | Depends on | Read |
|---|---|---|
| conditional formats (`RowConditions` :1752) | row index, row count | the index |
| `rowspan` (`CountVerticalMergeSpan` :1822) | the rows below | its part, whole by definition |
| table indent (`TablePlacementCss` :1802) | the first row's first cell margins | the head (first row's properties kept with it) |
| header rows | the leading rows | the head |
| top border, collapsed | the row above (§5.2) | one row more |
| formula fields (`DocxFieldTable` :520) | any row | the rows the formula names, on demand; a part that has one says `ReadsOtherBlocks` |
| `SEQ` counters, fields open from before | all before | the state at the anchor, then the group's rows |
| footnote numbers | the note references of the block | the index's references from `firstNote` on |

List numbers inside cells need nothing: only a block's own first paragraph gets a label (`_listLabel`, :91, :370) and the scan counts body-level paragraphs only
(DocxBodyBlockScanner.cs:420), so a numbered paragraph in a cell is drawn without its number today. That is a gap of its own, not made or closed here.
When it is closed, the counters join the anchor's state.

### 4.1 What is sent for one key in a cell

Edit reply: as today, plus on its `BlocksChanged` entry `rows: { first, removed, inserted, textDelta }`. The fact exists already: `RowsChange`
(Tables.cs:315). `TellLettersLocked` drops it; it is passed on, by undo and redo too (`UndoOrRedoInTableLocked` :415).

Then one `TableParts` of **one part**, when the page next asks for it. Nothing of any other row. `followContentChange` marks that part stale, not the block.

| Edit | Told | Other parts drawn again |
|---|---|---|
| a key, a format in a cell | that row | none, unless its bottom border changed: the next one |
| row added or deleted | the splice | the rows next to it; when the table has row bands, those **on screen** below (`bandsFrom`, a kept part is stale when next shown, as list numbers are told by `Renumbered` and not by item) |
| last row added or deleted | the splice | the old and the new last row (last-row format, outer border) |
| merge or split of rows | the rows, their parts before and after | none |
| column command, table properties, style | the block (whole) | all: those shown now, the rest when shown. Every row's XML does change |

**Ask 2:** a band change redraws only what is shown, but if a band's format has another font size or spacing, all rows below change height. The pages
below are then laid out again from the edit on. This is what the document says; it is the only row edit whose layout work can go past the joint.

## 5. The drawing

### 5.1 Column widths

A drawn window must have the columns of the whole table. Today no `<colgroup>` is written; widths are `tcW` in the cells' CSS (`DocxTableFormatting.CellCss` :88)
and, unless `tblLayout` is `fixed`, Chromium's automatic layout, which reads the text of **all** rows.

**Decision:** LibreOffice's rule (2.1): `table-layout:fixed` with a `<colgroup>` from `w:tblGrid`; a row whose spans do not add up to the grid places its cells by its
own widths by the conditions of `shouldInsertRow`, drawn as its own nested grid. The grid is in the head, so every part agrees.
**Ask 3:** autofit tables whose grid differs from what Chromium works out now will look different (closer to LibreOffice). Whether Word's saved `tblGrid` holds the
widths Word shows is **not verified**; the Word run in §12 decides it before the change.

### 5.2 Borders between parts

- **Pages view:** the rows of one page stand in **one** `<table>`, so borders collapse as now. Only the first row of a page is an edge.
- **Continuous view:** each part is its own `<table>`. A part after the first starts with an empty row of no height that has the cells and bottom borders of the row
  above, and a part before the last draws no bottom border. Chromium then settles the shared edge by the same two rows as in a whole table. Tables with
  `tblCellSpacing` (separate borders) need no such row, but their spacing must not be counted twice.
- LibreOffice too gets the row above from the **table**, not from the page: `SwRowFrame::Format` :5464 looks up the previous line in the table structure.
- **Not verified:** that the empty row gives the same pixels. First thing to test (§11 step 2); if it does not, the service resolves the edge. No code is built on it before.

### 5.3 The continuous view and a table of 2,000 rows

- The scroller's list is the blocks with each body table replaced by its parts. `count` = blocks − tables + parts. A mapping (scroller row ↔ block, part) works
  by the tables' prefix sums: O(log tables), held as numbers.
- Drawn: the parts in the window only. The scroller keeps the screen and at least 1,200 px at each side (`MIN_EDGE_PX`, useWindowedScrollerWindow.ts:48) and grows by
  40 rows (`EXTEND_ROWS` :45). For 30 px rows and a 900 px screen that is about 110 mounted rows, not 2,000 (computed, not measured).
- `row-weights`: a part's text length from its group until its row is read. Landmarks, pinned rows (selection ends, caret) and `scrollToIndex` use the mapping.
- Row added: `replaceRows(at, 0, 1)` as a paragraph is today; the parts after it keep their elements and only their index moves (as `onLinesInserted`).
- *Difference from LibreOffice, named:* none in what is drawn. A row's height is known only once it is mounted (as every paragraph's here).

### 5.4 Places in a drawn table

About 60 places in `useFastDocViewEditor.ts` count from a block's text root; so do find, spelling and copy. **Decision:** `Place { block, offset }` stays. A drawn part carries `data-block`,
`data-part`; its text start is looked up in the page's own table of parts, **not** written into the HTML, so a key does not touch the parts below. All reading goes
through two functions: `placeOf` (part + offset inside → block offset) and `blockElement(block, offset)` → the part that shows it. The
callers that ask for a block's element without an offset are changed one by one; none may assume the whole table is there.

- Selection over parts not mounted: only its ends are pinned, the text comes from the service, as for blocks (`scrollerPins`).
- Up / Down (`gridOf`, fastDocViewTableLines.ts:15, builds the grid of all rows): over the caret's part and the next one. If that is not mounted, it is brought in first, as for the next paragraph.
- The caret in a cell whose part scrolls away: `caretAway`, as for a paragraph.

## 6. A page start names a row

```ts
interface PageStart { block: number; row?: number; offset: number; y0: number; ... }
```

In a body table `row` is the **first row of the part** the page starts in; `offset` and `y0` count from that part's start. Elsewhere `row` is absent.

- Page starts on a whole row: `offset` 0, `y0` 0. Page starts in a cut row or inside a merge: the part is drawn whole, pulled up by `y0` as a cut paragraph is.
- Order: block, row, offset. `sameStart`, `compareStarts`, `PagedPageList` (one Int32 column more: 23 bytes a page instead of 19), `pagedLayoutCodec` (a flag and a varint,
  `FORMAT_VERSION` 2) and the identity in `pagedRows.ts` follow. `PAGED_LAYOUT_VERSION` 42 goes up.
- **Why from the part and not from the table:** a letter typed in row 3 then changes no page start of row 900. With a table-wide offset every later start
  of the table would have to be moved, and the joint after an edit (`isKeptStart`) would never match.
- Rows added or deleted: later starts of that block get `row + delta` in `pagesAfter`'s `move`, as blocks do now.
- Footnotes are named by block and ordinal (`PagedPageNote`, `NoteCarry`); `firstNote` gives a part's first ordinal.

## 7. Measuring

- A pass holds the header rows (when repeated) and the parts from the page's row on, in one `<table>`, by weight up to about the pages aimed at. If the table ends within that, the
  next blocks follow. `BlockCache` entries are blocks or parts; one bound for both.
- The page's start: the drawn rows are in page order, so the row is found by a binary search over the `tr` of the pass. Then the search in its cells as now.
- `probeTop` lays out **one part**, with the table's head.
- **A page with repeated headers, or cut, needs its own flow** (`repeatsHeader`, `cutsTable`). That stays: `cutsTable` exists because Chromium lays a fragmented table out
  taller. But inside such a table the pass is bounded to one page and its look-ahead, so a table of P pages costs P pages, not P × the table.
- After an edit: `planBlocksChanged` starts at the page before the changed **part** and goes on until a page starts where one did (`isKeptStart` with `row`).
  LibreOffice: format the row, move the rest, split or take back rows until it fits (2.1).

### 7.1 Which rows split, keep, repeat

| Case | LibreOffice | Here |
|---|---|---|
| row may be cut | not when its height is fixed, not a repeated headline, else its attribute (`IsRowSplitAllowed` :5928) | `data-cant-split` as now, plus: an exact height never. Not told now: `RenderTable` writes `data-cant-split` for `w:cantSplit` only |
| row taller than a page | cut whatever the attribute says (`Split` :1232-1240) | as now (fixture `tall-cant-split-v1`) |
| headers do not all fit at the table's start | repeating turned off for the table (`SetRowsToRepeat(0)` :1282-1300; not inside a section, not in a split frame) | decided from header height and page height; the starts carry no `repeatsHeader` |
| the row after the headers may not be cut and does not fit under them, but fits a page | that page alone has no headline (`bOmitHeadline` :1329-1330 and :1434-1435, `RowFitsUnderHeadline` :6864) | `repeatsHeader` absent on that page start |
| cut row continues | headlines on top (:1475-1488), then the rest (follow flow line :1522) | header rows, then the part pulled up by `y0` and clipped |
| merged cell over the break | a row-span line is put in the follow (:1525-1546); the text goes on there | the merge's part drawn whole, pulled up by `y0`; a merge over 64 rows as in §3 |
| row keeps with the next | first paragraph of its first cell (`ShouldRowKeepWithNext` :5951); rows are moved on together (:1363-1401) | as now, within the pass; the page before is in the pass after an edit |
| whole table keeps with what follows | only up to 64 rows (`bLargeTable` :2462) | row count from the index |

Corrected in PAGED-VIEW-DESIGN.md §2.4 with this: it said the *row* keep is skipped for more than 64 rows. The source skips `bEmulateTableKeep`, the keep of the **whole table** with
what follows it; `bTableRowKeep` still works in a large table.

### 7.2 Tables in tables

- A nested table is part of its outer row: drawn, sent and measured with it. Its rows are not parts. It is cut over a page with its row, by the search in the cell's text.
- LibreOffice cuts nested rows too (`lcl_PreprocessRowsInCells` :572), and keeps the outer row whole-page when the first nested row may not be cut and does not fit (:1309-1327).
- Widths: the nested grid, by the rule of §5.1.
- **Limit, named:** one cell that holds a table of thousands of rows is one row, and a key in it costs that row. LibreOffice formats only the nested row, so it
  is better there. The way out would be parts inside a cell. **Ask 4:** leave it so until a real document shows it?

## 8. What each action costs

n = rows of the table, w = parts on screen with their margin, p = parts on a page, g ≤ 64 = a group or part.

| Action | Today | After | LibreOffice |
|---|---|---|---|
| open, first index | whole file once | the same pass; an anchor per 64 rows | the whole table is built at load |
| table comes on screen | n read, drawn, sent, mounted | w + g read; w drawn, sent, mounted | paint: the rows in the rectangle; layout done before |
| scroll in it | nothing (all is mounted) | the new parts | paint of the new rows |
| caret comes in | n read | g read | - |
| key in a cell | 1 row edited; n drawn and sent | 1 row edited; 1 part drawn and sent | paragraph, cell, row; the later rows move |
| same, Pages view | pages × n | from the page before to the joint: usually 2-3 pages of p | rows of the page piece; rows moved over the breaks |
| Enter in a cell | as a key | as a key | as a key |
| add or delete a row | n | 1 part and its neighbours; bands: w | the row; the later rows move |
| merge, split cells | n | the parts touched | those rows |
| column command | n (each row's XML changes) | n written once; w drawn | each row |
| undo of any of these | as the edit | as the edit | as the edit |
| page break in a header table | the table for each page | a page for each page | a page piece |
| find, select all and format, save | whole document, windowed | the same | the same |

Still proportional to n in memory after this step: 9 bytes a row for the table being edited (measured under 13 in `RunRowsReadPerKey`), and only for groups touched. `DocxTableRowIndex.Replace` (:135) moves the entries of all later rows and sums their groups again when rows are **added or deleted**: work that follows the table.
**Decision:** a group holds its own arrays and may have up to 128 rows; a row added or deleted changes its group only, and a full group is split in two. Finding a place goes over the group sums, one per about 64 rows.

## 9. What goes in the same change

- [US] `repeatHeaderRows`, `repeatHeaderOverCut`'s clone of the table, the class `paged-row-shown-before` (pagedFlow.ts) and what `removePageDrawing` undoes of them. Headers are drawn from the header parts.
- [US] `splitStart`'s list of all rows and `probeTop`'s clone of a whole table; `headerRowCount` and `spanningCells` over all rows before.
- [US] The whole-table path of `RenderBlocks` for body tables; `DocxTableRowIndex`'s constructor from a whole table; `TableRowsLocked`'s whole read.
- [APP] A table as one scroller row; `drawnHtmlOf` of a whole table (its part only); `gridOf` over all rows; marking a table block stale for a key in it.
- Test switches that read all rows (`ReadsAllRowsForTest`) stay only as the "fresh" side of comparisons.
- `cutsTable` stays (§7), with its cost bounded.

**.odt.** `OdtBlockHtmlRenderer.RenderTable` :1050 already writes a `<colgroup>`, and it uses the same paged code. If it stayed on whole blocks, all the old page code would have to stay. **Decision:** it
answers the same call: its rows drawn by range from the block's XML. *Named:* reading that XML stays proportional to the table (.odt is not edited here, and it is read once a window). Row anchors for .odt can follow.

**HTML and other markup.** `MarkupWindowedDocument` can hold a `<table` block (:611) and has no sections (:134). Whether it is ever shown in the Pages view, and how its automatic widths would be fixed: **not verified**.
Step 5 may not delete the old page code before this is settled.

## 10. Where it can go wrong

- **Two drawings of one part** (header copies): the copy has no ids, is not editable and is not counted in any offset, as `paged-repeated-header` is now.
- **Typing in a header row:** the copies on the shown pages are drawn again: as many as pages shown.
- **An edit while a part's fetch is out:** a part's reply has the copy's version; it goes through the same checks as a block's, with row splices added to the changes it is moved through.
- **Journal, undo over a save:** they name bytes and blocks, not parts. No change.
- **Deleted rows** (`trPr/w:del`, not drawn, RenderTable :1655): a part can be empty. It gets no scroller row, so the number of parts counts drawn rows only.
- **`WordParagraphFloats.Hoist`** runs on a block's whole HTML (DocxWindowedDocument.cs:430). It moves a frame to the start of its own paragraph only (`ParagraphOpenEnd`, WordParagraphFloats.cs:63), so it can run per part.

## 11. Steps, each whole and tested

1. Index: parts and anchors, sparse `DocxTableRowIndex`. No visible change.
2. Proof of the two assumptions: widths from the grid against real Word, and the shared border of two parts against the whole table. **Stop and report if either fails.**
3. Service: `RenderTableRows`, `TableParts`, `rows` in the change told. .docx and .odt.
4. Pages view: `row` in the page start, passes by parts, headers from parts.
5. Continuous view and editor: parts as scroller rows, places by part. The old code of §9 is gone.

Steps 3-5 reach master together: between them there would be two ways of drawing a table.

## 12. Tests

| What | How | Where |
|---|---|---|
| any range of rows = the same rows cut from the whole drawing | all table fixtures and the Word corpus, random ranges; HTML equal but for the edge row | .NET tests |
| after random edits (keys, Enter, rows, merges, undo, redo) what is kept = a fresh read | as `RunRandomInRows`, plus parts, anchors, text starts | .NET tests |
| anchors' text count = `DocxTableText`'s | every table of the corpus | .NET tests |
| work of a key, a row added, a table coming on screen | rows read, drawn, sent and mounted on 200, 2,000, 20,000 rows: the counts must be equal | .NET tests; live test in GitHub Actions |
| pages after an edit = pages laid out fresh; blocks, parts and pages measured do not grow with n | a new check beside `rowsAfterEditCheck.mjs` | page-checks.yml |
| headers, cut rows, merges over pages, headers too tall, row that does not fit under them | the `test-data/paged-tables` fixtures, new ones for the last two and for a merge over 64 rows | golden and LibreOffice probe workflows |
| shared border, cell spacing, right-to-left tables | pixels of parts against the whole table | page-checks.yml |
| column widths | Word (COM) and LibreOffice against ours: autofit, fixed, percent, grid that does not match, nested | word-page-compare.yml, libreoffice-probe.yml |
| caret, selection, copy, find, spelling, Up/Down across parts not mounted | live test scenarios | notebook-live.yml (app) |
| speed | key to paint in a 20,000-row table beside Monaco with a file of 20,000 lines, same run | GitHub Actions |

## 13. For the user

1. Index data for tables: about 32 bytes per 64 rows in the lines index beside the app, kept in memory with it (20,000 rows: about 10 KB). No drawn or read text is kept.
2. Row bands with another font size or spacing: a row added in the middle lays the rest of that table's pages out again. Accept?
3. Column widths from the table's own grid, as LibreOffice, instead of from the text: some autofit tables will look different from today.
4. A table of thousands of rows **inside one cell** stays one unit for now?

## 14. Not verified

- That Word's `tblGrid` holds the widths Word shows, for autofit tables.
- That the empty edge row gives the same border pixels as one whole table.
- Floating tables (`tblpPr`): how they are drawn and paged now.
- Whether a row of exact height is cut in the Pages view today (it is not marked; Chromium's own rule was not looked at).
- Markup documents in the Pages view.
- `SwTabFrame::Format` :3848 was read in part (position and width; no work by rows seen in that part); `lcl_ArrangeLowers`, `SwTabFrame::Invalidate`, `HandleTableHeadlineChange` and the bodies of the
  border painters in paintfrm.cxx were not read, so nothing here stands on them. `InsertFollowTopBorder` (paintfrm.cxx:2922) shows that LibreOffice may add a top border to a follow **without** headlines;
  what the first row of a page draws on top must be compared with it in step 4.
- How the live index would keep the anchors of an edited table (`DocxBlockRecordTree` holds a record per block; not read for this).
- The app's calls by block text root in find, spelling, copy and VS Code find were listed with a search, not read one by one.
- Every number marked "computed".
