# Tables drawn and paged by rows (design, no code yet)

Written 2026-12-25 on FastDocView `0a823f1e` and the app's `undo-next-app` `ef0c5d7fd`. The third step for big tables: the first two
made an edit read and write only its rows (`DocxWindowedDocument.Tables.cs`); drawing, sending and paging still take the whole table.

- **[LO]** LibreOffice core master, `sw/source/core/layout/tabfrm.cxx` unless another file is named. **[VS]** VS Code main. **[US]** this repo; **[APP]** the app
  (`vue-frontend/src/features/fast-doc-view`, `CSharpBackend/KitveiHakodesh.Core/FastDocView`). Line numbers are those of the copies read on 2026-12-24/25.
- **Decision** = chosen here. **Not verified** = not read or not measured; nothing may be built on it before it is (§14).
- A second reader opens the citations before any code (root CLAUDE.md, "Two sources of truth"). Done once on `43cd11f9`; what was found is settled in the text and in §15. **No code before the
  coordinator says so**, and none on a part marked "not verified".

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
  valid frame costs a visit, no format. The table piece's own height is then summed over all its rows (`SwTabFrame::Format`, end, just before :4130): a cheap walk, but one of the
  whole piece. `SwRowFrame::AdjustCells` :5638 touches that row's cells and the master of a merged one. A row that grows
  grows the table by the difference (`SwTabFrame::GrowFrame` :4130), and what follows gets a new position.
- **But not everywhere.** `Split` starts with `lcl_InnerCalcLayout(Lower(), LONG_MAX, true)` (:1183) and walks from the table piece's first row to the
  one that does not fit; `lcl_RecalcTable` :2132 without a first row starts at the first. That is the rows of one page piece (a new table: all of them).
- **Rows move page by page.** Too low: `Split` moves the rows after the cut to the follow; then the follow's whole `MakeAll` runs (:3355, nested at most 4 deep, `nStack < 4`), and after it
  `lcl_RecalcRow` from its first lower - a repeated headline, if there is one - over all rows down to the page's bottom (:3363). Room again: rows are taken back from the
  follow (`MakeAll` :2796-2927), a whole merge at once (`lcl_GetMaximumLayoutRowSpan` :971, used at :1036 and :2894).
- **Painting.** Content: `SwLayoutFrame::PaintSwFrame` (core/layout/paintfrm.cxx:3756) goes through the lowers, paints those that overlap the rectangle and ends at `aShortCut.Stop`.
  Collapsed borders: each paint makes a `SwTabFramePainter` (:4778), whose constructor (:2429) visits every cell of the page piece (`HandleFrame` :2436).
- **Widths never come from the text.** On import the separators come from `w:tblGrid` when its columns are as many as the row's spans add up to
  (writerfilter DomainMapperTableManager.cxx:706), else from the row's own cell widths (`shouldInsertRow` :572, used at :793). The grid is relative (:697-703): §5.1.

### 2.2 VS Code

`RenderedLinesCollection` (src/vs/editor/browser/view/viewLayer.ts): `onLinesChanged` :156 marks the changed line alone; `onLinesInserted` :179 and
`onLinesDeleted` :98 before the window only move its first line number, inside it they splice; the other line objects are kept.
A table row is our line.

## 3. The unit: a part

**Decision.** The block stays the address in the file, the service and the editor (`block`, `offset` in the table's text). What is drawn, sent, kept,
mounted and measured is a **part**: one `w:tr` of a body table, or the rows that vertical merges join, however many.

- `.doc` already works so: an outer row is its own `<table class="table-row" style="table-layout:fixed">` (`DocBinaryParagraphHtmlRenderer.RenderRow` :563).
- Rows joined by a merge stay together because their heights depend on each other: the last row takes what the merged cell needs over the
  rows above it (`lcl_CalcMinRowHeight`, case `-1 == nRowSpan`, :5296-5309).
- **A long merge is not cut** (changed from the first version, which cut every 64 rows). Such a cut moves when a row is added above it inside the merge, so every later part would be another one;
  a cut that stays with its row instead depends on the edits made, and a fresh read would give another drawing; and text taller than the first piece would make rows taller there, where
  LibreOffice and Word give the rest to the merge's last row. *Named breach:* a key in a merge of m rows costs m. It is the same kind as a table inside a cell (§13.4). The way out is a step of its own:
  each row a part, the merged cell a layer over them, and the last row's height as `lcl_CalcMinRowHeight` works it out (cell less the rows above).
- **A merge from a header row into the body** joins them in one part. The header is therefore named by **rows** (`headerRows`), never by parts: a repeated header draws those rows of the first part(s) alone, the merged
  cell ending with them, as the browser ends it today in `repeatHeaderOverCut`, which removes the other rows. What LibreOffice draws there was not read.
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
first touched. That alone does not make the caret coming in cheap: `TextOfBlockRead` (Tables.cs:230) reads the whole table and sends its whole text to the page. §4.2 replaces that call for tables.

Cost: an anchor of about 32 bytes per 64 rows (computed, not measured). It is index data written with the lines index beside the app in the existing pass (`FormatVersion` goes
up; an index of the old format is made again, no reader for it), no HTML and no XML. `TableRowsLocked`'s read of the whole table goes in the same change. The size is measured (§13.1).

**How an edit keeps the anchors.** `DocxBlockRecordTree` holds one record a block and, beside it, lists of items by record (page breaks, notes, bookmarks). `ChangeBlock` on a record that is not the last one put in
the change buffer copies all its items there (its `Replace` path). Anchors must not be such items: 313 of a 20,000-row table would be copied at the first key after an edit elsewhere. **Decision:** a table's record holds one
reference to a tree of its groups, `DocxTableRowTree`, on the same base class (`DocxRedBlackTree`): a node is a group with its own small arrays and cached sums. A key changes one group and the sums above it, O(log groups); a row
added or deleted changes its group, split in two over 128 rows and joined with its neighbour under 16. The file's groups stay as read; a changed one is a new object in its place. An undo makes the opposite change, as it does for the record tree now. The
save's rewrite of the index goes through the groups once, as through the blocks (a whole-document command).
The items of a table (page breaks, notes, bookmarks, index entries, field state) move from the block's record into these groups, by row. Then the copy of a big table's items at the first key, left open by bb5ae874, is gone too.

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

- `Blocks` answers a body table with its head facts (rows, parts, header rows, text length, footnote count, and the text length of each 64-row group for weights, §7) and **no** row HTML.
- The renderer gets `RenderTableRows(head, rows, rowIndex, rowCount, ...)`; `RenderTable` stays only for a table inside a cell or a text box, on the same
  row-drawing function. `ReadBlocks` of a whole table is no longer called to draw it.
- What a row needs beyond itself, and what is read for it:

| Drawn thing | Depends on | Read |
|---|---|---|
| conditional formats (`RowConditions` :1752) | row index, row count | the index |
| `rowspan` (`CountVerticalMergeSpan` :1822) | the rows below | its part, whole by definition |
| table indent (`TablePlacementCss` :1802) | the first row's first cell margins | the head (first row's properties kept with it) |
| header rows | the leading rows | the head |
| the lines above it and their room | the row above (§5.2) | one row more |
| formula fields (`DocxFieldTable` :520) | any row | the rows the formula names, on demand; a part that has one says `ReadsOtherBlocks` |
| `SEQ` counters, fields open from before | all before | the state at the anchor, then the group's rows |
| footnote numbers | the note references of the block | the index's references from `firstNote` on |

List numbers inside cells need nothing: only a block's own first paragraph gets a label (`_listLabel`, :91, :370) and the scan counts body-level paragraphs only
(DocxBodyBlockScanner.cs:420), so a numbered paragraph in a cell is drawn without its number today. That is a gap of its own, not made or closed here.
When it is closed, the counters join the anchor's state.

### 4.1 What is sent for one key in a cell

Edit reply: as today, plus on its `BlocksChanged` entry the change in rows. Most of it exists already: `RowsChange`
(Tables.cs:315). `TellLettersLocked` drops it; it is passed on, by undo and redo too (`UndoOrRedoInTableLocked` :415).

```
rows: { first, oldLast, newLast,     // these rows are others: whole parts, by the parts before AND after the change (a merge or split)
        changed?,                    // only these of them, [first, last] pairs (the count is kept): Replace All, several undo steps
        textDelta, notesDelta,       // text and footnotes of the rows after them move by so much
        looksFrom?,                  // rows from here on are drawn otherwise: bands, last row
        heightsFrom?,                // ... and may be of another height (a band's or last row's font, spacing or margins differ)
        header? }                    // header rows came, went, or are changed
```

- **Joining several changes** (`DocxBlocksChange.Add` / `Then`: undo steps, Replace All). Both in the same single block with `rows`: the rows are joined by the same arithmetic as the blocks are (`Then`), deltas are added, `looksFrom` /
  `heightsFrom` are moved by the later change and the earlier one is kept (`Moved`, `Earlier`), `header` is either's, and changes that keep the count become one `changed` list, at most `MaxChangedBlockRanges` pairs, then
  the whole range between them. If either has no `rows`, or the joined range is more than that one block: no `rows`, the block is told whole.
- **`Equals`** compares `rows` too. **`Reaches`** answers for other blocks and does not change; its twin for a part (`ReachesPart`: in the range, from `looksFrom` on, notes after a changed note count, a formula field in it)
  is one rule in C# and its copy in `pagedBlockCache.ts`, as `isReached` is now.
- **What is still told whole.** `ChangeOfRowsLocked` returns null when note references, bookmarks, index entries, field markup or the count of page breaks change. With the items held by row (§3.1) the first three and the page breaks become a splice of the
  group's items; a change of field markup stays whole, since a field may go on into other rows. Until that is built, adding a footnote in a cell and its undo cost n; it belongs to the index step (§11, 1b).

Then one `TableParts` of **one part**, when the page next asks for it. Nothing of any other row. `followContentChange` marks that part stale, not the block.

| Edit | Told | Other parts drawn again |
|---|---|---|
| a key, a format in a cell | that row | none, unless its bottom border changed: the next one |
| row added or deleted | the splice | the rows next to it; when the table has row bands, those **on screen** below (`bandsFrom`, a kept part is stale when next shown, as list numbers are told by `Renumbered` and not by item) |
| last row added or deleted | the splice | the old and the new last row (last-row format, outer border) |
| a key or format in a header row | that row, `header` | its copies on the pages shown |
| "repeat header rows" on or off, a header row added or deleted | the rows, `header` | the header rows; the pages by §7.2 |
| merge or split of rows | the rows, their parts before and after | none |
| column command, table properties, style | the block (whole) | all: those shown now, the rest when shown. Every row's XML does change |

A band change redraws only what is shown. If the bands' formats differ in what changes height, `heightsFrom` is told and the pages below are laid out again: the screen first, the rest when idle (accepted, §13.2). Rows below are not
rewritten in the file.

### 4.2 Text of a row

`paragraphText` of a table block gives the text of all of it. New: `TableRowText(documentId, block, offset)` → `{ row, rowCount, textStart, text }`, the text of the part that holds the offset, g rows read at most.

- The session's known texts are kept by (block, part) for tables; an edit moves the later ones by `textDelta`.
- `checkEditable`, `placeInFile`, `placeToFormat` (useFastDocViewEditor.ts:461, :489, :506) compare the drawn **part's** `domText` with the part's text. The rule stays: no offset is sent against another text.
- Callers that ask for a text only for its length take `textLength` from the head facts.
- For a table block `paragraphText` is refused, so that no caller reads the whole of it unnoticed.

## 5. The drawing

### 5.1 Column widths

A drawn window must have the columns of the whole table. Today no `<colgroup>` is written; widths are `tcW` in the cells' CSS (`DocxTableFormatting.CellCss` :88)
and, unless `tblLayout` is `fixed`, Chromium's automatic layout, which reads the text of **all** rows.

**Decision:** LibreOffice's rule (2.1): `table-layout:fixed` with a `<colgroup>` from `w:tblGrid`; a row whose spans do not add up to the grid places its cells by its
own widths by the conditions of `shouldInsertRow`, drawn as its own nested grid. The grid is in the head, so every part agrees.

- **Scaling.** The grid's numbers are relative: a separator stands at (sum of its columns) / (sum of all) of the table's width (:697-703, :761). The table's width is `w:tblW`; when that is a fixed width smaller than the grid's
  sum, the grid's sum (:716); when it is not given, the grid's sum, and in a nested table 100 % of its cell (:720-735). Here: `<col>` in per cent of the grid's sum, and the table's CSS width by these rules.
- **A row that does not fit the grid**, and its cells have widths (:793): its own widths relative to their sum. `shouldInsertRow` gives that to every fixed table, to a row with as many widths as grid columns used, and to a row that uses more
  columns than the grid has. In an autofit table the last cell is widened first (:840-849).
- **When it says no** - an autofit table whose row uses fewer columns than the grid has - no separators are set at all (:706-:875: neither branch). What Writer then makes of the row was not read. **Decision:** the cells stand on the grid columns
  they do use and the rest of the row stays empty, as Chromium draws such a row in a table with a `<colgroup>`. That is our choice, not LibreOffice's; compared in the Word run.
- Autofit tables whose grid differs from what Chromium works out now will look different (closer to LibreOffice). Word's saved `tblGrid` holds the widths Word shows (real Word, run 51732571263: tables by contents,
  with a long word, by the window, fixed, percent, uneven, nested, right-to-left, and a foreign one once Word saved it: 0-1 pt). **Two known differences:** a file another program made, whose grid is not its cells' widths, as given: 84 pt off;
  a long word typed by us in an autofit cell: Word widens the column when it opens the file, 42-156 pt off our old grid (fixed and uneven tables stay). Whether our edit should widen the grid as Word does is a later step of its own, LibreOffice's answer read first.

### 5.2 Lines

**Proof run (Chromium, `tablePartsProbe.mjs`, 40 random tables, whole and fractional line heights): with CSS collapsed borders the parts are not the whole table.** An empty row with the bottom borders of the row above: 40 of 40 differ, up to 6.5 px in
height (a row is as high as its tallest cell with that cell's half of the line; the empty row takes the thickest half). Each part drawing its own half of the line: heights equal, 38 of 40 differ. In the table looked at (seed 1) only lines differ: a dashed line in two
halves whose dashes do not meet, vertical dashes that start again at each row, corners. So collapsed borders are given up, for whole tables too.

**What LibreOffice does.**
- *Room.* `SwRowFrame::Format` (:5464; :5490-5580): all cells of a row start their content at one height, the row's top margin = the larger of (its own cells' largest top line + distance, `lcl_GetTopSpace` :5325) and (the thickest **bottom line of the row above** + the
  largest top distance). The bottom margin is the distance alone (`lcl_GetBottomLineDist` :5395). So the shared line has its room in the row **under** it. The last row's bottom line is the table's (`GetBottomLineSize`).
- *Place.* `SwTabFramePainter::Insert` (paintfrm.cxx:3071): a horizontal line is drawn from the edge **down** (`RefMode::Begin`), a vertical one centred on the column's edge (`RefMode::Centered`).
- *Which line wins.* `Insert( SwLineEntry&, bool )` (:3186) cuts the two lines of an edge into segments and takes `std::max(new, old)`. For a document from Word `Style::operator<` (svx/source/dialog/framelink.cxx:306) compares first by Word's weight, [MS-OI29500]
  2.1.168 for §17.4.66: the border's number × its width (single 1, double 3, ...; dotted and dashed weigh 1, whatever their width; `GetWordTableCellBorderWeight` :217), then by width, then double over single; equal: the later one, that is the lower or
  the right cell's. CSS takes the wider line instead, so today some edges show another line than Word.
- *Joints.* `FindStylesForLine` (:2757) finds the lines that meet at each end; for documents from Word the outer lines run through (`bWordTableCell`).

**Decision: the row under an edge owns its line; no CSS borders in a body table.**
- The table is `border-collapse: separate; border-spacing: 0` (or its `tblCellSpacing`, with today's own borders of each cell). The service works out each edge from the two rows beside it and writes a row's lines as one element of its own, positioned over the row: the
  horizontal segments of the edge above it, from its top down, and its vertical lines, centred, from its top to its bottom. Column places are per cent of the grid (§5.1), so no text is measured. The room is `padding-top` of the row's cells, by LibreOffice's rule.
- The last row's bottom line stands in a last line of the table. The same piece ends the table on each page.
- A row's drawing then depends on **that row and the one above** and stays in its own box: nothing of it is shared with another part. The line elements hold no text and are outside the cells' content, so a key in a cell does not touch them.
- A changed bottom border in a row redraws the next row, as §4.1 has it already.

**Proof run on this way: 0 of 80 tables differ** from the whole table drawn by the same rules, in height and in pixels. Against today's drawing: tables with the same line on every edge (1, 2, 3, 6 px) are exactly as high as today; random mixes of lines are 1 px lower to 16 px
higher over 8 rows, because one thick line moves all cells of its row, as in LibreOffice.

**Real Word (run 51733414419, a 6 pt line where thick, else 0.5; the text's place in each cell of 5 rows by 3 columns).** *Down:* a thick line between rows 2 and 3 at one cell, written under the upper cell or over the lower one, moves the text of **all** cells of row 3
by 5.25 pt (108.00 against 102.75) and nothing of row 2: the room is the row's under the line, whole, as LibreOffice's `lcl_GetTopSpace`. *Across:* a thick line at the side of one cell moves nothing, neither across nor down. Thick on every edge: rows 20.25-21 pt apart against
15-15.75, the first row 5.25 pt lower, and across +2.25, +1.5 and -0.75 pt in the three columns.

**Costs and open points.**
- About one element a line more in the DOM (a plain table of c columns: 2c + 1 a row). Mounted rows only; its time is measured in step 4.
- A row whose cells all belong to merges from above has no cell to hold its lines: they are drawn by the row that holds the merge, down to the part's end. To be built and tested; not in the probe.
- *Joints* are simpler than LibreOffice's: a horizontal line runs over the vertical ones by half of the thicker one. A difference of some pixels at a corner where thick lines meet.
- Text from the side: Chromium's collapsed cell loses half of its side lines; here the inset is the cell's margin alone. For one cell Word does the same (above: a side line of 6 pt moves no text). With thick lines on every edge Word moves it by up to
  2.25 pt; by what rule is not known: a named difference.
- **A page's end.** The multi-column flow shows no line under a page's last row, since the line belongs to the next row (`lined-pages.png`). The page adds the closing line itself, LibreOffice's way: the last row's own bottom line, with its room (`GetBottomLineSize`). A
  row that then does not fit goes to the next page. Today the page cuts the shared line: of 3 px, one was seen at the end of page 1 and two at the start of page 2.
- *Lines LibreOffice adds* there for cells that carry none: the first row of a follow **without** repeated headlines gets the bottom line of its page piece's last row (`InsertFollowTopBorder` :2922), and the last row of the **first** piece the top line of its first row
  (`InsertMasterBottomBorder` :2996). One row's lines from the other end of the page. Step 4, with a fixture; the Word run's PDFs show what Word does.
- Tables in text boxes and in cells are drawn by the same rules, so that there is one way of drawing lines.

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

In a body table `row` is the last **row whose top is at or above** the page's start; `y0` is how far below that top the page starts, and `offset` the first text shown there, counted from that row's start. Elsewhere `row` is absent.

- Page starts on a whole row: `offset` 0, `y0` 0, inside a merge too. Page starts in a cut row: `y0` > 0. The part that holds the row is drawn whole and pulled up by (the row's top in it) + `y0`, as a cut paragraph is.
- The row and not the part names it, so a merge or split elsewhere, or another rule for parts later, changes no page start.
- Two starts in a table are the same when block, row and offset are, and `y0` within half a pixel: two places in a cut cell without text have one offset.
- Order: block, row, offset, y0. `sameStart`, `compareStarts`, `PagedPageList` (one Int32 column more: 23 bytes a page instead of 19), `pagedLayoutCodec` (a flag and a varint,
  `FORMAT_VERSION` 2) and the identity in `pagedRows.ts` follow. `PAGED_LAYOUT_VERSION` 42 goes up.
- **Why from the part and not from the table:** a letter typed in row 3 then changes no page start of row 900. With a table-wide offset every later start
  of the table would have to be moved, and the joint after an edit (`isKeptStart`) would never match.
- Rows added or deleted: later starts of that block get `row + delta` in `pagesAfter`'s `move`, as blocks do now.
- **Footnotes are named by row.** `PagedPageNote`, `NoteCarry` and the keys of `noteHeights` (pagedLayout.ts:873) name a note by its ordinal in the block; a note added in row 3 would rename all later ones. They become (block, row, ordinal in the
  row), and move with `row`. The printed number still comes from the index (`firstNote`). `carriesFrom` asks for the changed **rows** in that block.
- `.rtf` and `.doc` have a block a row and no `row`: a block that is a table of one row. Nothing changes for them; headers do not repeat over such blocks today (`repeatHeaderRows` looks in one block) and that stays as it is.

## 7. Measuring

- A pass holds the header rows (when repeated) and the parts from the page's row on, in one `<table>`, by weight up to about the pages aimed at. If the table ends within that, the
  next blocks follow. `BlockCache` entries are blocks or parts; one bound for both.
- The page's start: the drawn rows are in page order, so the row is found by a binary search over the `tr` of the pass. Then the search in its cells as now.
- `probeTop` lays out **one part**, with the table's head.
- **A page with repeated headers, or cut, needs its own flow** (`repeatsHeader`, `cutsTable`). That stays: `cutsTable` exists because Chromium lays a fragmented table out
  taller. But inside such a table the pass is bounded to one page and its look-ahead, so a table of P pages costs P pages, not P × the table.
- After an edit: `planBlocksChanged` starts at the page before the changed **part** and goes on until a page starts where one did (`isKeptStart` with `row`).
  LibreOffice: format the row, move the rest, split or take back rows until it fits (2.1).
- **Weights by row.** `weight(first, end)` counts blocks. A pass from row 900 would count the whole table, so its size, the progress, `pagesBetween` and a gap's fraction would all be wrong. It takes two places (block, row): the prefix over blocks as now, and
  inside a table the text lengths of its groups from the head facts (313 numbers for 20,000 rows, only of tables met), evenly spread inside a group.
- `pagesAfter` (pagedPageList.ts:114) copies every page after the edit on every edit. That is older than this design and follows the document's pages, not the table; it is a breach of "a small change costs a small change" of its own, to be measured and
  put in the plan as its own step.

### 7.1 Where the new pages may join the old ones

A kept page after an edit in a table is right only if everything above its first row that can be seen on it is as before. `isKeptStart` keeps a start in the edited block when all of these hold:

1. its row is after the changed rows' last part;
2. `heightsFrom` is not told, or the start's row is before it (then it is before the edit);
3. **headers:** the start has no `repeatsHeader`, or the height of the header rows is what it was. That height is kept once for each table met and measured again when `header` is told. Same height: pages join, and the header copies on the pages
   shown are drawn again. Another height, or rows more or fewer: every later page of the table is laid out again, the screen first and the rest when idle. LibreOffice makes the headline frames of each follow anew (`HandleTableHeadlineChange` :4297);
4. no note carried over the start is of a changed row.

Today a start inside the edited block is never kept (`start.block <= newLast`), which hides all four.

### 7.2 Which rows split, keep, repeat

| Case | LibreOffice | Here |
|---|---|---|
| row may be cut | not when its height is fixed, not a repeated headline, else its attribute (`IsRowSplitAllowed` :5928) | `data-cant-split` as now, and written for an exact height too (now for `w:cantSplit` only) |
| row taller than a page | cut whatever the attribute says, a row of **exact** height too (`Split` :1232-1240 `SetForceRowSplitAllowed`; its minimum height is then not the fixed one, `lcl_CalcMinRowHeight`: `HasFixSize() && !IsForceRowSplitAllowed()`) | Chromium does so by itself: an exact row of 120 px moved whole to the next page, one of 300 px was cut in pages of 200 (probe). Fixture `tall-cant-split-v1`, and one for an exact row to be added |
| a cut that leaves nothing | `lcl_RecalcSplitLine` :714 checks after the cut: the table fits (:825-882); every cell of the cut row that is not covered holds something (:887, not in a row already cut before); the row does (:905); the rest does, unless it is a row-span line (:914). One fails: the table is split again **between** the rows (`MakeAll` :3316-3324, `bTryToSplit = false`). | the pass looks at the cut it got: a cell whose first line did not fit on the page, or a rest without text or picture → the page ends before the row, unless the row is taller than a page. A fixture for each |
| height of a cut "at least" row | the first piece has no minimum (`IsInSplit`); the rest needs the minimum less what stands on the pages before (`lcl_calcHeightOfRowBeforeThisFrame` :5428, used at :5273) | follows from drawing the row once and pulling it up by `y0`; a fixture |
| more than 10 header rows | none repeats (DomainMapperTableManager.cxx:249-253) | `HeaderRowEnd` :1726 gets the same limit |
| headers do not all fit at the table's start | repeating turned off for the table (`SetRowsToRepeat(0)` :1282-1300; not inside a section, not in a split frame) | decided from header height and page height; the starts carry no `repeatsHeader` |
| the row after the headers may not be cut and does not fit under them, but fits a page | at the table's start: the first page keeps the headlines alone and the row goes to the next page without them (`bOmitHeadline` :1329-1330); later: that page alone has no headline (:1434-1435, `RowFitsUnderHeadline` :6864) | the first page ends after the header rows; `repeatsHeader` absent on that page start |
| cut row continues | headlines on top (:1475-1488), then the rest (follow flow line :1522) | header rows, then the part pulled up by `y0` and clipped |
| merged cell over the break | a row-span line is put in the follow (:1525-1546); the text goes on there | the merge's part drawn whole, pulled up (§6) |
| row keeps with the next | first paragraph of its first cell, never in a nested table (`ShouldRowKeepWithNext` :5951). The rows before the cut that ask are moved on with it (:1363-1401), up to a row that may be cut and holds a merged cell (:1373-1390), and not when that would leave only headlines at a table's start (:1396) | today `[data-keep-next]` on the paragraph (pagedFlow.ts:94), nothing on the `tr`. Chromium holds the row with the next when **any** cell's paragraph asks (probe: first, second and all alike). So `data-keep-next` goes on the `tr` by LibreOffice's rule and has no effect on paragraphs in cells; the probe's KEEP lines from Word are read first |
| footnotes against a row that has no room | the table or its own note moves (`lcl_GetFootnoteRescue` :1147, `MakeAll` :3254-3278) | the note rules of a page as now (`footnoteFixpoint`: the last reference's line moves with its note). A difference, named; compared on a fixture, a step of its own if pages differ |
| rows come back to a page with room | the follow's first line and all the rows it keeps with must fit (`ShouldBwdMoved` :4477, `CalcHeightOfFirstContentLine` :7085); a merge comes whole | nothing to do: pages are laid out forward from the page before the edit, so what fits is there |
| whole table keeps with what follows | only up to 64 rows (`bLargeTable` :2462) | row count from the index |

Corrected in PAGED-VIEW-DESIGN.md §2.4 with this: it said the *row* keep is skipped for more than 64 rows. The source skips `bEmulateTableKeep`, the keep of the **whole table** with
what follows it; `bTableRowKeep` still works in a large table.

### 7.3 Tables in tables

- A nested table is part of its outer row: drawn, sent and measured with it. Its rows are not parts. It is cut over a page with its row, by the search in the cell's text.
- LibreOffice cuts nested rows too (`lcl_PreprocessRowsInCells` :572), and keeps the outer row whole-page when the first nested row may not be cut and does not fit (:1309-1327).
- Widths: the nested grid, by the rule of §5.1.
- **Limit, named:** one cell that holds a table of thousands of rows is one row, and a key in it costs that row. LibreOffice formats only the nested row, so it
  is better there. An open breach, with its time measured in NOTES.md; parts inside a cell are a step of their own (§13.4).

### 7.4 What reads a whole block's HTML or text today

With `Blocks` giving no rows, each of these would get nothing. They change in the same step as `Blocks` (step 3-5), none is left on the old way.

| Reader | Instead |
|---|---|
| pagedView.ts `markedHtml` :546 (search marks) | by part: `markForDisplay(block, part, html)`; the host counts a match from the part's text start |
| `bookmarkOffset` :1567, `numberAtBookmark` (page numbers in a contents list) | the service names the bookmark's row (bookmarks are held by row, §3.1) and its offset in it; no HTML is parsed for a table |
| page fill :2172 (blocks of the page and two more) | the parts from the page's row to the next page's, and two more parts or blocks |
| the check at :1090 | the next page's start by (row, offset) in that part |
| editor `isDrawnAsFetched` :578, `untilDrawn` :3606, `levelsDrawn` :673 | the same on the part that holds the place; `levelsDrawn` is for list items, which a table block is not |
| `kindAt`, `fastDocument.blockAt(block).kind` | from the head facts, unchanged |
| joining paragraphs :1339 (blocks between that are only markup) | unchanged: a table is never between |
| copy, `copyStitched` (useFastDocViewCopy.ts:70) | the range read is made of parts, in steps as now; a table's rows are put in one `<table>` with its head. It compares lengths of `textContent` with the drawn **part**. Whole tables stay windowed reads |
| read aloud, FastDocViewPage.vue:672 | asks for parts, in steps |
| search results list, useFastDocViewSearchResults.ts:70 | the part of each match, a call for each run of parts |
| spelling (useFastDocViewSpelling.ts) | works on each drawn root; its places get the part's text start (`placeAt`, `replaceText`) |
| VS Code find, `rangeIn` (useVsCodeFind.ts:690) | the match's offset less the part's text start; `indexesIn(block)` narrowed to the part's text |

## 8. What each action costs

n = rows of the table, w = parts on screen with their margin, p = parts on a page, g ≤ 64 = a group or part.

| Action | Today | After | LibreOffice |
|---|---|---|---|
| open, first index | whole file once | the same pass; an anchor per 64 rows | the whole table is built at load |
| table comes on screen | n read, drawn, sent, mounted | w + g read; w drawn, sent, mounted | paint: the rows in the rectangle; layout done before |
| scroll in it | nothing (all is mounted) | the new parts | paint of the new rows |
| caret comes in | n read, the text of n sent | g read, the text of 1 part sent (§4.2) | - |
| key in a cell | 1 row edited; n drawn and sent | 1 row edited; 1 part drawn and sent | paragraph, cell, row; the later rows move |
| same, Pages view | pages × n | from the page before to the joint: usually 2-3 pages of p | rows of the page piece; rows moved over the breaks |
| Enter in a cell | as a key | as a key | as a key |
| key in a header row, same height | n | 1 part; its copies on shown pages | that row in every follow |
| header rows turned on or off, or of another height | n | that part; all later pages of the table, the screen first | headlines of every follow made anew, its rows moved |
| add or delete a row | n | 1 part and its neighbours; bands: w; bands of other heights: all later pages of the table, the screen first | the row; the later rows move |
| footnote, bookmark or index entry put in a cell | n | 1 part, its group's items; notes after it are drawn again when shown | the paragraph; later note numbers |
| field put in or taken out of a cell | n | n (told whole, §4.1) | the paragraph |
| key in a merge of m rows, or in a table inside a cell | n | m, or that outer row | that cell and its row, the merge's last row |
| merge, split cells | n | the parts touched | those rows |
| column command | n (each row's XML changes) | n written once; w drawn | each row |
| undo of any of these | as the edit | as the edit; several steps at once: their rows joined (§4.1) | as the edit |
| page break in a header table | the table for each page | a page for each page | a page piece |
| find, select all and format, save | whole document, windowed | the same | the same |

Still proportional to n in memory after this step: 9 bytes a row for the table being edited (measured under 13 in `RunRowsReadPerKey`), and only for groups touched. `DocxTableRowIndex.Replace` (:135) moves the entries of all later rows and sums their groups again when rows are **added or deleted**: work that follows the table.
The tree of groups (§3.1) ends that: a row added or deleted changes its group only.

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

0. **Proofs, no product code.** Real Word (`scripts/word-table-probe.ps1`): widths from the grid, our row between banded rows, row keep, lines at a page's edge. Chromium (`paged-view/playwright/tablePartsProbe.mjs`): done; collapsed borders fail, lines
   owned by the row under them pass (§5.2). **Stop and report if the widths fail.**
1. **Index, alone.** 1a: `DocxTableRowIndex` as a tree of groups; a row added or deleted no longer moves the later entries. 1b: a table's items by row in the groups; `ChangeOfRowsLocked` splices them. 1c: anchors from the index pass, `TableRowsLocked` reads
   a group. Each useful by itself, no visible change.
2. **Small rules, alone:** exact rows and more than 10 header rows (§7.2), each with its fixture. Then the lines of §5.2 on today's whole tables, with Word's rule for which line wins: useful by itself, and the page layouts it changes are seen alone.
3. Service: `RenderTableRows`, `TableParts`, `TableRowText`, `rows` in the change told. .docx and .odt.
4. Pages view: `row` in the page start, weights by row, passes by parts, headers from rows, where pages join (§7.1), the cut-row rules.
5. Continuous view and editor: parts as scroller rows, places by part, every reader of §7.4. The old code of §9 is gone.

Steps 3-5 reach master together: between them there would be two ways of drawing a table.

Later, each its own step: parts inside a cell; a long merge by rows (§3); `pagesAfter` (§7); numbers of list paragraphs in cells (§4).

## 12. Tests

| What | How | Where |
|---|---|---|
| any range of rows = the same rows cut from the whole drawing | all table fixtures and the Word corpus, random ranges; HTML equal but for the edge row | .NET tests |
| after random edits (keys, Enter, rows, merges, undo, redo) what is kept = a fresh read | as `RunRandomInRows`, plus parts, anchors, text starts | .NET tests |
| anchors' text count = `DocxTableText`'s | every table of the corpus | .NET tests |
| work of a key, a row added, a table coming on screen | rows read, drawn, sent and mounted on 200, 2,000, 20,000 rows: the counts must be equal | .NET tests; live test in GitHub Actions |
| pages after an edit = pages laid out fresh; blocks, parts and pages measured do not grow with n | a new check beside `rowsAfterEditCheck.mjs` | page-checks.yml |
| pages after an edit that must **not** join too early | header row made taller, header on / off, bands of two font sizes, last-row format, a footnote put in row 3 with later notes carried over pages; pages = laid out fresh | page-checks.yml |
| several changes told as one | random edits undone several at once: the told rows cover every row that differs from a fresh read, and `Equals` tells them apart | .NET tests |
| headers, cut rows, merges over pages, headers too tall, row that does not fit under them, exact rows taller than a page, "at least" rows cut, 11 header rows, a merge from the header into the body, each failed check of a cut row | the `test-data/paged-tables` fixtures, new ones for those not there | golden and LibreOffice probe workflows |
| lines, cell spacing, right-to-left tables | pixels of parts against the whole table; which line wins against Word's PDF | page-checks.yml, Word run |
| column widths | Word (COM) and LibreOffice against ours: autofit, fixed, percent, grid that does not match, nested | word-automation-probe.yml with `scripts/word-table-probe.ps1`, libreoffice-probe.yml |
| caret, selection, copy, find, spelling, Up/Down across parts not mounted | live test scenarios | notebook-live.yml (app) |
| speed | key to paint in a 20,000-row table beside Monaco with a file of 20,000 lines, same run | GitHub Actions |

## 13. Rulings (2026-12-25)

1. **Row anchors in the lines index: yes.** Written in the existing pass; an index of the old format is made again, no old reader; `TableRowsLocked`'s read of the whole table is deleted in the same change; the size is measured (computed: about 32 bytes per 64
   rows, 20,000 rows about 10 KB). One group moves on an edit, never all (§3.1).
2. **Row bands: accepted**, only when the bands' formats differ in what changes height; the screen first, the pages below when idle. A count check: with equal heights as many pages are laid out in 20,000 rows as in 200. The rows below are not rewritten in
   the file. Word run 51732571263: a row added by us without `w:cnfStyle`, the rows below as they were: Word shows the bands right (16b 8i 16b 8i ...) and writes `cnfStyle` right when it saves. So the rows below are left alone.
3. **Widths from `w:tblGrid` as LibreOffice: yes, after one Word run** over tables Word itself saved, and an autofit cell typed in by us, saved and opened in Word. If Word's grid is not what Word shows in more than rare cases: stop. **Answered: it is (§5.1), the design goes on.**
4. **A table inside a cell as one unit: allowed as a step**, named in NOTES.md as an open breach with its measured time; parts inside a cell are a later step.

5. **A merge of many rows as one unit (§3): allowed as a step on the same terms as 4**, in place of the cut every 64 rows that gave wrong heights and moving parts: named in NOTES.md as an open breach with its measured time, its way out a later step.

Word's answer on **keep with next**: like LibreOffice (`ShouldRowKeepWithNext`) it looks at the row's first cell only: the setting in the second cell alone does not hold the row, in the first or in all it does.

## 14. Not verified

- Floating tables (`tblpPr`): how they are drawn and paged now.
- Markup documents in the Pages view.
- `lcl_ArrangeLowers`, `SwTabFrame::Invalidate`, `CalcFlyOffsets`, the middle of `SwTabFrame::Format`, and the bodies of `lcl_GetFootnoteRescue`, `ShouldBwdMoved` and `CalcHeightOfFirstContentLine` (their calls were read): nothing here stands on them.
- What Writer draws for a row without separators (§5.1), and for a merge from a headline into the body (§3).
- By what rule Word moves text across when every edge is thick (§5.2).
- The app's calls by block text root in find, spelling, copy and VS Code find were listed with a search, not read one by one.
- Every number marked "computed".

## 15. The second reading (on `43cd11f9`): what became of it

| Point | Where |
|---|---|
| after a split the follow's whole `MakeAll`; the sum of all rows' heights; borders by every cell; the search for the previous line; exact rows; the text sent when the caret comes in | §2.1, §5.2, §7.2, §3.1 |
| 1. header changed, heights from a row on, note counts, joining changes | §4.1, §7.1 |
| 2. notes by part | §6: by **row**, not by part, so that a merge or split renames none |
| 3. text by part | §4.2 |
| 4. long merges, header rows inside a merge | §3: not cut; the header named by rows |
| 5. rules of a cut row | §7.2 |
| 6. scaling of widths, rows outside the grid | §5.1 |
| 7. weights by row | §7 |
| 8. readers of a whole block | §7.4 |
| 9. corrections, .rtf | above; §6 |

Two points taken otherwise than proposed. `InsertMasterBottomBorder` serves the first page piece only (`if (mrTabFrame.IsFollow() || !mrTabFrame.GetFollow()) return`, paintfrm.cxx:3019), not every page's last row. And the search in
`SwRowFrame::Format` runs only for collapsed borders and a print area that is not valid, not at each format.

## 16. Beside the Layout branch's `tableWindow.ts`

Read on `pages-layout-rebased-4` aa8891d2: `paged-view/src/tableWindow.ts` whole; in `pagedMeasurer.ts` `WholeTable`, `knowTable`, `windowFrom`, the start of `measure`, `twinOf`, `heightUnderHeader`, `keepsHeader`; in `pagedFlow.ts` the page start, `cellNumbers` and
`setColumns`' caller. The rest of that branch: not read for this.

**What it does.** The block's whole HTML is laid out **once** in a second probe (`knowTable`, tables over 65,536 characters or a page that starts inside one). From that clone it reads the rows' places and the columns' widths, and each pass is then given a copy of the table with
the rows of its pages alone (`windowOf`, `sliceOf`); one empty row above and one below, as high as the rows left out, keep every place, text offset, cell and note number as in the whole table. It ends "pages × the table" for laying out. It does not end the table itself: the whole
HTML is still fetched and parsed, laid out whole again when its text, width or zoom changes (`isTableOf` compares the HTML), so **a key in a cell still costs n**, and its row numbers, counts and spans are lists of n.

**Which one stays: the design.** `tableWindow.ts` works on a table that is there whole; the design never has it whole. Both together would be two ways of paging one table. Until steps 3-5 land, `tableWindow.ts` comes in with the Layout branch and does its work; step 4 deletes it.

| In Layout | In the design |
|---|---|
| **Kept as rules, on rows instead of a copy** | |
| `windowFrom`: a pass holds the rows of its pages and **one page more**, for what keeps together at its end | the look-ahead of a pass (§7), given in parts |
| rows that all keep for more than a page (`keptUpTo`, `isChain`): the page ends where it is full, nothing after it is asked | the same rule in §7.2, "row keeps with the next"; without it a chain of n rows would be measured whole |
| `keepsHeader`, `heightUnderHeader`: header rows left out on a page where a row that may not split has no room under them | §7.2 names the same LibreOffice code (`RowFitsUnderHeadline`); the code is taken, asking the header rows' height kept for the table (§7.1) |
| the page start's `cells`: for each cell of a cut row how far it is pulled up, because cells cut between their own lines do not end at one height | **missing in §6**, which pulls the whole part up by one `y0`. `PageStart.cells` is kept; a cell is named by its number in the **row**, not in the block |
| `inner`: the same window for a table in a cell | not in step 4 (§7.3 draws a row whole). It is the starting point for "parts inside a cell", with the clone it needs replaced |
| its fixtures and checks (`tableWindowCheck.mjs`, random pages, row rule documents) | kept: they say what the pages are, however they are made. Checks of the slice's own markup go with it |
| **Replaced, not to be ported** | |
| `knowTable`, `WholeTable`, `tableProbe`, `forgetTable`, `isTableOf`: the table laid out whole | heights from the parts laid out, the next page from the last (§7); `probeTop` one part |
| `tableSource`, `sliceOf`: a copy cut from the whole HTML | `TableParts` sends the rows asked for (§4) |
| the stand-in rows and `data-outside-text / -cells / -notes`, `textLength`, `cellNumbers`, `rowNumbers`, `twinOf`, `wholeRowOf`: places counted through rows that are not there | places counted from the row (§5.4, §6); no row stands for another |
| `columnsOf`, `columnEdges`, `setColumns`, `PageStart.columns` and its place in the page list and the codec: columns read from the automatic layout of all rows | the grid in the table's head (§5.1), the same for every page; not stored with a page start |
| the merged-cell loop of `windowOf` over all spans | rows joined by a merge are one part (§3) |
| `LONG_TABLE`, the size from which a table is treated so | one path for every table (§3) |

**What follows for the steps.**
- Step 4 changes page starts Layout already stores: the codec is 3 there (`columns`, `cells`), so the design's is **4** and not 2 as §6 says, and `PAGED_LAYOUT_VERSION` one above the joined one.
- Step 4 is written on the tree that has Layout, or its rules for cut rows, keeps and headers would be made twice. Steps 1-3 do not touch these files' rules and can go before.
- In resolving Layout onto the joined tree, nothing of the above is to be reworked first: `tableWindow.ts` is taken as it is.
