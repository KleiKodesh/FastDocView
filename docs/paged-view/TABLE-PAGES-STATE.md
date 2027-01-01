# Tables laid out page by page: state at the pause of Friday 2027-01-01 (not to land; for who goes on)

Scope: long tables in the Pages view (FastDocView `paged-view`, and the few app files below). Nothing else is this piece's.

## Branches
- `wip/table-pages` (app the same name, pinned to it): **own rows**, layout version 82, on master with layout 80. Done, with the reviewer. Lands after tables-5 (81), which is merged into it first.
- `wip/table-slice` (this one): **B**, the measurer gets a shorter table (`pagedTableSlice.ts`), on top of own rows. `PagedTableRows` is gone. Not reviewed.
- `wip/pass-size-page-start` 5c8a9120 (on 923f4b6e): a page's start does not depend on how many pages a pass holds (`withLastLineGap`). Its own landing, number 84.
- Landed: the browser's steps (`pagedSteps.ts`), a saved layout only at its own screen scale.

## Next, in this order
1. What the reviewer brings on `wip/table-pages` 1b87ee6d.
2. Merge tables-5 into it once landed. The checks again, CI by the coordinator.
3. `test-data/apache-poi/deep-table-cell.docx` ends the tab, in master too: how deep it is, whether our layout or the browser's own does it, what LibreOffice does. One look.
4. B. Finish line: a letter in 1,000 rows near Monaco's (now 360-430 ms; master 510-600). Left:
   - the whole `keptPagesCheck` in 147 and 131, the 931 page starts, `ownRowsFiles`, the times; then NOTES and a layout number;
   - where its page starts are other than own rows' (random documents 7, 19, 66, 82, 99, 110), ours before was wrong: columns moved when a row with a thick line was not on the page; LibreOffice keeps them. To be looked at again after the join;
   - the check "a long table at a zoom" goes by CSS zoom: take the screen's scale (`--scale`) instead, and take `readZoom` / `cssZoom` out in a commit of its own: the app zooms by WebView2's ZoomFactor;
   - 1,000 rows under one merged cell stay whole: a step of its own;
   - a key at 250 rows (80-90 ms);
   - why all pages behind are laid out for 9-25 s after a letter in the middle or at the end of a table in 50,000 paragraphs (master the same).
5. `wip/pass-size-page-start`: the check in 131, join, number 84.
6. C: an edit starts at the page of the changed row. Read first: `SwTabFrame::Format`, `SwRowFrame`, `SwCellFrame`, `lcl_RecalcRow`. 8,000 rows end the browser today (over 13 GB): C's finish line. A column as wide as its widest word moves the whole table: tell the coordinator
   the time at 8,000 rows before building. Then a word twice (the last paragraph of a long cell on two pages), then D.

## Waiting for the user, nothing built
The scale changing while a document is open (NOTES, "A layout saved on a screen of another scale", Open): words on no page today. Advised: lay out again, the page shown first from its own start (`PageStart.block`, `offset`), the rest behind.
Today an opening in the middle waits for the layout from the start (`openingPosition`, `whenLaidOut`). Later: one fixed step for every screen, as LibreOffice. A CSS zoom of 1/scale round the view does not do it as the code is: words were lost.

## Traps
- Playwright's `deviceScaleFactor` only tells a page the scale; the browser lays out as at 100 %. Use `--force-device-scale-factor` (`--scale` in the checks).
- Every run in a folder of its own, of a tree nobody changes meanwhile: switching the app's sources under a hosted run gave a false red.
- `speed`: when the word typed is the widest of its column, the row leaves the view and "the letter shows" says nothing: take how long the page was held.
