# Content controls over whole paragraphs ("body control"): state at the hand-over, 2026-12-31

Not finished, not on master. This folder goes when the work lands; what stays true moves to NOTES.md. "Not checked" means just that.
**Waits for the user's word to go on** (order of 2026-12-28: finish what was begun, no new work).

## Where
- FastDocView `wip/body-control`: the library part. Last code commit 6e4970b5, on the caret places as they were BEFORE their landing.
  Master has moved since (caret places 0b90911d, selected cells, find in selected cells, page tables): merge master first.
- FastDocView `wip/body-control-golden` e2ccde4e: only for the golden run (page starts of the corpus). Keep both branches.
- App: nothing written yet for it. `wip/body-control` has journal `FormatVersion` 21, master 20 or more: the coordinator gives the real number at the landing.

## Design (approved by the coordinator)
- Each paragraph, table or nested control inside a body-level `<w:sdt>` is a block of its own, and the control's two ends are two blocks without text,
  `ContentControlStart` / `ContentControlEnd` (`kind.IsControlEdge()`, `kind.DrawsNothing()`). The app's `BlockKindName` maps them to 'other'.
- A control without content, inside another wrapper, or with attributes on `w:sdt` / `w:sdtContent` stays ONE block of kind `Other`.
- Index version 38 -> 39, text version 2, journal version up; edits of an older journal are kept beside, as always. Block numbers change once: it goes out
  with one release, not several.
- LibreOffice reads block controls as ordinary paragraphs (DomainMapper.cxx, LN_CT_SdtBlock_sdtContent). What is saved follows Word: `word-answers/`.
- Nothing may change for a document without such a control: page starts, block numbers, HTML.
- A lock (table of contents) must be possible in one place (`ControlsAround`); whether a contents table is locked is the USER's decision, still open. Until then no extra lock.
- Copy or cut that takes one end writes a whole control or none. Today copy writes plain text and HTML only.

## Named differences from Word (to go in NOTES.md)
- Typed over a selection from before the control into it: the text goes in the paragraph where the selection starts.
- A control left with one paragraph by a delete stays a block control. A bookmark wholly inside a range that is split over an end stays.
- A table put in at the start of a control's first paragraph: Word leaves an empty paragraph before it inside the control, ours none.
- Tables on the two sides of a control's end stay two tables (as Word), so `FollowsTableLocked` does not step over ends.
- Everything selected and deleted takes the control too, one empty paragraph is left (as Word).

## Done in the library
Scan, index, drawing; edits inside; the ends (Enter, Backspace, Delete, typing, joins); deletes over them; Find and Replace All over ends (`DocxFindEdges.Markup`, two
`ControlWalk`s in `ReplaceRun`, a locked control goes to `LeftOutChanges`); lists copied over an end; STYLEREF; the old way of editing a control as one block is deleted.
Tests passed at 6e4970b5: the library suites; `--editing` with its 2 known Linux file-lock failures. NOT run since journal 21: `--fidelity`, the corpus dump, the app's Core build.
Corpus at e2ccde4e: 2,185 documents, 92 differ: 87 hold a body control, 5 only show the clock. Golden: three documents differ, all as they should.

## Left, in order
1. Merge master. Where it meets: what an undo tells (`DocxStepText`, now over paragraphs: an end block among them), selected cells, find in selected cells, the count of places.
2. Readers over an end block still to check: `NotesSave`, `HeaderFooterSwitch`, `IndexAfterSave`, `BlockRenderGuard`, `TakenOut`, the viewer, print, export, `SaveEditedTextAsCopy`,
   `ThingBeside` / `CharacterLengthBeside`, `ParagraphsFromLocked`, Sort over ends, copied cells. NOTES.md gets the list of every reader that parses a block and what it does with an end.
3. Copy and cut over an end (above).
4. NOTES.md: design, readers, Word and LibreOffice tables with the differences above, the changed corpus documents each with LibreOffice's page beside it, the cost of `ControlsAround`,
   controls with attributes. Check and say whether .doc and .rtf have such blocks (not checked).
5. `wDateValueFormat.docx` of the corpus: look into its difference, one line (not looked into).
6. A control inside a line, today: Backspace beside it takes nothing, the caret stays, no message. When its inside takes a caret, the step inside comes with it (LibreOffice's caret steps in).
7. The app: tell the coordinator before touching `useFastDocViewEditor.ts`. Formats send the counts of places for both ends (`PlacesBefore` / `EndPlacesBefore`); remove 'DeleteNote' from
   `notebooksApi.ts` and its two labels (`i18n/locales/{he,en}/fastDocView.json`); live tests.
8. Before landing: the corpus again, golden, `--fidelity` and the saved files in real Word (ask the coordinator for the runs), every red one with its cause named.
9. After it, the page: an end block's kind in the paged view, and the typed space in a left-to-right paragraph with Hebrew (first see live whether the space or the caret jumps).

## The tab's saved place (belongs to the one change of block numbers; nothing written)
VS Code (read 2026-12-28): `viewModelImpl.ts` saveState keeps line and column of the first visible line and its distance from the top; reduceRestoreState clips them
(`validatePosition`) and scrolls there; `textFileEditor.ts` restores it with no look whether the file changed on disk. So a number alone is VS Code's way. It would leave the reader
elsewhere once, after our own renumbering. The coordinator's bounds if that is mended: the first words kept beside the number as one short string; looked for in a window of a few hundred
blocks round the number, through the service's windowed read, never the whole document; not found = the number, clipped; no message.

## Open, found on the way (not begun)
- `domOffset`, `domText`, `domPosition` (app, notebookDomText.ts) read a whole table: 24-30 ms a key in 15,000 cells (`time-lookups-in-a-big-table.mjs` times them).
- A soft hyphen, an empty equation and an empty ruby take a key press of their own though nothing is seen: read what LibreOffice does.
- The undo of a Replace All, a sort, rows or tables put in, and a step replayed after a restart tell no exact place: a caret beside a picture may end on its other side.
- A STYLEREF that shows a heading's text is drawn again only behind the typing: read LibreOffice's timing.
- The page: about 220 ms after a Replace All; the freeze of `joinedLines` when very much changes at once (plan: one number a change, the new blocks' text length together, in
  `DocxBlocksChange` and the app's answer; the pass is cut by the text length of the blocks' HTML in hand; one of the two askers of `weights` takes the other's answer).
- A plain paragraph of 1 MB is slow. A real Windows input method beside a box is not checked (tests send the word by Chromium's protocol).

## In this folder
- `word-answers/`: real Word 16 through its API. `bodyword*.txt`: scripts/word-body-control-probe.ps1 (the second run repeats the first's seven cases with the caret put truly
  inside the control; use it, not the first, for typing and Enter at its start. The third: tables beside a control, everything deleted or typed over); `lockword*.txt`:
  scripts/word-locked-control-probe.ps1; `markword.txt`: scripts/word-format-marks-probe.ps1.
- `libreoffice/`: `ask.py`, `ask2.py` drive LibreOffice's caret and keys over UNO on a document `mk.py` makes.
- `time-lookups-in-a-big-table.mjs`: node, arguments: paged-view/src/index.ts, 'head' or '' (a repeated header row), the app's vue-frontend folder.
