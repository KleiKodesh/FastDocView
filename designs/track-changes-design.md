# Track changes: design for the source check (nothing here is built)
DATA as MS Word, behaviour as LibreOffice (LO, master as fetched 2026-12-22/23, sw/source/...). "W" = measured in real Word 16.0.17932, run 51421859927 (edits, no marks before). "probe" = waits for run 51421865236 (edits over marks already there) or the next probe. DRM = core/doc/DocumentRedlineManager.cxx, DCOM = core/doc/DocumentContentOperationsManager.cxx.

## 1. One text, several views
| | LO | ours |
|---|---|---|
| Model | One node text holds inserted AND deleted text. A hiding layout maps it: `CheckParaRedlineMerge` (core/text/redlnitr.cxx:388) builds extents of what is shown | Edit offsets count direct runs, runs in w:ins / w:moveTo and runs in w:del / w:moveFrom. The page gets a paragraph's hidden spans with it and maps like the extents. A paragraph without changes is unaffected |
| Deleted paragraph mark | Both nodes stay, the frame merges them. Properties: first node that is not empty, else the last (`FindParaPropsNodeIgnoreHidden`, same file) | Both blocks stay, so block numbers do not move. The hidden view draws the text at the next block's start, as today |
| Views | Show / hide deletions (view2.cxx FN_REDLINE_SHOW) | Word's four: All Markup; Simple (as No Markup + a margin bar); No Markup (today's look: deletions hidden); Original (insertions hidden, old formatting). The last two hide by the same mapping |
| Colours | `SwRedlineItr::Seek` (redlnitr.cxx): attributes by author, both of a stacked pair, moves green with double line | Same, as CSS classes with an author number |
The index's text lengths, word count and headings keep today's count (final text).

## 2. Marking: one place under all edit commands
New file `DocxTrackedEdit.cs`, called by `DocxParagraphEditor` (ReplaceText, ReplaceRange, Split, JoinAll) and by the gate that rewrites paragraphs (`ReplaceParagraphsLocked`). It has three operations; the author and one time per edit are parameters.
- **Insert** (DRM PreAppendInsertRedline :1682): strictly inside an own insertion: part of it, whatever its time. At its edge: joined only if CanCombine. An own MOVED insertion is never extended (`!IsMoved`): split, ours between. In another's insertion or in any deletion, own too: split.
- **Delete** (DRM PreAppendDeleteRedline :1946): own insertion: really removed (LO: except anonymised ones, which are stacked; ours the same). Another's: w:del inside w:ins. Already deleted: nothing. Else w:del, w:t to w:delText, w:instrText to w:delInstrText.
- **Delete, what LO throws away and ours keeps** (ruling: reject all gives the file before): LO accepts tracked paragraph formatting in the range first (DCOM :4478-4480, tdf#119019) and drops a format change the deletion covers or overlaps; only a deletion strictly inside it keeps the format, stacked on top (`PushData`, PreAppendDeleteRedline, Format / Inside). Ours keeps both records under the deletion. Named difference.
- **Join / delete from mid-paragraph over several**: LO gives every later paragraph the first one's style and keeps the old for reject (DRM ca. 2640-2700, tdf#119571). W: only the LAST paragraph, the one that stays, takes the first one's properties, with w:pPrChange holding its own (`join-backspace-centred`, `delete-across-three`); a wholly deleted one between keeps its properties, no record (`delete-all`). The file is data: as Word.
- **Format**: w:rPrChange / w:pPrChange with the OLD properties, run by run; an existing one keeps its older original; back to the original removes it (W `bold-then-off`, `align-back`). On own inserted text Word writes w:rPrChange too (`bold-typed`): so do we. A style over several paragraphs: one record each (LO records one paragraph, their TODO). The paragraph mark's w:rPrChange when the whole paragraph is formatted (W).
- **Typing inside a formatted change** (a run with w:rPrChange): LO splits the format change, the new text carries no old formatting (PreAppendInsertRedline, Format / Inside). Ours: new text in its own w:ins, with the look but no w:rPrChange, the two halves keep theirs; what Word writes: probe, and Word decides.
- **Where new text goes beside our deletion**: W: typed over a selection or after Delete: after the deleted text; typed after Backspace, and pasted over a selection: before it. LO: insert after, then mark (DCOM ca. 4860-4990). It is the order in the file: as Word.
- Enter: the FIRST half's mark w:ins (W, LO `SplitNode`). Join: the first paragraph's mark w:del; both blocks stay. Enter then Backspace: nothing left (W).
- **Combining marks** (`SwRedlineData::CanCombine`, core/doc/docredln.cxx:1361): same author, type, comment, move id, within one minute, same stack below, same old formatting. Accept / reject joins by `CanCombineForAcceptReject` (:1378), which leaves the stack out.
- Tracking OFF: text typed inside a change is cut out of it (`SplitRedline`, DRM :2927). This changes today's edits in such paragraphs.
- **What Word does NOT track** (W): insert / delete a column, merge, split cells, change case: done, unmarked. LO tracks columns as cells. As Word in the file; whether we do them unmarked as Word or refuse is main's decision (I suggest as Word).
- **Also written by Word** (W): cell shading: w:tcPrChange (and w:tblGridChange); margins: w:sectPrChange; a deleted content control: w:customXmlDelRangeStart / End around its tags; a deleted link: a field with w:delInstrText HYPERLINK; whole paragraphs cut and pasted: w:moveFrom / w:moveTo with named ranges; words cut and pasted: plain w:del and w:ins; Replace All: one w:del + w:ins per match.
- Rows: w:trPr/w:ins|w:del, each cell paragraph's mark and text too (W, new and deleted rows, tables). Deleting an own new row removes it. An edit with no tracked form yet is REFUSED while tracking is on, never made unmarked, unless Word itself makes it unmarked.
- w:id: one more than the largest in the file; the open scan keeps that one number. Whether Word needs ids unique across parts: open.

## 3. Undo, journal, setting
- One edit = one undo step, as today: marks are part of the block's new XML.
- The journal records author and time, so a replay writes the same marks. An older app would replay such a record unmarked: **DocxEditJournal.FormatVersion must rise**; number yours.
- Switching tracking on or off is no undo step (`SetRedlineFlags`, DocumentRedlineManager.cxx:1295): through `SetSettingOutsideUndoLocked` of wip/part-steps, with its own journal record.

## 4. Caret, selection, search, copy
- Shown deletions take the caret and selection as text. Hidden ones are stepped over in one move. After Delete / Backspace the caret stands on the side the deletion went (`DeleteSel` with `Normalize`, core/edit/eddel.cxx).
- Search finds what the view shows. Replace: a match partly in a deletion is refused; one wholly in a deletion is replaced and stays deleted; deletions hidden inside a match are removed when tracking is off (`ReplaceImpl`, core/crsr/findtxt.cxx:1120).
- Replace All while tracking: the same piece splice with marks. Speed against Monaco: to be measured, same run.
- Copy, cut and drag leave deleted text out, shown or not; insertions are copied as plain text (`SwTransferable::Copy(bIsCut, bDeleteRedlines = true)`, `PrepareForCopy`, uibase/dochdl/swdtflvr.hxx:183-184; basesh.cxx:350, 355; `lcl_DeleteRedlines`, DCOM:372). Only Reinstate copies with false (core/edit/edredln.cxx:135). Pasted text while tracking is one insertion.

## 5. Accept, reject, next, previous
- One: the area joined by CanCombineForAcceptReject; a move by its id; one undo step.
- By selection (`lcl_AcceptRejectRedl`, DRM :1064): a change cut by the selection's START is taken first, its inside part only, whatever its type. Then two rounds: paragraph-format changes; if there were none, all the others (one cut by the END: its inside part). So with a paragraph-format change in the selection LO needs a second press; its reason is content changes during Redo (tdf#119824). Ours keeps undo as pieces of the file, so that reason does not hold: **one step, FOR MAIN'S RULING**.
- All: `AcceptAllRedline` (DRM :4105), last to first, every story, ONE undo step.
- Next / previous (`SelNextRedline` DRM :4138, `SelPrevRedline` :4264; crstrvl.cxx:2588, 2615): selects the change with its neighbours of the same type and author. LO walks its table with no area check, notes and headers before the body: Previous from the body's first change goes on into headers, frames and notes; Next from a note goes on through them into the body; Next from the body's last change wraps to the start of the caret's area (in a table: first the cell's start, then the table's; wrtsh/move.cxx:211), so it can stay in a cell.
  Ours: stays in the caret's area both ways and wraps to that area's start or end, never to a cell's. Reason: a jump from page 200 back into a header by "previous" follows LO's node order, not the document's; and the other parts are read only when needed. **Difference, FOR MAIN'S RULING.**
- Off when recording is protected (uibase/uiview/viewstat.cxx:406) and when the selection holds no change. For us: all of a locked file is read only, so off too.
- "Accept / reject and go to next": the same, then Next (uibase/uiview/view2.cxx:1129).
- Reinstate (core/edit/edredln.cxx:99-173): an insertion is marked deleted (not combined with our own); a deletion is copied after itself as a new insertion; switches tracking on; one undo step. Last of these commands.
- Windowed: LO holds a table of all changes; ours holds none. Next / previous reads the body in chunks from the caret to the first change; accept all streams through the piece builder as Replace All does. Worst case (no change in a huge file) reads the whole body once: to be measured. If too slow I ask before any index or cache.

## 6. Proof
- For every edit case with tracking on: **reject all gives the file before, accept all gives the file the same edit makes with tracking off** (formatting and ids normalised). Marks of other authors survive byte for byte.
- word-edit-fidelity: the same edits in real Word with tracking on, and Word accepts / rejects ours to the same result.

## 7. Differences from LO, on purpose
No table of all changes in memory; four views instead of two; refusal instead of an unmarked edit; authors, dates and stacked marks written as Word writes them.

## 8. The coordinator's points
**a. Scope.** LO keeps one table for all stories, sorted by node: notes, then frames, headers and footers, then body (sw/inc/ndarr.hxx:169-180; docredln.cxx:667). Accept / reject ALL: one step over document.xml, footnotes.xml, endnotes.xml, every headerN / footerN part; text boxes lie inside those parts (w:txbxContent), in both mc:Choice and mc:Fallback. comments.xml: next probe. This needs the shared step of wip/part-steps: not built before it is proven. Next / previous: section 5. What Word's Accept All covers: next probe; if the file differs, Word wins.
**b. Copy.** Section 4.
**c. Accept all in a huge file.** Undo keeps piece references into append-only buffers, not bytes (`DocxPieceRun`), as Replace All. Paragraphs without marks stay references; only rewritten paragraphs' new bytes are added. The journal record holds the operation (accept or reject, scope), and a replay runs it again. So memory follows the changed paragraphs, not the file. A file changed in EVERY paragraph would add its new bytes once: an accepted w:ins is only its two tags less, so the text between can stay a reference. Time, longest frame and memory measured on 50,000 paragraphs.
**d. Field codes.** Agreed with aa23dc32f7b5b1033: w:instrText <-> w:delInstrText only in `DocxTrackedEdit`; the field writer writes plain w:r and I wrap. W: a deleted field stays a complex field, all its runs inside the one w:del. A new field: Word leaves the separator and the result outside w:ins (`field-new`), so reject leaves them behind: ours puts all five runs in w:ins, a named difference.
**e. Comments.** Deleting a comment is never tracked (PostItMgr.cxx:1677, ruled). Tracked deletion of text with a comment: LO removes the comment's range when its end is in the deleted range (DCOM :4451-4476, tdf#111524). By the ruling "reject all gives the file before" ours keeps the anchors in place; what Word does: next probe, with a774b091ac095bb2e.
**f. Replace All while tracking.** I measure it: a round with tracking on in the replace-speed rig, same run as Monaco, Replace All, undo, redo, longest frame.
**Refused while tracking, each with its reason shown (he + en)**: section breaks; picture size and place; changing a list's definition; a match partly in a deletion; Reinstate until built. Dragged text is made as Word: a move for whole paragraphs, else delete + insert.
**Note numbers.** W (run 51421557817 of a8a952b173d8354a1): a note keeps its number in every view. LO renumbers; the file's number is data: as Word, as today.
