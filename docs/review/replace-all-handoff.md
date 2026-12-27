# Review of "Replace All over line ends": handoff (2026-12-27), stopped on the coordinator's order
Code: FastDocView 3bd3d219..1eec279b, app f4e3b507d..17efe7af0.
VERDICT: NONE REACHED. Nothing was built or run. LibreOffice, VS Code and Word sources: NOTHING OPENED, so no point
below is a proven bug: each is from reading our code only, and the deciding source is still to be read.
Paths below: FR = FastDocView/Docx/DocxWindowedDocument.FindReplace.cs, FJ = ...FindJoined.cs, JT = DocxJoinedText.cs
Lines at 1eec279b: FR Paragraphs Read 1110, ReplaceInParagraphs 1456, QuickPart 1611, ReplaceInTable's loop 1665, `if (!isOfCells) break;` 1685;
JT 123 (cell ends become line ends), 176 (RangeOf's refusal); FJ BytesOf 374; DocxWindowedDocument.UndoRange.cs 322 and 326 (NotRead);
DocxParagraphEditor.cs JoinedContent 725.

## Findings from reading (to confirm)
1. [likely blocks landing until Word and LibreOffice are asked] A cell's end is matched by "\n".
   JT constructor turns '\r' and '\x07' of a table's text into '\n'; JT RangeOf refuses only matches over MORE than one block, so
   one inside the table block passes; FR ReplaceInTable then gives the new text to the first cell's paragraph and keeps the cells.
   Input: 2x2 table, one paragraph a cell, `\n` -> space. By reading: a space is added at the end of cells;
   `\n` -> `\n`: an empty paragraph is added in them. No row, cell or table is joined or removed.
   Paragraph + table: not joined (RangeOf returns null; ReplaceRun.Replace also refuses).
   Open: do Word's ^p and LibreOffice's `$` / `\n` match a cell's end? Did the page do the same before?
   The tests are said to take it as intended (DocxExpressionFindTest KeptAsText; from the earlier review, not opened by me).
2. [breach of "work follows what changed", by reading; not timed] FR ReplaceInTable: the outer loop
   `for (int end = changes.Length; end > 0;)` starts with DocxTableText.Read(tableXml), and a match over two paragraphs of the SAME
   cell ends the inner loop (`if (!isOfCells) break;`) and is made alone by DocxTableEditor.ReplaceRange. So each such match reads the
   whole table again: matches x table size. The same way is taken for a block that is a content control (IsTable is true for it),
   so a long text inside one control is the worst case. Whether the base had the same loop: not checked.
3. [question of what the user is told] A match from a paragraph into a table, a control or an unreadable block is passed over by JT
   RangeOf and is not counted; one over a section break IS counted (Paragraphs.Make -> LeftOut). The page can then tell of one, not
   of the other. The brief lists "between a paragraph and a table" as passed over; what the page says: app not read.
4. [suspicion, data loss] Markup between two blocks (a body-level bookmarkEnd, commentRangeEnd) when the paragraph before it is
   joined: DocxParagraphEditor.JoinedContent's quick way asks for "</w:p>" at the end, else the slow way goes by the paragraph's own tags.
   Not followed: whether that markup is in the block's bytes, and whether the slow way keeps it.
5. [not proven ready] QuickPart (last commit): net48 never built, --find-replace never run with it (its own commit title says so).
6. [difference, named in NOTES.md] Paragraphs that become one take the first one's properties (LibreOffice sw_JoinText, cited, NOT opened
   by me); Word the last one's. Coordinator's decision; it changes what is saved, so the user may want to know.

## The slow case, joinedLines (17.7 s Replace All, 6.4 s redo): partly traced
- All 123,007 paragraphs become one. In the service the group runs over all batches, so FJ ReplaceJoinedLocked's BytesOf returns null
  (blocks of more than one batch) and FR ReplaceRun.Read reads every block AGAIN from the body, after the search had read it.
- FR ReplaceInParagraphs then holds, together: the bytes of all paragraphs (Paragraphs.Held), a string for each part, the joined string
  (Joined), DocxTextDirection.Directed over the whole of it, and its UTF-8 bytes. Several whole texts at once; the result is one
  paragraph, so one whole text cannot be avoided there, the copies can. Not measured.
- UndoRange.cs ReachOf: above ReachScanBytes the answer is NotRead (lists, notes, neighbours all "may differ").
- The handoff puts the service at 4.3-5.5 s and most of the rest in drawing (pagedLayout.ts measurePass). I did not open that,
  nor find why redo takes 6.4 s.

## Read, nothing wrong found (reading only)
- Section breaks: a match over a paragraph with w:sectPr is left out on every way I followed (InsideParagraph, LeavesNothing, QuickPart step
  aside for sectPr; Paragraphs.Make leaves it out); one that ends in a break's paragraph keeps the break on the last paragraph made.
- `keepsSections: true` in Splice agrees with that.
- Stop: checked before the splice; the tree is changed only in ReplaceRun.Splice, in one step. Undo as one step: by that, not run.
- Journal: the record is the list of changes after WithoutSameEnd, left-out ones included; ReplaceEachLocked leaves them out again.
  That replay gives the same bytes: NOT proven (dense and sparse ways, ManyChanges / DenseChanges, both need the run below).
- Buffers: a JoinedSlot given back by Drop and used again is not read for an older group (BytesOf compares First / Last).
- KeptPlaces: cost by the changes up to the place.

Read whole: FR but for lines 420-454, FJ, JT; the FastDocView diffs of ParagraphEditor, ParagraphFormatter, ParagraphText,
PlainFind, SearchThreads, Editing, UndoRange, WindowedDocument.cs, NOTES.md; both Word probe scripts; both handoffs; the brief.

## NOT read
- LibreOffice: findtxt.cxx (DoSearch and the replace), DocumentContentOperationsManager.cxx (replace, join), docedt.cxx sw_JoinText and
  sw_GetJoinFlags, CanJoinNext, ndtxt.cxx ReplaceText / JoinNext. VS Code: findModel.ts, textModelSearch.ts, replacePattern.ts, textModel.ts.
- The whole app diff (16 files). In FastDocView: DocxTextFind.cs, DocxScriptExpression.cs, all tests, DocxTableText.cs, DocxTableEditor.cs.
- Footnote marks, fields over paragraphs, content controls inside a paragraph, bookmarks and comments, tracked paragraph marks (w:ins/w:del in
  w:rPr), w14:paraId, list numbering, bidi after a join. Old code left beside the new; most claims in comments and NOTES.md.

## Word probe: ^p and tables (not written as a script; same form as scripts/word-replace-paragraph-ends-probe.ps1)
Document: "before", a 2x2 table (A1 "one" + second paragraph "two"; B1 "three"; A2 empty; B2 "four"), "after". Fresh copy for each case.
Print for each: Execute's result, rows and cells, each cell's text with \r and \a shown, body paragraphs, then Undo(1) and the same again.
- ^p -> space; ^p -> x^p; ^p -> ^p^p; ^p -> nothing; ^p^p -> ^p; wildcards ^13 -> space and ^13{1,} -> ^p
- three^p -> X (a cell's only paragraph); four^p -> X (last cell of the table); two^p -> X (last paragraph of a two-paragraph cell)
- before^p -> X (paragraph before the table); ^pafter -> X (paragraph after it)
- the same first four with a nested table in B2, and with a merged cell
More, in the same script, no table: ^p -> space where the first or the second paragraph has: a footnote mark at its end; a bookmark over both;
a field over both; a tracked inserted and a tracked deleted paragraph mark; list numbering; a block content control round one of them.
Then save, and print w:pPr, bookmark pairs and note references of what was saved.

## Runs wanted (none started)
1. In FastDocView at 1eec279b, one after the other, never side by side in one folder: `dotnet run -c Release --project FastDocView.Tests --
   --find-expression`, then `-- --find-replace`. Why: finding 5. Also a net48 build.
2. The Word probe above, by scripts/ask-word.sh. Why: finding 1 and the data-loss list.
3. `--replace-expression-time <docx> '\n' ' '` on tables of 1,000 and 2,000 rows with two paragraphs in each cell, and on one content control
   of 1,000 and 2,000 paragraphs. Why: finding 2; twice the size must take about twice the time.
4. The same with KH_EDIT_TIMINGS=1 on the sample book, for the stages of joinedLines, undo and redo.
5. RevCheck (see review-replace-all.md; its file may be gone with that session's scratchpad), or a new one: random edits, then undo, redo and
   journal replay, bytes compared, with ManyChanges set low and high.
6. docx-package-save.yml at the tip: files saved after these replaces open in Word without repair.
