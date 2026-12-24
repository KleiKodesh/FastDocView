# Tracked changes and content controls in a paragraph's text (design notes)

```text
Counting the text of tracked insertions, tracked deletions, content controls and smart tags. Design notes, no code. FastDocView at wip/docx-fidelity-2 0e3c6cfa + my uncommitted work.

TODAY: a paragraph's text is the text of its own runs and of those in links (DocxRunEditor.RunIndexes -> DocxLinks.AddRuns). A run in w:ins, w:del, w:sdt, w:smartTag has no length: no place in it,
an edit beside it leaves it. Proven for 12 edits x insertion / control / deletion (DocxLinkEditTest.RunEditsAfterNested). The page draws w:ins and w:sdt text, so its places had to be mapped
(notebookDomText.ts placeInOther); text commands from such a place are refused on the page.

1. WHERE A PARAGRAPH'S TEXT IS COUNTED
C# (FastDocView/Docx)
 - the root: DocxRunEditor.Runs, ReadRuns, ReadAllRuns, RunRanges, RunIndexes; DocxLinks.AddRuns, Of, LeftWhole, OutsideAt, Cut
 - DocxParagraphEditor.Text and every function that takes an offset there (RunAt, ReplaceText, ReplaceRange, ReplaceEach, Split, Join)
 - DocxParagraphFormatter (run offsets of FormatRange, in three places), DocxParagraphMark, DocxPlaceMarks (two), DocxParagraphShapeMemo, DocxWordAt
 - DocxNoteEditor.ReferenceRuns, InsertReference; DocxNoteFields (note text places)
 - DocxStyleFromText.RunAt / the first text of a range; DocxClipboardHtml; DocxParagraphSearch; DocxParagraphFind (kept only for old journals)
 - DocxTableText (cell paragraphs), DocxTableEditor (split at a place)
 - DocxWindowedDocument: Editing.cs (ParagraphText, range ends), FindReplace.cs (two), Styles.cs, Tables.cs (two), NextStyle.cs, Paragraphs.cs
 ALREADY COUNT inserted and control text: DocxSearchTextScanner, WordXmlSearchBytes / WordDocumentQuickSearch (whole-file search), DocxParagraphText. So the search and the editor disagree today.
Page (vue-frontend/src/features)
 - notebooks/notebookDomText.ts: domText, domOffset, placeCaret, domPosition, readDrawing, alignDrawn, fit, readsAs, drawnTextBeside, splitDrawnParagraph, cutDrawnParagraphs, joinDrawnParagraphs,
   cellParagraphIn, placeInOther (new)
 - fast-doc-view: useFastDocViewEditor.ts (checkEditable, placeInFile, placeToLookAt, copyEnds, closingCaret), useFastDocViewFindReplace.ts (two), useFastDocViewSpelling.ts (three),
   useFastDocViewPagedEditing.ts (two), useFastDocViewNoteField.ts, fastDocViewWordOperations.ts, fastDocViewTableLines.ts, useNotebookDocument.ts, inline completion; useVsCodeFind.ts, vsCodeFindPlaces.ts
 When the library counts them, placeInOther and the refusals for such a paragraph go; a deleted run then has to be told apart (drawn or not).

2. HOW LIBREOFFICE HOLDS THEM (read by me)
 - Inserted and deleted text are characters of the paragraph's one text; a redline is a range over it. Typing: DocumentContentOperationsManager.cxx InsertString -> SwTextNode::InsertText at a content index,
   whatever redline is there. Deleting with recording on: DeleteAndJoinWithRedlineImpl makes a RedlineType::Delete range and leaves the characters. Typing with recording off inside a tracked range splits it
   (DocumentRedlineManager.cxx SplitRedline).
 - The view that hides deletions maps places both ways: modeltoviewhelper.cxx ModelToViewHelper (ExpandMode::HideDeletions -> SwScriptInfo::selectRedLineDeleted), ConvertToViewPosition /
   ConvertToModelPosition; the layout by redlnitr.cxx sw::CheckParaRedlineMerge. Find uses the same: findtxt.cxx skips deleted text only when the layout hides it (IsHideRedlines).
 - A content control is a pair of characters in the same text: a start character and an end one, each one place long; its text is between them (attrcontentcontrol.cxx SwTextContentControl::ToString:
   GetStart() + 1 to *End() - 1).
 So: one text, every kind counted, and a list of ranges to hide. The nearest here: RunIndexes goes into ins / del / sdt / smartTag, each run told what it is in; "drawn" text = without del runs, by a map as ModelToViewHelper.
 A control's two edge characters have no counterpart in our text: a place at its edge is ambiguous (in or beside), as at a link's (DocxLinks.OutsideAt) and a note's mark (NoteMarksBefore).

3. AN EDIT OVER A TRACKED INSERTION OR A CONTROL
 Ours leaves it and takes the text around it ("replaced over it to next" -> aZ[IN]xt). LibreOffice takes it with the rest (one text). Track changes: Word as measured decides.

WORD, STILL TO BE MEASURED (docx-package-save cases; nothing of this is known)
 a. typing inside, at the start and at the end of a w:ins by another author, recording off, then on
 b. deleting and typing over a selection that takes in part of a w:ins, all of it, a w:del beside it; recording off and on
 c. find and Replace All: a text wholly in a w:ins (known from `replace-all`: Word finds it), half in it, across a w:del, wholly in a w:del
 d. bold and a paragraph style over them (known: `bold-over-tracked`, Word formats runs in an insertion)
 e. typing inside, at both edges of a run-level w:sdt; over a selection that takes in part of it, all of it; the same with w:lock contentLocked / sdtLocked
 f. Enter inside each; Backspace joining two paragraphs with w:ins in the paragraph mark's w:rPr

4. OLD JOURNALS
 Records hold offsets and (Enter: DocxParagraphSplit) run indexes in today's counting; undo records hold byte offsets of the body. The rule at DocxEditJournal.FormatVersion covers it: "raised by every change ... to
 how a paragraph's places are counted"; another version's journal is not replayed and not deleted, its state is ChangedOutside. So raise the version (the coordinator's number) and an old journal shifts nothing,
 but its unsaved edits are not recovered either. To recover them, the old counting would have to stay for old records under other record numbers, as DocxParagraphFind stays; that is two countings through every
 function of point 1, so I advise the version. Undo history kept over a save (DocxCarriedHistory) is pieces of bytes, no offsets of text: not concerned.
```
