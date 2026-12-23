# Edits compared with real Word (docx fidelity audit)

What the editor saves must show the same in Word, open without repair, and keep everything Word wrote. This audit makes every edit
twice from the same file, by the service and by real Word (COM), lets Word save both, and compares the two files.

- Cases: `test-data/word-edit-fidelity/cases.json`. Sources: `mixed-v1` (tracked change, comment, bookmark over two paragraphs, content
  control, equation, text box in mc:AlternateContent, footnote, list, field, merged table, section with a header, custom XML, w14
  attributes), `minimal-v1` (nothing but styles), `marks-v1` (marks and properties unlike their neighbours'), `edges-v1` (tracked marks and
  properties, links and notes at a paragraph's edges), `bold-v1` (a style that is bold itself), `ends-v1` (an empty line and an empty cell a selection comes to), `links-v1` (links at a paragraph's start, middle and end, alone, of two looks, in a note), `cells-v1` (two paragraphs in a cell, a table style with a size, an empty last line), `looks-v1` (direct looks a style or a clearing meets), `tracked-v1` (paragraphs whose marks, text and properties are tracked, tables with them), each as made by
  `make-sources.py` and again as saved by Word (`-word`, made in the run).
- Run: docx-package-save.yml, job `edit-fidelity` (every push to master that touches the editing; by hand input `only_fidelity`, `fidelity_cases` =
  a regular expression over the names).
  1. `--edit-fidelity`: the service's edits; every part the edit does not concern is byte for byte the source's; undo gives the source's body.
  2. `FastDocView.SchemaCheck`: Open XML SDK validation (Microsoft 365), errors the source has too left out.
  3. `scripts/word-edit-fidelity.ps1`: Word's own edit; Word opens ours (DisplayAlerts 0: a file to repair makes Open throw); pages compared.
  4. `--edit-fidelity-compare`: both files as Word wrote them, part by part, without session ids (rsid, paraId, nsid) and with runs of one look joined.
- The edits are the ones the page sends (`useFastDocViewEditor.ts`, `FastDocViewOpenDocuments.Editing.cs`): Enter is a split (in a table a replace), made
  as a replace too, which must give the same document; a note's text is typed into it.
- `"open"` in a case: a known difference with its reason, listed below. What it is, is held in `open-differences.json` (the number and hash of its lines, the lines to read, the pages of
  Word's own edit / ours): any change, better or worse, fails the run with the lines, until the file (or the mark) is corrected. To write it again from a run's
  artifact, unpacked (an "A or B" is kept by hand: Word is not the same in every run): `--edit-fidelity-compare test-data/word-edit-fidelity <out> [cases] --record`, after reading the new lines.
- Lists are compared by the level each paragraph has, not by the definitions: over COM Word makes a one-level one, ours is the nine-level one its buttons make.
- `"accept"` in a case: a difference that is no fault, a regular expression over its line, with the reason below.

## Inventory: each edit, what it writes, what proves it in Word

All go through `DocxWindowedDocument.Editing.cs: MakeParagraphEditLocked` (`ApplyParagraphEdit`).

| Edit (record) | Made by | XML written | Cases | State |
|---|---|---|---|---|
| Typing, delete (`ReplaceText`) | `DocxParagraphEditor.ReplaceText`, `DocxRunEditor` | the run's `w:t` / `w:tab` / `w:br` | `type-*`, `delete-*` | same as Word |
| Typing in an empty line | `DocxRunEditor.WithFirstRun` | a run with the mark's look | `type-in-empty-*` | fixed |
| Enter (`Split`; in a table `ReplaceRange` of two empty lines) | `DocxParagraphEditor.Split`, `PutNextStyleLocked` | two `w:p`; new mark's `w:rPr`; `w:next`'s style | `enter-*`, `mark-enter-*` | fixed |
| Join (`JoinNext`) | `DocxParagraphEditor.Join` | one `w:p` | `join-*` | fixed |
| Plain paste, typing over paragraphs (`ReplaceRange`) | `DocxParagraphEditor.ReplaceRange` | as above | `paste-*`, `type-from-*`, `delete-from-*` | fixed |
| Rich paste (`ReplaceRangeFormatted`) | `FormatPastedLocked` | runs, styles, lists | none | gap: no case |
| Character formatting (`FormatRange`) | `DocxParagraphFormatter.FormatRange` | `w:rPr`, the mark's `w:pPr/w:rPr` | `bold*`, `size-*`, `format-*`, ... | marks marks and Grow Font fixed; open: runs inside a tracked insertion |
| Clear formatting | the same + `ResetParagraph` | `w:rPr`, `w:pPr` | `clear-*` | same; open: the writing direction stays |
| Paragraph formatting (`SetFormat`) | `DocxParagraphPropertyXml.Apply` | `w:pPr` | `align-*`, `indent*`, `hanging-*`, `shading-border`, `direction-rtl` | same as Word |
| Lists (`SetFormat.List`) | `DocxWindowedDocument.Paragraphs.cs` | `w:numPr`, numbering.xml | `list-*` | open: List Paragraph style |
| Paragraph style (`SetStyle`) | `DocxParagraphFormatter.SetStyle` | `w:pStyle` | `style-*` | fixed (`DocxStylePut`); open: below |
| Styles made, updated, renamed, deleted | `DocxWindowedDocument.Styles.cs` | styles.xml | none | gap: no case |
| Sort | `DocxWindowedDocument.Paragraphs.cs` | paragraphs moved | `sort` | same as Word |
| Replace All (`ReplacePlain`) | `DocxWindowedDocument.FindReplace.cs` | as typing | `replace-*` | open: a match partly in a tracked insertion |
| Replace (`ReplaceEach`, `ReplaceFound`, `ReplaceSpans`) | the same | as typing | none | gap: no case |
| Notes (`InsertNote`, `SetNoteText`, `DeleteNote`) | `DocxNoteEditor` | footnotes.xml / endnotes.xml, the reference | `note-*` | as Word but `note-new-styled` |
| Note text edits, numbering (`EditNote`, `SetNoteProperties`) | `DocxWindowedDocument.NoteEditing.cs` | the note; `w:footnotePr` | none | gap: no case |
| Tables (`InsertTable`, `TableEdit`, `SplitCell`) | `DocxTableEditor` | `w:tbl` | `table-*` | as Word: see Tables |
| Undo, then save | `Undo` | the source's body | `undo-all` | same (accepted: an unused list definition stays) |

## Paragraph marks (measured in Word 16, the cases named)

- The mark's look is formatted by a range that goes on past its paragraph (`size-over-paragraphs`, `bold-over-list`), and by one over all of
  a single paragraph's text (`format-whole-paragraph`, `color-over-field`); the last of several paragraphs keeps its mark's look, unless the
  selection goes on to the document's end (`all-*`, `to-end-*`: Ctrl+A, Ctrl+Shift+End; the edit's `ToDocumentEnd`), empty or not. A drag to the last text's end
  leaves the last mark (`drag-*`). The last of several paragraphs of a cell keeps its mark too (`cell-bold-two`). Grow Font leaves a single paragraph's mark,
  in a cell too (`edge-grow-cell`), and takes the others.
- A link, a tracked insertion, a content control or a note's mark at the paragraph's edge and outside the range leaves the mark alone (`edge-bold-*`).
  The edit's offsets do not say whether such content is in the range: ours then leaves the mark, also when it was selected with the text.
- Ctrl+Shift+End inside the last paragraph takes its mark (`to-end-bold-part`).
- Text typed or pasted in an empty line has the mark's look (`type-in-empty-with-mark-look`, `paste-in-empty-look`).
- Enter: the new mark, the first half's, has the look of the place (`enter-end-look`); the second half keeps the old mark (`mark-enter-end`).
- At a paragraph's end the next line has the mark's look, whatever the text before it has (`enter-red-end-type`). Lines pasted there all have the
  place's look, and their marks; the last one keeps the paragraph's mark (`paste-red-end`). LibreOffice has no mark's look apart: the text's goes on
  (`ndtxt.cxx SwTextNode::SplitContentNode`, `CutImpl` leaves the attributes that end at the place, empty, in the second paragraph).
- A look chosen at the caret: typed at a paragraph's end it is put on the mark too, so Enter goes on with it (`caret-bold-*`). Enter pressed first
  (`chosen-enter-*`, `DocxParagraphEnter`): the new mark has it, at the end both marks and what is typed next; inside or at the start the text after the place is left.
  LibreOffice carries a look chosen at the caret over too (an empty attribute, `CutImpl` with no length: `CopyAttr`).
- Enter at the end of a paragraph whose style has a `w:next`: that style, no direct properties but the
  writing direction (`enter-end-heading`, `enter-next-style`, `enter-next-bidi`); an empty heading too (`edge-enter-empty-heading`).
- Enter and tracked changes (`edge-enter-*`): the second half's mark stays inserted or deleted, the new one is not; the change of the paragraph's
  properties (`w:pPrChange`) ends in both halves; a mark's `w:rPrChange` stays with the second half, not with a next style.
- Joins and tracked marks (`tracked-*`): the joined paragraph's mark is the last one's, so its `w:ins` / `w:del` / move mark stays and the first one's goes with
  its mark; a new row, column or split cell takes no revision of the paragraph it is made like.
- Joined, or a range replaced from the paragraph's start: the last paragraph's properties when nothing is left of the first (`join-empty-*`,
  `delete-from-start-*`), else the first's (`paste-from-middle-into`). LibreOffice: `sw/source/core/doc/docedt.cxx sw_GetJoinFlags`, which
  differs in one case, a range up to the last paragraph's end (it keeps the first's); Word's is followed.

## Paragraph styles (put on over direct formatting)

- The direct paragraph properties go, numbering, frame and borders too. Word also drops the writing direction; ours keeps it on purpose, as LibreOffice
  (`docfmt.cxx lcl_RstAttr`, tdf#151857).
- Each character property on its own: the value most characters of the first selected paragraph have goes, from every selected paragraph, when no fewer have it than have
  none (`style-count-tie`, `style-count-values`, `style-looks`). Of two values as long, the one that comes first in the text. The mark counts as one character, a field's code and marks, a tracked
  change's and a content control's text too; a link counts its field code, plain (`style-count-runs`; the code's length for an outside address is not counted: not measured).
- What the new style gives itself goes as well (`threesizes`, `boldoff`), and what the old one gave: Word does not even read a direct value that says what the paragraph's
  style says, so bold text in a bold style is plain in Normal (`style-bold-to-normal`; Word's own files hold no such value). A bold or the like turned off goes always (`style-bold-again`), but where the document's defaults are bold: there it stays, however much text has it (`style-defaults-*`; italic is taken to be the same, the other toggles are not compared).
- A selection that ends at a paragraph's start does not take that paragraph (`select-end-*`; a browser's triple click gives one): so with every edit of whole paragraphs, in a
  cell too (`TakenTo`). An empty cell too, by a format of characters as well (`select-end-empty-cell-*`); a style made or updated takes no look from it (`select-end-create-style*`). LibreOffice does take it (`docfmt.cxx SwDoc::SetTextFormatColl`). The document's end is given as an end of int.MaxValue.
- Kept: text with a character style whole, highlight, shading, a border, superscript, text width, text effects, language (`style-looks`, `style-count-kinds`).
- LibreOffice takes away only a look that covers the whole paragraph (`edfcol.cxx SwEditShell::SetTextFormatColl`: `RstTextAttrs` with bExactRange), the rest when asked to
  (`docfmt.cxx lcl_SetTextFormatColl`); Word's is followed.

## Clearing

- Clear character formatting (`Font.Reset`) takes a character style and the language too, and leaves the highlight; Clear All (`ClearFormatting`) takes the highlight as well (Word
  kept it in one run of six: `clear-looks-all` does not hold it). LibreOffice keeps the style and the language (`textsh1.cxx` FN_FORMAT_RESET); Word's is followed.
- Clear All over a part of one paragraph leaves the paragraph's own properties (`clear-part-middle`, `clear-cell-part`, all of a note's text beside its mark: `link-note-clear`); over all
  its text, at a caret, and in every paragraph of a range over several (`clear-across-parts`) they go, the list too (`clear-list-text`).
- A link's runs keep their character style (`link-clear-*`).

## New notes

- The note's text and mark have Word's note styles (footnote text, footnote reference; endnote likewise), found by their names, made as Word makes them when the document has
  none (`DocxWindowedDocument.NoteStyles.cs`; `note-new-minimal`), Default Paragraph Font with them.
- The mark in the text has the direct look of the text it is put in (`note-new-bold`, `note-new-hebrew`), of the paragraph's mark in an empty one (`note-new-empty`).

## Font sizes (Grow / Shrink Font)

- Each size, left-to-right (`w:sz`) and right-to-left (`w:szCs`), grows from its own effective one: the run's, else its character, paragraph and table style's, else the
  document's defaults (`grow-looks-heading`: 16 pt to 18; `cell-grow-styles`). A table style's part for a first row or column is not counted.
  LibreOffice too starts from the shown size, but adds 2 pt and gives one size to every script (`sw/source/uibase/shells/txtattr.cxx`, FN_GROW_FONT_SIZE).

## Tables

- A new table's columns together: the text's width less half a point in a document of Word 2013's layout (compatibility mode 15), wider by the cells'
  margins in an older one (`table-new`, `table-new-minimal`). Its Table Grid is based on Normal Table, added too when the document has none.
- A new column takes no room from the others: the table grows and its width is set in twips (`table-column-*`). LibreOffice keeps the table's
  width (`swnewtable.cxx SwTable::NewInsertCol`); ours only where that width is a share of the page (`table-column-of-share`).
- A row below in a merged cell is in the merge, right under the cell's first row (`table-merged-row-below`). LibreOffice puts it under the
  cell's last row (`swnewtable.cxx lcl_LineIndex`).

## Where ours differs, and why

- `delete-over-*`: Word's own Delete / Backspace over COM leaves the two paragraphs apart when the range starts inside the first; its typing and
  pasting over the same range join them, as ours does. The script types over the range and takes the letter away. Real key presses: not checked.
- `size-font`, `format-font-marks`: ours names the East Asian font too; the runner's Word has no East Asian support and refuses it.
- `list-new-bullet`: ours writes the bullet character U+2022, Word the Symbol font's; both draw a round bullet.

## Open (the cases marked "open"; full runs 51201347420 and 51202452789)

- `bold-over-tracked`, `all-bold-edges`, `all-size-edges`, `all-grow-edges`: runs inside a tracked insertion, a content control are not formatted;
  Word formats a note's mark too (`edge-lone-mark-*`; ours leaves it, also where Clear takes a directly superscript mark's look away).
- `cell-bold-across`, `cell-bold-from-body`, `cell-bold-to-body`: a selection over several cells is of whole cells in Word, one that begins or ends outside
  the table of whole rows; ours formats the text selected, as the page shows it. LibreOffice too selects whole cells (`crsrsh.cxx SwCursorShell::UpdateCursor`: the table cursor) and
  the whole table from outside (`swcrsr.cxx SwCursor::IsSelOvr`; from inside a table out it refuses). The page's selection has to show whole cells first; then the edit follows it.
- `type-after-note`: text typed right after a note's mark goes before it: the edit's offset cannot say which side (the page's change too).
- `link-*-into`, `-from`, `-half`: Word selects all of a link a selection's edge falls in; ours formats what is selected.
- `select-end-create-style-cell`: a style made from a cell's text takes the spacing the table's style gives too in Word; ours the paragraph's own look alone.
- `style-select-one-part`: a part of one paragraph selected: Word puts the style's look on that part alone, ours the style on the paragraph, as LibreOffice (`docfmt.cxx SwDoc::SetTextFormatColl`).
- `all-clear-*`, `clear-one-text`: Word's clearing takes the writing direction away with the other direct properties; ours keeps it, as LibreOffice (`textsh1.cxx` FN_FORMAT_RESET).
- `note-new-link-*`: at a link's edge Word puts a note's mark into the link, ours beside it as typed text; in text of a character style the mark has that style's look as its own in Word.
- `list-new-*`, `list-off`: Word puts List Paragraph on a new list's items and takes it off with the list.
- `note-new-styled`: in text of a character style Word gives the note's mark that style's look as its own; ours has the note's style alone.
- `replace-all`: Word finds a text that is wholly inside a tracked insertion too; ours does not read it.
- Not covered: change tracking switched on, Strict documents, and the gaps in the table above.
