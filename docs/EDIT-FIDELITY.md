# Edits compared with real Word (docx fidelity audit)

What the editor saves must show the same in Word, open without repair, and keep everything Word wrote. This audit makes every edit
twice from the same file, by the service and by real Word (COM), lets Word save both, and compares the two files.

- Cases: `test-data/word-edit-fidelity/cases.json`. Sources: `mixed-v1` (tracked change, comment, bookmark over two paragraphs, content
  control, equation, text box in mc:AlternateContent, footnote, list, field, merged table, section with a header, custom XML, w14
  attributes), `minimal-v1` (nothing but styles), `marks-v1` (marks and properties unlike their neighbours'), `edges-v1` (tracked marks and
  properties, links and notes at a paragraph's edges), `bold-v1` (a style that is bold itself), `ends-v1` (an empty line and an empty cell a selection comes to), `links-v1` (links at a paragraph's start, middle and end, alone, of two looks, in a note), `objects-v1` (what counts no text: pictures, symbols, content controls, a formula, marks), `cells-v1` (two paragraphs in a cell, a table style with a size, an empty last line), `looks-v1` (direct looks a style or a clearing meets), each as made by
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
| Enter (`Split`; in a table `ReplaceRange` of two empty lines) | `DocxParagraphEditor.Split`, `WithNextStyleLocked` | two `w:p`; new mark's `w:rPr`; `w:next`'s style | `enter-*`, `mark-enter-*` | fixed |
| Join (`JoinNext`) | `DocxParagraphEditor.Join` | one `w:p` | `join-*` | fixed |
| Plain paste, typing over paragraphs (`ReplaceRange`) | `DocxParagraphEditor.ReplaceRange`, `WithNextStyleLocked` | as above | `paste-*`, `type-from-*`, `delete-from-*` | fixed |
| Rich paste (`ReplaceRangeFormatted`) | `FormatPastedLocked` | runs, styles, lists | none | gap: no case |
| Character formatting (`FormatRange`) | `DocxParagraphFormatter.FormatRange` | `w:rPr`, the mark's `w:pPr/w:rPr` | `bold*`, `size-*`, `format-*`, ... | marks marks and Grow Font fixed; open: runs inside a tracked insertion |
| Clear formatting | the same + `ResetParagraph` | `w:rPr`, `w:pPr` | `clear-*` | open: a character style stays |
| Paragraph formatting (`SetFormat`) | `DocxParagraphPropertyXml.Apply` | `w:pPr` | `align-*`, `indent*`, `hanging-*`, `shading-border`, `direction-rtl` | same as Word |
| Lists (`SetFormat.List`) | `DocxWindowedDocument.Paragraphs.cs` | `w:numPr`, numbering.xml | `list-*` | open: List Paragraph style |
| Paragraph style (`SetStyle`) | `DocxParagraphFormatter.SetStyle` | `w:pStyle` | `style-*` | fixed (`DocxStylePut`); open: below |
| Styles made, updated, renamed, deleted | `DocxWindowedDocument.Styles.cs` | styles.xml | none | gap: no case |
| Sort | `DocxWindowedDocument.Paragraphs.cs` | paragraphs moved | `sort` | same as Word |
| Replace All (`ReplacePlain`) | `DocxWindowedDocument.FindReplace.cs` | as typing | `replace-*` | open: a match partly in a tracked insertion |
| Replace (`ReplaceEach`, `ReplaceFound`, `ReplaceSpans`) | the same | as typing | none | gap: no case |
| Notes (`InsertNote`, `SetNoteText`, `DeleteNote`) | `DocxNoteEditor` | footnotes.xml / endnotes.xml, the reference | `note-*` | open: the notes' styles |
| Note text edits, numbering (`EditNote`, `SetNoteProperties`) | `DocxWindowedDocument.NoteEditing.cs` | the note; `w:footnotePr` | none | gap: no case |
| Tables (`InsertTable`, `TableEdit`, `SplitCell`) | `DocxTableEditor` | `w:tbl` | `table-*` | rows, delete, merge as Word; open: below; `SplitCell` no case |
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
- Enter: the second half has not the first's own page break before, keep with next and keep lines (LibreOffice: `ndtxt.cxx SwTextNode::MakeNewTextNode`; Word keeps them).
- Enter at the end of a paragraph whose style has a `w:next`: that style, the direct properties and the look kept, an outline paragraph's own list not (the same function);
  Word drops all but the style (`enter-end-heading`, `enter-next-style`, `enter-next-bidi`, `edge-enter-empty-heading`).
- Plain lines pasted there: each the next style of the one before it, as each is split off (LibreOffice: `parasc.cxx SwASCIIParser::ReadChars`); Word keeps the
  heading's style on all (`paste-at-title-end`, open).
- Enter and tracked changes (`edge-enter-*`): the second half's mark stays inserted or deleted, the new one is not; the change of the paragraph's
  properties (`w:pPrChange`) ends in both halves; a mark's `w:rPrChange` stays with the second half, with its look.
- Joined, or a range replaced from the paragraph's start: the last paragraph's properties when nothing is left of the first and something of the last (`join-empty-*`,
  `delete-from-start-*`), with the first's page break before; else the first's (`paste-from-middle-into`). LibreOffice: `sw/source/core/doc/docedt.cxx sw_GetJoinFlags`,
  `sw_JoinText`. Word takes the last one's when the range goes up to its end, too.

## Paragraph styles (put on over direct formatting)

LibreOffice's rules (the user's decision: what a command does is LibreOffice's); Word's are measured and kept as open differences (`style-*`).

- The direct paragraph properties go but the numbering, a page break before and the writing direction (`docfmt.cxx lcl_RstAttr`); the numbering goes when the new style, or one it is based on,
  names a list and the style changes (`docst.cxx SwDocShell::ApplyStyles`, bResetListAttrs). A frame and the section's end are not the paragraph's look and stay.
- Each paragraph by itself: a direct character look that all of its text has goes, highlight and language too; a part's look and a character style stay (`txtedt.cxx SwTextNode::RstTextAttr`,
  exact range). Word decides by what most characters of the first selected paragraph have.
- A selection that ends at a paragraph's start takes that paragraph too, with every command on whole paragraphs, in a cell too (`docfmt.cxx SwDoc::SetTextFormatColl`; `select-end-*`). Word leaves it.
  A style made or updated from the selection takes no look from it (`select-end-create-style*`).
- Not done: Ctrl + click (all character formatting reset), an inline heading for a part of a paragraph (`docst.cxx MakeInlineHeading`).

## What a delete takes beside the text

`delete-object-*`, on `objects-v1` (pictures, symbols, content controls, bookmarks and other things without text): the table is in NOTES.md, "What a deletion takes beside the text". LibreOffice decides
what goes; open for that reason: `-bookmark-exactly`, `-point-at-start`, `-anchored-whole-paragraph`. A locked control has no case: Word refuses the delete, ours takes it as LibreOffice does.

## Font sizes (Grow / Shrink Font)

- 2 pt more or less than the shown size of the text's script (`w:szCs` for Hebrew and Arabic, `w:sz` else): the run's, else its character, paragraph and table style's, else the document's
  defaults; the one new size is written for every script (`sw/source/uibase/shells/txtattr.cxx`, FN_GROW_FONT_SIZE), from 2 to 1000 pt. A table style's part for a first row or column is not
  counted. Word: each script's size from its own, on its size list (`grow-*`).

## Where ours differs, and why

- `delete-over-*`: Word's own Delete / Backspace over COM leaves the two paragraphs apart when the range starts inside the first; its typing and
  pasting over the same range join them, as ours does. The script types over the range and takes the letter away. Real key presses: not checked.
- `size-font`, `format-font-marks`: ours names the East Asian font too; the runner's Word has no East Asian support and refuses it.
- `list-new-bullet`: ours writes the bullet character U+2022, Word the Symbol font's; both draw a round bullet.

## Open (the cases marked "open"; full runs 51201347420 and 51202452789)

- `enter-red-end-type*`, `caret-bold-*`: Bold chosen at the caret at a paragraph's end and typed: Word puts it on the paragraph's mark too, so Enter goes on bold.
  A coloured run ends the paragraph and its mark is plain: Word types plain on the next line. Ours takes the last run's look in both.
- `bold-over-tracked`, `all-bold-edges`, `all-size-edges`, `all-grow-edges`: runs inside a tracked insertion, a content control are not formatted;
  Word formats a note's mark too (`edge-lone-mark-*`; ours leaves it, also where Clear takes a directly superscript mark's look away).
- `cell-bold-across`, `cell-bold-from-body`, `cell-bold-to-body`: a selection over several cells is of whole cells in Word, one that begins or ends outside
  the table of whole rows; ours formats the text selected, as the page shows it.
- `type-after-note`: text typed right after a note's mark goes before it: the edit's offset cannot say which side (the page's change too).
- `link-note-clear`: all of a note's text is a part of its paragraph (the note's mark is not selected), so Word leaves the note's paragraph style; ours takes it away.
- `link-*-into`, `-from`, `-half`: Word selects all of a link a selection's edge falls in; ours formats what is selected.
- `select-end-create-style-cell`: a style made from a cell's text takes the spacing the table's style gives too in Word; ours the paragraph's own look alone.
- `style-select-one-part`: a part of one paragraph selected: Word puts the style's look on that part alone, ours the style on the paragraph.
- `clear-*`, `all-clear-*`: Word takes a character style and the language too, and keeps the highlight, which ours removes (Font.Reset always; ClearFormatting on one word (`clear-looks-all`)
  took it in most runs and kept it in some, the same file and Word: that one word is compared without it, by the case's "accept", which `--record` cannot lose); clearing all of a paragraph's part leaves its paragraph properties, clearing
  whole paragraphs takes the writing direction and the numbering too.
- `list-new-*`, `list-off`: Word puts List Paragraph on a new list's items and takes it off with the list.
- `note-new*`, `note-end-new`: ours writes a superscript mark and 10 pt text; Word uses its footnote styles, whose spacing moved a page (3 against 2). The
  separators of a new notes part: Word gives them `w:spacing` after 0, single line; ours have none.
- `replace-all`: Word finds a text that is wholly inside a tracked insertion too; ours does not read it.
- `table-new-minimal` (indent, width, no `w:basedOn` in the new Table Grid), `table-new` (cell widths up to 4 twips), `table-column-*` (Word
  keeps the columns' widths, the table grows), `table-merged-row-below` (Word puts the row in the merged cell, ours below it).
- Not covered: change tracking switched on, Strict documents, and the gaps in the table above.
