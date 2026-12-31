# Edits compared with real Word (docx fidelity audit)

What the editor saves must show the same in Word, open without repair, and keep everything Word wrote. This audit makes every edit
twice from the same file, by the service and by real Word (COM), lets Word save both, and compares the two files.

- What decides: what is kept and written in the file is Word's; what a command or a key does is LibreOffice's (its source, cited). A case where Word's command does
  something else is "open" with LibreOffice's rule as its reason; what ours wrote there must still be read and kept by Word as it is (step 5).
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
  5. Back and forth, on Word's own files: Word opens the service's file, edits it again and saves; the service edits that (`--edit-fidelity-trip`, `trip.json`; nothing but
     the document's text may change); Word opens and saves it (`-Step trips`). Then (`--edit-fidelity-trip-compare`) every file of ours is the same after Word saved it, and the document edited in turns is as
     one with all the edits made by Word: text, looks, styles, notes, settings, parts, pictures, and as the service draws it. The "open" cases are held to the first alone.
- The edits are the ones the page sends (`useFastDocViewEditor.ts`, `FastDocViewOpenDocuments.Editing.cs`): Enter is a split (in a table a replace), made
  as a replace too, which must give the same document; a note's text is typed into it.
- `"open"` in a case: a known difference with its reason, listed below. What it is, is held in `open-differences.json` (the number and hash of its lines, the lines to read, the pages of
  Word's own edit / ours): any change, better or worse, fails the run with the lines, until the file (or the mark) is corrected. To write it again from a run's
  artifact, unpacked (an "A or B" is kept by hand: Word is not the same in every run): `--edit-fidelity-compare test-data/word-edit-fidelity <out> [cases] --record`, after reading the new lines.
- Lists are compared by the level each paragraph has, not by the definitions: over COM Word makes a one-level one, ours is the nine-level one its buttons make.
- `"turnsDiffer"` in a case: a known difference of the document edited in turns alone, with its reason: a regular expression for each of its lines. Any other line fails the run, and so does one of them that is
  gone. `table-in-rtl`: "Oseen " typed by us as the last text of a right-to-left cell: the space waits in the Latin run for what comes behind it; Word's `TypeText` of the whole text puts it with the paragraph, its
  keys leave it in the Latin run too. Whatever comes behind it later decides it (a letter, a paste, a note's mark, a field, the next paragraph joined), while it is what was typed last.
- `"accept"` in a case: a difference that is no fault, a regular expression over its line, with the reason below. `"without"`: the same for a part of a line, taken out of both files' lines; the rest of the line is compared.
- Step 5's "the same after Word saved it" reads both files as Word saves them (`WordEditFidelity.AsSaved`, each seen in run 51739203831): style ids by the style's name and note ids by their place, as Word gives new ones at every
  save; direct formatting equal to what the styles give left out (Word drops it; LibreOffice keeps it on the text, so ours writes it); a tracked change that changes nothing left out; a formula's runs of one look joined;
  a notes part of separators alone, which Word adds; a picture's file no part refers to any more, which Word leaves out (ours leaves it in the package after its picture is deleted).
- `delete-object-picture`: `attachedSchema`, the name space of the document's smart tag, stands in the settings of Word's own file of that case alone (run 51739997556), in none after it: accepted.
- `note-*-hebrew`: typed with the Hebrew keyboard in the empty note, Word puts the keyboard's direction on the note's mark (`rtl`, with the font hint `cs` or without: both seen); typed at the end of a line with text it does not (`type-hebrew-at-latin-end`). Ours has no keyboard to ask: left out by "without".
- No case for text in a `w:bdo`: Word itself writes it otherwise at each save, one U+202C more every time and the text after it taken in (run 51739997556); a deletion over one is as Word's there. `--range-delete` holds it.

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
| Character formatting (`FormatRange`) | `DocxParagraphFormatter.FormatRange` | `w:rPr`, the mark's `w:pPr/w:rPr` | `bold*`, `size-*`, `format-*`, ... | fixed; Grow Font as LibreOffice |
| Clear formatting | the same + `ResetParagraph` | `w:rPr`, `w:pPr` | `clear-*` | open: LibreOffice's rule |
| Paragraph formatting (`SetFormat`) | `DocxParagraphPropertyXml.Apply` | `w:pPr` | `align-*`, `indent*`, `hanging-*`, `shading-border`, `direction-rtl` | same as Word |
| Lists (`SetFormat.List`) | `DocxWindowedDocument.Paragraphs.cs` | `w:numPr`, numbering.xml | `list-*` | same as Word, List Paragraph too (`DocxWindowedDocument.Paragraphs.cs`) |
| Paragraph style (`SetStyle`) | `DocxParagraphFormatter.SetStyle` | `w:pStyle` | `style-*` | fixed (`DocxStylePut`); open: below |
| Styles made, updated, renamed, deleted | `DocxWindowedDocument.Styles.cs` | styles.xml | none | gap: no case |
| Sort | `DocxWindowedDocument.Paragraphs.cs` | paragraphs moved | `sort` | same as Word |
| Replace All (`ReplacePlain`) | `DocxWindowedDocument.FindReplace.cs` | as typing | `replace-*` | open: a match partly in a tracked insertion |
| Replace (`ReplaceEach`, `ReplaceFound`, `ReplaceSpans`) | the same | as typing | none | gap: no case |
| Notes (`InsertNote`, `SetNoteText`, `DeleteNote`) | `DocxNoteEditor` | footnotes.xml / endnotes.xml, the reference | `note-*` | as Word; at a link's edge as LibreOffice |
| Note text edits, numbering (`EditNote`, `SetNoteProperties`) | `DocxWindowedDocument.NoteEditing.cs` | the note; `w:footnotePr` | none | gap: no case |
| Tables (`InsertTable`, `TableEdit`, `SplitCell`) | `DocxTableEditor` | `w:tbl` | `table-*` | new tables as Word; columns, rows in a merge as LibreOffice: see Tables |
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
- At a paragraph's end the text's look goes on, in the next line and in lines pasted there (`paste-red-*`), as in LibreOffice (`ndtxt.cxx SwTextNode::CutImpl` leaves the
  attributes that end at the place, empty, in the second paragraph). Word's Enter goes on with the mark's look: the two differ where the mark has another than its text (`enter-red-end-type`).
- A look chosen at the caret: typed at a paragraph's end it is put on the mark too, so Enter goes on with it (`caret-bold-*`). Enter pressed first
  (`chosen-enter-*`, `DocxParagraphEnter`): the new mark has it, at the end both marks and what is typed next; inside or at the start the text after the place is left.
  LibreOffice carries a look chosen at the caret over too (an empty attribute, `CutImpl` with no length: `CopyAttr`).
- Enter: the second half has not the first's own page break before, keep with next and keep lines (LibreOffice: `ndtxt.cxx SwTextNode::MakeNewTextNode`; Word keeps them).
- Enter at the end of a paragraph whose style has a `w:next`: that style, the direct properties and the look kept, an outline paragraph's own list not (the same function);
  Word drops all but the style (`enter-end-heading`, `enter-next-style`, `enter-next-bidi`, `edge-enter-empty-heading`).
- Plain lines pasted there: each the next style of the one before it, as each is split off (LibreOffice: `parasc.cxx SwASCIIParser::ReadChars`); Word keeps the
  heading's style on all (`paste-at-title-end`, open).
- Enter and tracked changes (`edge-enter-*`): the second half's mark stays inserted or deleted, the new one is not; the change of the paragraph's
  properties (`w:pPrChange`) ends in both halves; a mark's `w:rPrChange` stays with the second half, with its look.
- Joined, or a range replaced from the paragraph's start: the last paragraph's properties when nothing is left of the first and something of the last (`join-empty-*`,
  `delete-from-start-*`), with the first's page break before; else the first's (`paste-from-middle-into`). LibreOffice: `sw/source/core/doc/docedt.cxx sw_GetJoinFlags`,
  `sw_JoinText`. Word takes the last one's when the range goes up to its end, too. With nothing left in either, the first one's properties
  with the last one's mark (`WithMarkLookOf`), whether deleted over, joined or replaced: `sw_JoinText`, the branch for a first one without text, resets its character attributes and puts the other's on
  it. Run in LibreOffice 24.2.7 (marks of 20 and 40 pt): the caret and the next letter are 40 pt, though the .docx it saves has the first one's mark. Word's file has the last one's
  (scripts/word-emptied-runs-probe.ps1, run 52205771908), and that is what is written here; Word takes its paragraph properties too (named difference, as above).

## Paragraph styles (put on over direct formatting)

LibreOffice's rules (the user's decision: what a command does is LibreOffice's); Word's are measured and kept as open differences (`style-*`).

- The direct paragraph properties go but the numbering, a page break before and the writing direction (`docfmt.cxx lcl_RstAttr`); the numbering goes when the new style, or one it is based on,
  names a list and the style changes (`docst.cxx SwDocShell::ApplyStyles`, bResetListAttrs). A frame and the section's end are not the paragraph's look and stay.
- Each paragraph by itself: a direct character look that all of its text has goes, highlight and language too; a part's look and a character style stay (`txtedt.cxx SwTextNode::RstTextAttr`,
  exact range). Word decides by what most characters of the first selected paragraph have.
- A selection that ends at a paragraph's start takes that paragraph too, with every command on whole paragraphs, in a cell too (`docfmt.cxx SwDoc::SetTextFormatColl`; `select-end-*`). Word leaves it.
  A style made or updated from the selection takes no look from it (`select-end-create-style*`); one made from a cell's text has what the table's style gives it too, but toggles and what its own style sets (`create-style-in-sized-cell`).
- Not done: Ctrl + click (all character formatting reset), an inline heading for a part of a paragraph (`docst.cxx MakeInlineHeading`).

## Clearing

- As LibreOffice (`textsh1.cxx` FN_FORMAT_RESET, `docfmt.cxx SwDoc::ResetAttrs`, `lcl_RstAttr`): a character style, the language, the writing direction and the list stay, the highlight
  goes. Clear All takes a paragraph's own properties when all of its text is in the range or at a caret, not when a part is, the first and last of several too.
- The paragraph style and a page break before the paragraph stay, as in LibreOffice; Word's Clear All takes both.

## Built-in styles

- One place makes them: `BuiltInStyleLocked` (`DocxWindowedDocument.BuiltInStyles.cs`), on the undo step of the edit that uses one the first time. A style the document has is used
  as it is, found by its name (Word translates the ids in a localised Word, not the names); a missing one is added with those it is based on, linked to and followed by.
- The definitions, `FastDocView/Docx/wordBuiltInStyles.xml`, are what Word 16 saved (`scripts/word-styles-probe.ps1`, kept in `test-data/word-styles/`), made into one list by
  `scripts/make-word-built-in-styles.py`. `--built-in-styles` puts every paragraph style on text in documents of two sets of defaults and compares each with Word's own file.
- Word writes a style against the document it goes into (measured with 12 pt / 8 pt after / theme fonts and 14 pt / 6 pt after / an own font): spacing, fonts and sizes the
  defaults or the base style say already are left out; `toc` and `index` indents are so many text sizes (240 at 12 pt, 280 at 14); `Body Text First Indent` has the document's space
  after. A style the user puts on text loses `w:semiHidden`; one that comes with a note or comment keeps it. `List Bullet` / `List Number` 1-5 bring a list of their own.
- Header and footer tab stops are A4's (4513, 9026: Hebrew Word's); English Word writes Letter's (4680, 9360).
- A theme font in a file without a theme part (`Title`, `heading 1`): Word shows its default theme's (Aptos Display); LibreOffice's import
  finds no font and sets an empty name (`DomainMapper.cxx lcl_attribute`, `DomainMapper_Impl.cxx getFontNameForTheme`), its kind staying the default font's, so it shows a
  serif of the machine (`PhysicalFontCollection.cxx FindFontFamily`); ours shows Times New Roman (`DocxStyleCascade.ThemelessFont`).
- The page shows them as LibreOffice's import reads them (`StyleSheetTable.cxx ApplyStyleSheetsImpl`, `ApplyNumberingStyleNameToParaStyles`): the defaults, the styles from the base
  down, the style's list under its own indents. No difference found by reading; not compared as pictures.

## New notes

- The note's text and mark have Word's note styles (footnote text, footnote reference; endnote likewise), found by their names, made as Word makes them when the document has
  none (`note-new-minimal`), Default Paragraph Font with them.
- The mark in the text has the look of the text it is put in, its character style's too, as its own (`note-new-bold`, `note-new-hebrew`, `note-new-styled`, `note-new-link-middle`), of the paragraph's mark in an empty one (`note-new-empty`).

## What a delete takes beside the text

`delete-object-*`, on `objects-v1` (pictures, symbols, content controls, bookmarks and other things without text): the table is in NOTES.md, "What a deletion takes beside the text". LibreOffice decides
what goes; open for that reason: `-bookmark-exactly`, `-point-at-start`, `-anchored-whole-paragraph`. Asked again (word-emptied-runs-probe.ps1, run 52205771908): in Word a bookmark goes when all the text it
covers is deleted, by a selection, letter by letter, cut or typed over, `_Toc` and `_Ref` ones as well; undo brings it back, except a point at the word's end after the word was typed over. A locked control has no case: Word refuses the delete, ours takes it as LibreOffice does.

## Font sizes (Grow / Shrink Font)

- 2 pt more or less than the shown size of the text's script (`w:szCs` for Hebrew and Arabic, `w:sz` else): the run's, else its character, paragraph and table style's, else the document's
  defaults; the one new size is written for every script (`sw/source/uibase/shells/txtattr.cxx`, FN_GROW_FONT_SIZE), from 2 to 1000 pt. A table style's part for a first row or column is not
  counted. Word: each script's size from its own, on its size list (`grow-*`).

## Tables

- A new table's columns together: the text's width less half a point in a document of Word 2013's layout (compatibility mode 15), wider by the cells'
  margins in an older one (`table-new`, `table-new-minimal`). Its Table Grid is based on Normal Table, added too when the document has none.
- As LibreOffice, not Word: a new column takes its room from the others, the table keeps its width (`swnewtable.cxx SwTable::NewInsertCol`; `table-column-after`, `-before`, ...);
  so it does when columns are deleted: the columns beside them share the room, half each, at the table's edge all to the one (`swnewtable.cxx PrepareDeleteCol`; `table-column-delete*`,
  `table-columns-of-span`; Word leaves the others as wide as they were and the table narrower, a row that ended in the deleted part shorter); a row below a merged cell goes under its last
  row (`lcl_LineIndex`; `table-merged-row-below`); a cell split into rows leaves an automatic height automatic (`SwTable::NewSplitRow`; `table-split-rows`).
- As Word, not LibreOffice: a new table's cells are paragraphs like the one it is put at, style, spacing, right indent, alignment, direction and its mark's look, without its list, page break before
  and frame; its left indent is the table's, `w:tblInd` and narrower columns (`table-in-*`). LibreOffice's take the direction and the alignment alone (`ndtbl.cxx SwDoc::InsertTable`).
- As LibreOffice, not Word: a page break before the paragraph moves to a table put before it (`ndtbl.cxx SwDoc::InsertTable`), written on the table's first paragraph
  (`wrtw8nds.cxx MSWordExportBase::OutputTextNode`); Word repeats it in every cell, so each row is on a page of its own (`table-in-page-break-before`).

## Plain text pasted

- Its last line end makes no paragraph, wherever it is pasted (`paste-break-*`): Word and LibreOffice alike (`parasc.cxx SwASCIIParser::ReadChars`: "We skip the last one at the end").
  So by LibreOffice's code a text of one line end alone puts nothing in, and one of two makes one paragraph. Word refuses the first ("Command failed", so nothing is put in) and does the same with the second (`paste-line-ends-*`, run 51743615676).
  Lines put after plain text are plain, whatever the look of the paragraph's mark (`paste-bold-mark-end`).

## Letters of the other direction

- A run is drawn by its own `w:rtl`, with its font, size and bold of that direction (`w:cs`, `w:szCs`, `w:bCs`). So text put in is written into runs as Word writes them (`DocxTextDirection.Directed`); what stood there is
  never turned or cut otherwise. Asked of Word in `word-digits-in-hebrew-probe.ps1`: runs 51999930365, 52001404819, 52001718219, 52002323433; each answer is a line of `DocxTextDirectionTest.WordCases`.

| Put in (R: `w:rtl`, L: without; right-to-left paragraph) | Word, `Selection.TypeText` key by key | Word pasted, inserted, replaced: what we write, typed too |
|---|---|---|
| "של 12 ועוד", "עמ' 5, 7-9 (ועוד 12)" | one R | the same |
| "סרט 3D ועוד" | R "סרט 3", L "D ", R "ועוד" | R "סרט 3", L "D", R " ועוד" |
| "גופן part 12 ועוד", "A4" | L "part 12 " | L "part 12", R " ועוד" |
| "של abc (def) ועוד" | L "abc (def) " | L "abc (def)", R " ועוד" |
| "של (abc) ועוד" | R "של (", L "abc) " | R "של (", L "abc", R ") ועוד" |
| "abc, def. ועוד" | L "abc, def. " | L "abc, def", R ". ועוד" |
| "abc (def של) ועוד" | L "abc (def " | L "abc", R " (", L "def", R " של) ועוד" |
| "one של (לכל) two", "one 12 של 34 two", left to right | L "one 12 ", R "של 34 ", L "two" | L "one 12 ", R "של 34", L " two" |
| "12 abc" / "12 של" first in the paragraph | the paragraph's direction | the same |
| into R "של 12 ועוד" | digits stay in that run | |
| into R "של abc" | L "def" after it, L "x" in the middle: R L R | |
| into Hebrew without `w:rtl` | a Hebrew letter R, digits and spaces stay | |

- The rule (`DocxTextDirection.Sides`, the one place for it): a letter goes into a run of its own direction, a digit with the letter before it, spaces and stops between two directions with the paragraph, a pair
  of brackets as in UAX #9 N0.
- Typed text is cut as Word cuts the same text put in whole, not as `TypeText` leaves it: with TypeText's runs Word itself draws the stop or bracket after Latin on the wrong side of it ("של (abc) ועוד"). TypeText
  gave the same runs with the keyboard set to Hebrew by COM; real key presses are not verified (run 52002549131: an unactivated Word saved nothing typed so).
  At the end of the paragraph (or of a line in it) what is no letter waits in the run at the caret till a letter or a closing bracket decides it. Where something stands behind the caret nothing waits
  (2026-12-28): "word " typed before "לכל" is L "word", R " לכל" at the space, as Word has the same text put in whole; it stayed L "word " when its user stopped there, and Word drew the space on the
  wrong side of the word (26 cases of the comparison with Word). Every key, Backspace too, decides anew all that was typed since the caret was put there, so key by key gives the runs of the same text typed
  at once: "x" after that space is L "word x" again. What goes over joins the run beside it when the look is the same. All in the key's own undo step and journal record. Only what was typed on in one place is turned
  (`DocxWindowedDocument.TypedOnLocked`): never what stood in the file, or was typed before another edit, an undo or typing elsewhere. A caret moved away and back to the same place with nothing typed between
  is not known to the document: there it still turns. A save ends nothing: the notebook saves by itself while its user types, and the copy opened after it goes on (`DocxEditHistory.TypedOn`).
- A closing bracket typed after one that opens in the file (or was typed before) goes to that one's run; one that closes nothing is passed over (UAX #9 BD16). `TypeText` does so after L "abc (def" and leaves it in the caret's run after
  R "של (", L "abc"; pasted, or with the direction set to Hebrew first (`Selection.RtlRun`), Word gives it the paragraph's direction in both, whatever run opened it, and draws "abc (def)" with the last bracket on the wrong
  side (`ask-close-*` in `word-digits-in-hebrew-probe.ps1`). A bracket pasted alone comes as a typed one here.
- A run without `w:rtl` is right-to-left where its paragraph's style or the document's defaults have `w:rtl` (`ask-paragraph-style-*`, `ask-defaults-*`), in a cell its table's style too, by the parts for its row and column (`ask-table-style-*`, `ask-first-row-style-*`): Latin put in gets `<w:rtl w:val="0"/>`, Hebrew stays in the run. A `w:rtl` of its character style
  counts for nothing, on or off (`ask-style-*`, `ask-character-off-style-*`), nor does a numbering style's (`ask-list-style-*`). For the first: Word takes the run for left-to-right and saves `w:val="0"` on it; Hebrew put in gets a run of its own, which we write with a `w:rtl` (Word leaves that one to the style).
- In a left-to-right paragraph spaces and brackets go so (measured: starts "one של 5% two", "של (לכל abc) two"), and stops: "one של. two" is L "one ", R "של", L ". two", typed and pasted (`ask-stop-ltr`, `ask-stops-ltr`).
- `Selection.RtlRun` / `LtrRun` before `TypeText` (nearer to a changed keyboard than `KeyboardBidi`): what is typed goes into a run of the direction set, digits and signs too. Set only before each letter, the signs stay in the run
  before, as with plain `TypeText`; set before the signs, they go with the letter after them (L " abc (def", R ") ועוד"; R " 12 ועוד" after L "part"; L " 3D"). Word decides nothing there by the text: it saves the keyboard the
  writer had, which the page does not know.
- Text of the page: typing and one pasted line come as the same edit. One with letters of both directions, and lines, are taken whole; one line of one direction as typed, so at the paragraph's end a stop
  that ends it waits in the run at the caret where Word's paste gives it the paragraph's direction.
- Named: a sign typed over a selection goes with the paragraph, and a digit typed on after it is then in that run (in one edit: in the run the selection began in).
- "3D" after Hebrew: Word cuts it itself and draws D3. The page here and LibreOffice draw such a file 3D (both order the paragraph's whole text; the page marks only R runs in a left-to-right paragraph,
  `WordHtmlText.RunDirectionCss`).
- Other than Word's: a digit typed after a paragraph's first word was deleted has that word's look (Word: the run's after it); a digit typed over a selection of two looks goes into the run the
  selection begins in (Word: the one it ends in). LibreOffice's look over a selection: NOTES.md, "The look of text typed over a selection". A space and a Hebrew letter typed after Hebrew that has no `w:rtl`:
  both go right to left (Word by keys: the space stays; put in whole: both R, `ask-after-unflagged`).
- Digits put in right before a number of the other direction go with the letter before them all the same, as Word has it: "pq 5" before R "12" is L "pq 5", R "12"; "5" after R "של " before L "12" is R "של 5", L "12"
  (`ask-number-before-number`, `ask-digit-before-latin-number`, typed and pasted).
- Other than LibreOffice's (`writerwordglue.cxx GetPseudoCharRuns`, ICU's `ubidi_setPara` over the paragraph's whole text at each save): digits after Hebrew stay in its run, where LibreOffice cuts them into a
  left-to-right one; "3D" is cut, where LibreOffice has it whole; nothing that stood there is cut again. A file of LibreOffice's keeps its runs, and what is typed in such a number or at its end goes
  into its run.
- Words saved cut by earlier versions (L "abc", R " ", L "def") stay cut, and Word draws them def, abc. No repair is made.

## Where ours differs, and why

- `paste-at-end-props`: Word takes the centring off a centred paragraph plain text is pasted at the end of; ours leaves it, as LibreOffice (`parasc.cxx`: `SwASCIIParser::ReadChars` puts the text in with `InsertString` and splits with `SplitNode`; `CallParser` then sets at most the font and the language on it, `InsertItemSet`; no paragraph attribute is touched).
- A style put on a paragraph with `w:bidi`: Word took it away in the runs up to 2026-12-24 and leaves it in 51739203831; ours leaves it, as LibreOffice.
- `delete-over-*`: Word's own Delete / Backspace over COM leaves the two paragraphs apart when the range starts inside the first; its typing and
  pasting over the same range join them, as ours does. The script types over the range and takes the letter away. Real key presses: not checked.
- `size-font`, `format-font-marks`: ours names the East Asian font too; the runner's Word has no East Asian support and refuses it.
- `style-delete-base`: a named exception to "commands by LibreOffice" (the user, 2026-12-23: styles as Word's): what a deleted style gave goes into the styles based on it, so their text keeps
  its look, as Word; LibreOffice only puts them on the deleted one's parent (`format.cxx SwFormat::Destr`: `DerivedFrom()`), and the look is lost (`DocxStyleUpdate.WithBase`).
- `list-new-bullet`: ours writes the bullet character U+2022, Word the Symbol font's; both draw a round bullet.

## Open (the cases marked "open"; full runs 51201347420 and 51202452789)

- `cell-bold-across`, `cell-bold-from-body`, `cell-bold-to-body`: a selection over several cells is of whole cells in Word, one that begins or ends outside
  the table of whole rows; ours formats the text selected, as the page shows it. LibreOffice too selects whole cells (`crsrsh.cxx SwCursorShell::UpdateCursor`: the table cursor) and
  the whole table from outside (`swcrsr.cxx SwCursor::IsSelOvr`; from inside a table out it refuses). The page's selection has to show whole cells first; then the edit follows it.
- `type-after-note`: the library puts text, a paste or an Enter behind a note's mark when told how many marks stand before the place (`DocxParagraphEdit.PlacesBefore`; in
  LibreOffice the mark is a character of the text, `ndtxt.cxx SwTextNode::InsertText`). The page does not tell it yet, so there it still goes before the mark.
- `link-*-into`, `-from`, `-half`: Word selects all of a link a selection's edge falls in; ours formats what is selected.
- `style-select-one-part`: a part of one paragraph selected: Word puts the style's look on that part alone, ours the style on the paragraph, as LibreOffice (`docfmt.cxx SwDoc::SetTextFormatColl`).
- `clear-*`, `all-clear-*`: LibreOffice's rule, see Clearing; Word takes the character style, the language, the list and the writing direction too, and keeps the highlight
  (Font.Reset always; ClearFormatting on one word (`clear-looks-all`) took it in most runs and kept it in some, the same file and Word: that one word is compared without it, by the case's "accept", which `--record` cannot lose).
- `table-in-indent`, `table-in-right-indent`: Word leaves the cells' `w:tcW` as wide as without the indent, beside its own narrower `w:gridCol`; ours writes the columns' width in both, as LibreOffice (`docxattributeoutput.cxx DocxAttributeOutput::TableCellProperties`).
- `table-column-*`, `table-columns-*`, `table-split-rows`: LibreOffice's rules, see Tables; `table-in-text-14`: Word joins two tables side by side, ours stay two, as LibreOffice's.
- `color-over-field`: the format is Word's; the second turn's typing in a paragraph with a field is refused (`openTurns`), with the work on fields in the body.
- `note-new-link-tail`, `-head`, `-heavy`: at a link's edge a note's mark goes beside the link as typed text, as in LibreOffice (`thints.cxx SwTextNode::InsertHint` puts it in with `InsertText`); Word puts it into the link. Its look is Word's: before the link none of the link's, after it the link's.
- `edge-lone-mark-clear`, `-baseline`: a note's mark stays raised whatever is taken off its text, as in LibreOffice (`txtftn.cxx SwFootnoteSave` lays the notes' style over the text's look); Word takes the raising away.
- `replace-all`: Word finds a text that is wholly inside a tracked insertion too; ours does not read it.
- Not covered: change tracking switched on, Strict documents, and the gaps in the table above.
