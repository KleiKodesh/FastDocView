# The caret's place among things without text (journal 18): design

The question: an offset counts letters only. A picture, a note's mark, a symbol or a content control has no letter, so several places share one
offset, and all of them meant "before everything there". Agreed on 2026-12-28. **Built: the library and the journal** (NOTES.md "The caret beside what counts no text"); the drawn mark, the service and the
page are not.

## What the sources do

- **LibreOffice**: a picture in the line, a note's mark, a field and a content control each are a character of the text
  (`thints.cxx GetCharOfTextAttr`: RES_TXTATR_FLYCNT, FTN, FIELD, CONTENTCONTROL give CH_TXTATR_BREAKWORD; a control has one at its start and one at its end,
  `attrcontentcontrol.cxx SwTextContentControl::ToString`). So the caret's index alone says the side; `ndtxt.cxx SwTextNode::InsertText` puts the text at it.
  An object anchored at a character and a bookmark's end are none. Undo keeps that index (`unins.cxx SwUndoInsert`: m_nContent).
  Backspace and Delete take one character to the side (`delete.cxx SwWrtShell::DelLeft`: OpenMark, Left(1), Delete): the picture goes with one press.
- **Word** (asked through its API, `scripts/word-caret-places-probe.ps1`; not real key presses), text `ab` and then the thing:

| Thing | Places | X typed / Enter at the place |
|---|---|---|
| picture in the line, note mark, symbol, non-breaking and soft hyphen, alignment tab (`ptab`), `pgNum`, ruby | before, behind | where the caret is; "picture, note, picture": 4 places, X between each |
| smart tag, `customXml`; tracked insertion, deletion, move target (one letter in it) | before, behind | outside the element on both sides |
| formula | before, inside at start and end, behind | where the caret is |
| content control, `w:dir`, `w:bdo` | before, inside at start, inside at end, behind; two controls side by side: 7 | where the caret is; Enter inside the control of a picture is refused |
| floating anchor | none | before it; at the paragraph's end behind it |
| bookmark's end | none | behind it |

  Backspace behind a picture, a note mark, a field, a ruby or a control: the first call deletes nothing, it selects the thing. Behind a symbol, a non-breaking or soft hyphen: it goes;
  behind an alignment tab or `pgNum`: the first call deletes nothing.
  Delete before a picture, a note mark, a symbol, a ruby: it goes; before a control: nothing.

## What ours did before

Library (run on `ab`, thing, `cd`):
- Typing, a pasted line, a rich paste: always before all things there, also with `StartItems` / `EndItems` given (they say what is deleted, not where text goes).
- Enter, a table put in: before a picture, a symbol or a note mark, but **behind** a content control or a tracked insertion. Typing goes before those: not the same place.
- `NoteMarksBefore` (typing, Enter, both pastes) already says the place, for note marks only. No code of the app fills it. A note put in and a table do not read it.
- Backspace / Delete go by letters: `CharacterLengthBeside` gives the letter beside the offset, so with the caret beside a picture the letter on its other side goes.

Page (app `wip/command-speed-5` d9485235, read, not run): `caretBeforeMark` / `placeCaret` move a caret that stands behind a drawn part without text to before it
(`positionBeforeEmptyDrawnPart`), and what is typed there goes through the model, before it. So behind a picture there is no place at all.
A content control, a tracked insertion, a smart tag, a symbol, a non-breaking hyphen are drawn as plain letters with nothing to tell them
(`DocxBlockHtmlRenderer.RenderInlineChildren`): the drawn text is then not the file's, and typing anywhere in that paragraph is refused (`editableLength`).

## The field

`int? PlacesBefore` on `DocxParagraphEdit`: how many of the things **with a place of their own** at `Offset` stand before the caret. It takes the place of
`NoteMarksBefore` and of `StartItems` (one count, one meaning: where the text goes and where the deletion begins); `EndItems` becomes `EndPlacesBefore`, the same count at the
range's other end. The old three are deleted. Null: not told, as today (find and replace, which know letters only).

- With a place: picture in the line, note mark, symbol, both hyphens, ptab, pgNum, ruby, formula, content control, smart tag, customXml, dir, bdo, tracked insertion and move
  target. Each counts one, whatever is in it.
- Without: floating anchors, bookmark and permission ends, comment marks, tracked deletions (we do not draw them, so the caret cannot stand on a side of one; Word, which
  shows them, has two places). The text goes, as in Word: behind a bookmark's end, before an anchor, and at the paragraph's end behind everything (`RunAtEnd`).
- Inside a control, a formula, an insertion is **not** covered: their letters have no offset with us. That is a design of its own.
- A selected floating object cannot be told by this count. `StartItems` counts it today, in the tests only. It would get a field of its own when the app needs one.

| Edit | Has the fault | With the field |
|---|---|---|
| typing, paste, rich paste | yes | text right behind the n-th thing |
| Enter, table put in | yes, and other than typing at a control | split right behind the n-th thing |
| note put in | yes | the mark behind the n-th thing |
| Backspace, n > 0 | yes, takes the letter before the thing | takes the n-th thing: a range from n - 1 to n (as LibreOffice; Word selects first) |
| Delete, a thing behind the caret | yes, takes the letter behind the thing | takes thing n + 1 |
| join (Backspace at a start) | the caret after it | offset and count of the first paragraph's end |
| pictures put in | no such edit in the library yet | takes the field from the start |

Backspace / Delete at a content control or an insertion: refused, and the user is told (`DocxThingBeside.Kept`). Word deletes nothing at a control; LibreOffice 24.2, asked, neither: the caret steps
inside (before the start, behind the end, locked or not), and the next press takes a letter in it. One that draws nothing is stepped over and stays.

**Undo and redo**: `DocxCaret` gets the same count, so the caret comes back to its side (`DocxStepCarets`).

**How the text gets there**: the way of `DocxPlaceMarks.BehindNoteMarks`, for every kind: one character put at the place, the ordinary edit after it, the character
taken out. The work is that paragraph's (the cell's row in a table), as for typing now. An edit with count 0 or null, plain typing, makes no such step.

## Who fills it

1. The library marks each thing with a place in the HTML it draws (one attribute, the same for all kinds). A content control, an insertion, a smart tag then are drawn parts with
   no text for the page, as a picture is: the rest of the paragraph can be typed in. Nothing in it can be, as now.
2. The page counts the marked parts between the last letter and the caret, as `fieldPartsBefore` does for fields, and sends it with every edit and undo place.
   The arrow keys stop once on each side of a part; the browser by itself stops twice between two pictures that touch, so that step is the page's own.
3. The service passes it on and gives it back in the result (caret and selection start).

## The journal

Version 18 writes the two counts before an edit that has them (in place of the note marks' record). A journal of version 17 is not read by it: it is put beside under its version's name
and the user is told, as at every change of version (`DocxEditJournal.ReadExisting`, `OtherVersionKept`). So no old meaning has to be kept in the code.

## Order, and how it is checked

Library and journal, then the drawn mark, then service, then page. Tests: the table above as Word's answers, each thing alone, in pairs and three in a row, in a paragraph, a cell, a note and a
header; for every place typing, Enter, both pastes, Backspace, Delete, undo, redo, and the replayed journal equal to the live document; the saved files in Word (`docx-package-save.yml`); on the live page
the caret on both sides of a picture.
