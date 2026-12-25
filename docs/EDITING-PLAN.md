# Editing .docx in FastDocView - plan

First user: per-book notebooks (KitveiHakodesh "My notes" page). Later: editing big .docx in FastDocView.

## Principles

- Reading stays as it is: the index (`DocxRandomAccessIndex` + SeekableDeflate checkpoints) loads only the
  chunks on screen. Editing loads only the chunks being edited.
- Edits are actions on text runs, never "replace the run with new HTML":
  `InsertText(run, offset, text)`, `DeleteText(run, offset, length)`, `SplitRun(run, offset)`,
  `SetRunProperties(run, props)`. Untouched markup is kept byte for byte.
- The .docx is never edited in place (Word's old "fast save" was dropped for leaking deleted text and
  corrupting files). Every save writes a full new package to a temp file and swaps it in.

## Edit model

- Piece table over the indexed chunks (like VS Code's piece tree): an edited chunk holds its new XML;
  unedited chunks stay references into the original file.
- Undo: in-memory log of inverse actions.
- v1 scope: text and run formatting only. Edits inside fields, tracked changes (`w:ins`/`w:del`),
  hyperlinks, `mc:AlternateContent`, smart tags are refused. New notes/images/styles come later
  (they need relationship and content-type changes).
- Chunk boundaries sit between top-level blocks (paragraph / table) only.
- New runs copy the neighbouring run's attributes (rsid optional); `settings.xml` is not touched.

## Journal (crash recovery)

- One per document: `<app>\Journals\<sha256 of normalized full path>.journal` (through AppFileLocator;
  never beside the document, never AppData).
- Header: magic, version, random salt, full document path, base document fingerprint
  (size and last-write time only - no content hash yet: a tool that rewrites the file keeping both would
  slip past it).
- Record: length, sequence number, salt, edit action (run, offset, old text, new text / props), CRC32 of
  the record. Append only; flushed every 1-2 s or when typing stops.
- On open: journal present -> check the fingerprint. Same -> replay up to the first bad CRC/salt and cut
  the file there. Different (document changed outside) -> ask: recover or discard.
- Every change to what an edit writes, or to how places are counted, raises `DocxEditJournal.FormatVersion`: a replay runs the new
  rules while undo / redo is stored as byte offsets. A journal of another version is told as `OtherVersionKept` and put beside, never replayed.
- After a successful save: new salt, new fingerprint, truncate.
- Pattern from SQLite WAL (salted, checksummed frames; recovery stops at the first bad frame).

## Save

- Write the new package to a temp file in the document's folder:
  - unchanged zip entries copied raw (no recompress);
  - `document.xml` streamed from original chunks + edited chunks, each index chunk (>= 64 KB) compressed
    independently (deflate full flush at chunk boundaries); CRC32 combined per chunk (`crc32_combine`);
  - sizes and CRC in the local headers (no data descriptors), ZIP64 only when needed,
    `[Content_Types].xml` first.
- Flush, then `File.Replace` (managed; ReplaceFileW underneath, keeps ACLs/attributes; no P/Invoke in the core).
  Every read goes through `WordDocumentFileStream` (never get in Word's way).
- Before writing: document changed on disk since open (size + last-write time, like VS Code's etag)
  -> refuse, offer reload. Never merge.
- Sharing violation (open in Word): keep the journal, tell the user, retry later. Notebook shows
  read-only while Word holds it.
- After save: restamp the index cache; chunks after an edit get new offsets and their own re-index
  (anchors, bookmarks, note refs, fields, text-length groups, checkpoints), tested against a full rebuild.

## When to save

- Small files (notebooks): auto-save ~2 s after typing stops (VS Code `afterDelay` is 1 s).
- Big files (threshold measured, about 5-20 MB): save on idle / close / Ctrl+S only; the journal holds
  the edits until then.

## Notebooks (KitveiHakodesh)

- New notebook from a small built-in template written by hand in code (`NotebookTemplate`: the smallest
  package Word opens without a repair, RTL Hebrew defaults), not a file saved by Word.
- Known gap: two books with the same title in the same catalog folder share one notebook file.
- Folder and file created on the first typed character, in the catalog's folder structure under the
  folder the user chose.

## Order of work

1. DONE - Package writer: copy entries raw + write `document.xml` from pieces; atomic replace; tests that Word
   and LibreOffice open the result (GitHub Actions `docx-package-save.yml`). `DocxPackageWriter`, `DocxPackageSave`.
2. DONE - Run actions on one paragraph's XML + undo / redo: `DocxRunEditor` (raw-text splicing, untouched bytes
   kept), `DocxBodyEdits` (edited blocks over the file, per-block undo snapshots), `DocxEditedPartStream`
   (document.xml composed for the writer), `DocxWindowedDocument` ApplyEdit / Undo / Redo / SaveEdits; edited
   blocks render through `DocxBlockXmlReader`. Harness `--editing`.
   Run address: position among the paragraph's direct `w:r` children (runs inside hyperlinks, fields, content
   controls, revisions not addressable yet). After a save the host reopens the document.
2b. DONE (small documents) - Paragraph actions: split (Enter) and join (Backspace at the start): `DocxParagraphEditor`
   (pPr copied to both halves, the section break stays on the second, Word's paragraph ids dropped from the new one, an
   empty side gets an empty run to type in). Small documents (in-memory mode) edit their held body by splices
   (`DocxLiveBody`: undo / redo per splice) and scan the index again after every edit (~3 ms on a notebook), so headings,
   numbering, notes and search stay exact. Journal record `DocxEditJournalParagraph`. Big (sidecar) documents: run
   edits only for now. Harness `--editing`; Word / LibreOffice open the split file (`paragraph-v1.docx`).
3. DONE - Journal: `DocxEditJournal` (header with salt + document fingerprint, records length / sequence / salt /
   CRC-32, replay stops at the first bad record and cuts the tail; reset on save). `DocxWindowedDocument`
   AttachJournal / DiscardJournal / FlushJournalToDisk / EditedBlocks; the host passes the journal folder (the app:
   beside itself, AppFileLocator). A crash between the save's swap and the journal reset reports ChangedOutside
   (the edits are already in the file): the host offers discard. Harness `--editing`.
4. DONE - Index update after save (sidecar mode): `DocxWindowedDocument.IndexAfterSave` - body checkpoints captured
   again by one inflate pass over the new part (no XML scan), positions after an edited block shifted by its size
   change, the edited blocks' text lengths and headings read again, notes parts moved to their new place
   (`DocxRandomAccessIndex.Rebased`, `DocxNotesPartIndex.At`); stored as the sidecar, so the reopen is instant.
   Checked against a full rebuild of the saved file (80,000 blocks: totals, headings, checkpoints, HTML).
   In-memory documents are small and re-read on reopen.
5. DONE - Notebook editor in KitveiHakodesh on top of 1-4, one contenteditable, VS Code's model: typing inside one
   paragraph (characters, deletes that leave text, an IME) is drawn by the page at once and sent as one "replace
   paragraph text" edit when typing pauses (100 ms, at most every 500 ms) or before any other input - no round trip per
   key. Undo groups typing like VS Code's `shouldPushStackElementBetween` (a new step on another kind of edit, a moved
   caret, a word typed after a space): `DocxParagraphReplaceText.ContinuesUndoStep` joins the last splice, journal
   record type 4 keeps it across a crash. Enter and joins are drawn by the page too (sent in order after the typing);
   paste and selections over paragraphs are one `replace` edit (one undo step); undo / redo are service edits drawn
   again from the file. One open copy per notebook, every window a view of it. Saved 2 s after the last edit (reopened on the saved file); journal forced to the
   disk 1 s after the last edit (`flush`, VS Code writes backups 1 s after a change). Paragraphs whose drawing shows
   text that is not their runs' (list labels, fields) are not edited there. Formatting: step 7.
6. DONE - Hardening: a copy being edited is never closed for idling; a copy gone (service restart) is opened again by
   the page, the journal bringing its edits back. Word saving the file while edits are held keeps the copy open
   (`WordDocumentChangedOutsideException`) and the user chooses: keep this version (save with overwrite) or take the
   file's ("revert"). Keeping it writes this document.xml into Word's new package when everything it refers to is
   still there and the same (`DocxOverwriteReferences`: relationship ids, styles, lists, notes, comments - Word
   rewrites styles and settings on every save, so byte-equal parts are never the test); else refused, and the page
   puts the text on the clipboard. Real Word in CI: docx-package-save.yml, harness `--word-conflict`. `KeepOriginal` (the host calls it with the flush) copies the file beside its
   journal once there are unsaved edits; when the file was changed outside after a crash, `RescueEdits` makes the edits again on that
   original and the host saves them as a separate file. Without a kept original the journal is dropped and the user told. A crash
   between a save's swap and the journal reset gives a separate file that equals the saved one. A save Word's lock
   refuses is retried every 3 s. Undo goes on across a save (`TakeEditHistory` / `AdoptEditHistory`: the history moves
   to the saved file's copy when it holds the same body; journal record `DocxEditJournalBodyChange` for undo / redo
   after a save). A save's files beside a document are named by a checksum of its name (`DocxSetAside`): the temp file, swept by a
   later save of that document only; the original while the new version moves in (the backup name of `File.Replace`; two renames where
   the volume refuses it), put back by the next opening when nothing stands under the document's name and the swap had not finished (the new version still lies
   beside); the new version, when nothing stands there and there is no original. A finished swap, or a document standing under its name, ends their claim: kept as `<name> (kept <time> <checksum>).docx`, never put back (check: `--swap-crash`). A journal of another
   `FormatVersion` is put beside (`...-v<n>.journal`, one a version: the next replaces one whose document changed) and taken up again by that version while the document
   is the same; it goes with a discard, so with the document when it is deleted.
7. DONE (backend, small documents) - Formatting: `DocxParagraphFormatRange` (bold / italic / underline / color / highlight /
   size over a range across paragraphs; runs split at the range's ends, never merged; rPr children in CT_RPr order; b+bCs,
   i+iCs, sz+szCs so Hebrew shows it; false writes `w:val="0"` / `"none"`; highlight only ST_HighlightColor names) and
   `DocxParagraphSetStyle` (`w:pStyle` first in pPr; only paragraph styles the document has). `DocxParagraphFormatter`;
   one splice per command (one undo step), journal paragraph types 6 / 7. Harness `--editing` (`DocxFormatEditTest`).
   Clear formatting (Word's Ctrl+Space / Home > Font eraser): `DocxRunFormat.Clear` removes every direct run property but
   rStyle, lang, noProof, rtl, cs, specVanish, oMath, rPrChange; `DocxParagraphFormatRange.ResetParagraphs` also resets each
   paragraph whose text is all in the range (`ResetParagraph`: direct pPr gone; pStyle / a page break that is on / numPr / bidi / textDirection / sectPr / framePr /
   cnfStyle / divId / pPrChange kept, the mark's rPr cleared) - as LibreOffice's FN_FORMAT_RESET
   (sw/source/uibase/shells/textsh1.cxx, aResetableSetRange: languages and writing direction kept). Text typed after a
   clear at a caret: `DocxParagraphReplaceText.ClearFormat`. Journal types 12 / 13, run-format mask bit 64.
8. DONE (backend, small documents) - Find / replace (the notebook's find widget, VS Code's model): `FindInParagraphs`
   (bounded steps of hit blocks + counts over each paragraph's text as the edit offsets count it, matched as the in-document search:
   `DocxParagraphSearch`; tables and unmodelled blocks not searched) and
   `DocxParagraphReplaceFound` (Replace one = one match of one paragraph; Replace All = one splice of the hit range, paragraphs
   without a match kept byte for byte: one undo step, one index update, journal paragraph type 25, the places replaced; a replacement with a
   line end refused). `DocxParagraphFind`: only the replay of older journals (type 8). Harness `--editing` (`DocxFindReplaceTest`), `--edit-stress` times it.
9. DONE (backend, small documents) - Footnotes: insert (`DocxParagraphInsertNote`), a note's text as plain lines
   (`DocxParagraphSetNoteText`), delete with its reference (`DocxParagraphDeleteNote`; a deletion over a reference too);
   numbers counted again locally (index splice, no scan); journal paragraph types 9-11, body change kind 6 (with its note);
   saved into footnotes.xml (made when missing). NOTES.md "Editing footnotes". Harness `--note-edit` / `--editing`
   (`DocxNoteEditTest`), `--edit-stress` times it.
