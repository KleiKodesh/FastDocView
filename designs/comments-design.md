# Comments in the docx: design, second version (2026-12-23, after the checker's points and the coordinator's rulings; the commands wait for the checker)
File = as Word writes and reads it. Commands = LibreOffice's code.
Word = measured in real Word, run 51419015314 (68 edits, 13 damaged files; scripts/word-comments-probe.ps1 on wip/comments; log cmt/w1.log, files cmt/word1).
LO = LibreOffice master, read today. Ours today = harness `--comment-marks` (cmt/ours1.txt). (cmt = scratchpad/cmt)

## 1. What is in the file (Word)
- Body: `commentRangeStart`, text, `commentRangeEnd`, a run (rStyle CommentReference) with `commentReference`. An answer has marks of its own over the same text. New: S E R per comment, after those there.
- comments.xml: id, author, date (LOCAL wall clock, written with "Z", seconds 00), initials; paragraphs CommentText, first run annotationRef.
- commentsExtended: one per comment, keyed by the paraId of its LAST paragraph; paraIdParent, done. commentsIds: that paraId -> durableId. commentsExtensible: durableId -> dateUtc. people.xml: author, provider "None".
- LO writes fewer: DocxAttributeOutput::WritePostItFieldsResolved only resolved ones and answers, WritePostItFieldsIds / ..Extensible only those with a UTC date. We follow Word: all four parts for a new comment. Missing parts are not added to a file for other edits.
- Word REFUSES a file whose marks name a comment that is not there. A comment without its reference is dropped on opening (its answers become comments). So: body marks and part elements change in one step; on doubt the element stays, never the mark.

## 2. Where marks go when the text changes. p = text offset of the reference; edit range a..b
| edit | rule (Word) | ours today |
|---|---|---|
| text typed / pasted at the end of commented text | after the reference: not commented | goes in: comment grows |
| at its start, also paragraph start | before the range start | paragraph start: comment grows |
| at a comment left with no text | before it | goes in or before |
| Enter at the end | marks stay on the old line | reference moves to the new line, its small style on the typed text |
| Enter at the start | marks go with the text | range start stays on the old line |
| delete, a < p < b (paragraph marks count as one place) | comment goes, body marks and parts | stays, empty |
| delete, p = a or p = b | comment stays, range empty | the same |
| range start in a..b, reference after it | start moves to a | the same |
| copy, a < p < b | copied with new ids, same author, dates, answers linked among the copies | lost |
| cut + paste | the same: moved with new ids | lost |
| table row / column / table deleted | comment goes | marks go, element stays in comments.xml |
Several comments ending together: text goes after the LAST, as in LO: SwAnnotationWin::MoveCaret (AnnotationWin.cxx:432) leaves a comment past CountFollowing() of them. (Word: after the first.)
LO differs: its comment is a character of its own (SwPostItField in a SwTextAnnotationField) that the user can stand before or after; text typed at a mark's end does not grow it (SwTextNode::Update); MarkManager::isDeleteMark removes a mark wholly in the range, deleteMarks moves one partly in it; SwTextNode::CopyText copies comments and EstablishParentChildRelationsOfComments re-links answers, within one paragraph. p = a or p = b: in LO the user chooses, as the comment is a character to stand before or after and to select or not. Our text has no character for it, so the caret cannot say which: the comment stays (nothing is lost).
LO's DelRight takes only the comment's character; no code found that takes the range mark with it, except in tracked deletion (tdf#111524). We take both: Word refuses a mark that names a comment that is gone.
A reference deleted while its range start is in an earlier block: the start is looked for block by block backwards in the live body and removed in the same step.

## 3. Commands (each: LO's function; ours the same unless said)
- New (SwWrtShell::InsertPostIt, SwFieldMgr::InsertField): a selection is the range; at a caret NO range, only the reference (Word reads that: probe broken 3, scope empty). A comment already at the caret is opened, no second one made. Selected cells: the whole range. A selected picture: the comment is on it. Author from the app's setting (SwModule::GetRedlineAuthor), local and UTC time.
- Not in headers, footers, notes (textfld.cxx:1773; Word refuses) and text frames.
- Answer (SwAnnotationWin::ExecuteCommand FN_REPLY): parent = the comment ANSWERED, right behind it. Only if Word reads and keeps an answer to an answer (probe `-Part answers`); if not, the root, and that is the reason. LO's quoted text (InitAnswer) is not taken: a .docx answer already hangs on its comment.
- Resolve this comment (ToggleResolved) and resolve the thread (the menu's FN_RESOLVE_NOTE_THREAD, AnnotationWin2.cxx:1160: root = not IsThreadResolved(), the answers follow; so one open comment -> all are resolved, reopened only when all were resolved): two commands.
- Delete (SwAnnotationWin::Delete): only this comment. Its answers stay; the file names no parent that is gone, so each answer to it is written without paraIdParent and is a comment of its own (Word reads it so).
- Delete thread (DeleteThread): all of them. Difference: one undo step; LO posts one deletion after another ("We have no undo ID at the moment").
- Delete all, delete all by an author (SwPostItMgr::Delete): one undo step, the app asks first.
- Make an answer a comment of its own (SetAsRoot): paraIdParent taken away; its own answers stay with it (MoveSubthreadToRoot).
- With track changes on, deleting a comment is not tracked (ConfigureForCommentDelete: only LO's own format can keep that).
- Next / previous (SwCursorShell::MoveFieldType): every comment, answers too; stops at the first and last.
- An empty comment is deleted when left (the lost-focus code, AnnotationWin2.cxx:1071): the app's part, by the delete command.
- Edit text (UpdateData: one undo step per visit): the note engine (DocxNoteEditor) over the comment's paragraphs, annotationRef in the place of footnoteRef. The last paragraph keeps its paraId through splits and joins, because the other parts name it.
- Later: format all comments at once; hide all, hide those of one author.

## 4. Steps, undo, crash
- One edit = one step of the shared part-steps piece (wip/part-steps): body splices + SetElement on the parts; Add for missing parts. Undo and redo as one.
- Ids: w:id = highest + 1; paraId < 0x80000000 and durableId < 0x7FFFFFFF, random, not in use. Ids in the undo history are not used again.
- A new or pasted comment's ids and dates are in its journal record, so replay gives the same bytes: new record kinds, so FormatVersion must rise (the number is main's).
- Author name and initials come in as parameters (DocxRevisionAuthor.cs); "unknown author" text is the caller's.

## 5. Windowed
- Shown rows: ids from the rows' own XML; each id's element read from comments.xml by a table of byte offsets (id, offset, last paraId), made by one streaming read at the first comment asked for. No comment text is held.
- A row inside a range that starts above it: a table of marks (id, start block, end block) from one streaming pass over the body when first needed, moved by the edits. Metadata, no text; it grows with the number of comments (NOTES will say so). To measure with 10,000 comments on 50,000 paragraphs in a GitHub run: memory, first use, one edit.
- Next / previous: from that table; answers included. LO SwCursorShell::MoveFieldType collects and sorts all fields on each press; that is the difference, for speed.

## 6. Not checked
Real Word UI (threads pane) only through automation; a tracked deletion over a comment (LO DeleteAndJoinWithRedlineImpl: the comment's character stays inside the deletion, its range mark goes when the mark's end is after the deletion's start and not after its end; Word: the track changes worker's next probe; until then our marks stay where they are); comments inside links, fields, content controls; LO import with ranges across cells. LO PostItMgr layout (CalcRects, LayoutByPage) and VS Code's comment widgets not read: both side by side before the app part.
