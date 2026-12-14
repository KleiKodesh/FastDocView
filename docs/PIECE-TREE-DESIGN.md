# Windowed edit layer: a piece tree like VS Code's

Status: design (branch `piece-tree`). Replaces `DocxLiveBody` (whole body as one `byte[]`, copied on
every edit, in-memory documents only) and the sidecar refusals ("Paragraphs are split and joined in
small documents only for now").

## Sources mirrored (github.com/microsoft/vscode, main, read 2026-12-13)

| VS Code file | What we take |
|---|---|
| `src/vs/editor/common/model/pieceTreeTextBuffer/rbTreeBase.ts` | `TreeNode` (`parent/left/right/color/piece/size_left/lf_left`), `SENTINEL`, `leftest/righttest`, `next/prev`, `leftRotate/rightRotate` (fix `size_left`/`lf_left`), `rbDelete` (+ fixup), `fixInsert`, `updateTreeMetadata`, `recomputeTreeMetadata`, `calculateSize/calculateLF` - one to one |
| `.../pieceTreeTextBuffer/pieceTreeBase.ts` | `Piece(bufferIndex,start,end,lineFeedCnt,length)`, `StringBuffer(buffer,lineStarts)`, `PieceTreeBase.insert` (append-to-node fast path at `_lastChangeBufferPos`, insert left / middle split / right), `delete` (same node: head/tail/`shrinkNode`; across nodes: tail + head + `deleteNodes`), `createNewPieces` (chunks over `AverageBufferSize` = 65535 get their own buffer), `appendToNode`, `deleteNodeHead/Tail`, `nodeAt` (+ `PieceTreeSearchCache`), `nodeAt2` (line -> node), `offsetOfNode`, `getAccumulatedValue/getIndexOf`, `rbInsertLeft/Right`, `PieceTreeSnapshot` (piece list copied, read lazily), `iterate` |
| `.../pieceTreeTextBuffer/pieceTreeTextBuffer.ts` | `applyEdits`: validate, sort ascending, `_getInverseEditRanges` -> reverse operations (old text read from the tree before the edit), `_doApplyEdits` applies descending (delete then insert per op) |
| `.../pieceTreeTextBuffer/pieceTreeTextBufferBuilder.ts` | original chunks become read-only buffers 1..n; buffer 0 is the change (add) buffer |
| `src/vs/editor/common/model/editStack.ts` | `SingleModelEditStackData(beforeVersionId, afterVersionId, changes: TextChange[])`, `append` + `compressConsecutiveTextChanges` (typing joins one step), `EditStack` push/undo/redo; alternative version id = our saved point |

## The two allowed differences

1. **Blocks, not lines.** VS Code caches per piece `lineFeedCnt` and per node `lf_left`; per buffer
   `lineStarts`. We cache per piece `blockCount` (block starts inside it) and per node `blocks_left`;
   per buffer `blockStarts`. `nodeAt2(line, column)` becomes `NodeAtBlock(block, offsetInBlock)`.
   The CRLF code (`shouldCheckCRLF`, `fixCRLF`, `validateCRLFWith*`, `adjustCarriageReturnFromNext`) has
   no counterpart: a block boundary is one position, never a two-character pair that an edit can split.
2. **Rich text (docx XML).** Buffers hold UTF-8 bytes of `w:body` XML, not UTF-16 strings; offsets are
   byte offsets (the index already speaks them). Edits replace whole run/paragraph XML (the editor
   already produces it); blocks are `w:p`/`w:tbl`/`w:sdt` top-level elements.

## Buffers

- **Buffer 0 - add buffer** (VS Code `_buffers[0]`, the change buffer): append-only `byte[]` chunks
  plus `blockStarts` found when appended (the XML we insert is scanned with `DocxBodyBlockScanner`
  on the inserted bytes only). Inserts over 64 KB (paste) get their own buffers, as `createNewPieces`.
- **Buffer 1 - original body** (`DocxOriginalBodyBuffer`): never loaded whole.
  - sidecar mode: reads through `DocxEntryInflation.OpenView(package, entry, index.Checkpoints)`
    (zran checkpoints already in the index), bounded window cache;
  - in-memory mode: the `byte[]` the open already inflated (no copy).
  - `blockStarts` = `DocxRandomAccessIndex.BlockStartOffset` (on disk, Elias-Fano) - not copied.

## Tree

`DocxPieceTree` = `PieceTreeBase` ported: `DocxPieceTreeNode` (rbTreeBase), `DocxPiece`
(`BufferIndex, Start, Length, BlockCount`; buffer position is a byte offset plus the block ordinal,
as VS Code's `BufferCursor(line, column)`), `DocxPieceTreeSearchCache`. A fresh document is one piece
(buffer 1, whole body). Typing at the end of the last added piece hits the `appendToNode` fast path:
O(log n) with no allocation beyond the appended bytes.

API used by the document:
`Length`, `BlockCount`, `BlockStartOffset(block)`, `GetBytes(start, length, Span<byte>)`,
`Replace(start, end, bytes)` (= one `applyEdits` op: delete then insert), `Snapshot()`, `Iterate`.

## Block metadata (index) after edits

Today `ReindexLiveLocked` rescans the whole live body. New: a second tree of the same shape over
**block records** (kind, style, heading, text length, note refs, list info): original pieces point at
index rows (on disk), added pieces at records made by scanning the inserted blocks. Edits to the body
tree are mirrored as block-range edits on it (blocks removed/inserted are already known:
`MarkLastBlocks`). Whole-document facts that depend on preceding blocks (list numbering, note numbers,
SEQ) are recomputed from the nearest index checkpoint forward, only as far as values change. Open
risk: measure on the 50k-paragraph doc; if a run past the window is needed, that is reported, not hidden.

## Undo / journal / save

- Undo: `Splice(Start, Removed, Inserted, ...)` stays (it is VS Code's `TextChange`); `Removed` is read
  from the tree before the edit (`_getInverseEditRanges`), joining stays as `compressConsecutiveTextChanges`.
  `Snapshot/Restore` hold a piece-list snapshot, not a body copy.
- Journal: records unchanged (start, removed length, inserted bytes) - replay goes through the tree.
- Save: iterate pieces in order; original pieces stream from the inflation view sequentially (one
  forward pass, checkpoints only at the first piece), added pieces written from their buffer. After the
  save the document reopens over the new file (as today), tree reset to one piece.

## Measures (before / after)

`FastDocView.Tests --edit-stress` (50k paragraphs) and `--edit-stress-file` (12 MB sample), CI
`docx-package-save` workflow: per key, Enter, paste 1 MB / 10 MB, select-all bold, save, open, process
memory. Before-numbers are taken on master before the switch.

## Status / next step (2026-12-13, handed to cloud)

Done: VS Code bodies read and design checked against them: `applyEdits` (sort, reverse ops read via
`getValueInRange` before the edit, `TextChange(oldPos, oldText, newPos, newText)`); `_doApplyEdits`
(descending, replace = `delete` + `insert`); `EditStack.pushEditOperation` + `compressConsecutiveTextChanges`;
`textModel._applyUndo/_applyRedo` (same apply path); builder: buffer 0 = change buffer, chunks 1..n.
Coordinator decision: no rescan, block metadata lives in the tree (block starts AND ends per buffer +
per-node counts); list/note numbering forward-only from the edit.

Step a) done (rebased on master af642e05; builds net48 + net10):
- `DocxPieceTree.RedBlack.cs` - rbTreeBase.ts ported one to one (`Node` = TreeNode, `Next/Prev/Detach`,
  `Leftest/Righttest`, `CalculateSize`, `CalculateStarts/CalculateEnds` = calculateLF, `ResetSentinel`,
  `LeftRotate/RightRotate`, `RbDelete` + fixup, `FixInsert`, `UpdateTreeMetadata`, `RecomputeTreeMetadata`) plus
  `rbInsertRight/Left` from pieceTreeBase.ts. lf_left = `StartsLeft` + `EndsLeft`; sentinel per tree.
- `DocxAddedBuffer` keeps block start and end counts apart (a chunk of a large insert may hold a start whose
  end is in the next chunk; the old equal-count check threw there).
- Harness `--piece-tree [edits]` (DocxPieceTreeRandomEditTest): random inserts / deletes / snapshot restores
  against a byte-array model, every node's metadata and the red-black invariants checked after each edit.

Step b) done (in-memory documents; sidecar edits still refused until step d):
- `DocxLiveBody` holds a `DocxPieceTree`: original = `DocxOriginalBodyBuffer.OverBytes(file body, own compact
  table over the opened index)`, buffer 0 = change buffer. `Splice` kept (VS Code `TextChange`), `Removed` read
  from the tree before the edit; `Do` = delete + insert (`_doApplyEdits`); `State` = piece snapshot.
- Inserted blocks: starts from `ScanBlocksAlone` on the inserted bytes, each end = next start (as the index).
- Readers after an edit read through `DocxPieceTreeSnapshotStream` (VS Code `PieceTreeSnapshot`, seekable);
  slices (`ReadString`, `BlocksStayLocal`) read through the tree.
- Still flattening the body (`DocxLiveBody.Body`, a whole copy): `ReindexLiveLocked` (whole rescan), save,
  plain-text copy, overwrite-conflict check, history adoption - steps c and e remove them.
- Original block lookups go through the compact table's anchors (`BlocksStartingBefore`): one span scanned.
- `--edit-stress` checks the tree's block starts / ends against the index after splits, joins, paste, undo/redo.

Step c (i) done - the block-record tree:
- `DocxRedBlackTree<TPiece, TMetrics>` (DocxRedBlackTree.cs): rbTreeBase.ts ported once, generic over what a node caches of
  its left subtree (VS Code `size_left` + `lf_left` as one metrics value). `DocxPieceTree` (size, block starts, block ends)
  and `DocxBlockRecordTree` (blocks, text length, headings, saved page breaks) both sit on it.
- `DocxBlockRecordTree`: pieceTreeBase.ts with a block as the unit. Buffer 1 = the opened index's records (text-length
  prefix = VS Code lineStarts; headings, page breaks), buffer 0 = append-only change buffer. `Replace(first, removed, records)`
  = delete (split at both ends, deleteNodes) + insert one piece: O((changed blocks + pieces touched) log n).
  `TextBefore(block)` = getAccumulatedValue; group totals, headings and page breaks are listed only when asked (subtrees
  without any are skipped).
- `DocxRandomAccessIndex.Records`: made from `BlockTextLengths` at the first block-changing edit, then shared by every
  edit's index; `WithBlocksReplaced` and the typing path (`ShiftLiveIndexLocked`) change it in place instead of copying
  the per-block length array, the group totals, the headings and the page breaks. `TextLengthGroupTotals`, `Headings`,
  `PageAnchors` are made from it at the first ask; `EstimatedTextLength` reads it directly (two O(log n) sums per group).
- Still copied per block-changing edit (later parts): the span anchors (list state, part ii), note references
  (numbering, part ii), open fields / sections / bookmarks / index entries (part iii).
- QA: the record tree has a `Version`; an index stamps it (as DocxPieceTreeStream) and an older index refuses to read
  the shared tree. Headings / PageAnchors are read under the document lock. A failed `DocxPieceTree.Replace` puts back
  only the pieces it touched (no whole snapshot; undo at 17k pieces 1.7-2.0 -> 0.05-0.09 ms), under the change lock.
  `DocxBlockRecordTree.Replace` has VS Code's appendToNode branch (records put in right after the last change piece
  extend it). Note: a split replaces its block, so the change piece's end is cut before the insert and repeated Enter
  does not hit that branch (as in VS Code, a delete does not move `_lastChangeBufferPos`).
Step c (ii) done - anchors, note references and numbering in the record tree:
- Records also carry each block's byte length (a block's offset = bytes before it + block 0's offset), its note
  references (kind, id, numbered or custom mark) and the span anchor at its start (predecessor kind / style, list-state
  delta). Per node: bytes, notes, numbered footnotes, numbered endnotes, anchors of the left subtree.
- Positions are never stored, so nothing shifts: anchor offsets come from the byte sums, a note's number is the numbered
  references of its kind before it + 1 (Word / LibreOffice ftnidx.cxx: counted on from the change), `AnchorIndexOf`,
  `AnchorAt`, `NoteReferencesInBlocks`, `NumberedNotesBefore` are O(log n) descents. `Anchors` / `NoteReferences` arrays
  are listed only when asked (save, the host's notes list after a change that moved notes).
- List numbering forward from anchors: each anchor keeps its full list state once computed (`AnchorFacts.ListState`);
  (superseded by QA 7: list items are local, states folded forward lazily) the states stay valid across edits and a span rescans from its anchor's kept state
  (no fold from the document start per edit).
- `WithBlocksReplaced` keeps the old anchor rules (anchors inside the range go, their deltas fold into the next; new
  anchors a span apart with the carried state; the anchor after the range takes the last new block as predecessor) as
  O((anchors in the range) log n) tree operations. The opened index stays array-based (the original buffer reads it);
  the first edit builds the tree from its arrays (O(n) once).
- DocxWindowedDocument: the note numbers by id are rebuilt only when references came, went or moved, and only when
  asked; a block being drawn resolves its own references from the records (O(log n)). Section restarts read
  `NumberedNotesBefore`.
- Measured (50k, a note every 10th): see the commit. Remaining per-edit copies: open fields, sections, bookmarks, index
  entries (part iii).
- Checks: `--piece-tree` also runs DocxBlockRecordTreeRandomEditTest (random replaces vs a plain list: lengths, sums,
  group totals, headings, page breaks, left sums, red-black rules); `--edit-stress` compares totals, headings, page breaks
  and estimates with a fresh scan at every model check.
QA 7 + lists local (2026-12-13):
- A failed `Replace` that appended to the change buffer sets `_lastChangeBufferPos = -1` (no appendToNode over orphaned
  bytes); `DocxAddedBuffer.Append` grows every array before writing. Record tree: VS Code's `AverageBufferSize` test on
  its appendToNode branch.
- List items are local edits. The anchor after the range (and new anchors in it) are marked invalid, their old state kept;
  `DocxCompactBlockTable.ListStateAt` folds them again lazily, span by span, from the first invalid one, and
  `SetRefoldedListState` stops at the first state equal to its old one - VS Code textModelTokens.ts
  `TrackingTokenizationStateStore` (setEndState, acceptChange, invalidateEndStateRange), `TokenizationStateStore.setEndState`,
  `updateTokensUntilLine`. Deltas carry absolute counters (DocxListCounter.DeltaState), so a folded anchor gets a new delta.
- The opened index builds the records' original buffer while indexing (`BuildOriginal`); every edit session starts from a
  one-piece tree over it, O(1). The buffer is shared and never written: a tree keeps its own facts for original anchors
  (copy on write). Note counts come from the totals; the note id ceiling from each buffer's highest id (a max cannot ride
  the left sums).
- `--list-edits`: restarts (startOverride), levels, two lists, numId / level changes, numbering taken off, notes with
  numRestart eachSect; a fresh scan after every edit compares every block's list label, anchors, note counts and every
  note's label. `--edit-stress` runs the same comparison after every timed step.
- Paste 10 MB: the cost was `DocxParagraphEditor.ReplaceRange` (LINQ per character + Replace per line), not the index.

QA 8 + step c (iii) (2026-12-13):
- Invalid list anchors: a per-buffer Fenwick count in the record tree's sums (`Metrics.InvalidAnchors`), first invalid by
  descent, O(log n), nothing shifted (VS Code keeps `_invalidEndStatesLineNumbers` as an array RangePriorityQueueImpl).
  Non-list edits never invalidate; `FoldListNumbering(ms)` = VS Code `_backgroundTokenizeForAtLeast1ms`, called by the host
  when idle (NOT wired in the host yet); drawn blocks fold on demand (`forceTokenization`). VS Code's heuristic tokens for a
  viewport past the first invalid line (`tokenizeHeuristically` / `guessStartState`) are not mirrored: a wrong label would
  stay on screen without a redraw event. One list over 50k: read the end right after an item at the top 55 ms (33 spans);
  background steps 1.4-1.8 ms each.
- Record tree Replace all or nothing (touched pieces put back); own facts of removed original records dropped; note id
  ceiling includes the undo / redo history.
- Range items in the records (VS Code decorations / intervalTree.ts: items move with edits, positions never stored): bookmarks,
  XE / TA entries, section ends (layout + note rules) and the fields open at a block's start, per record; listed only when
  asked. Edits holding bookmarks, index entries and one-paragraph fields are local; an edit inside fields open over the range
  (same stack at every block and after, no field markup or heading in old or new blocks) is local and the new blocks start
  inside them (nodeAcceptEdit: an edit inside a range moves only its end). Still a rescan: section breaks, tables, a field
  over a block boundary or a counted field (SEQ / AUTONUM / LISTNUM) put in or taken out.

QA 9 (2026-12-13):
- Range items listed per kind and only from the pieces holding any (`Metrics.OpenFields` added; `OpenFields()`, `Sections()`,
  `Bookmarks()`, `IndexEntries()` walk those subtrees). `BlockOfBookmark` walks the bookmark pieces in body order and stops at
  the first match (a name is no sum, so no descent by name). Note numbering / page setup are made again only when the section
  count or the block count changed (section first blocks move with Enter / join).
- Typing in (or splicing) a section-ending paragraph whose w:sectPr bytes stay the same is local; its SectionRecord is carried.
- List folding (VS Code textModelTokens.ts + tokenizerSyntaxTokenBackend.ts, read 2026-12-13): drawing a span past the first
  state still to fold uses a guessed state - the state before the edit (`tokenizeHeuristically` / `guessStartState`;
  `refreshRange` draws with them). `FoldListNumbering(ms, changedBlocks)` folds in idle steps
  (`_backgroundTokenizeForAtLeast1ms`) and reports the block ranges whose labels changed (`setTokens` ->
  `onDidChangeTokens` ranges). The guess is the old state, the same state the fold stops at, so a confirmed guess is never
  reported and a wrong one always is (VS Code must re-request heuristic ranges, `refreshRange`; we need not).
  (Corrected in QA 10: steps measured 7.5-25 ms in CI, 2-9 ms locally - a step then folded a whole span.)
- Note id ceiling: a running maximum on the live body (note changes pushed + every index used), O(1).

QA 10 (2026-12-13):
- Every fold reports: the ranges a fold changes go to a pending list on the table, whoever forced the fold (a draw, a read
  of a block's XML or text, the fresh-scan compare); `FoldListNumbering(ms, ranges)` hands out all of it (VS Code
  `forceTokenization` -> `updateTokensUntilLine` -> `setTokens` fires `onDidChangeTokens` as the background tokenizer does).
  With `ranges` null they stay pending. A new table after an edit takes them on: ranges after the edit shifted, ranges in
  the edit's own blocks dropped (the host draws those again).
- Steps below one span: the time is checked after every unit scanned (64 KB in QA 10, 16 KB since QA 11) (VS Code checks `sw.elapsed() > 1` per line in
  `_backgroundTokenizeForAtLeast1ms`) and a half-scanned span is kept and resumed by the next step. Local (one list over
  50k, 33 spans): 1 ms steps 1.0-2.8 ms (rare 5-9 ms: span start / GC), 132 steps, 268 ms in all; 0 ms steps longest
  0.85 ms, median 0.32 ms. Not measured in CI yet at the time of writing (see the run in the report).
- Viewport rule (VS Code `tokenizeHeuristically`): when the first state still to fold is at or after the viewport's first
  anchor, `RenderBlocks` folds synchronously up to the viewport's last anchor (`updateTokensUntilLine(endLineNumber)`); only a
  viewport wholly past it draws from guessed states. The guess is the old state, not VS Code's `guessStartState`: that one
  walks back over less-indented lines (`findLikelyRelevantLines`) - code indentation, which says nothing about docx list
  numbering (difference 3b: a Word document, not code). The old state is also exactly where the fold stops, so a confirmed
  guess needs no redraw.
- Sections: a carried w:sectPr whose last block moved (same counts) makes the note numbering / page setup again; the
  carried record is clamped onto the new blocks (Over kept), as a fresh one.
- `BlockOfBookmark`: a name -> count map kept by Replace (VS Code textModel.ts `_decorations`, id -> node): an absent name is
  O(1). A held one still walks the bookmark pieces to the first match, O(bookmarks before it + log n): VS Code reaches a
  node's offset by parent links, but here a bookmark is a buffer record and the piece holding it is not reachable from it
  without a per-buffer piece index (not built).

QA 11 (2026-12-13):
- Fold step loop as `_backgroundTokenizeForAtLeast1ms`: the time checked at the top of each unit (the first unit always
  done); a unit is 16 KB scanned (a quarter chunk) or one state stored. Forced folds are reported as VS Code
  tokenizerSyntaxTokenBackend.ts does: `forceTokenization` -> `_tokenizer.updateTokensUntilLine(builder, lineNumber)` ->
  `setTokens(builder.finalize())`, and `setTokens` fires `_onDidChangeTokens` with the changed ranges whoever called it.
- Fold-step outliers, timed per part in the --list-fold log (open span / scan / store states / first invalid / GC pause):
  every slow step was in the scan. With 64 KB units a unit cost ~2 ms (so a 1 ms step was 2 ms); the 85-265 ms outliers
  seen once were garbage-collection pauses inside `DocxBodyBlockScanner.Feed` (GC.GetTotalPauseDuration; the scan allocates
  ~370 KB per 64 KB, list labels and per-block lists, in a 420 MB test process), not fold work. After: 1 ms steps 1.0-1.6 ms,
  longest 2.66 ms; 0 ms steps median 0.08 ms, longest 2.9 ms (local, 50k items, 33 spans).
- Pending ranges: moved by a known edit (typing and splices pass it), dropped on a whole rescan. A carried w:sectPr move
  is passed to UseLiveIndexLocked only once the index is made.

QA 12 (2026-12-13):
- Scan allocation per 64 KB scanned (one numbered list, net10, GC.GetAllocatedBytesForCurrentThread around Feed and the
  label resolver): before 405 KB (resolver 258 KB); after 65 KB (resolver 43 KB). Changes: the label context built in one
  reused builder (no array / list / set / Join per paragraph; same string, checked against the old join over --list-edits,
  --fields and --real); labels formatted in a reused per-thread builder; the label lookup of a finished span reused by the
  next span (in a numbered list every label differs, so the lookup was regrown per span) and the per-block lists sized to
  the span's known block count; field instruction streams pooled. The frequent captured attributes (pStyle, numId, ilvl)
  were already read as bytes; the rare ones still go through a string.
- FirstInvalidListAnchor per unit is O(log n) (descent by the invalid counts); measured 1-1.4 ms over 200 steps in all,
  so it is not cached mid-span.

Step d (2026-12-14): sidecar documents take paragraph edits, no 8 MB edit limit:
- The records' original buffer of a sidecar index (no per-block arrays) reads its prefixes per group of 64 blocks
  (`DocxRecordPrefix.OverSpans`: the index's group totals, then one span scanned for a group's blocks, 32 groups kept) -
  VS Code keeps each original chunk's `lineStarts`; here the chunk is a span, read when an edit reaches it. O(groups) sums
  at the start, never a pass over the blocks. Sparse items (headings, notes, anchors, bookmarks, sections...) from the
  index's lists (metadata it holds).
- The edited body reads the file's body through a view of its own (`DocxOriginalBodyBuffer.OverView`); the document takes
  the package stream from its first reader. Run edits stay block overlays (the sidecar index is rebased at save) until the
  first paragraph edit, which takes them into the edited body (one undo step per block).
- Save streams the pieces (`DocxPieceTreeStream`, VS Code createSnapshot + read): the body is never flattened, in-memory
  documents too. A sidecar save lets the file go once its body is read (Windows replace).
- File changed or gone outside while a big document is edited: overwrite, rescue copy and history take-over refused with
  typed errors (its unedited text is the file's), as big documents were before.
- `--sidecar-edits 90000 400 5`: 13 MB body (over the 8 MB limit, sidecar by policy), 3 run edits then 400 random typing /
  Enter / join / undo / redo against a model, 0 whole rescans, the paragraphs around each edit and all of them every 50
  edits checked; save 80 ms, reopen 173 ms, every paragraph and the block count as the model's (local).
- Not yet: the sidecar index is not written after a paragraph-edit save (the reopen indexes the saved file again).

Step e (2026-12-14): streaming save (step d) and journal replay through the tree:
- Paragraph / run edits in the journal replay through the same local paths as live edits. A body-change record (an
  undo / redo of a history taken over across a save) maps its byte range to its blocks through the block table and is
  spliced as an edit's blocks are (`TryIndexSpliceLocked`), a whole scan only where an edit would scan too.
- Tests: the undo-past-save journal replays with 0 whole rescans and round-trips through save + reopen; the sidecar test
  closes 400 unsaved edits, reopens, replays (0 whole rescans, 694 ms on 13 MB), compares every paragraph to the model,
  saves, reopens and compares again.

Parent repo, for the merge step (not done; parent master untouched):
1. Core service (KitveiHakodeshService, FastDocView RPC): after every edit, while `HasListNumberingToFold` is true and the host is idle
   (no request for ~50 ms), call `DocxWindowedDocument.FoldListNumbering(1, ranges)` in a loop while it returns true and the
   host stays idle (VS Code: runWhenGlobalIdle, steps of >= 1 ms, yield between); collect `ranges`. Also call
   `FoldListNumbering(0, ranges)` (one chunk of folding at most, then the hand-out) after every read, draw and save request, so folds
   those forced are pushed too. Ranges not yet pushed when an edit comes: drop the ones in the edited blocks and shift the
   ones after by the edit's block delta (the core does the same for its own pending list).
   Push them to the page as a "list labels changed" event: `{ blocks: [[first, count], ...] }`. `HasListNumberingToFold` tells
   whether to keep the idle loop alive.
2. vue-frontend (FastDocView editor view): on that event, redraw the blocks of the ranges that are in the rendered window only
   (VS Code's view model invalidates visible lines on onDidChangeTokens). After an edit whose result says list items changed,
   redraw the visible blocks to the end of the edit's span as well (that span holds the edit, not reported).
3. No other API change: `RenderBlocks` draws with guesses by itself.

Next: (3) readers + `IDocxBlockTable` metadata through the tree, drop
`ReindexLiveLocked` and the sidecar refusal; (4) save writer streaming pieces; journal replay through the
tree; (5) before/after stress numbers, rebase on the footnote commits (coordinator signals), QA, merge.

## Steps

1. `DocxPieceTree` + RB tree port, unit-checked against a plain `byte[]` model (random edits).
2. `DocxOriginalBodyBuffer` (both modes).
3. `DocxLiveBody` over the tree; readers (`ReadBlockBytes`, `OverBody`) read through it.
4. Block-record tree; drop whole-body reindex; drop sidecar refusals and the 8 MB edit limit.
5. Save writer streaming pieces; journal replay through the tree.
6. Rebase on footnote commits; stress numbers; QA; merge.
