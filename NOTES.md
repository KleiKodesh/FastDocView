# FastDocView — design notes

Goal: open huge Word files (.docx and old binary .doc) and render any window of paragraphs to
HTML in milliseconds, without ever holding a decompressed copy of the document, so the app's
windowed (virtual-scroll) view can show them instantly. No page layout: paragraphs flow, page
breaks are a thin rule.

## Why random access is hard for .docx

`word/document.xml` is one deflate-compressed zip entry. Deflate has no seek: every byte may
back-reference the previous 32 KB of *output*, so reaching paragraph 50 000 normally means
inflating everything before it. Word itself keeps no layout cache in the file
(`w:lastRenderedPageBreak` is write-only metadata; see conversation 2026-10-28).

## The zran technique (Deflate/)

Mark Adler's `zlib/examples/zran.c` (v1.7, 2025 — supports raw deflate):

1. One sequential pass inflates the stream. At deflate **block boundaries** (the only clean
   resume points) roughly every 1 MB of output we save a **checkpoint**: compressed byte
   position + leftover bits of the previous byte (blocks are not byte aligned), uncompressed
   offset, and the last 32 KB of output (the window later back-references copy from).
2. To read at uncompressed offset X: take the last checkpoint ≤ X, seed the inflater with its
   window, re-seat the bit reader, inflate forward ≤ 1 MB, return the bytes.

Cost: ~32 KB per checkpoint → ~3 % of the uncompressed XML. A 1 GB document.xml → ~32 MB index.
Seeks are a few ms (the inflater runs ~40–60 MB/s managed).

`DeflateCheckpointInflater` is a from-scratch managed RFC 1951 inflater (no zlib, no
SharpZipLib) because .NET's `DeflateStream` cannot be primed with a window or started at a bit
offset. It pauses between symbols, so a read can stop at any output byte, and it fires
`BlockBoundaryReached` where a checkpoint is valid. `DeflateHuffmanDecoder` uses a 10-bit fast
table plus puff.c's canonical walk for longer codes.

Prior art looked at: `GzipSeekable` (NuGet 0.1.0, managed, gzip-only wrapper), `indexed_gzip`
(Python), `jzran` (Java), `zindex`. None handles a raw-deflate zip entry directly, and the glue
(zip offsets + paragraph map) is the real work, so the inflater was written here.

**Not zlib:** .NET's zlib (DeflateStream) has no checkpoint/resume API, and the one managed
zlib port that has it (ZLibDotNet 0.1.1) mis-decodes our real files and is not faster — see
LEARNINGS 2026-10-28. The inflater stays ours; its speed work follows zlib's inflate_fast design.

## The .docx index (Docx/)

`DocxRandomAccessIndexBuilder` does the one pass. While inflating it feeds every chunk to
`DocxBodyBlockScanner`, a byte-level XML state machine (no DOM) that finds every child of
`<w:body>` (**block** = paragraph / table / content control / other) with its offset, kind,
`w:pStyle`, list label (counted here, `DocxListCounter`) and text length, plus headings, note
references, sections, bookmarks and the fields open at each block. The root element's opening
tag (its namespace declarations wrap each block so it can be parsed in isolation,
`DocxBlockXmlReader`) is kept too.

### Compact sidecar (format v13, 2026-11-02; block starts since v33)

The sidecar holds no per-block table **but the block starts** (v33, `DocxChunkedBlockStarts`: in memory 2 bytes
a block relative to its 64 KB chunk, as VS Code's `StringBuffer.lineStarts`; in the file delta varints), so an
edit finds a block without scanning its span. A change of texts only (Replace All) is laid over the records as
length deltas (`DocxTextOnlyChanges`, `DocxRecordPrefix.Changed`); undo and redo apply the same numbers. The sizes
in the table below are from before v33. What else it stores:

- **Checkpoints** (`DeflateCheckpointTable`, SeekableDeflate): one per ~2 MB of inflated XML,
  snapped by `DeflateCheckpointSelector` to the deflate block boundary of the region's first half
  that needs the fewest window bytes (every boundary there is captured as a candidate, sealed 32 KB
  later with the count of window bytes the following output copied; a history-free boundary — 0
  bytes — is taken at once). Positions as varint deltas; all sparse windows (unreferenced bytes
  zero, history-free windows dropped) in one `DeflateWindowStore`: groups of 8 windows, each group
  one Brotli stream (net10; Deflate on net48, which has no Brotli in the BCL — the codec byte is
  stored, a Brotli store is unreadable on net48 and the index is rebuilt there with Deflate, which
  both read). Sample: 37 checkpoints, 17 history-free, 24 KB.
- **Anchors** (`DocxIndexAnchor`): one at the first block start past every 256 KB of output
  (`AnchorSpanBytes`, independent of the checkpoints — a rescan seeks to the nearest checkpoint
  anyway): the block's index + offset, the block before it (offset, kind, style — a window starting
  at an anchor's block reads its neighbour without scanning backwards) and the **list-numbering
  state** (`DocxListCounter.ExportState`: every list's counters + applied start overrides) as a
  delta from the previous anchor; in memory a full state is kept for every 8th anchor. Sample:
  348 anchors, 14 KB.
- Text-length **totals per 64 blocks** (scroll weights: group average until the span is scanned,
  exact afterwards), headings / note references / bookmarks with their blocks as **Elias-Fano**
  (`EliasFanoSequence`, ~2 + log2(n/count) bits per block index), sections (width table + byte
  ids), open-field stacks and string tables deflated.

Block i → position / kind / style / label / text length: `DocxCompactBlockTable` finds the span,
seeds a fresh `DocxBodyBlockScanner` at the anchor (`SeedAtBodyLevel`, list counter restored from
the anchor's state) and scans forward only as far as asked, keeping the span scanner for later
requests (4 spans cached, LRU). The same scanner and counter as the index pass ⇒ the same values
by construction (CompactIndexTest compares random + span-edge blocks against a full reference
scan; the golden dump of every block's HTML before/after the change was byte-identical for the
123 007-block sample). The bytes inflated while locating a window stay in a bounded ring
(256 KB, grows to 4 MB for a search batch), so the window renders from them without a second
inflate; sequential windows stay one inflate pass.

Measured, dor-hamelaktim-shabbat.docx (91.6 MB document.xml, 123 007 blocks), Release net10:

| | per-block layout (v12) | compact (v13), 2026-11-02 | compact after the speed work, 2026-11-03 |
|---|---|---|---|
| sidecar | 1 173 069 B | 59 326 B (24 KB windows, 14 KB anchors, 5 KB bookmarks, 4.4 KB weights, 3.5 KB headings, 3 KB sections, 3 KB rest) | 59 326 B (unchanged) |
| reopen from sidecar | 138 ms | 146 ms | ~145 ms |
| first window after reopen | 82 ms | 194 ms (numbering.xml parsed whole on the first window) | 60–70 ms (only the lists the window uses are parsed) |
| random single block, 200 probes | median 3.3 ms, p90 5.7 | median 7.9 ms, p90 14.7 | median 5.4 ms, p90 9.2 (same-moment base: 6.8 / 10.6) |
| sequential window of 40 | — | ~+2 ms over the render itself | ~+1 ms |
| full sequential render, 123k blocks | 13.0 s | 18.4 s | ~16.4 s (within this box's noise of the 2026-11-02 base) |
| search, 2 queries over all blocks | 2.6 / 2.7 s | 3.4 / 2.7 s | 2.4 / 2.8 s |

What the 2026-11-03 work found and fixed (golden dump of every block byte-identical throughout; the
machine was shared with another agent's builds, so the table's wall times are ± 20 %):

- **The retained-bytes ring restarted on every read that did not continue it**, so after the first
  miss every window and every search batch seeked back to a checkpoint and inflated its bytes a
  second time: 608 of 615 windows of a full render, 25 of 25 search batches (instrumented). Now
  `ReadBlockBytes` collects the bytes while the span scan locates the window's last block, whatever
  the length (a 5000-block search batch included) — one inflate pass — and the ring only holds the
  scan's own chunks. What stands before a span in its lists: "List numbers from what each span does
  to its lists" (2026-12-25).
- **numbering.xml parsed whole on the first window** (1.15 MB, 464 lists; ~75 ms quiet, 150+ loaded):
  `DocxNumberingPartSlices` cuts the part into its top-level elements by bytes, and a num /
  abstractNum is parsed the first time a list asks for it.
- **The "95 MB/s inflater" was the tiered JIT's tier-0 code**: with tiering off the old loop ran
  at ~350–450 MB/s, the same as the rewritten one (SeekableDeflate: inflate_fast / libdeflate
  design, one linear output buffer, word copies). The rewrite is kept because it runs at that
  speed from its first call (`AggressiveOptimization`), where the old loop spent a process's
  first tens of MB — a reopen's first windows — four times slower. .NET's zlib does ~770 MB/s;
  the remaining lever is to feed the span after a checkpoint to it as a synthetic stream (a
  stored block holding the window + the compressed bytes re-packed by the leftover-bit shift).
- Scanner label path: the nine level definitions of a list resolved once per list (was nine
  dictionary walks per list paragraph), the labeller's CSS / pPr caches keyed by reference (a
  record's value hash hashed its strings per paragraph), style / numId / ilvl read from the
  attribute bytes (no string per tag). Scan of 24 MB with labels: 244 → ~200 ms; the scan is
  ~1 s of a full render, so this is small.

A random block now costs: inflate from the checkpoint (~1.2 MB at ~400 MB/s ≈ 3 ms) + rescan
from the anchor (≤ 256 KB at ~120 MB/s ≈ 1 ms) + render. Only a faster inflater (native zlib via
the synthetic stream, or a yet faster managed loop) moves the median much further.

The `.doc`, `.odt`, `.rtf` and markup (.txt / MHTML) indexes follow the same principle (anchors +
rescanning, no per-block table) since 2026-11-03; see each format's section.

The index is saved to `%LOCALAPPDATA%\KitveiHakodesh\FastDocView\<name>.<hash>.wordindex`
keyed by path, validated by file length + last write time. Cold build runs at about 40 MB/s of
XML with a few MB of RAM.

## When indexing is worth it (WordIndexPolicy)

The checkpoint index only pays off for big bodies. `WordIndexPolicy` decides per file from the
uncompressed body size (read from the zip central directory / the FIB, no index pass):

- **InMemory** (default below 8 MB of body): one pass that scans *and* keeps the inflated body
  for the session; nothing is written. ~40 MB/s, so ≤ 200 ms. A 4 MB Hebrew docx opens in
  ~250 ms this way.
- **Sidecar** (≥ 8 MB, or forced, or already cached): checkpoints + sidecar file; re-open in
  tens of ms whatever the size.

The host overrides the threshold / forces a mode (`ForcedMode`) and gets the decision with its
reason (`WordIndexDecision`). `WordWindowedDocumentOpener.DecideFolder` lists every Word file
under a folder with its decision for a picker; `BuildSidecarIndexes` builds the chosen ones with
per-file progress. The demo viewer shows this under File → Open folder.

### Sidecar cache folder: LRU (2026-11-03)

`WordDocumentIndexCache` keeps `%LOCALAPPDATA%\KitveiHakodesh\FastDocView` (or the policy's `CacheDirectory`) bounded;
it used to grow without end.
- **Record**: next to `X.wordindex` a tiny `X.wordindex.source` (document full path, length, last-write ticks at save
  time). The document comes from `IndexPathFor` (it remembers the last 64 index paths it computed), so no caller changed.
- **Last use** = the sidecar's last-write time: set on every save and on every open whose `TryLoad` validates it (one
  file-time write; the sidecar's content does not depend on it). NTFS last-access is often off, so not used.
- **Atomic writes**: every format's `Save` now goes through `WordDocumentIndexCache.Save`: a temp file unique to the
  writer (`X.wordindex.<pid>-<random>.tmp`, `FileShare.None`), then one rename over the old file (net10
  `File.Move(overwrite)`, net48 `File.Replace`). Before, all writers shared `X.wordindex.tmp` and did delete + move
  (two instances could clobber each other's temp; a reader could see no file). A failed save (disk full, old file held)
  leaves no temp file and is a cache miss, not an error (.docx / .doc callers no longer see the exception).
- **Trim** (`Trim(directory, limits)`, also callable by the host): temp files and records with no sidecar older than an
  hour; sidecars whose document is gone (only when its folder still exists: an unplugged drive or share keeps its
  sidecars) or whose length / time differ from the record; then least recently used first until both caps hold.
  Record-less (older) sidecars take part in the LRU only.
- **Caps** (`WordDocumentIndexCache.Limits`, a `WordIndexCacheLimits`; the host or Core sets it, so a
  user setting can replace them later): default 16 MB and 500 sidecars (decided 2026-11-03; was 256 MB / 4,000, too
  generous). Measured sidecars: compact formats 3-60 KB (the .docx sample 59 KB, the 40 MB .doc sample 16-17 KB), so
  16 MB holds ~270 of the largest compact ones and the byte cap can bind before the count cap; losing an old sidecar
  only costs one slower first open.
- **When**: never on the caller's thread. Once per process per folder on the first use of the cache (a validated
  open or a save), and again after a save at least 10 minutes after the last trim; on a background thread at lowest
  priority. `TrimsAutomatically = false` turns it off (the browser build has no threads: it catches that and skips).
- **Concurrency** (the service, a second app instance): a delete of a file another process holds open (readers
  `File.ReadAllBytes`, writers' temp files) fails on the sharing violation and is skipped (`SkippedInUseCount`); a
  sidecar whose last-write time moved since the listing (used again) is kept; files that vanish mid-trim are ignored.
  A reader that loses the race to a delete sees a missing file = a cache miss, rebuilt.
- **Pending delete** (2026-11-03): a delete of a file another handle holds with delete sharing (MarkUsed's
  SetLastWriteTimeUtc, a virus scanner, the indexer; every delete on a file system without POSIX delete) leaves the name
  until that handle closes, and any open, delete or rename onto it is access denied - an `UnauthorizedAccessException`,
  not an `IOException`. Every format's `TryLoad` but RTF's let it out of `File.ReadAllBytes`; all now read through
  `WordDocumentIndexCache.TryReadSidecar` (null = a cache miss). A save whose rename onto the old sidecar fails (held,
  pending delete) retries once after 1 ms, then is a cache miss. Test: `PendingDelete` in `--index-cache` makes the state
  deterministically (a delete-sharing handle + a delete-on-close open) and checks every read, save, mark, trim and open.
- Tests: `--index-cache` (also in the default run): eviction order, count cap, size cap, stale (changed, deleted,
  folder missing, no record), orphan temps / records, a sidecar held open, 3 s of saves + reads racing ~5,600 trims
  (0 exceptions, 0 torn reads), the real open path (record written, reopen marks use, change -> stale).

## Multiplatform / WASM

The core takes `Stream`s (`DocxWindowedDocument.OpenFromStream`, `DocBinaryWindowedDocument.
OpenFromStream`, `DocxRandomAccessIndex.Write/Read`) and has no reflection or drawing, and one
P/Invoke (dwrite.dll, `WindowsFontFamilies.cs`; returns before the call when not on Windows; not built for `browser-wasm` yet), so it should compile for `browser-wasm`; file-system conveniences (`Open(path)`, sidecar
cache folder) live only in the opener/documents' path overloads. A browser project is **not in
the repo yet**: the `wasm-tools` workload is not installed on this machine (installing writes to
Program Files → elevation). Next step once installed: a `net10.0-browser` project exposing
`open(bytes)` / `renderBlocks(first, count)` through `[JSExport]`, with the index kept in memory
or handed back to JS for IndexedDB.

## Rendering (Html/, DocxHtml/)

`DocxStyleCascade` loads `styles.xml` whole (it is small) and resolves docDefaults → basedOn
chain → direct pPr/rPr into the format-neutral `WordParagraphFormatting` / `WordRunFormatting`.
Runs emit only the CSS that differs from the paragraph's base run, so most runs have no inline
style. Headings become `<h1>`–`<h6>` from `w:outlineLvl` or built-in "heading N" names.

**List numbering is counted at index time.** A list paragraph only says "list 7, level 0"; its
number is the count of earlier items, which a windowed renderer never sees. So the scanner runs
`DocxListCounter` (one counter vector per abstractNum, deeper levels reset, `w:start` and
per-num `startOverride` honoured; style-inherited numPr via `DocxStyleCascade.NumberingOf`) and
stores the finished label per block (`"3."`, `"2.a"`, `"ט״ו."`). Formats: decimal, letters,
roman, hebrew1 (gematria with geresh/gershayim), hebrew2, bullets, `%1.%2` patterns. Not done:
`w:lvlRestart`, legal numbering. `.doc` lists: see "Binary .doc" below (same counter idea, LSTF/LFO tables).

Deliberately not done yet:

- **Images** — drawn since 2026-11-03 (see "Pictures, tables, list gaps" below); .doc pictures and floating RTF \shp are still `[image]`.
- **Fields** — done 2026-11-04: see "Word fields (all formats)" below.
- **Word 6/95, encrypted, MHTML-as-.doc** — rejected with a clear message (RTF, also when saved as .doc, opens as RTF).

## Coverage plan — "full flow-preview coverage" (estimate 2–3 weeks, not months)

Parsing is the cheap part; each item below is mostly the semantics → CSS table plus a test file.
Ordered by value for text-heavy Hebrew documents:

1. Footnotes/endnotes (deferred by user) — bodies from footnotes.xml, shown like commentary.
2. ~~Themes — `theme1.xml` fonts and colors~~ — done (.docx).
3. Tables, properly — `tblGrid`/`tcW` widths, borders (`tblBorders`/`tcBorders`), row heights, `tblInd`, nested tables, `.doc` rows reassembled from cell marks into `<table>`.
4. Images — `drawing`/`pict` → rels → blob endpoint (inline only; floating as inline).
5. Text boxes / shapes — `mc:AlternateContent` → `w:txbxContent`. A wps text box (DrawingML wp:anchor / wp:inline with
   wps:txbx) is a real box where it is anchored, placed by the same WordPictureHtml.AppendPlacement as pictures (wrap,
   side, dist gaps, offset): wp:extent width, height fixed or a minimum with a:spAutoFit (LibreOffice
   oox/source/drawingml/textbodypropertiescontext.cxx:255-259), bodyPr insets (:75-80; unset = ECMA-376 Part 1 21.1.2.1.1
   defaults 0.1in / 0.05in), vert (:132), a:xfrm rot, srgbClr solid fill / noFill, a:ln width / colour / prstDash. Theme
   colours: see "Drawn shapes" below. Linked boxes: the first box holds the chain's whole txbxContent, so it shows all the
   text (no split). rtf / .doc boxes: still the old inline frame; .docx shapes, groups and VML shapes: drawn as SVG ("Drawn shapes" below) (.odt / .fodt boxes and shapes: see
   "OpenDocument text boxes and shapes" below).
   Wrap on both sides of an object is not possible in CSS: CSS Shapes 1 section 2 ("does not allow content to wrap
   on both sides of a float"); see "Two-sided and contour wrap (all formats)" below.
6. Paragraph borders/shading, tab stops (`w:tabs` positions), character spacing/scale, caps/small caps, underline styles, `w:lvlRestart`, legal numbering.
7. ~~Fields~~ — done for .docx / .doc / .rtf (see "Word fields (all formats)").
8. Tracked changes toggle (show/hide `w:ins`/`w:del`), comments ignored.
9. Math (`m:oMath`) → MathML (ECMA-376 §22.1 maps almost 1:1).
10. `.doc`: ~~fonts (Sttbfffn), lists (PlcfLst/LFO → the same label counter), footnotes (PlcffndRef/Txt), tables~~ done; the remaining common sprms.

Out of scope on purpose: page layout, headers/footers, columns, exact Word metrics.

## Footnotes and endnotes (Word draft-view model)

Word's continuous/draft view keeps notes out of the text and shows them in a notes pane. Same
here: a reference renders as `<sup class="note-reference" data-note-kind data-note-number>`, and
every block is delivered with the bodies of the notes it references (`WordDocumentBlockHtml.Notes`),
so the host lists the notes of the visible blocks without a second round trip.

- **Numbering is counted at index time** (same reason as list numbers): .docx — the scanner counts
  `w:footnoteReference` / `w:endnoteReference` per kind in body order (`customMarkFollows` → no
  number, the following run is the mark). .doc — PlcffndRef/PlcfendRef order, FRD.nAuto ≠ 0 → numbered.
- **Printed numbers follow each section** (`WordDocumentNoteNumbering`, 2026-11-12): number format, start and
  restart per section and kind - .docx `w:sectPr` footnotePr / endnotePr (numFmt, numStart, numRestart; kept per
  section in the index, v22), .doc sprmSNfcFtnRef / sprmSNFtn / sprmSRncFtn and the endnote twins (read at open
  from the Sepx), RTF `\sftnn*` `\sftnstart` `\sftnrst*` (and `\saftn*`; the document-level words are the defaults,
  `\sectd` resets to them). Measured in Word 16 (test-data/word-notes, Word's PDF): continuous = start + every
  earlier note of that kind in the document (a later section's start is an offset, not a reset: start 10 after four
  notes prints 14); each section = start + the earlier notes in that section; no section properties = decimal /
  lower roman from 1 - Word ignores settings.xml footnotePr / endnotePr for numbering. LibreOffice keeps one
  document-wide setting instead (dmapper DomainMapper.cxx:3170-3215, ww8par.cxx:5060-5085 from the Dop only,
  rtfdispatchflag.cxx:367-450 document words only), so Word is the reference. **Each page** cannot be done in a
  windowed flow view (no pages); LibreOffice numbers per page in its layout. We count it like each section (a
  section starts a page): right on a section's first page, continuing on later pages where Word restarts.
  .odt: the citation text LibreOffice wrote is shown (its layout already applied the rule); without one,
  `text:start-numbering-at="chapter"` restarts footnotes at each outline-level-1 heading.
  .docx first open: a section's properties come at its END, after its notes. A block whose notes lie past the last
  section the index has read is drawn with the defaults and marked provisional (`WordDocumentBlockHtml.IsProvisional`),
  so the host fetches it again once the index is final - the same refresh as fields that need the whole index.
  An up-front pass over the body was tried and dropped: it put a second inflate of the 87 MB sample body on the
  open path (first open ~240 ms -> 0.85-1.1 s). Reopens read the rules from the index (v22).
- **Bodies are streamed like blocks.** .docx: the index pass also scans footnotes.xml / endnotes.xml
  (`DocxNotesPartScanner`: note id → byte range, separators dropped) with deflate checkpoints
  (`DocxNotesPartIndex`, persisted in the sidecar, format v4); a note is read on demand from its
  range (`DocxNoteXmlReader`) and its rendered HTML kept in a cache bounded to ~2 M characters.
  The policy weighs body + notes, so a small body with huge notes still gets a sidecar.
  Proven by `--notes-streaming 20000`: 113 MB footnotes part → open +5 MB heap, reopen 53 ms,
  141 notes read across random windows, heap +2 MB. .doc: the CP ranges from
  PlcffndTxt / PlcfendTxt in the footnote / endnote stories (story starts from ccpText, ccpFtn,
  ccpHdd, ccpAtn), rendered paragraph by paragraph; the leading 0x02 shows the label.
- **Notes in text boxes** (2026-11-12): a note in an ODF draw:text-box (nested frames too) or shape text, and a .docx
  reference in w:txbxContent, is indexed and rendered like any other, numbered in document order (`TextBoxNotesTest`).
  LibreOffice drops them (sw thints.cxx, RES_TXTATR_FTN outside body / split fly) and refuses a note in shape text; Word
  cannot insert them (N3 in docs/SUPPORTED-FEATURES.md). Fontwork shapes draw plain text, so the renderer steps past
  their notes' references to keep the block's later marks in step with the index; the same for dimension labels and
  for shapes the shape builder leaves out (no geometry, a draw:frame inside a draw:g), in document order.
- `NoteReferences` (kind, number, block) for "next footnote" navigation; `NoteCounts`.
- Demo: notes pane under the text (All footnotes / All endnotes), click highlights, hover tooltip.
  Verified live: 239 / 234 footnotes in the samples; synthetic file checks endnotes (i, ii, iii).

### Editing paragraph properties: Home > Paragraph (2026-12-15)

- `DocxParagraphSetFormat(endBlock, DocxParagraphFormat)` (journal paragraph type 19): w:jc, w:bidi, w:ind, w:spacing, w:shd,
  w:pBdr and w:numPr spliced into each paragraph's w:pPr, every other byte kept; new children placed by CT_PPrBase's sequence
  (checked on datypic's CT_PPrBase schema page: pStyle ... numPr, suppressLineNumbers, pBdr, shd, tabs, ... bidi, adjustRightInd,
  snapToGrid, spacing, ind, contextualSpacing, mirrorIndents, suppressOverlap, jc, textDirection, ...; then CT_PPr's rPr, sectPr,
  pPrChange). pBdr children in CT_PBdr order top, left, bottom, right, between, bar (from memory). One splice, one undo step;
  paragraphs with the same head (start tag + w:pPr) formatted once.
- w:jc is logical as the renderer reads it (left = start, right = end; DocxStyleCascade.ApplyParagraphProperties):
  Word's visual Align Left / Right buttons are "visualLeft" / "visualRight", made logical here by the first paragraph's direction. Word's own writing of jc in bidi paragraphs: not checked.
- A button that takes away what is there (`Toggle`: bullet, number, list, borders, spaceBefore, spaceAfter) is decided inside the edit: one call, no
  look asked first. Lists by LibreOffice's rule (txtnum.cxx SwTextShell::ExecEnterNum, FN_NUM_BULLET_ON / FN_NUM_NUMBERING_ON; ednumber.cxx
  SwEditShell::SelectionHasBullet / SelectionHasNumber): the list goes when every paragraph with text in the range is such an item, else all get it
  (before 2026-12-28 the first paragraph alone decided). Read up to the first paragraph that is none: at most the range the edit writes anyway. A level of
  w:numFmt none is neither a bullet nor a number (IsItemize / IsEnumeration), and w:numId 0 no item. LibreOffice's outline-numbered paragraph that is not counted (IsCountedInList)
  has no mark of its own in a .docx: not modelled. Borders and spacing have no toggle in LibreOffice: a picked border is set (svx tbcontrl.cxx DispatchBorderItem -> SwWrtShell::SetAttrItem),
  spacing goes up and down by 57 twips and is greyed over paragraphs that differ (viewtab.cxx SID_PARASPACE_INCREASE). So they are Word's, asked of Word 16.0.17932
  (scripts/word-mixed-toggles-probe.ps1, 2026-12-28; the ribbon's commands by ExecuteMso, not a click):
  - top, bottom, left, outside: taken away only when every paragraph of the range has them, one without text and one in a cell too; else all get them. (Right: not asked.)
  - inside: only put on, never taken away by a second press.
  - space before (OpenOrCloseUp): by the first paragraph; any space above 0 is taken away. Space after: the same rule, not asked.
- Lists: Bullets / Numbering / Multilevel make a w:abstractNum + w:num (ids above the document's, saved into numbering.xml by the
  paste lists' path, a numbering part made when missing). A bullet spec shares one list. "none"
  removes w:numPr (numId 0 when the style gives a list, §17.9.18).
- Measured in Word 16.0.20625 (COM, 2026-12-15):
  - ApplyNumberDefault (taken as the Numbering button) joins the number list of the paragraph just above whatever its format
    (1. / 1) / a) lists -> 3. / 3) / c)), else a new list from 1. Our button sends "continue:number:...". A library pick joins only a
    list of its own format: our choice (ApplyListTemplate with ContinuePreviousList false restarts; the gallery's own rule not checked).
    Under a heading numbered by its style it joins the headings' list too (1. heading, 2. body, 3. next heading), as here. Under a
    sub-level item: not measured (ours: the same list, level 0). With such a heading list in the document Word also joined it
    from after a plain paragraph (4.); ours starts a new list there.
  - Level places (ListGalleries + saved numbering.xml): bullets / numbers 720 a level hanging 360, lowerRoman levels right-aligned
    hanging 180, hebrew1 centred; multilevel 360 a level hanging 360, "1.1.1." 360/360, 792/432, 1224/504, 1728/648 ... 4320/1440.
    Word also gives list items the List Paragraph style (contextual spacing): we do not.
  - Paragraph border sides are PHYSICAL: w:pBdr left in a w:bidi paragraph is drawn at the left margin (exported PDF), the same
    from .doc (sprmPBrcLeft80 / sprmPBrcLeft) and .rtf (\brdrl) saved by Word. w:ind left in the same paragraph is the start side.
    LibreOffice imports pBdr left as LEFT_BORDER too (writerfilter DomainMapper). Table cell borders: not measured.
  - Open Up Paragraph (OpenOrCloseUp) adds 12 pt before, and takes it away. Add Space After's amount: not found in a source.
- List markers typed as text (the page's editor, 2026-12-15): `DocxParagraphFormat.DeleteTextStart` deletes the typed marker in the same
  edit (journal key "cut"), so one undo gives the typed text back. List "new:" / "new=N:" before a number spec: a list of its own
  counting from N, never joined to the one above. Both from LibreOffice (sw/source/core/edit/autofmt.cxx GetDigitLevel: at most two
  digits; BuildEnum: "-" and "*" make the default bullet, SetStart from the typed number, SetNumRuleMode::CreateNewList). Keys on an
  item: edtwin.cxx KEY_RETURN on an empty item ends the numbering, KEY_TAB / Shift+Tab at its start change the level, KEY_BACKSPACE at
  its start takes the marker. There LibreOffice keeps the item's indent when it has text; ours goes with the list. Word's own rules
  for these keys: not measured (COM TypeText / TypeBackspace / TypeParagraph in Word 16.0.20625 skip them); from memory Word makes
  "-" a hyphen bullet and keeps the indent on the first Backspace.
- Tab / Shift+Tab over a selection (2026-12-15): `IndentSteps` with `ListItemsOnly` (journal key "items"): every list item of the range moves
  a level, the rest stays. Microsoft's support page "Change the list level": select the items, then Tab / Shift+Tab. Plain paragraphs in
  between: no Word source found; LibreOffice docnum.cxx SwDoc::NumUpDown changes the nodes with a list rule alone. At the first / last
  level an item stays and the others move; LibreOffice then changes none of them (#i24560#).
- Enter on an empty list item that ends a section (w:sectPr in its w:pPr): it leaves the list and keeps the break. LibreOffice's
  KEY_RETURN rule has no exception for it; what Word does there: no source found.
- Character-unit indents (2026-12-22): w:ind can say each indent in hundredths of a character too (leftChars / startChars, rightChars /
  endChars, firstLineChars, hangingChars), and Word lets those win. `DocxParagraphIndents` takes them off, or turns them off with 0 when
  a layer under the paragraph (w:pPrDefault, a table style and its parts for single rows or columns, a style, a list level) gives them,
  whenever an edit writes twips; a 0 the paragraph held stays. Measured in Word 16 (scripts/word-home-probe.ps1, runs 51165243432,
  51168726967; scripts/word-indent-probe.ps1, runs 51183586185, 51186409998; 12 pt text, leftChars 300 = 36 pt):

  | w:ind | Word |
  |---|---|
  | leftChars=300 left=2000 (what our edit wrote before) | 36 pt: the edit does not show |
  | left=2000, or leftChars=0 left=2000; the same with start / startChars, right / rightChars / endChars, in w:bidi too | 100 pt |
  | left=2000 over leftChars=300 of a style, a list level, a table style or w:pPrDefault | 36 pt; with leftChars=0 beside it 100 pt |
  | left=2000 hangingChars=200 (hanging=480), leftChars=0 or not | left 24 pt, hanging 24 pt: w:left is not read |
  | leftChars=300 with hanging=360 in twips | left 54 pt: the hanging part comes on top |
  | firstLineChars=0 or hangingChars=0 over an inherited one | both turn off both |
  | hangingChars=0 alone over a style's hangingChars=200 hanging=480 | the style's twips: hanging 24 pt |
  | over a style with left=720 right=720 firstLine=480: leftChars=500 / hangingChars=200 / leftChars=500 hangingChars=200 | left 60 pt / left 24 hanging 24 pt / left 84 hanging 24 pt: units take the lower layer's twips away |
  | a list item over a style with leftChars=300 / firstLineChars=200 | the style's; with leftChars=0 / hangingChars=0 the list's own |
  | leftChars=0 left=2000 over leftChars=300 of a table style's part for the first row | 100 pt when the row, the cell or the paragraph has w:cnfStyle (Word writes the row's); with none of them 36 pt (runs 51191133917, 51201574011) |
  | a style that names a list (w:numPr), in a chain | its level's indents go over w:pPrDefault, the table style and the styles it is based on, under its own w:ind and those of styles based on it (runs 51201574011, 51203541392) |
  | the unit: Normal 10, 12, 16 pt; a style or the text of another size | leftChars counts in the default paragraph style's size, firstLineChars / hangingChars in the paragraph's own |

  LibreOffice's counterpart: docxattributeoutput.cxx FormatTextLeftMargin / FormatRightMargin / FormatFirstLineIndent write the 0 over a
  style's character units; DomainMapper.cxx (LN_CT_Ind_*) + DomainMapper_Impl.cxx finishParagraph read them. Differences: ours writes the 0
  over the other layers' units too, and moves the start indent to twips when the hanging part changes unit (LibreOffice adds the hanging
  part to leftChars only when it is in characters; Word adds twips too).
  The drawing still reads the twips alone (DocxStyleCascade.ApplyParagraphProperties): Word writes both, so its files look right. Where
  another program wrote twips that differ, an edit keeps what the page shows: over left=2000 hangingChars=200 hanging=480 a new first
  line keeps left=2000, and in Word the start moves from 24 to 100 pt. Not handled: the unit of a first line with no twips beside it in
  text whose own size (not its style's) differs.
  Table style parts (`DocxTableCellConditions`): an edit works from the parts the cell itself gets, by the renderer's rules
  (`DocxTableConditionOrder.OfRow` / `OfCell`); of the other cells' parts only the units count, turned off in case a row moves there. A
  nested table has none of the outer one's (Word). The part is named (w:cnfStyle on w:trPr / w:tcPr) only on the rows and
  cells whose w:ind an indent edit changed (`MarksOf`) and on those a table command made, changed or brought to another part when a
  paragraph there turns units off (`WithMarks`), and only when the style's part indents in units; a mark naming a part the row or cell
  no longer has is taken away there. A paragraph's own w:cnfStyle is left. Word drops a w:leftChars="0" in a row that is not the first, so there a deleted first row brings the units back; ours keep the 0.
  A style's list level among its styles: `IndentsUnderStyleList`. The drawing (DocxStyleCascade.ApplyNumberingLevel) still lets a w:ind of a
  style UNDER the naming one win; Word does not. Not handled: a style with numId 0 over a list style also takes the indents
  under it away in Word (left 0).
  Speed (run 51194428573, scripts/indent-speed-compare.ps1): 50,000 paragraphs with a w14:paraId each, all selected: start indent, Increase
  and Numbering 49-146 ms; at 14eca8bc 149-424 ms on the same runner. Paragraphs that differ in their start tag alone share one formatting.
- Increase / Decrease Indent: a list item moves a level and gives up its own start and first line indents (`LevelChanges`; Word, run
  51200964936: left=2000 at level 1 is 2160 at level 2, no w:ind; LibreOffice's SwDoc::NumUpDown sets the level alone and keeps them),
  except the w:hanging that says the text began at the margin, which becomes the new level's. Another paragraph's start indent (its first line's place when that hangs) moves to
  the next / previous multiple of w:defaultTabStop, or to a nearer start indent or first line of the paragraph just before or after it
  in the same body, cell or note; never below 0. A range moves by what its first plain paragraph moves. Measured (runs above): COM
  Indent / Outdent, the IncreaseIndent / DecreaseIndent commands and the ribbon's buttons (ExecuteMso) agree in every case but one
  (over hangingChars COM changes nothing and the other two show the move, but the old w:ind is written; ours writes the move). The 1000 -> 1200 of run 51168726967 was a
  neighbour's indent. LibreOffice: docfmt.cxx SwDoc::MoveLeftMargin, multiples of the default tab stop, each paragraph for itself; the
  neighbours and the common step are Word's. Not measured: a range that starts with a list item, notes, a neighbour beyond a table.
- A list put on a plain paragraph keeps its place: the number stands where the text began, the text the level's hanging after it
  (`DocxParagraphIndents.ListOnChanges`; no direct w:left when the text began at the margin, or when that is the level's own place and
  the styles alone begin the text there). Word:
  COM ApplyNumberDefault / ApplyBulletDefault, and the Numbering button when it joins a list above. For a new list the button makes
  a list definition moved by the indent instead, 18 pt further in (left=1000: number at 68 pt, not 50), and gives a range of differing
  indents different levels; ours writes a direct indent on level one, so that the definitions stay few and taking the list off
  gives the first line's place back, as in Word (left=1000 hanging=400 comes back as left=600: the hanging is gone there too). A text at the
  margin over a style's indent gets the level's own w:hanging, by which taking the list off finds the margin (Word, run 51201574011:
  a direct left=0 over List Paragraph comes back at 0). LibreOffice drops the start, end and first-line indents (docnum.cxx SwDoc::SetNumRule,
  ResetIndentAttrs); Word and ours keep the end indent. An item that changes its
  list keeps its indent (the button in Word; COM drops it).
- A list taken off an item with an indent of its own: the text begins where the number stood (Word's button: left=1440 hanging=360 -> 1080).
  An item without one goes back to its style's indent; Word gives 0 for a list its button had just made, 18 pt for one the file held.
- Sort (`DocxParagraphSort`, type 20): paragraphs only (a table or section break refuses), stable, case ignored, empty first.
  It reads the selected paragraphs whole (a sort needs every key).
- `ParagraphLooks(block)`: style cascade + direct pPr resolved, list kind / format / level - for the ribbon and the dialog.

### Home > Styles: the Quick Style gallery (2026-12-15)

- `QuickStyles()`: the paragraph styles with w:qFormat on (Primary Style, ECMA-376 Part 1 17.7.4.14) that are not w:hidden
  (17.7.4.4) or w:semiHidden (17.7.4.16), by w:uiPriority ascending, none = last (17.7.4.19), then name. Spec text checked on the
  Open XML SDK pages that quote ISO/IEC 29500-1 (PrimaryStyle, SemiHidden, UIPriority). That Word's gallery is exactly this set:
  from memory, not checked in [MS-OI29500]. Character / linked styles' gallery entries are not listed (paragraph styles only).
  Latent styles (w:latentStyles) are not listed. Reads styles.xml only (DocxStyleCascade.ParagraphStyles), never the body.
- LibreOffice keeps qFormat / semiHidden / unhideWhenUsed / uiPriority only in the style's grab bag to write them back
  (sw/source/writerfilter/dmapper/StyleSheetTable.cxx:569-601); on export it guesses qFormat for its own styles
  (sw/source/filter/ww8/docxattributeoutput.cxx:7329-7357 lcl_guessQFormat). So Word's meaning (the spec) stands.
- Each entry carries its resolved run look (size, bold, italic, underline, caps, color, font) for the gallery's drawing.
- `ParagraphLooks(block).StyleId`: the paragraph's w:pStyle, the default paragraph style when it has none (the lit gallery entry).
- Applying is the existing `DocxParagraphSetStyle` (by Word name, one splice, one undo step). `--edit-stress` 50k paragraphs:
  select-all heading 1 150 ms, its undo 16 ms (Release, this PC, 2026-12-15).

### Editing endnotes and note properties (2026-12-15)

- Endnotes (Word's Ctrl+Alt+D): `DocxParagraphInsertNote(offset, Endnote)` - the same reference run and note shape as a
  footnote (`w:endnoteReference`, `w:endnoteRef`), numbered on their own (lower roman by default). Text, delete, undo and
  the journal go through the footnote paths (journal paragraph type 17). A document without endnotes.xml gets one at save
  with the two separators (ids 0, 1), its relationship, content type and settings.xml `w:endnotePr` list, as LibreOffice
  writes it (docxattributeoutput.cxx FootnotesEndnotes, WriteFootnoteEndnotePr).
- "Footnote and Endnote" dialog, whole document: `DocxSetNoteProperties(kind, pos, numFmt, numStart, numRestart)` rewrites
  every section's `w:footnotePr` / `w:endnotePr` (CT_SectPr order: after the header / footer references, footnotePr before
  endnotePr - docxattributeoutput.cxx StartSection aOrder; children as WriteFootnoteEndnotePr writes them: pos when not the
  default, numFmt, numStart when not 1, numRestart when not continuous); one undo step (journal type 18). The index stays
  local: a sectPr that changed only in its note properties carries its section record with the new rules
  (`TryIndexSpliceLocked`), numbers come from the rules when drawn - no whole rescan (harness check). A save mirrors the
  last section's values into settings.xml's footnotePr / endnotePr (LibreOffice writes both from one setting); Word itself
  numbers by the sections (see the numbering note above). `NoteProperties(kind)` reads the last section's values.
- Hebrew note numbers: hebrew1 / hebrew2 are drawn by `DocxNumberingDefinitions.FormatNumber`, the list formats (harness:
  15 = טו, 16 = טז, hebrew2 2 = ב). Not checked against Word's own note numbers past 22 (where list and field hebrew2 differ).

### Editing footnotes (small documents, 2026-12-13)

- `DocxParagraphInsertNote` / `DocxParagraphSetNoteText` / `DocxParagraphDeleteNote` (`DocxNoteEditor`): a reference run
  `<w:r><w:rPr><w:vertAlign superscript/></w:rPr><w:footnoteReference w:id/></w:r>` and a note whose first paragraph starts
  with its `w:footnoteRef` mark, as LibreOffice writes them (sw/source/filter/ww8/docxattributeoutput.cxx
  FootnoteEndnoteReference, FootnotesEndnotes, FootnoteEndnoteRefTag). Direct superscript: a notebook has no reference
  character style. Note text 10 pt (Word's "footnote text", from memory). Notes are edited as plain lines.
- New and edited notes live in `DocxLiveBody.Notes` (only the notes an edit touched); a `Splice` carries the note change,
  so the body bytes and the note undo / redo together (VS Code `pushEditOperations`: one batch, one undo step). A note's
  text alone changes no body byte: no index update (VS Code textModel.ts `handleBeforeFireDecorationsChangedEvent`: an
  injected text change redraws only its lines).
- Numbers: a reference no longer forces a scan of the body. `DocxRandomAccessIndex.WithBlocksReplaced` splices the
  sorted reference array: the replaced blocks' references out, the new ones numbered on from the last auto-numbered
  reference of their kind before them, the later ones shifted by the change - LibreOffice's `SwFootnoteIdxs::UpdateFootnote`
  (sw/source/core/doc/ftnidx.cxx) over its sorted footnote array, custom marks keep no number. Section restarts stay in
  the label (`WordDocumentNoteNumbering`). `NoteVersion` tells the host to list the notes again.
- Deleting text over a reference deletes it (inside one paragraph only references strictly inside the range: a mark on
  the range's edge stays); the note is dropped from the part at save when the body no longer references it.
- Save: footnotes.xml / endnotes.xml rewritten from the file's part (dropped notes out, edited replaced, new appended);
  a document without one gets footnotes.xml with the two separators LibreOffice writes (ids 0 and 1), its relationship
  and content type. Placement in the Pages view is the existing layout (the foot of the page holding the reference,
  LibreOffice sw/source/core/layout/ftnfrm.cxx `SwFootnoteBossFrame::AppendFootnote`).
- `--edit-stress` (50k paragraphs, 5000 notes, this PC, two runs): insert + undo 3.7-7.4 ms (start / middle / end),
  insert at the start renumbering all 5000 1.8-3.4 ms, undo 1.6-2.9, redo 1.8-3.1, delete 1.8-3.0, a note's text
  0.03 ms; open + whole index 46-107 ms; save rewriting footnotes.xml 72-160 ms. Typing in a paragraph with a
  reference keeps the same reference array (no `NoteVersion` change, no note list reload).
- A custom-mark reference (`w:customMarkFollows`: the mark is its run's text, ECMA-376 §17.11.13) goes with a deletion
  that covers its whole mark text (the reference element removed, the mark deleted as text); a numbered one (no
  length) goes when strictly inside the deletion.
- Find / replace (`DocxParagraphSearch`) matches as the in-document search does (`WordDocumentSearchMatcher`, or the host's query
  language through `IWordSearchSpanQuery`), each match a place in the paragraph's edit offsets. The page draws the places
  the library gives (`FindPlacesInParagraphs`, the blocks it shows only). The journal keeps a replace as its places (type 25), so a
  replay never depends on a query language.
- Find / replace: a numbered reference mark is one character of the searched text, so a match can run over it and its replace takes the note
  ("Find and Replace All with expressions", at the end). A match that takes a part of a custom mark is passed over (`DocxParagraphFind.SpansMark`).
- A new footnotes part also writes settings.xml `w:footnotePr` with `w:footnote w:id="0"` and `"1"` (the separators), as
  LibreOffice does (sw/source/filter/ww8/docxexport.cxx WriteSettings "Has Footnotes" ->
  docxattributeoutput.cxx:9573 WriteFootnoteEndnotePr, listtag XML_footnote), before the CT_Settings elements that follow
  it (order from memory); an existing footnotePr is kept. Word opening the saved files (new, deleted + edited, undone):
  docx-package-save.yml.

## Formatting coverage — audited, not guessed

`FastDocView.Tests -- --audit <files>` streams every text-bearing part (.docx) or
every PAPX/CHPX/style UPX (.doc) and lists constructs the renderers don't handle. On the
דור המלקטים samples both read **0 unhandled**. Deliberately ignored (listed in the audit as such):
pagination (widow/keep/page-break-before), proofing and language ids, revision ids (rsid), kerning,
script hints, east-asian fonts, frame/table positioning. Added for it: tab stops (`tab-size`),
contextual spacing, paragraph/character shading, small caps / caps / character spacing,
`webHidden`, section breaks, table widths / borders / cell margins / vertical alignment,
.doc fonts (SttbfFfn), .doc table rows as real rows (widths, RTL, cell shading, borders),
huge PAPX in the Data stream, `sprmCSymbol`. Found and fixed: `sprmTDefTable`'s cb counts the
operand plus one — reading it as the length desynced every later sprm of table rows.

## Binary .doc (DocBinary/)

The old format already has random access: the **piece table** (Clx → PlcPcd) maps character
positions (CP) to file offsets, each piece either 8-bit cp1252 or UTF-16. So:

- `CompoundFileReader` — [MS-CFB] header, FAT via DIFAT, directory, mini FAT; streams are
  exposed as `Stream`s mapped over their sector chains (nothing copied).
- `DocBinaryFileInformationBlock` — FIB offsets (Word 97+ layout: fcClx at 0x1A2, etc.).
- `DocBinaryParagraphIndex` — one streamed scan for paragraph marks (0x0D / 0x07 / 0x0C) →
  `int[]` of paragraph start CPs; cached as a sidecar like the docx index.
- `DocBinaryFormattedDiskPages` — PAPX/CHPX by file offset through PlcfBtePapx / PlcfBteChpx
  and the 512-byte FKPs (cached per page).
- `DocBinaryStyleSheet` — STSH: names, base chain, sti (1–9 = Heading 1–9), UPX grpprls.
- `DocBinaryPropertyModifiers` — the sprm subset that matters for HTML (jc, bidi, indents,
  spacing, bold/italic/underline/strike, size, color, highlight, super/sub, hidden, fSpec).
- `DocBinaryListDefinitions` + `DocBinaryListCounter` — **list labels, counted at index time**
  like the .docx side. PlfLst (FibRgFcLcb97 index 73: cLst + 28-byte LSTFs, then the LVL array
  that `lcbPlfLst` does not count — one LVL per simple list, nine otherwise) and PlfLfo (index
  74: lfoMac + 16-byte LFOs + LFODatas with LFOLVL overrides; extra 0xFFFFFFFF dwords before
  the first LFOLVL are skipped as LibreOffice does). A paragraph's `sprmPIlfo` (0x460B) is a
  1-based LFO index (0xF801 = none, 0xF802.. = negated index), `sprmPIlvl` (0x260A) the level
  (0x0C = skipped). Label = the LVL's xst with the placeholders at `rgbxchNums` replaced by the
  counters (a placeholder's char value is the level it shows), `nfc` (MSONFC, [MS-OSHARED]
  §2.2.1.3) mapped onto `DocxNumberingDefinitions.FormatNumber`: 0 decimal, 1/2 roman, 3/4
  letters, 0x16 decimalZero, 0x17 bullet, 0x2D hebrew1, 0x2F hebrew2, 0xFF none, others decimal.
  Restarts: a deeper level resets when a more significant one than its restart limit appears
  (`fNoRestart` / `ilvlRestartLim`); LFOLVL `fStartAt` applied the first time that LFO is met;
  `fLegal` shows inherited numbers as decimal. Stored per block as `BlockListLabelIds` into an
  interned `ListLabels` table (index format v4) and rendered as `<span class="list-marker">`.
  Measured on the 40 MB sample: 407 LSTF / 447 LFO, 83,200 of 106,442 blocks labelled (the
  .docx twin: 99,965 of 123,007), 536 distinct labels, cold open unchanged (1.6–1.9 s either way).
  Not done: the LVL's own grpprlPapx/grpprlChpx (indent of the number, its font), `ixchFollow`
  (a space always follows), list labels on the first paragraph of a table row, a list style
  linked through `rgistdPara`.
- **Fast-saved files**: each Pcd's `Prm` ([MS-DOC] §2.9.214) is expanded once when the piece
  table is read — a Prm1's `igrpprl` picks one of the Clx's Prc grpprls (kept in
  `DocBinaryPieceTable.PrcGrpprls`), a Prm0's `isprm` maps through the spec's §2.9.215 table
  (names resolved against §2.6.1/§2.6.2) to a 3-byte grpprl. `Piece.PrmGrpprl` is applied after
  the PAPX of each paragraph (`ResolveParagraph`, `ReadTableInfo`) and after the CHPX of each run
  inside that piece (§2.4.6.1 / §2.4.6.2). The samples have no Prm (0 of 1,962 pieces); the
  corpus pass is the only coverage so far.

### .doc reads: reopen and search without re-reading (2026-11-03)

A measured audit found needless re-reads; fixed (`--doc-reads <file>` reports them: an unbuffered counting stream,
so the numbers are the bytes and read calls the reader asks the file for; `--doc-search-golden <files>` compares the
one-pass search with the old path on any files).

- **Section first blocks in the index** (sidecar format v7, older sidecars are rebuilt): the index pass records the
  block each PlcfSed section starts in (`SectionFirstBlocks`, Elias-Fano), as .docx does. A reopen used to rescan a
  span per section (`BlockAt` for 278 sections through an 8-span cache).
- **Search is one pass** (`DocBinarySearchCursor`): the piece characters are read once in 64K chunks and serve both
  the block scanner (boundaries) and the matcher (each block's characters handed over when its end is known); the
  characters read past a batch stay buffered, so the next batch of the same search continues without a re-read.
  The scanner skips heading text (`CollectsHeadings = false`). The old path (compact-table block ranges + a second
  `ReadText` per block) stays as `SearchByBlockRanges`, the golden reference: `--search` checks both give the same
  batches (hit blocks, counts, next block, end) - Hebrew plain and pointed, English, mixed, match case on/off, notes
  on/off, batch sizes 500 / 37 / 1 and random starts - on the sample and 10 test-data files. Note bodies are still read
  per note (`FeedSearchText`). Theoretical difference: a surrogate pair split by a 64K chunk boundary decodes as two
  U+FFFD (ReadText decoded per piece); not seen in any file.
- **Compound file**: `SectorChainStream.Read` reads consecutive sectors that are also adjacent in the file with one call.
- **List tables**: LSTF / LVL / LFO records are read through a 16 KB `BufferedStream`, and a LVL in three reads
  (LVLF; both grpprls + cch; the characters) instead of one per field.
- **FKP page cache**: LRU (evicts the least recently used page) instead of clearing all 512 pages when full.

Measured on dor-hamelaktim-shabbat.doc (40 MB, 106,442 blocks), net10 Release, idle priority on a busy machine
(CPU time is the steadier number):

| | before | after |
|---|---|---|
| reopen from the sidecar: bytes read | 29,949,545 | 1,186,087 |
| reopen: read calls | 126,633 | 2,830 |
| reopen: wall / CPU ms | 1,860-3,300 / 1,750-2,000 | 70-140 / 30-140 |
| full search (absent word, 213 batches of 500): bytes read | 58,961,006 | 31,128,941 |
| full search: read calls | 221,716 | 7,960 |
| full search, warm: CPU ms | 2,940-3,125 | 1,200-1,330 |

The first full search after a reopen still costs more CPU (~2.6 s) than a warm one: PAPX lookups for every paragraph
warm their caches. Golden dumps (`--golden`) of the sample and 11 test-data .doc files are byte-identical before/after.

## Queued after the current work (user, 2026-10-29)

1. **Right-to-left errors:** some items render LTR in the .doc sample in the demo. The user thinks it
   is broader: run visual comparisons over many files and fix every class of difference at its cause.
   **Reference = LibreOffice headless PDF** (user, 2026-10-29; first Word's PDF, then changed to
   LibreOffice: `soffice --headless --convert-to pdf`) - the PDF's pages are the reference images, not
   screenshots. Our side: the rendered page in
   the demo. Images are allowed for this comparison; debugging a specific bug stays live/DOM.

## Page text width (user, 2026-10-29 - confirmed design, queued)

The FastDocView page's text column uses the book view's max-width mechanism (centred column; on a
narrow window it fills the width and the margins disappear) but the width comes from the document:
page width minus left/right margins as Word / LibreOffice define them (.docx sectPr pgSz/pgMar, .doc
SEP, .odt page layout, .rtf paperw/margl/margr). No page setup (.txt etc.): Word's default for a new
document (verify in a source). Per section, like Word; computed at index time. Zoom scales the width
so lines break at the same words.

Update 2026-11-25: .txt and web archives (`MarkupWindowedDocument`) report NO sections (they have no page), so the
host picks the width: the app gives them the book view's reading-column width (`--lines-content-max-width`, its
setting) for the text and the notes pane. Word-family formats without page setup still report Word's default.

Library side (branch work/page-width): `IWordWindowedDocument.Sections` - `WordDocumentSection(FirstBlockIndex,
TextWidthTwips)` in block order, the first at block 0 (`WordDocumentPageSetup`). .docx: w:sectPr (pPr = ends the
section at that paragraph; the body's own = the last section), pgSz w:w - pgMar left/right - gutter; index format 8.
.doc: PlcfSed + Sepx (sprmSXaPage / SDxaLeft / SDxaRight / SDzaGutter), read at open (one record per section);
defaults 12240 / 1800 / 1800 (POI SEPAbstractType). .rtf: \paperw \margl \margr \gutter and the \sectd-reset
per-section forms, RTF 1.5 defaults 12240 / 1800 / 1800; index format 2. .odt / .fodt: master pages from styles.xml
(or the .fodt head) - page-layout-properties page-width - margins (- loext:margin-gutter); a paragraph / table style
with style:master-page-name starts a section; text before uses "Standard"; index format 2. .txt / .mht: Letter with
1 in margins = 9360 (LibreOffice Word-import defaults, PropertyMap.cxx). Not covered: w:gutterAtTop (settings.xml),
mirrored margins, columns (the width is the whole text area, not one column).

## App integration plan — the FastDocView page (approved 2026-10-28)

**Book view is NEVER FastDocView.** FastDocView is its own page: feature folder
`vue-frontend/src/features/fast-doc-view/`, route `/fast-doc-view`, own stores and names. It only
borrows the book view's design and the shared components. (The old idea of slotting documents into
the lines view as synthetic books is dropped.)

User decisions (2026-10-28):
1. Word-family files (.doc .docx .docm .dot* .odt .ott .fodt .rtf) open in FastDocView by default;
   "open as PDF" (the existing Word → PDF conversion, print layout) stays as an option.
2. .txt moves to FastDocView too (today's `/txt-view` holds the whole file in memory).
3. Rename this repo to FastDocView before the app references it.

Backend (KitveiHakodesh: Core owns everything, the service is transport only):
- Core (net10, AOT) ProjectReferences FastDocView (+ SeekableDeflate, TextEncodingDetection).
  `Core/FastDocView/`: open-document registry with idle close; index cache under app data.
- Service ops, one Dispatcher case each: open (summary), blocks(first, count), headings, weights,
  close, and search (new library feature: windowed search over blocks, never the whole text).
  Access through `LocalFileGrants`. File changed on disk → a typed error → the page reopens.
  The hosted relay (ServiceRpcRelay) needs no change.

Frontend:
- `FastDocViewPage.vue`, a document composable (bounded block cache near the window),
  `webview-host/fastDocViewApi.ts` (modelled on `seforimApi.getLinesPaged`); route in `tabStore`
  `TabRoute`, `AppPageView` (keyed per tab), recents, restore by `localFilePath`; he + en texts.
- Routing in `localFileStore`: Word family and .txt → `/fast-doc-view`; "open as PDF" keeps the
  conversion path.

Shared with the book view — reuse as-is: WindowedScroller (+ bar: headings → `landmarkTiers`,
`EstimatedTextLength` → `rowWeights`), SplitPane (text above, notes pane below), TreeView, useZoom,
useVirtualizedTextSelection, useLineCopy, ContextMenu, FloatingSearchBar, root font/theme variables.
Move to shared first (small): text-column CSS (from BookViewLinesContent), BookViewSidePanel,
toolbar overflow/drag helpers, select-all / Ctrl+F keys, zoom key (per tab/file, not bookId),
a per-file saved-position field in tabStatePersistence.
Generalise (medium): TOC tree over headings, scrollbar heading tooltip, title-bar breadcrumb branch,
search bar UI + match navigation, footnote hover (useNoteTooltip), position capture/restore.
Own to FastDocView: a simple toolbar in the same style, the notes pane, document search.
Not shared (library-specific): commentary, annotations, bookmarks, word links, versions, related books.

Order: rename → .odt on-demand index → shared refactors (book view live-checked after) → Core +
service ops → page → routing → live Playwright checks.

## Specifications used

- ECMA-376 Part 1 (5th ed., 2016), WordprocessingML §17 — https://ecma-international.org/publications-and-standards/standards/ecma-376/
- [MS-DOCX] Word extensions to .docx — https://learn.microsoft.com/openspecs/office_standards/ms-docx/
- [MS-OE376] how Office implements ECMA-376 — https://learn.microsoft.com/openspecs/office_standards/ms-oe376/
- [MS-DOC] Word binary format (rev. 12.5, 2026) — https://learn.microsoft.com/openspecs/office_file_formats/ms-doc/
- [MS-CFB] compound file — https://learn.microsoft.com/openspecs/windows_protocols/ms-cfb/
- RFC 1951 deflate; zlib `examples/zran.c` — https://github.com/madler/zlib/blob/develop/examples/zran.c
- PKWARE APPNOTE (zip, Zip64) — https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT

## Roadmap from the LibreOffice research (2026-10-28)

Two read-only research passes over LibreOffice master (writerfilter DomainMapper, ww8par6 sprm
dispatcher, sprmids.hxx, xmloff txtprmap / XMLTextListBlockContext / txtparai, sw xmltbli).
Everything below fits the paradigm: index-time counters/state, render-time per block, no whole-
document model (LibreOffice builds a full SwDoc; we keep only the semantics).

**.docx / .doc gaps, ranked (impact for Hebrew books × cheapness):**
1. ~~.doc sprmCHpsPos is 0x4845~~ — fixed (we had 0x4840 and listed 0x4845 as kerning).
2. ~~Theme fonts (`csTheme`/`minorBidi` → theme1.xml)~~ — done 2026-10-28 (see "Theme, underline, emphasis" below).
3. .doc list labels (PlcfLst / PlfLfo / LVL) — biggest .doc gap; reuse the index-time counter.
2. Theme fonts (`csTheme`/`minorBidi` → theme1.xml) — Hebrew text can get the wrong font today. Index-time theme parse.
3. ~~.doc list labels (PlcfLst / PlfLfo / LVL)~~ — done (see "Binary .doc"); number-run formatting and `ixchFollow` remain.
4. Numbering `suff`, `lvlJc`, `lvlRestart`, `isLgl`, `numStyleLink`, picture bullets — index-time.
5. ~~Theme colors (`themeColor` / tint / shade, `clrSchemeMapping`)~~ — done 2026-10-28.
6. Hyperlinks: docx rels + HYPERLINK fields, .doc PlcfFld; open-field state per block at index time.
7. ~~.doc fast-saved files: per-piece Prm / Prc sprms~~ — done (`Piece.PrmGrpprl`); no sample with a Prm yet.
8. Inline images (docx rels, .doc PICF) through a blob endpoint — render-time.
9. .doc text boxes (txbx story) after the anchoring paragraph — index-time map.
10. `w:sym` / CSymbol glyph with its font (Wingdings bullets).
11. Table-style conditional formatting (`tblStylePr` firstRow / banding) — render-time per row; row count per table at index time.
12. Emphasis marks (`em` → `text-emphasis`) — .docx done 2026-10-28; .doc / RTF / ODT done 2026-11-09 (see the section of that date).
13. Underline styles + color (`u@val`, `u@color` + theme) — .docx done 2026-10-28; .doc sprmCKul patterns / sprmCCvUl still open.
14. Drop caps as a floated first letter (`framePr@dropCap`, sprmPDcs 0x442C).
15. .doc field-code hiding check (CFFldVanish).

**Open formats (design: OdtBodyBlockScanner etc., same IWordWindowedDocument contract):**
1. `.docm/.dotx/.dotm` — opener only (S).
2. ~~**ODT/OTT**~~ — done 2026-10-28, see "OpenDocument text (Odt/)" below. content.xml checkpointed like document.xml; automatic styles + font faces come
   before office:body and are captured during the index pass into the sidecar; lists flattened to
   blocks with labels per XMLTextListBlockContext rules (xml:id, continue-list, continue-numbering,
   start-value); notes are inline `text:note` — their body byte ranges recorded at index time and
   rendered separately; property map from txtprmap (per-script font/size variants, text-position,
   writing-mode for RTL). Split huge tables into row blocks. (M–L)
3. ~~**FODT**~~ — done with ODT. Same scanner over the plain file: offsets only, no checkpoints — the fastest format. (S after ODT)
4. **Flat OPC** — docx parts as byte ranges inside one XML; feeds the docx pipeline via a part-source abstraction. (S–M)
5. **Word 2003 XML** — close to docx element names; inline footnotes. (M)
6. ~~**RTF**~~ — done 2026-10-28, see "RTF (Rtf/)" below. byte-offset blocks at `\par` / `\row`, with a formatting-state snapshot per block (state carries across paragraphs). (L)
7. HTML/MHTML-as-.doc, `.txt` — low priority. (S–M)
Unverified against source (from memory, check before implementing): ODF note import, ODF package
encryption rules, RTF / Word 2003 importer paths, .doc list-table details.

**Rule: always double-check against the source, never rely on memory alone.** Every format fact
above is verified in the spec ([MS-DOC], [MS-CFB], ECMA-376, ODF 1.3) or the real upstream code
(LibreOffice sprmids.hxx / ww8par6.cxx / DomainMapper.cxx / xmloff) before it is implemented.

## Theme, underline, emphasis (.docx, 2026-10-28)

`DocxTheme` (DocxHtml) loads `word/theme/theme1.xml` and `word/settings.xml` once per document in
`DocxDocumentParts` (both are a few KB) and the style cascade resolves through it; the renderer's
static `ApplyRunProperties` / `ApplyParagraphProperties` keep their signatures and gained theme-aware
overloads. Every rule below was read from the source named, not from memory:

- **Theme fonts** — `rFonts` `asciiTheme` / `hAnsiTheme` / `cstheme` win over `ascii` / `hAnsi` / `cs`
  (ECMA-376 §17.3.2.26: "If the asciiTheme attribute is also specified, then this attribute shall be
  ignored"; LibreOffice DomainMapper.cxx `LN_CT_Fonts_asciiTheme` overwrites even with an empty theme
  face, "apparently what Word 2013 does"). `minorBidi` / `majorBidi` first take the supplemental
  `a:font script="Hebr"` face selected by `settings.xml` `w:themeFontLang/@bidi` (he-IL → Hebr), then
  `a:cs` — the order of LibreOffice `ThemeHandler::getFontNameForTheme`; Word's Office theme has an
  empty `a:cs`, so without this step Hebrew would fall back to the Latin face. Our one deliberate
  deviation: a theme slot that resolves to nothing falls back to the explicit attribute instead of
  overwriting with "" (keeps the docDefaults' David rather than losing the font). `eastAsiaTheme`
  resolves through the supplemental font of `w:themeFontLang/@eastAsia` (zh-CN -> Hans), then `a:ea`.
- **Theme colors** — `w:color`, `w:shd` (`themeFill*`), `w:u`, `w:bdr`, `w:pBdr` edges:
  `themeColor` → `clrSchemeMapping` (background1 → bg1 → light1, text2 → t2 → dark2; spec defaults
  when the mapping is absent, §17.15.1.20) → `a:clrScheme` entry (`srgbClr/@val` or
  `sysClr/@lastClr`). The theme supersedes the explicit value when it resolves (§17.3.2.6 "If the
  themeColor attribute is specified, then the val attribute is ignored"; the same sentence on shd
  §17.3.2.32 and bdr §17.3.2.4); without a theme part the explicit `val` — Word's precomputed
  fallback, which LibreOffice uses directly — is kept.
- **Tint / shade formula** — per RGB component, tint `C' = 255 − (255 − C)·T/255`, shade
  `C' = C·S/255` (T, S the hex byte). The spec's prose formula is an image in every copy we could
  reach, so it was reconstructed from the spec's worked examples (accent1 C0504D tint 99 → D99694,
  accent6 F79646 shade 80 → 7B4B23) which it reproduces to the unit. LibreOffice scales HSL
  luminance by the same factor (`Color::ApplyTintOrShade`, tools/color.cxx); Word's own palette
  rounds slightly differently (accent1 4472C4 tint 99: ours 8FAADC, Word writes 8EAADB).
- **Underline** — `u/@val` (ST_Underline §17.18.99) → `text-decoration-style` (double / dotted /
  dashed / wavy; single, words, thick solid), thick and `*Heavy` → `text-decoration-thickness:0.15em`,
  `u/@color` (+ theme) → `text-decoration-color`; `none` keeps the underline off. `words` (skip
  spaces) has no CSS equivalent and renders as a plain underline — same as LibreOffice's WORD_MODE.
- **Emphasis marks** — `w:em` (ST_Em §17.18.24): dot / underDot → `text-emphasis: filled dot`,
  comma → `filled sesame`, circle → `open circle`; underDot adds `text-emphasis-position: under right`.
  LibreOffice maps the same four (DomainMapper::getEmphasisValue).
- Test: `DocxThemeAndUnderlineTest` over `SyntheticDocxGenerator.Write(..., withThemeSamples: true)`
  (paragraphs 45–49); the audit's handled run properties now include `em`.
- **Character scale + Word 2010 text effects (2026-11-09)** - character scale (.docx `w:w`, .doc sprmCCharScale 0x4852,
  RTF `\charscalex`, ODT `style:text-scale`; 1..600 else 100 as LibreOffice) is drawn per word by
  `WordHtmlText.AppendScaled`: an inline-flex box `width:calc-size(max-content, size * f)` with the word inside,
  `flex:none` + `transform:scaleX(f)`, centred (works the same in RTL and LTR). Lines still wrap between words; spaces
  are scaled in boxes of their own (white-space:pre, then <wbr> for the break); font-stretch was rejected (Hebrew fonts have no width axis). Live: every box = f x natural width in the
  app page, including under its CSS zoom. `w14:textFill`: solid (scheme colours + transforms) is the colour, with alpha an
  rgba; gradFill = CSS linear (ang + 90deg) / radial (fillToRect centre) gradient with `background-clip:text` (a second empty layer clipped to the border box keeps a highlight behind the letters). `w14:glow` = two blurred text-shadows (rad/2, rad); `w14:shadow` = one
  text-shadow from dist/dir/blurRad; sx/sy/kx/ky are not drawn: Word draws them as a scaled / skewed copy of the glyphs
  anchored at algn (e.g. its perspective shadows lie flat behind the text), while CSS text-shadow can only offset and blur;
  a transformed copy would need a second positioned text layer per line, which breaks wrapping and the windowed render. **w14:alpha is transparency**, the opposite of a:alpha
  (LibreOffice DomainMapper.cxx:3733-3737, docxattributeoutput.cxx:3825-3828). Test: `TextEffectsFidelityTest`
  (+ test-data/word-text-effects, Word 16 COM), live: `vue-demo/playwright/textEffectsCheck.mjs`.
- **w14 OpenType typography, reflection, 3-D text (2026-11-16)** - checked against Word 16's XPS output (glyph indices per
  run; its PDF export writes plain WinAnsi text and draws neither reflection nor 3-D, so XPS is the reference).
  `w14:ligatures` ([MS-DOCX] 2.6.4.3: standard = liga, contextual = clig, historical = hlig, discretional = dlig, all),
  `w14:numForm` / `w14:numSpacing`, `w14:cntxtAlts` (calt), `w14:stylisticSets` (ssNN) -> `font-variant-ligatures`,
  `font-variant-numeric`, `font-feature-settings` (`WordRunFormatting.OpenTypeCss`). **Word applies no ligatures and no
  calt unless set** ("fl" stays two glyphs without the property; Word 16's own new documents carry standardContextual in
  docDefaults), so .docx runs turn both off where a browser applies them, complex-script runs included (otherwise every
  Hebrew run in a Latin-based paragraph would carry a reset; required shaping - ccmp, rlig, init/medi/fina, mark - is not
  affected). numForm / numSpacing / stylistic sets are drawn on Latin runs only (Word ignored numForm on rtl digits). A `font-variant` shorthand (small caps) resets the longhands, so
  they are written again after it. LibreOffice keeps all of them in the grab bag only (DomainMapper.cxx:3749-3757).
  `w14:reflection`: Word draws it per line as a faded mirror image starting at the baseline, as tall as the text above it.
  `-webkit-box-reflect` draws nothing on a wrapping inline, so each word is an inline-block trimmed with
  `text-box:trim-both text alphabetic` (box = ascent..baseline, line height unchanged) with
  `-webkit-box-reflect:below dist linear-gradient(to top, stA stPos, endA endPos)` (the mask is applied before mirroring:
  its bottom is next to the text). Lines still break between words; blur / sx / sy / kx / ky are not drawn.
  3-D text (`w14:scene3d` / `w14:props3d`): Word rasterises the whole run as a lit picture; with its front camera the
  extrusion is hidden and the bevel only shades the face (blue bevelled text came out as darker / lighter blues of the
  run colour), so the plain letters are the nearest CSS. .doc and RTF saved by Word keep none of these (round trip checked).
  Test: `TextEffectsFidelityTest` (DocxOpenTypeTypography, DocxReflection).
- **Word's shaping per script, .doc / RTF default (2026-11-16)** - Word 16 XPS of test-data/word-text-effects/w14-scripts-v1.docx
  (make-w14-scripts-fixture.ps1): Hebrew in David Libre (its hebr liga: vav + U+05C2) and Arabic in Arial (arab liga: the
  Allah ligature; arab calt), each with ligatures none + no cntxtAlts and with all + cntxtAlts: **identical glyph indices
  for both settings**. Word ignores w14 typography on complex-script runs: Hebrew never gets liga (vav + U+05C2 stays two
  glyphs; ccmp and mark positioning still apply), Arabic always gets its ligatures (Allah = 4 characters to 1 glyph). So
  complex-script runs get `font-variant-ligatures:no-common-ligatures no-contextual` whatever they set, and each stretch of
  Arabic letters is wrapped in a `font-variant-ligatures:normal` span (`WordHtmlText.WithWordScriptShaping`, .docx / .doc /
  RTF; text with no Arabic letter is returned as it is). Whether Word applies calt to Arabic was not visible (none of the
  installed Hebrew fonts has calt; Arial's Arabic calt gave the same glyphs either way), so Arabic keeps the browser default (measured since with Calibri: always on, see below).
  .doc and RTF store no typography settings; the document style sheet carries Word's default for them
  (`WordDocumentHtmlStylesheet.WithWordShaping`), .docx too.
- **Shaping by the letters' script; Arabic calt; ODT and web archives (2026-11-16)** - Word splits a run by script: a
  Hebrew run Word itself saves always carries w:rtl (Word 16 added it to Hebrew typed into an LTR paragraph), but a
  hand-made .docx may not, so `WordHtmlText.WithWordScriptShaping` sets each Hebrew word back to Hebrew's shaping
  (`HebrewShapingSpan`) when the run's own OpenType CSS turns on more (`WordRunFormatting.ShapesHebrewApart`), and each
  Arabic word gets `font-variant-ligatures:normal;font-feature-settings:normal` (a 'liga' 0 from a liga/clig split
  would otherwise override it). Arabic calt measured with Calibri (its arab calt rewrites beh-beh-beh; found by a browser
  width scan): test-data/word-text-effects/w14-arabic-calt-v1.docx (make-w14-arabic-calt-fixture.ps1) gives XPS glyphs
  4750;5854;4792 / 5623;4850;4792 with w14:cntxtAlts off and on alike, and fontTools shows 4750, 5854 and 5623 are outputs
  of Calibri's calt lookups (5854 of calt only): Word always applies calt to Arabic = the browser default. Same file: Latin
  "fi" in David Libre is glyph 534 (one ligature) only with ligatures all; the Hebrew vav + U+05C2 stays 550;704;805 both ways.
  ODT follows LibreOffice, which shapes with HarfBuzz's defaults (liga, clig, calt on, as the browser) unless the font name
  carries features: vcl/source/font/FeatureParser.cxx:24-56 splits at the first ':' (include/vcl/font/FeatureParser.hxx:23-24,
  separator '&'), each token through hb_feature_from_string (vcl/source/font/Feature.cxx:44-58), "lang=" excluded;
  `OdtStyleCascade.FontWithoutFeatures` turns them into font-feature-settings. Web archives are HTML the browser prints, so
  their font-variant-ligatures / -numeric CSS is now kept (WebArchiveStylesheet). Test: `TextEffectsFidelityTest`
  (WordScriptShaping, OdtFontFeatures).


## OpenDocument text (Odt/, 2026-10-28)

.odt / .ott (zip) and .fodt (flat XML) behind the same `IWordWindowedDocument` contract.

- **Detection** by content, never extension: a zip whose stored `mimetype` entry is
  `application/vnd.oasis.opendocument.text` (or `-template`) → `WordFileFormat.OpenDocument`;
  XML whose root is `office:document` with that mimetype → `FlatOpenDocument`. A manifest
  `encryption-data` on content.xml → `NotSupportedException("password-protected OpenDocument is not supported")`.
- **Index pass** (`OdtBodyBlockScanner`): byte-level like the docx scanner (vectorised text skip,
  quote-to-quote tag jumps, names compared as bytes bucketed by length, prefixes mapped through the
  root's xmlns declarations). Before the body it captures the root tag and the font-face / styles /
  automatic-styles sections and feeds them to the cascade. Blocks: `text:p`, `text:h`, whole
  `table:table`; lists flattened to one block per list paragraph — the block's byte range is the
  paragraph alone. `text:section`, `text:numbered-paragraph`, index elements (only their
  `text:index-body`) are transparent; `text:soft-page-break`, `text:tracked-changes`, `*-source`
  templates, declarations are skipped.
- **List labels** counted at index time (`OdtListNumbering`), rules read in LibreOffice
  (XMLTextListBlockContext / XMLTextListItemContext / txtlists / txtimp SetStyleAndAttrs):
  root `xml:id` = list id; `continue-list` follows the continue chain to the master;
  `continue-numbering="true"` without continue-list continues the last processed list of the same
  style; nested lists inherit id/style/restart, the 2nd+ sub-list of an item restarts; only the first
  paragraph of a list-item is numbered (list-header and paragraphs after a nested list are not);
  item `start-value`. Level formats from `text:list-style` (xmlnumi.cxx defaults: format "1",
  start 1, display-levels 1). NOT from source: deeper counters are cleared when a level is numbered
  (Writer's usual behaviour); `text:style-override`, the OOo-1.x default-list-id path and the
  MS-Office "continue by style" path are not implemented.
- **Notes** are inline (`text:note`): number per class in body order (+ notes-configuration
  start-value — the offset semantics are NOT source-verified), label = the citation text the producer
  wrote (else `text:label`, else the configured format). The note-body byte range is stored; the body
  is rendered from the parsed block and delivered as `WordDocumentNoteHtml`; note text is excluded
  from the block's text length and heading text. Counting per page/chapter is shown document-wide
  (flow view).
- **Styles** (`OdtStyleCascade`): default-style → parent chain → style; property names from
  txtprmap.cxx (text, paragraph) and sw xmlitemm.cxx (table, column, cell). Complex-script variants
  (`*-complex`) win in RTL paragraphs (no per-character script detection). The index stores the
  sections reduced to what rendering reads (no list styles, no unmapped attributes): the LibreOffice
  conversion of the sample has 14.5 MB of `office:styles`, 3058 list styles — a reopen would parse
  them every time otherwise.
- **Modes**: package in-memory (content.xml kept, small files), package sidecar (deflate
  checkpoints over content.xml), flat (the file is the view; the sidecar only saves the pass).
- **Measured** (dor-hamelaktim-shabbat.docx converted by LibreOffice 25.x headless: content.xml 55.8 MB,
  121,650 blocks, 183 headings, 234 footnotes): cold index 1.76 s (the .docx with an 87 MB body:
  1.9 s), reopen 151 ms (docx 111 ms), 30-block windows 4–19 ms. Synthetic 100k blocks: .odt cold
  ~290 ms, reopen 47 ms; .fodt (17 MB) reopen 6–8 ms; random 40-block windows ≤ 28 ms.
- **Not done**: huge tables are one block (no row split — no table near 2 MB seen yet); lists inside
  table cells and notes get a plain bullet, not their counted label; heading outline numbering
  (`text:outline-style`) is not shown except where the producer wrote `text:number`; tab stops,
  images (placeholder), list-level indents (a fixed 18 pt per level) are approximations.
## On-demand index for the first open (.docx, 2026-10-28)

The first open of a big .docx no longer waits for the whole index pass. With
`WordIndexPolicy.IndexesOnDemand` (the dev server sets it; the library default stays off so
`BuildSidecarIndexes`, the corpus pass and older hosts keep the one-go build) a sidecar open with no
cached index scans only until the first 100 blocks are known and returns.

- `DocxIncrementalIndexBuilder` owns the body's inflater (`DocxEntryInflationCursor`, the pull form of
  `DocxEntryInflation.Run`: same 256 KB chunks, same checkpoint rule) and the `DocxBodyBlockScanner`.
  It is advanced **synchronously in the caller's thread** ("until block N is known" / to the end) - no
  background thread. A block is known once the next one has started (or `</w:body>` was seen).
- `IDocxBlockTable` is what the block reader and renderer read per block; the finished
  `DocxRandomAccessIndex` and the builder (over its known blocks) both serve it. The block reader's
  `DeflateRandomAccessStream` is opened over the builder's live checkpoint list, so it already seeks
  anywhere in the part scanned so far.
- `DocxWindowedDocument`: `BlockCount` = `EstimatedBlockCount` while incomplete (known + unscanned
  body bytes / average block bytes so far), `KnownBlockCount`, `IsIndexComplete`, `CompleteIndex()`.
  `RenderBlocks(first, count)` first advances the scan to `first + count`; a jump to the end pays the
  rest of the pass once. `EstimatedTextLength` past the known blocks returns the known average;
  headings / note references are those of the known blocks.
- **Notes**: `DocxIncrementalNotesPart` pulls footnotes.xml / endnotes.xml forward only until a
  referenced note's range is found (Word writes notes in reference order, so early blocks find theirs
  near the start; every part is still inflated once in total). Chosen over "scan the notes first"
  because a notes part can be bigger than the body (`--notes-streaming`).
- On completion the finished index replaces the builder (scanner lists freed, note reader re-opened
  over the index) and `Open(path)` saves the sidecar. The index is **byte-identical** to
  `DocxRandomAccessIndexBuilder.Build` (shared `CreateIndex` / `CreateNotesPartIndex`).
- Dev server: blocks responses carry `X-Known-Block-Count`, `X-Estimated-Block-Count`,
  `X-Index-Complete`; the summary has `knownBlockCount` / `isIndexComplete`. The demo uses the
  estimate as the scroller count, corrects it from every blocks response (no polling) and refetches
  headings + weights when the index completes. Weights are applied only while their length matches
  the count. `playwright/incrementalCheck.mjs` checks it live.
- Measured (`--incremental-open`, JIT warm): 1M-block synthetic (350 MB body) open + first 40
  blocks ~25 ms (was ~10 s for the full pass), window at 10 % ~1 s, at 50 % ~1 s more, completion
  from 50 % ~1.6 s; the 87 MB-body sample first window ~80 ms, 10 % ~170 ms, 50 % ~0.8 s, end ~0.4 s.
  Heap at 50 %: 27 MB (synthetic) / 13 MB (sample).

## On-demand first open for RTF, .txt and MHTML; cancellable opens (2026-11-04)

The streaming formats now open like .docx / .odt: with `WordIndexPolicy.IndexesOnDemand` a sidecar open
with no cached index returns after the first 100 blocks (MHTML: also after the 64 KB of body text its
direction is read from), and `ScanAhead` runs the **same one pass** on, paused between calls.

- RTF: `RtfRandomAccessIndexBuilder.Incremental` / `AdvanceUntilKnown` / `CreatePartialIndex` / `Complete`.
  The main pass pauses the parser right after a block ends, as span rescans already did (`RtfParser.Fill`
  seeks before every read, so windows may move the shared stream between steps). A partial index's last
  span ends at the last known block's end, so `RtfCompactBlockTable` reads it unchanged. Notes and
  bookmarks of the block still being read are left out; the open section is closed provisionally.
  `FindBookmark` scans on until found; field lookups (mid-render) see only the known blocks.
- .txt / MHTML: `MarkupIncrementalIndexBuilder` is the pass (the static `Build*` run it to the end). A
  partial `MarkupRandomAccessIndex` (`IsPartial`, never saved) ends at the bytes read so far, past the
  start of the block still being read; its last span rescans like a middle span, and
  `MarkupCompactBlockTable.BlockEnd` of the last known block is the next block's start from that rescan.
  `MarkupLineReader.Fill` now seeks (shared stream).
- Documents re-make the partial index lazily (only when a window, search or lookup needs it after a scan
  step). Direction and stylesheet are fixed at open. The finished index is byte-identical to the one-go
  build (`--streaming-incremental`).
- Measured (`--streaming-incremental`, 300k blocks): RTF 22.8 MB open 33 ms (first window 84 ms);
  .txt 11.2 MB open 6 ms; MHTML 16.5-17.9 MB open 4 ms. Live (vue-demo): text shown after 133 ms (.txt)
  and 303 ms (.rtf), count only grows.
- RTF direction (2026-11-04 fix): the paragraph majority is counted over the first 100 blocks only, in the one-go
  pass as in the on-demand one, so a first open and a reopen from the saved index show the same direction.
- .doc stays one-go: its index pass on the 40 MB sample is 0.5-0.9 s cold, and it is cancellable. (Superseded 2026-11-22: .doc opens on demand too, see "Cold first open".)
- Cancellation: `WordWindowedDocumentSet.Open(..., cancellation)`; every builder checks the token per
  step (also when the first blocks are already known). After an on-demand open returns, the token is
  dropped: later steps run under the host's own scan calls. The app's service cancels by the page's open
  id (`fastDocViewCancelOpen`) when the tab closes or another file replaces the open;
  `playwright/cancelCheck.mjs` checks it live (dev server: `/api/open-cancel`, `/api/open-cancels`).

## Plain text and Word web archives (Markup/)

**.txt is read as HTML** (user's decision): embedded tags render, `<h1>`-`<h6>` feed the outline.
One block per line; a line break inside a tag or a comment does not end a block. `MarkupBlockScanner`
scans raw bytes (single-byte code pages and UTF-8: vectorised `IndexOfAny('<', '\n', '\r')` over text
runs, no decoding) or 2-byte units (UTF-16), and stores per block the start tags open at its start
(interned), so a window parses standalone; `MarkupBlockRenderer` reopens them, escapes a '<' that does
not start a tag, drops comments / script / style, strips on* handlers and non-http(s) URL schemes
(entities decoded first), replaces images with `[image]`, closes what is left open. Both sides share
the tag rules (tag ≤ 2048 code units, comment ≤ 64 KB, else text). Lines over 64 KB split at a space,
over 256 KB anywhere outside a tag (UTF-8: never inside a sequence). Implied end tags (li, dt/dd,
td/th, tr, p closed by block starts) follow the HTML rules, scoped; stack depth capped at 32.

**Encoding (.txt) = Notepad++, via the TextEncodingDetection library** (sibling repo
github.com/KleiKodesh/TextEncodingDetection, `ProjectReference` like SeekableDeflate; 2026-10-28).
Verified in Notepad++ source (Buffer.cpp `copyFileContentToScintilla`/`detectCodepage`/
`resolveLoadedEncoding`, Utf8_16.cpp `determineEncoding`/`utf8_7bits_8bits`, EncodingMapper.cpp,
Parameters.h defaults): empty → UTF-8; BOM (FE FF, FF FE, EF BB BF; no UTF-32) → uchardet on the
first 128 KB+4 (autodetect is on by default; > 0.60; TIS-620 dropped; names without a Notepad++
mapping such as KOI8-R / EUC-JP fall through) → UTF-16 LE without BOM (even length, byte0≠0,
byte1=0, IsTextUnicode statistics, emulated and checked against Win32) → UTF-8 structure (NUL or a
sequence cut by the block end = not UTF-8; 7-bit opens as UTF-8) → ANSI = windows-1255. The uchardet
is a port of the copy Notepad++ bundles (not modern uchardet), checked against that C++ compiled
with MSVC on a 2,628-case matrix + uchardet's test folder. Codes it can return: 65001, 1200, 1201,
1251, 1252, 1253, 1255, 28595, 28597, 28598, 10007, 866, 855, 932, 936, 51949, 950 — all decode on
net48 and net10 (`FromCodePage`). The index keeps the code page and the reason (e.g.
`uchardet windows-1255 (0.99)`). Change vs the old reimplementation: a UTF-8 sequence cut by the
128 KB sample end now counts against UTF-8 (as in Notepad++), but uchardet decides UTF-8 first on
real files; on 500 real files the result changed for 0. Double-byte code pages (932/936/949/950/51949)
never split a block between lead and trail byte (trails are >= 0x40, so CR/LF/space/'<' never fall
inside a character). Index format v2 (re-detects old .txt indexes). LibreOffice
(tools/source/stream/stream.cxx `SvStream::DetectEncoding`, called from sw/source/filter/basflt/iodetect.cxx
`SwIoSystem::IsDetectableText`, sw/source/filter/ascii/parasc.cxx) does BOM then ICU ucsdet with no
confidence threshold, fallback the system ANSI code page. `<meta charset>` is not honoured for .txt
(Notepad++ only sniffs it for HTML/XML file types).

**Loose .html / .htm: not supported (decided 2026-11-03).** Real web pages often need scripts, external CSS and live
resources that a static windowed reader does not run, so they would render broken. The reader, its encoding prescan
and its test were removed. Word web archives (MHTML) stay: they are self-contained static documents.

**MHTML** (.mht/.mhtml, and .doc files beginning with "MIME"): `WebArchiveContainer` reads headers only
(RFC 2045 §5.1 parameters, RFC 2046 §5.1.1 boundaries; a part may itself be multipart with its own boundary, e.g.
Internet Explorer's multipart/related > multipart/alternative > text/plain + text/html) and takes the first text/html part, depth
first; its body is
decoded streaming (`MimeTransferDecoder`, RFC 2045 §6.7 quoted-printable leniently, §6.8 base64) and
scanned in Elements mode: a block per p / h1-6 / table / div / list element outside tables. Per block
the index keeps a **resume point** = encoded offset × 4 + skip: quoted-printable restarts at the token
that produced the byte (no decoder state survives a token boundary; soft breaks produce nothing),
base64 at the 4-character group start with 0-2 bytes to skip. Charset from the part's Content-Type
(fallback windows-1255). Word's head `<style>` is kept, scoped under `.word-document`, @-rules dropped.
Measured: synthetic 20k-block QP / base64 1.1 MB: cold ~70 ms, reopen ~1 ms. The corpus has 1 such .doc
(of 5,355 Word files).

Measured (.txt, sidecar forced): largest real txt 4.6 GB / 6.9 M blocks — cold 5.7 s, reopen 101 ms,
60-block window 0.35 ms avg; synthetic 37 MB / 1 M blocks — cold 311 ms, reopen 15 ms, window 0.24 ms.
Corpus sample (largest 200 + random 300 of 11,276 txt): 0 crashes; windows-1255 234, UTF-8 201,
7-bit 44, UTF-8 BOM 18, UTF-16 LE BOM 3.

**Compact sidecar (format 6, 2026-11-03)**: no per-block table. The index keeps one `MarkupSpanAnchor` per
~64 KB of text (`AnchorSpanBytes`): a `MarkupBlockScanner` snapshot (`MarkupScanState`: the open block - index,
start, stack id, text length so far - plus the live element stack as an interned stack + its tags' lengths, the
unpushed / table depths, two flags) taken where the scanner holds only text-level state - between two fed pieces, or (.txt,
format 27) by the scanner itself at the first block start past the span
(`IsAtSpanPoint`: no tag, comment, raw text, pending CR or half a code unit); MHTML adds the decoder resume points of
the snapshot position and of the open block's start. Anchor 0 is a fresh scan from the text's start. Besides the
anchors: text-length totals per 64 blocks (scroll weights; exact once a span is scanned), the interned stacks, the
headings (Elias-Fano blocks, levels, texts deflated), the head CSS. A block's start / end / text length / stack /
resume point: `MarkupCompactBlockTable` rescans its span with the same scanner seeded from the anchor (8 spans
cached, LRU). The index pass hands finished blocks off into the groups (no per-block lists even while building).
**.txt is fed in fixed 64 KB pieces** (after the 128 KB detection sample) by both the pass and the rescans: a line
over 64 KB splits at the first space the per-byte path sees, and where that path starts depends on the piece
boundaries, so a rescan must see the same boundaries (the pass now reads full pieces even from a trickling stream).
Golden dumps (every block's HTML, headings, search hits, reopen from the sidecar) byte-identical before/after for 11
files: real Otzaria books (UTF-8 44 MB, the same text as windows-1255 19 MB and UTF-16 39 MB), the edge-case and
Shift_JIS long-line fixtures, synthetic UTF-16 BE, synthetic MHTML 20k and 300k blocks (QP + base64), Firefox MHTML.

Measured 2026-11-03 (Release net10, idle priority, 2 cores; shared box, +-20 %):

| file | sidecar before (v5) | after (v6) | % of file | reopen before / after | first window | random block median / p90 before -> after |
|---|---|---|---|---|---|---|
| real UTF-8 .txt 44.6 MB, 53,677 blocks | 439,366 B | 59,764 B | 0.13 % | 5 / 12 ms | 0.6 / 1.3 ms | 0.3 / 0.4 -> 0.5 / 0.7 ms |
| same text cp1255 19.3 MB | 723,710 B | 49,989 B | 0.26 % | 20 / 34 ms | 7.5 / 17.6 ms | 0.3 / 0.3 -> 0.7 / 1.2 ms |
| same text UTF-16 38.7 MB | 724,504 B | 51,578 B | 0.13 % | 6 / 14 ms | 0.6 / 2.0 ms | 0.3 / 0.4 -> 0.9 / 1.4 ms |
| synthetic MHTML base64 18.7 MB, 300k blocks | 1,513,976 B | 3,197 B | 0.017 % | 8 / 2 ms | 4.7 / 22 ms | 0.8 / 1.5 -> 3.6 / 5.5 ms |
| synthetic MHTML QP 17.3 MB, 300k blocks | 1,513,976 B | 2,875 B | 0.017 % | 13 / 11 ms | 3.1 / 2.9 ms | 1.5 / 1.8 -> 2.8 / 5.2 ms |

**Span rescans run lazily, MHTML anchors every 16 KB (2026-11-03, same format 6).** The v6 table above measured the
first window once per process (JIT included: the base build showed 22 ms on the same first call too). Best-of-15
reopens with TieredCompilation=0, A/B in the same minute against a worktree at b20507f, synthetic MHTML base64 300k:
first window 0.85 ms (v5) / 3.5 ms (v6) / 0.94 ms (now); random block median 0.81 / 4.06 / 1.27 ms (QP: 0.71 / 3.55 /
1.05 ms). Cause: every first touch of a span rescanned the whole 64 KB span (~2.5 ms of decode + tag-heavy scan at
~25 MB/s) even when the window needed its first 40 blocks; the 0.8 ms common to all three is the reopen of the file
handle + render. Fix: `MarkupSpanRescan` keeps the span's scanner (and MHTML decoder) alive and feeds the pass's own
pieces only until the asked-for block is complete (its next block started), resuming there on the next ask; MHTML
anchors every 16 KB (`WebArchiveAnchorSpanBytes`; .txt spans stay 64 KB, its anchor at the first block start past each - format 27). Sidecar 3,197 -> 3,359 B
(base64) and 2,875 -> 3,045 B (QP): the anchors compress to ~0.8 B per KB of text. Golden dumps byte-identical for
the 11 files. Older v6 sidecars still read (anchors are stored), with 64 KB spans.

**Search and windows read each byte once (2026-11-03).** `ReadText` used to read (MHTML: decode again from the first
block's resume point, in 64 KB reads) the very bytes the span rescans had just read and decoded to find the blocks'
bounds. Now `MarkupSpanRescan` hands every piece it feeds its scanner to a `WordIndexByteRing` owned by the table
(64 KB, grows to 4 MB; one contiguous range), `ReadText` scans the blocks in order and copies their text from the ring;
it reads only when the bounds were known from an earlier scan and the bytes are no longer held. Full search over a
reopened index (no span scanned yet), synthetic 20k, batches of 50 and 500, bytes read / file size: .txt (7 encodings)
2.00x -> 1.00x; MHTML quoted-printable 3.46x -> 1.18x, base64 3.21x -> 1.09x (what is left is the rescans' 4 KB
encoded pieces running past each 16 KB anchor, read again by the next span). `--text` / `--mhtml` check it
(`SearchReadsOnce`). Golden dumps byte-identical on 9 markup files (edge cases, Shift_JIS long line, search-v1,
synthetic .txt utf8 / cp1255 CR / UTF-16 BE 20k, synthetic MHTML QP / base64 20k, Firefox MHTML).

On the real books **the headings are ~90 % of the sidecar** (14,525 headings = 46.7 KB; 6,521 long ones = 53.7 KB):
the outline's own text, deflated. Anchors are 2-4 KB, the weights 1-2 KB. At 256 KB spacing the anchors were 4x
smaller but an MHTML random block cost 17-30 ms median (the scanner rescans ~25 MB/s of tag-heavy HTML), so 64 KB.

Open: a Word table as one block is not
bounded (one huge table = one big block); EstimatedTextLength counts bytes (UTF-8) or units (UTF-16).
## RTF (Rtf/, 2026-10-28)

.rtf behind the same `IWordWindowedDocument` contract. Detected by the `{\` signature (any extension).
RTF is plain bytes, so like .fodt the file itself is the random-access view: no checkpoints.

- **One streaming pass** (`RtfParser` + `RtfRandomAccessIndexBuilder`): a byte-level tokenizer with a
  group-state stack; no document model. Blocks: a paragraph ends at `\par` / `\sect` outside a table; a
  table row (`\trowd` … `\cell` … `\row`) is one block (`TableRow`, like .doc rows — a whole table would
  be unbounded). A block's range starts right after the previous terminator (or after the last header
  group at the root), and the parser's **group-state stack at that point is stored with it** (plain
  `RtfGroupState` structs as bytes, interned: the 300k-block synthetic has 25 distinct stacks, the
  largest real file 6). A window restores the stack and parses only its own bytes — a block that ends
  inside a group (`{\i … \par}`) and the next one that starts with the `}` both render right.
- **Header tables** read once by the pass into the index (`RtfDocumentTables`): fonts (name, `\fcharset` /
  `\cpg` / name suffix → code page), colors, paragraph styles (name + `\outlinelevel`), list table +
  overrides (only for counting; labels are stored per block), note formats, `\ansicpg`, `\deff`.
  In a window the header destinations are skipped.
- **Text**: 8-bit text and `\'hh` decode through the run's code page — set by `\f` from the font's
  charset (LibreOffice: only `\f`, not `\af`, changes it), `\plain` → the `\deff` font's, `\rtlch` →
  1255 when `\ansicpg1255` (LibreOffice). Bytes are decoded per run so double-byte code pages work;
  runs of `\'hh` are gathered in one go (Hebrew is written that way). `\uN` + `\ucN`: N chars skipped,
  where a byte, a `\'hh`, a control word and `\binN` + data each count one and a brace ends the skip
  (RTF 1.5 spec). Code pages come from `CodePagesEncodingProvider` (net10) / the framework (net48).
- **Fonts / RTL**: `\f \fs \b \i` and `\af \afs \ab \ai` go to the Latin or complex-script slot by
  LibreOffice's run-type rule (after `\rtlch`, or `\ltrch` then `\rtlch` → complex). A run's slot is
  picked by its characters' script (Hebrew/Arabic → complex) — but a complex slot never set since
  `\plain` falls back to the Latin value, because RichEdit writes Hebrew with `\f`/`\fs` only (our
  choice, not from a source). `\ql`/`\qr` are physical sides: Hebrew paragraphs in the 115 real files
  are `\rtlpar\qr` 2,147 times vs `\ql` 3, so `\qr` in an RTL paragraph is the start side (corpus
  evidence; the spec is silent). `\li`/`\ri` physical, `\lin`/`\rin` logical (preferred when given).
- **Lists**: labels counted at index time from `\listtable` / `\listoverridetable` (`\levelnfc` →
  LibreOffice's getNumberFormat map, `\leveltext` first char = length, placeholders at `\levelnumbers`
  positions, `\levelnorestart`, `\lfolevel` start-at once per override); when the paragraph carries
  `\listtext` / `\pntext` (Word's flat label) that text is rendered instead and no label is stored.
- **Notes**: `{\footnote …}` inline; `\ftnalt` → endnote; auto-numbered when the body had `\chftn`
  since the previous note (else a custom mark: number 0, label "*"), per kind, in body order,
  formats from `\ftnn*` / `\aftnn*` (default decimal for both — the spec is silent on the endnote
  default), `\ftnstart` / `\aftnstart`. The reference `<sup class="note-reference">` is written where
  the note group ends; the body is a `WordDocumentNoteHtml` with the block; note text is not counted
  in the block's text length or heading text.
- **Headings**: `\outlinelevel` 0-8 on the paragraph, else the style's (`\outlinelevel` in the style
  sheet or a "heading N" name); `\outlinelevel9` = body text.
- **Skipped** (whole group, fast brace scan honouring `\bin`): every LibreOffice DESTINATION we don't
  render (header/footer, info, bookmarks, fldinst, pict data, themedata, datastore, …) and any `\*`
  destination we don't know. Pictures / objects / equations → `[image]` / `[object]` / `[equation]`.
  `\upr` shows its `\ud` half. Fields show `\fldrslt`. Nested tables: `\itap`, `\nestcell`, and the
  `\nestrow` inside `{\*\nesttableprops}` (its `\trowd`/`\cellx` are not applied to the outer row).
- **Audit** (`--rtf-audit`, and the corpus pass): control words outside skipped destinations that the
  reader does not act on; each ignored one is listed with its reason in `RtfFormattingAudit.IgnoredByDesign`.
  The 115 readable real RTF files on the dev machine (118 listed; 3 OneDrive placeholders): 0
  crashes, 0 unhandled, 0 first windows that look mis-decoded (Latin-1 letters where Hebrew was meant).
- **Measured** (busy machine, JIT warm): largest real file 6.8 MB / 15,110 blocks — index pass
  ~105-150 ms, sidecar cold open 140-175 ms, reopen 17-20 ms, 40-block window in the middle 14 ms.
  Synthetic 23 MB / 300,016 blocks: full index 230-330 ms (parser alone ~135-200 ms), sidecar cold
  open ~410 ms, reopen ~46 ms, random 40-block windows <= 9 ms.
- **Not done**: paragraph borders/shading, tab stops, cell merges (`\clmgf` / `\clvmgf`), row heights
  and table borders, hyperlink targets, style
  formatting not repeated in the paragraph (Word always repeats it), `\pn` (Word 6) numbering without
  `\pntext`, Shift-JIS lead bytes that are `\`/`{`/`}`, the Chicago note format (from memory).

## Format support limits (corpus pass 2026-10-28)

- Not supported, precise NotSupportedException: HTML saved as .doc, encrypted .doc/.docx/.odt (Word 6.0/95 is read
  since 2026-11-17, Word for Windows 1.x/2.0 since 2026-11-18, Word 2003 XML is translated - below).
- **Live demo check of every format (2026-10-28):** .odt (121,650 blocks), .fodt, .rtf, .txt (ToratEmet),
  .mhtml and .docx all pass liveCheck.mjs. **Speed gap:** a cold .odt open shows text only after the
  whole index is built (2.6 s on the 121k-block sample) — .odt has no on-demand index like .docx yet.
- **Word 6.0 / 95 .doc (read since 2026-11-17).** Version branches in the DocBinary reader, as LibreOffice's ww8 filter
  takes them (no Microsoft spec exists; every fact below was read in LibreOffice master, ww8scan.cxx / ww8par*.cxx /
  ww8struc.hxx / sprmids.hxx):
  - FIB (WW8Fib ctor, IsSevenMinus): ccpText..ccpHdrTxbx at 0x34..0x50 (ccpMcr at 0x40 counts in the story order, GetBaseCp),
    fc/lcb pairs 0..37 from 0x58, then pnChpFirst / pnPapFirst / cpnBteChp / cpnBtePap at 0x18A..0x190 and pairs 38..61 from
    0x192 - the same pair indices as Word 97. No table stream: the WordDocument stream holds the tables (and pictures).
  - Text: piece fcs are plain offsets; all pieces are UTF-16 when the FIB's fExtChar is set, else 8-bit (WW8Cp2Fc). 8-bit text
    is in the code page of its font's character set (ReadPlainChars -> GetCurrentCharSet; an ANSI font is "don't know",
    GetFontParams #i52786#, then the language). FastDocView picks ONE code page per document (first font with a non-ANSI
    single-byte charset, else the FIB lid's code page, else cp1252) - hand-rolled tables for cp874 and cp1250-1258.
  - Sprms: one-byte ids, sizes from GetWW6SprmSearcher (unknown ids are variable), wIdent 0xA697-0xA699 make 111-113 2-byte
    font codes (patchCJKVariant / Read_AmbiguousSPRM), else 111-116 are the right-to-left bold, italic, font, language,
    colour, size; 64 is the right-to-left paragraph. `DocBinaryWord6Sprms` rewrites each Word 6 grpprl as a Word 97 one where
    it is read (FKP pages, style UPXs, Sepx, Clx Prc, Prm0 = the sprm id itself + operand), so the renderer has no version
    branch. 2-byte Word 6 BRCs become Brc80 (WW8_BRC(WW8_BRCVer6)); 10-byte TCs become 20-byte TC80s (ReadDef, bVer67).
  - FKPs: PAPX BX 7 bytes, PAPX length one byte (no Word 97 second length byte), 2-byte bin-table page numbers; a bin table
    shorter than cpnBte is rebuilt from consecutive FKPs (GeneratePLCF). STSH: 8-bit Pascal style names (cp1252, Read1Style).
    Font table: byte length then FFNs (cbFfnM1, flags, wWeight, chs, ibszAlt, 8-bit name in the font's code page).
  - Code page per run (2026-11-17, second pass): `PieceTable.RunUpperHalf` decodes each CHPX run (cut at paragraph ends)
    with its font's character set, else the paragraph style's font, else sprmCLid / the style's language, else the
    document's code page - LibreOffice's GetCurrentCharSet order; the index scan, search and rendering all read through it.
  - Numbering (second pass): `DocBinaryWord6Numbering` counts sprmPNLvlAnm / ANLD / section OLST in the index pass, inside
    the list counter's state (negative keys) so anchors restore it. Outline levels nest under a running level-10
    numbering (tdf150197: 1. 2. 2.1 .. 4.2; LibreOffice shows 4.1 there and its test says it should be 2.1).
  - Checked: `Word6DocumentsTest` (in --fidelity); text equals LibreOffice's text export on Word95, 57843, Word6_sections2,
    Bug50955 (Cyrillic, 74,814 words). Bug51944 (0xA699, fExtChar) needed the UTF-16 rule. The fuzz files crash-7 and
    ofz21168-1 fail with the piece-table error. Open: drawing objects, a real right-to-left Word 6 file to check sprms 64 / 111-116 (ANLD label spacing / fonts: done 2026-11-24, see Word 1.x / 2.0 below).
- **Word 6.0 / 95 Asian double-byte text (2026-11-18).** LibreOffice ww8par.cxx ReadPlainChars (bVer67): a Far East
  build's file sets fExtChar and stores 16-bit units; a unit >= 0x3000 is a double-byte character (high byte lead, low byte
  trail) in the run's CJK code page (GetCurrentCJKCharSet: run / style font, else language), any other unit its low byte in
  the 8-bit code page; 8-bit bytes go through Custom8BitToUnicode, which falls back to cp1252 for undefined bytes. Here the
  CP model stays one character per CP: 16-bit units map 1:1; 8-bit double-byte text (a run whose font charset is 128 / 129 /
  134 / 136) puts the character on the lead byte's CP and a NUL on the trail's (render and search drop unhandled control
  characters; a trail byte is >= 0x40, never a mark). Tables: per code page a 64K char table built once from
  CodePagesEncodingProvider (net10) / the framework (net48). Checked: ooo17498-1..4, ooo8726-1 equal LibreOffice's text
  export with white space removed; a cp932 8-bit fixture built from Word6.doc renders and is found by search.
- **Word for Windows 1.x / 2.0 .doc (read since 2026-11-18).** A further version branch, all from LibreOffice master
  (ww8scan.cxx / ww8par2.cxx / ww8par6.cxx / styles.cxx, eWW1 / eWW2):
  - No compound file: wIdent 0xA59B / 0xA59C (Word 1) or 0xA5DB (Word 2) at offset 0 (GetFIBVersion); the opener sends
    them to the .doc reader and the whole file is the WordDocument stream (`DocBinaryWord2FileStream`, a view per reader).
  - FIB (WW8Fib ctor): the Word 6 rglw (ccpText at 0x34), then 6-byte fc/lcb pairs (Readcb: 2-byte lcb) from 0x58 in the
    Word 97 order; Word 1 has fcPrEnvPort only (no fcPrDrvr / fcPrEnvLand), so its pairs from there are two behind.
    Word 2: pnChpFirst / pnPapFirst / cpnBteChp / cpnBtePap at 0x13E..0x144; Word 1: the counts at 0x136 / 0x138.
    Never UTF-16. A FIB lid below 999 is a country code (GetFIBCharset), not a language.
  - Clx: the Pcdt length is 2 bytes (OpenPieceTable). Sed 6 bytes, Sepx length 1 byte (WW8PLCFx_SEPX).
  - FKPs (NewFkp, WW8FkpSizeTabVer2 = 1, 1): PAPX = length in words, stc (1 byte), PHE (6), grpprl; CHPX = a Word2CHPX
    (ReadWord2Chpx) turned into sprms as ChpxToSprms does: the bold .. vanish bits as 128 + bit toggles, ftc / kul / lid /
    ico / hps / hpsPos only when their fs flag is set (plus fSpec and fcPic, which ChpxToSprms drops).
  - Sprms: GetWW2SprmSearcher sizes; `DocBinaryWord2Properties` rewrites them as Word 6 ones (paragraph ids kept, PIstd
    widened, character 60-77 +25, section 115-145 +25, table 146-164 +36 = ww8par2.cxx:1706-1730), then the Word 6 path
    makes them Word 97. Dropped as LibreOffice drops them: 12 / 13 / 18 and the picture 94-99. Since 2026-11-24 also read
    (below): the right-to-left 80-86, 50 and 20.
  - Style sheet (ImportOldFormatStyles): cstcStd, then names / CHPXs / PAPXs by slot, then iMac (next, base) pairs; slot n
    is style code (n - cstcStd) & 255 and a paragraph's istd is that code; base 222 = none; built-in ids from
    GetCanonicalStiFromStc (254 .. 246 = Heading 1 .. 9). Fonts (WW8Fonts, eVersion <= eWW2): cbFfnM1, weight, chs, name.
  - Right-to-left Word 2 (2026-11-24). Word2CHPX (ww8struc.hxx:59-102; ReadWord2Chpx ww8par2.cxx:4132-4274): byte 1 bits
    0x10 fBoldBi, 0x20 fItalicBi, 0x40 fBiDi; byte 2 bit 0x80 fsIcoBi; byte 3 bits 1 / 2 / 4 fsFtcBi / fsHpsBi / fsLidBi;
    icoBi at 11, ftcBi 14, hpsBi 16, lidBi 18. They become Word 6 111 / 112 (toggles like fBold), 113 / 116 / 114, and the
    run's colour for icoBi when the run is right to left (Word 97 has one colour). LibreOffice's ChpxToSprms
    (ww8par2.cxx:4090-4127) writes fsFtcBi (the flag) as the font and two bytes for the one-byte sprm 85 - not copied.
    fBiDi has no Word 6 sprm: `DocBinaryWord2Properties.RightToLeftRun` (250, unused by Word 6) carries it to sprmCFBiDi
    for Word 2 files only. Sprms 80-86 (GetWW2SprmSearcher ww8scan.cxx:164-171, GetWW2SprmDispatcher ww8par6.cxx:5761-5767):
    80 / 81 / 82 / 83 / 85 the same way, 84 the text colour (LibreOffice Read_TextColor), 86 sprmCFBiDi, 87 (diacritics'
    colour) dropped. Paragraph sprm 50 is "sprmPFBiDi pap.fBiDi" in GetWW2SprmSearcher (ww8scan.cxx:137; the dispatcher's
    comment says sprmPFLocked, copied from Word 6, and reads nothing) -> the Word 6 right-to-left paragraph (64).
    A right-to-left run's 8-bit text is decoded in the code page of its ftcBi font, else of lidBi, before the Latin font
    rule (a Hebrew Word 2 run keeps its Latin ftc). LibreOffice decodes it by the Latin font (GetCurrentCharSet).
  - Word 2 line spacing (sprm 20, 2 bytes: GetWW2SprmSearcher ww8scan.cxx:107; antiword prop2.c iGet2InfoLength gives it 1,
    which cannot hold a twips value). The Word 6 binary format document (Microsoft, 09/03/94, "sprmPDyaLine (opcode 20)
    moves a 4 byte LSPD ... lspd.dyaLine and lspd.fMultLinespace ... When lspd.fMultLinespace is 0 ... positive AT LEAST
    ... negative EXACTLY"): Word 2 stores only dyaLine (Word 2's choices were auto / at least / exactly; multiple spacing
    came with Word 6), so it becomes LSPD { dyaLine, 0 }. LibreOffice never applies it (ww8par6.cxx:4568 wants 3 bytes for
    eWW2, then would treat it as a multiple). No Word 2 file in test-data has sprm 20 (FKPs and style sheets scanned).
  - Pictures, Word 2 and Word 6 (2026-11-24): the PIC (Word 6 binary format document, Picture Descriptor; ww8graf2.cxx:445
    "Only the first 0x2e bytes are the same between version 6/7 and 8+") then the data at cbHeader in the WordDocument
    stream (Word 2: the file). mm 99 = a bitmap (bm = Windows BITMAP at 0xE): one plane at 1 or 24 bits per pixel is served
    as a .bmp (rows flipped, padded to 4 bytes; 1 bit black on white); LibreOffice skips every mm 99 picture
    (ww8graf2.cxx:413). mm 94 / 98 name a linked file (ww8graf2.cxx:245-257): "[image]". Any other mm is a Windows metafile
    (LibreOffice ReadWindowMetafile, ww8graf2.cxx:268): its box at (dxaGoal - crops) x mx and (dyaGoal - crops) x my, as a
    WMF blip keeps its box in every format here.
  - Word 6 / 95 ANLD labels (2026-11-24; ANLV = ww8struc.hxx:620-651 WW8_ANLV, the Word 6 binary format document's ANLD
    table): fSetBold / fSetItalic / fSetSmallCaps / fSetCaps (byte 3 bits 0x10..0x80) say fBold / fItalic / fSmallCaps /
    fCaps (byte 4 bits 0x08..0x40) decide; fSetStrike / fSetKul (byte 4 bits 1 / 2) for fStrike (0x80) / kul (byte 5 low 3
    bits); ico (byte 5 high 5 bits, 0 = auto: the mark's colour); ftc at 6 (0xFFFF / 0x8001 in every real file = none: only
    a font in the table applies); hps at 8 (0 = auto); fPrevSpace (byte 4 bit 4) = one space before the label. Spacing:
    dxaIndent (12) "width of prefix text", dxaSpace (14) "minimum space between number and paragraph" -> the Word 6 legacy
    level layout already used for Word 97 fWord6 levels and w:legacy (`WordListLabelLegacy`); without fHang (byte 3 bit 8)
    the paragraph's hanging indent does not place the text (LibreOffice SetBaseAnlv ww8par2.cxx:546-554: fHang hangs the
    label by |dxaIndent|, else dxaIndent is only the label-to-text distance). LibreOffice applies none of the label's
    character formatting (only ftc, for symbol bullets: ww8par2.cxx:577-578). The ANLV is the section OLST level for
    outline levels when there is one, else the ANLD - the same one that counts (`DocBinaryWord6Numbering.LabelLevelOf`).
  - Word 16 is no reference here: it refuses to open Word 2 and Word 6 files on this machine (File Block, 0x800A18A0),
    and saves neither. Fixtures are patched copies of word2.doc and tdf150197 (`OldWordFormattingTest`, in --word6 /
    --fidelity). word2.doc's lcbSttbfFfn is 0 (LibreOffice: "font table is broken", ww8scan.cxx:7222): its fonts are read
    by neither reader; the fixture gives the table its 40 bytes.
  - Checked: `Word6DocumentsTest.RunWord2` (in --fidelity and --word6): text equals LibreOffice's text export on word2.doc,
    ooo2535-1-WW2.doc, ooo40683-1-WW1.doc; bold / italic runs as in its .fodt (ooo2535: 43 bold spans here, 41 there - the
    same text split differently); the damaged ww5/pass files open or fail as damaged.
- Malformed XML in any part → InvalidDataException naming the part (LibreOffice opens some of these,
  e.g. math-malformed_xml.docx, with a recovering parser — not done here).
- Malformed XML: see "Malformed XML (repair mode)" below — .docx keeps the content before the
  first error; .odt/.fodt content.xml/styles.xml still fail with InvalidDataException naming the part.

## Malformed XML (repair mode, 2026-10-28)

What LibreOffice does (read in source, master + libxml2 2.15.4 from download.lst):
- sax/source/fastparser/fastparser.cxx: libxml2 push parser, options only `XML_PARSE_NOENT |
  XML_PARSE_HUGE` — **no XML_PARSE_RECOVER**. libxml2 parserInternals.c `xmlCtxtVErr`: a fatal
  error with `recovery == 0` sets `disableSAX = 1`, so no event follows it; `xmlParseChunk` returns
  the error and fastparser throws SAXParseException.
- .docx (sw/source/writerfilter/ooxml/OOXMLDocumentImpl.cxx `resolve`): the SAXException is
  rethrown unless `SfxObjectShell::IsContinueImportOnFilterExceptions` (sfx2 objmisc.cxx) — the
  user approved the repair prompt (or repair mode is on). Then the document keeps what was imported
  before the error. Without approval the load fails: ooxmlimport.cxx testMathMalformedXml asserts
  the component is null.
- .odt/.fodt (sw/source/filter/xml/swxml.cxx ReadThroughComponent): a SAXParseException in
  styles.xml / content.xml is ERR_FORMAT_FILE_ROWCOL — the load fails (odfimport testForcepoint108,
  uiwriter testThreadedException assert failure). meta.xml / settings.xml errors are warnings.
- Error classes (libxml2 parser.c 2.15): mismatched end tag XML_ERR_TAG_NAME_MISMATCH, duplicate
  attribute xmlErrAttributeDup, undeclared entity xmlHandleUndeclaredEntity (fastparser's getEntity
  callback returns only predefined/char entities and userData != ctxt, so DTD-declared entities are
  never looked up), illegal character, premature end — all XML_ERR_FATAL: everything stops there.
  (With XML_PARSE_RECOVER, which LibreOffice does not set, an end tag closes the innermost open
  element whatever its name — xmlParseEndTag2 — and duplicate attributes are reported but parsing
  goes on.)

What we do:
- Strict XmlReader / XDocument parsing stays the normal path, unchanged. Only when it throws
  XmlException is that block / note / part re-read by `WordDocumentXml.LoadUntilFirstError`: the
  tree of every node delivered before the first error, open elements closed there. Same reader
  settings (DtdProcessing.Ignore — nothing external is ever fetched or expanded).
- Applies to .docx body blocks, notes, styles, theme, settings, numbering. ODF since 2026-11-16: see below.
- The body / notes scanners step over `<!DOCTYPE … [internal subset]>` (DocxDocumentTypeDeclarationSkipper);
  it was taken for an unterminated comment, which swallowed the body.
- Differences from LibreOffice: (1) recovery is per block — LibreOffice drops everything after the
  first error in the part, we drop the rest of the failing block only (knowing the part-wide first
  error needs a whole-part strict parse at index time); the same per w:num / w:abstractNum of numbering.xml and per style; (2) text in the same text node before an
  undeclared entity is lost (XmlReader throws for the whole node; libxml2 delivers the characters
  before '&'); (3) we open without a repair prompt.
- Corpus: math-malformed_xml.docx, tdf165348_broken_package.docx, ExternalEntityInText.docx and
  clusterfuzz POIXWPFFuzzer-6733884933668864.docx (theme1.xml) now open. Speed on well-formed input:
  index build / scanner on the 87 MB sample within run-to-run noise (scanner 187–233 MB/s both).

### ODT / FODT malformed XML (2026-11-16)

LibreOffice fails the whole .odt on a content.xml / styles.xml error (swxml.cxx above); we now keep what precedes it,
as for .docx:
- The body scanner (OdtBodyBlockScanner) keeps one name hash per open frame and checks every end tag against it: a
  mismatched end tag (libxml2 XML_ERR_TAG_NAME_MISMATCH, fatal) stops the scan (`IsMalformed`). A body cut short ends
  the same way (no `</office:text>`). Both keep the blocks complete before the break (`KeepCompleteBlocks`, now also
  when none is complete) and set `OdtRandomAccessIndex.HasUnreadableRest` (index format 19): the document then has one
  more block, the render guard's "could not be read" placeholder. Frames seeded at a span anchor have no name (0) and
  are not checked; span rescans never pass the cut, which is the index's last block end.
- Errors the byte scanner does not see (an illegal character, a duplicate attribute) are left to the per-block parse,
  as in .docx: the block keeps the content before its error.
- styles.xml keeps the styles before its error (unchanged). In a .fodt the same error precedes office:text, so nothing
  can be kept: a clear "not well-formed before the office:text body" error.
- Harness: `--odt-malformed` (six cases x .odt / .fodt x in memory / sidecar / on demand).

## Word XML formats: Flat OPC and Word 2003 XML (2026-11-16)

Both are sniffed from the root element (WordWindowedDocumentOpener.DetectFormat: pkg:package in
http://schemas.microsoft.com/office/2006/xmlPackage; w:wordDocument in http://schemas.microsoft.com/office/word/2003/wordml),
never the extension (Tika's Word 2003 sample is named .doc). LibreOffice reads Word 2003 XML through an XSLT filter
(filter/source/xslt/import/wordml/) and has no Flat OPC import for Writer (oox filterdetect.cxx looks only inside zips).

- Flat OPC (`Docx/DocxFlatPackageStream`): the file is shown to the unchanged .docx reader as a zip of STORED entries.
  One byte-scanning pass at open finds each pkg:part (pkg:name, pkg:contentType) and the byte range of its pkg:xmlData
  content or its pkg:binaryData base64 text (characters counted for the decoded size). A stored entry's data is then a
  window onto the file itself (so the index's offsets are file offsets and every read is windowed as for a stored .docx
  part); a binary part is decoded from base64 only when a read reaches it (the last one cached). Local headers, the
  central directory and a [Content_Types].xml from the parts' content types are synthesized. UTF-8 only.
- Word 2003 XML (`Docx/Word2003PackageStream` + `Docx/Word2003XmlTranslator`), windowed since 2026-11-19 (until then the
  whole file was translated into a .docx package beside the sidecar before the first paint):
  - Open: one byte pass (`Word2003SourceScanner`: vectorized sequence search for six tags, no XML parse) finds the
    body's byte range, every w:binData (name, base64 range, decoded length), every w:hlink w:dest, and whether the body
    holds w:footnote / w:endnote. The header trees before w:body (w:styles, w:lists, w:docPr, w:fonts/w:defaultFonts:
    small) are translated into styles / numbering / settings; [Content_Types], the relationships (one per link target
    and picture, ids in file order, then frozen) and the media parts (base64 ranges decoded on read) are laid out as a
    virtual stored zip (`DocxVirtualPackageStream`, shared with Flat OPC). Decide + Open make one pass (cached by path,
    length, time).
  - document.xml / footnotes.xml / endnotes.xml are derived entries (zip method 0xF003, no data): the .docx index pass
    pulls them through `IDocxDerivedPartSource` (`DocxEntryInflationCursor`), and the readers' views come from it
    (`DocxEntryInflation.OpenView`). `Word2003BodyBlockSplitter` cuts the body into its elements (looking through
    wx:sect / wx:sub-section) by bytes; each block is translated on its own by an XmlReader fragment (the root's
    namespaces as context) into one XmlWriter whose root start tag is the part's prefix, so a block's bytes are the same
    whether translated in the index pass or later from a checkpoint. A checkpoint (block offset in the file, offset in
    the translated part) is recorded every 64 KB of output and saved in the sidecar as a deflate checkpoint with no
    window; a window translates from the nearest one (at most ~64 KB). Note ids = block offset + 1, 2, ... (no state
    carried between blocks); a notes part translates only the blocks whose bytes hold that note tag.
  - Measured (big-2003-v1.xml: the 87 MB-body sample saved by Word as wdFormatXML, 91 MB, 123,007 blocks; machine busy,
    numbers vary 2x): open pass 93-230 ms, first paint with the pass cached 161-172 ms vs the .docx 139-144 ms; cold first
    paint 0.4-0.7 s vs the .docx 0.3-0.7 s in the same runs; a window at 3/4 of the file 10-25 ms (the .docx 20 ms); the
    rest of the index 7.6 s vs 3.1-3.6 s for the .docx (every block goes through XmlReader + XmlWriter). Before: the whole
    translation ran before the first paint.
  - Malformed: a block that fails to parse is closed where it broke and ends the part (as the whole-file translation
    did). UTF-8 only; files over 1 GB are refused (note ids are ints).
  Mapping (LibreOffice wordml2ooo*.xsl and Word's own .docx save of the same document): wx:sect / wx:sub-section /
  wx:pBdrGroup unwrapped, other wx: dropped; w:listPr/w:ilfo -> w:numPr/w:numId; w:lists/w:listDef/w:list/w:ilst/w:lsid/
  w:plt/w:nfc -> w:numbering/w:abstractNum/w:num/w:abstractNumId/w:nsid/w:multiLevelType/w:numFmt (MS-DOC codes via
  DocBinaryListDefinitions); w:footnote / w:endnote inline in the run -> a reference + the note in its own part (ids from
  the block's offset); w:hlink -> w:hyperlink (external relationship per target, w:bookmark -> w:anchor); aml:annotation
  bookmarks -> w:bookmarkStart/End, insertions unwrapped, deletions / comments / formatting changes dropped; w:binData
  "wordml://..." -> word/media + v:imagedata r:id; hyphenated names to camel case (b-cs, first-line, line-rule, h-ansi),
  fareast -> eastAsia, vmerge -> vMerge, on/off -> 1/0; w:defaultFonts -> styles docDefaults; xml:space="preserve" on
  every w:t (the 2003 root's attribute is not inherited by a separate part); picture bullets: w:listPicBullet /
  w:listPicBulletId -> w:numPicBullet / w:numPicBulletId (w:lvlPicBulletId keeps its name), its w:pict's w:binData ->
  word/media with word/_rels/numbering.xml.rels naming the pictures (LibreOffice wordml2ooo_list.xsl:255-267 reads the
  same w:listPicBullet/w:pict/w:binData and v:shape style as a list-level-style-image).
- Check (`--word-xml`; `--word2003-big file.xml [file.docx]` times a big file): test-data/word-xml (made by Word: make-word-xml-fixtures.ps1, SaveAs2 19 / 11, PDF by
  ExportAsFixedFormat). `Word2003WindowedTest`: the 2003 fixture's body repeated 600 times (6,600 blocks, 1,200 notes):
  shuffled windows and notes read on demand / from a built sidecar / reopened equal the in-memory read, search and
  GetText find every copy. The Flat OPC file renders exactly as the .docx (in memory, sidecar, reopen, on demand); the 2003
  file has the .docx's text, formatting, list labels, notes, table, link and picture (Word's PDF text, pdftotext, has the
  same lines); the picture-bullet fixture (make-picture-bullet-fixture.ps1) draws the same two picture labels as its
  .docx. Remaining differences against the .docx come from what 2003 XML cannot hold: theme colours (a literal
  colour instead), Word 2010 ligatures, the picture's DrawingML extent (150 pt vs 149.98 pt).

## Word fidelity pass (.docx, branch work/oxpt-ideas, 2026-10-28/29)

Ideas taken from Open-Xml-PowerTools (MIT, read only) and re-checked in ECMA-376, [MS-OI29500], LibreOffice
writerfilter/dmapper and Word 16 (COM / PDF export of synthetic files). Regression checks: `FastDocView.Tests
--fidelity` (DocxFidelityTest*.cs, seconds).

- **Toggle properties** (b, bCs, i, iCs, caps, smallCaps, strike, emboss, imprint, outline, shadow, vanish) are kept per
  style layer (`WordToggleLayers`): last value wins inside a basedOn chain, table / paragraph / character styles XOR,
  docDefaults on stays on, direct formatting absolute (Word 16). dstrike and webHidden are not toggles.
- **Script choice**: a run with w:rtl or w:cs uses cs font / szCs / bCs / iCs for all its text; without them ascii /
  sz / b / i, even for Hebrew letters and in a bidi paragraph (Word 16 PDF). East Asian characters use the East Asian
  font slot (`WordEastAsianText`, one path for .docx / .doc / .odt; classification shared with the SmartArt measuring code,
  `DocxDrawingTextFonts.EastAsianScriptOf`): Han, kana, Hangul, CJK punctuation and full-width forms take rFonts eastAsia /
  eastAsiaTheme in every run, w:rtl and w:cs runs too; `w:hint="eastAsia"` also moves Latin-1 punctuation / symbols (not
  its letters, not U+00AB), U+02B0-U+04FF (spacing modifiers, Greek, Cyrillic) and U+2000-U+2E7F, but only in runs without
  w:rtl / w:cs. .doc: sprmCRgFtc1 (0x4A50), sprmCIdctHint (0x286F, 1 = East Asian; ww8par6.cxx Read_IdctHint), STSHI ftcFE
  as the default (ww8par2.cxx:3727). ODT: style:font-name-asian; Word's ODT export drops the hint. RTF: Word's own output is
  already split by script (\dbch\afN). Measured: test-data/word-east-asian (Word 16 PDF per character, pdf-fonts.py),
  `--east-asian-font`. LibreOffice agrees (scriptchangescanner.cxx: WEAK characters follow ScriptHintType::Asian, tdf#163660
  Asian characters keep the Asian font inside right-to-left runs). Only the HTML changes; GetText / search are untouched.
- **Underline / strike**: lines are drawn on the runs, never on the paragraph (a child cannot remove a parent's line);
  .docx draws the underline on text pieces: not under the spaces ending the paragraph (unless compat ulTrailSpace),
  "words" skips spaces, a bare `<w:u/>` draws nothing; dstrike = double line-through on its own element.
- **Lists**: lvlOverride/lvl, numStyleLink, lvlRestart, isLgl, suffix (tab / space / nothing), label = mark rPr + lvl
  rPr; hebrew1 = Word's letters without geresh, cycling after 392. pPr/rPr formats the mark only (label, empty
  paragraph height).
- **Shading** w:shd patterns mixed as LibreOffice CellColorHandler; highlight wins over run shading.
- **w:sym** keeps its font (U+F0xx). **Links**: w:hyperlink (r:id / anchor), HYPERLINK fields (also across
  paragraphs: the index stores the fields open at each block start, format 7) and fldSimple; only http(s), mailto
  and #bookmark become `<a>`; bookmarks render as element ids.
- **Tables**: tblStylePr conditional formatting chosen and layered as LibreOffice DomainMapperTableHandler (tblLook,
  bands, corners); Word's default-paragraph-style 11/12 pt and left-alignment rule unless
  overrideTableStyleFontSizeAndJustification; deleted rows / cells hidden.
- **Neighbours**: a body block is rendered with the paragraph before and after it (read in the same pass as the
  window) - border groups (pBdr incl. between) and deleted paragraph marks (text joins the next paragraph, which keeps
  its pPr) work across blocks; inside cells / text boxes the siblings are used.
- **Tabs**: stops merge across layers ("clear" removes); the paragraph writes them as `data-tabs` and a ptab as
  `data-ptab`; the page's tab pass lays them out (see "Tab layout" below).
- **A justified paragraph's manual breaks**: its lines up to the last one stand in a block of their own (`justified-lines`, stretched), the rest in
  `after-justified-lines`. The last break is a `<br>` at the first block's end, as every other: a reader of the page counts the paragraph's text by it (the app's
  editor: without it the page's text was one letter short of the file's, and no key typed in such a paragraph was taken). With nothing after the break the second
  block holds the empty last line (next point).
- **The empty line after a manual break that ends a paragraph** (`Html/WordLastLineHtml.cs`; .docx, .doc, .rtf, .odt): the text has a line after the break, and
  the caret stands in it (LibreOffice: frmform.cxx `SwTextFrame::Format_`, itrform2.cxx CH_BREAK). It is a filler `<br class="last-line">`, no character of the
  text. Its height is the paragraph mark's (LibreOffice porlay.cxx `SwLineLayout::CalcLine`, itratr.cxx `SwAttrIter::SeekToEnd`; the flag is set for .docx, .rtf and
  .doc; .odt: the paragraph's own look). It stands in the break's run when the mark's line is as high, so letters typed there take that run's look as in the file; else in a
  span `mark-line` of its own. The span is needed: in Chromium a `<br>`'s own line-height does nothing in standards mode (159 and 131, measured).
  Real Word gives that line the mark's height as well (word-last-line-probe.ps1, Word 16.0.17932, 2026-12-28, Arial, .docx): two lines, a 20 pt break over an 11 pt mark, are 36 pt
  high (single lines: 22.5 and 12.75), an 11 pt break over a 20 pt mark 35.25, over a 30 pt mark 47.25; a 20 pt blank after the break leaves it the mark's (36).
  Not drawn: after a break followed only by a floating shape or a blank (a line of blanks is as the drawing makes it), and in DrawingML shape text.
- **Compatibility** (settings.xml w:compat, `DocxCompatibilitySettings`, read like LibreOffice SettingsTable):
  compatibilityMode (highest valid, absent = 12), doNotExpandShiftReturn (default: lines ending in a manual break
  of a justified paragraph are stretched), autospacing (280 / 100 twips + LibreOffice's first / last / same-list
  adjustments), mode > 14 no space before a paragraph starting with a page / column break, stated mode 11-14 trims
  trailing spaces in table cells, ulTrailSpace. Not handled (no source behaviour found in LibreOffice):
  useNormalStyleForList, doNotUseIndentAsNumberingTabStop, allowSpaceOfSameStyleInTable, doNotSuppressIndentation,
  underlineTabInNumList, forgetLastTabAlignment, useWord2002TableStyleRules - the formatting audit lists them.
- Known gaps: links inside notes do not resolve r:ids (notes have their own rels); trailing-space handling is per
  paragraph end, not per wrapped line; CSS has one dash pattern and no double wave.
- Demo rig ports: FASTDOCVIEW_DEV_URL / FASTDOCVIEW_DEMO_PORT / FASTDOCVIEW_DEMO_URL (defaults 5188 / 5189). On the
  real .docx the liveCheck reload-anchor checks and notesCheck "document has notes" fail on master as well (pre-existing).

## Rendering comparison against LibreOffice's PDF (branch work/word-compare, 2026-10-29)

Reference = LibreOffice headless (`soffice --convert-to pdf`, private `-env:UserInstallation` profile, below-normal
priority) - user's decision; Word COM was tried first and paginating the 40 MB .doc did not finish in 15 minutes.
Scripts (scratchpad, not in the repo): `ref.py` (convert + sample pages + PyMuPDF line runs: bbox, font, size, flags;
pieces of one visual line merged), `--word-compare-page` (harness: blocks holding the sampled lines, written as a
static page at the reference text width), `measure.mjs` (Playwright: per paragraph computed direction, alignment,
dominant font / size / weight / style by letters, line boxes), `compare.py` (match lines to paragraphs by letters;
classes: placement, indent per side relative to the page's least indented paragraph, font family / size / bold /
italic; side-by-side PNGs), `report.py` (HTML report, before / after).

Fixed causes (each with a harness check):
- sprmPJc80 and sprmPDxaLeft80 / sprmPDxaRight80 are physical left / right ([MS-DOC] 2.6.2), sprmPJc and
  sprmPDxaLeft / sprmPDxaRight logical; all were read as start / end, so RTL paragraphs had their indent on the
  wrong side (`DocBinaryBidiTest`).
- sprmCFBoldBi / sprmCFItalicBi were merged into bold / italic; a right-to-left run draws with the Bi set only
  (`WordRunFormatting.EffectiveIsBold`).
- A right-to-left run in a left-to-right paragraph (w:rtl, sprmCFBiDi, \rtlch) is laid out right to left with its
  punctuation (ECMA-376 1st ed. rtl; RTF 1.5 \rtlch): rendered as `unicode-bidi:embed;direction:rtl` - an embedding,
  not a `dir` span (isolate), so consecutive RTL runs keep one right-to-left order.

Known limits of the reference: LibreOffice stops drawing all formatting (underline, bold, list labels) in the .doc
sample from about page 1900; `compare.py` reports differences after such a cliff apart. LibreOffice picks the
complex-script font / size / weight by the characters' script; Word (checked for .docx, LEARNINGS 2026-10-28/29)
by the run's rtl flag - font-family / size differences on Hebrew runs without sprmCFBiDi / w:rtl are that
disagreement until checked in Word.

## List label layout (branch work/indent-parity, 2026-10-29)

Measured per paragraph against LibreOffice's PDF (scratchpad tools lref.py / lmeasure.mjs / lcompare.py: label position,
label-to-text gap, first-line and later-line start, end indent, line height, paragraph pitch, line count; per page the
median start-side shift is removed because the column estimate of a PDF is only good to a few points).

- Shared `WordListLabelHtml`: the label starts at start indent + first-line indent; after a tab suffix the text starts at
  the next stop after the label's position - a custom stop, the start indent when the paragraph hangs, else the next
  default stop (Dop dxaTab / defaultTabStop, 720). The label is an inline-block with that gap as min-width. lvlJc / LVL jc
  end or centre: a zero-width nowrap flex box (flex-end / center) so the label ends at / centres on its position. A label
  wider than the gap pushes the text on (Word would use the following stop; the label's width is not known server-side).
- .doc: the LVL's grpprlPapx (indents, list tab) applies between the style and the paragraph's own sprms (LibreOffice
  ww8par3.cxx applies it at sprmPIlfo; Word writes sprms in ascending order, so Ilfo precedes the indent sprms); grpprlChpx
  formats the label; ixchFollow 0 tab / 1 space / 2 nothing (LibreOffice ww8par3.cxx); sprmPChgTabs(Papx) fill TabStops
  (one operand layout for both, as LibreOffice Read_Tab).
- .docx: the numbering level's w:pPr (indents, tabs) and w:lvlJc are stored with each interned list label (index format 9)
  and applied by the renderer between the style and the direct pPr. Numbering via the paragraph style keeps the style's
  own w:ind (LibreOffice DomainMapper_Impl finishParagraph: "the para-style indents have priority"); direct numPr lets the
  level override the style; direct w:ind wins over both. settings.xml w:defaultTabStop drives the default stop.
  Precedence taken from LibreOffice's source (it states it emulates Word) - not re-checked in Word.
- RTF: the \listtext label (Word's flat copy) is drawn by WordListLabelHtml at the paragraph's first-line position, its
  \tab = tab suffix; \leveljc places it (LibreOffice rtfdispatchvalue.cxx maps \leveljc 0/1/2 to lvlJc left/center/right
  and ignores \leveljcn); \levelfollow 0/1/2 = tab/space/nothing for labels counted at index time.
- ODT: label-alignment levels (ODF 1.2 19.880/19.881: fo:margin-left, fo:text-indent, text:list-tab-stop-position,
  text:label-followed-by) are stored per list label in the index (format 3) and indent the paragraph; the older
  label-width-and-position mode keeps the fixed per-level step.
- Line spacing: auto spacing is a multiple of the font's single line height (`WordParagraphFormatting.SingleLineHeightEm`
  = 1.15 em, Times New Roman / Arial), not of the em - LibreOffice draws 12 pt lines 13.8 pt apart at line=240; exact
  (docx lineRule exact, .doc / RTF negative dyaLine / \sl, ODF fo:line-height length) is the stated height; at least
  is `max(1.15em, value)`. Since 2026-12-02 auto spacing uses the text's faces (see "Line height of auto spacing" below; .doc / .docx).

## In-document search (branch work/doc-search, 2026-10-29)

`IWordWindowedDocument.Search(query, WordDocumentSearchOptions, fromBlock, maxBlocksToScan)` returns
`WordDocumentSearchBatch(HitBlocks, NextBlock, ReachedEnd)`: one bounded step, block indexes only, nothing kept.
The caller loops from `NextBlock` until `ReachedEnd` (`NextBlock` = -1).

- **Windowed like rendering**: each batch reads its blocks through the reader's own windowed path (docx/odt: one
  contiguous read of the batch's byte range, one inflate pass; .doc: piece-table text; RTF: the block's byte range
  re-parsed from its index snapshot into a text-only sink; txt/MHTML: the block bytes). Text is fed straight into a
  KMP matcher - no XElement for body blocks, no HTML, no per-block strings kept.
- **On-demand index**: a batch past the known blocks extends the index exactly as `RenderBlocks` does (chosen over
  "search only the known blocks" so the caller needs no second loop). `ReachedEnd` only once the index is complete.
  The batch that completes the index also pays for the notes scan + sidecar save (778 ms worst batch on the
  87 MB sample); every other batch is ~10-40 ms at 500 blocks.
- **Normalisation = the app's book-view search** (KitveiHakodesh Core `SeforimDb/SeforimDbLineTextScan.cs`
  NormalizeQuery/IsIgnoredMark/FoldChar, and `vue-frontend/src/utils/hebrewTextProcessing.ts`
  SEARCH_IGNORED_MARKS / SEARCH_DOUBLE_QUOTES / SEARCH_SINGLE_QUOTES, both read 2026-10-29): U+0591-U+05C7 except
  the maqaf dropped; maqaf U+05BE = space; `" U+05F4 U+201C U+201D U+201E` = `"`; `' U+05F3 U+2018 U+2019 U+201A` and
  backtick = `'`; query trimmed; letters exact (the app is case-sensitive; `MatchCase=false` adds ToLowerInvariant).
  No final-letter folding (the app has none). MHTML blocks are HTML and walked exactly as the app walks a line's HTML.
- **What counts as text**: docx w:t only (w:delText, w:instrText not); w:tab/w:br/w:cr a space; paragraph, cell,
  w:br/w:cr, ODF line breaks, RTF \line and .doc vertical tab are separators too; w:pPr/w:rPr and mc:Fallback skipped (no match across them). ODF: text:p/text:h content, text:s = its count of
  spaces, note-citation / annotation / tracked-changes skipped. .doc: field codes hidden, results kept.
  RTF: \listtext labels skipped.
- **Notes are searched apart (2026-11-11)**: a block's count is its own text only - what its HTML shows (the note's
  mark, never its body). Mixing note matches into the block (the old `IncludeNotes`, removed) left the page unable to
  land on an occurrence that lived in a note. ODF text:note-body and RTF footnote groups (inline in the block) are
  skipped by every scanner; .docx / .doc notes are in their own part / subdocument and are not read. Notes have their
  own search, `SearchNotes(query, options, fromNote, maxNotesToScan)` (`WordDocumentNoteSearch`, one implementation for
  every format): note index = position in `NoteReferences` (the notes pane rows), counted in the note's
  `RenderNotesForDisplay` HTML walked as the app's highlighter walks it (tags skipped, an entity one character),
  paragraph tags separators; only the scanned notes are rendered. Check: `--search` (`DocumentSearchTest` per format,
  `NoteSearchTest` on POI files with notes).
- **Hit positions are not returned**: offsets in the plain text would not line up with the rendered HTML (list
  labels, field results, note marks), so the page highlights client-side with the app's highlighter, as the book
  view does. The `--search` check confirms on the samples' first 3000 blocks that hit blocks = blocks whose rendered
  HTML holds the query walked the app's way (0 differences, .doc and .docx).
- Timings (`--search <files>`, Release, 500 blocks per batch, cached index): .docx 87 MB body, 123,007 blocks:
  full scan 1.7-2.3 s (absent word), 2.3-4.2 s (word in 31,718 blocks), first hit 22-32 ms, avg batch 7-17 ms.
  .doc 40 MB, 106,442 blocks: full scan 0.4-0.7 s, first hit 6-12 ms, avg batch 1-3 ms. Cold on-demand .docx:
  open 0.2-0.75 s, full scan incl. building the index 6.5-8.4 s.

### .docx byte-level search (2026-11-03)

Profile first (sample above, Release, `DOTNET_TieredCompilation=0`, idle priority, 2 cores, best of 3 alternated, full
scan of a frequent word in batches of 500): reading the batches' bytes through the index ranges alone took 2.2 s - the
compact table rescans every span with the full `DocxBodyBlockScanner` (kinds, styles, list labels) just to find block
offsets; the raw sequential read of the same bytes is ~0.25-0.9 s (inflate). The XmlReader text pass on top: +1.8-2.5 s
(a node + a string per run). Notes: no measurable cost on the sample.

Now (`DocxSearchTextScanner`, `DocxCompactBlockTable.ReadSearchBytes`):
- **No span scan**: a batch reads its raw bytes from the view in one sequential pass, from the first block's start (an
  anchor, the previous batch's end, or - out of order - one span scan) to the end block's start (an anchor or the body
  end; otherwise on to the next anchor, the tail kept for the next batch). The scanner finds the block boundaries itself
  with the index pass's rule (every element starting at body level begins a block) and must come out at exactly the
  index's count at an anchor / the body end; any disagreement, an undefined entity or unterminated markup falls back to
  the index's per-block ranges from that block on. Read in pieces of 1000 blocks: a huge batch never holds more.
- **Text straight from the bytes**: tags skipped with vectorised searches (`>` outside quoted values), names compared
  only for the few local names that matter and resolved by namespace (root declarations + any declared in the block);
  w:t content decoded UTF-8 -> the matcher char by char (`FeedUtf8`), entities and character references decoded,
  CDATA kept, comments / PIs skipped. Same rules as before: w:t only (not w:delText, w:instrText, attributes), w:tab a
  space, w:br / w:cr / paragraph ends separators, w:pPr / w:rPr / mc:Fallback skipped. Markup inside a word (runs,
  proofErr, bookmarks, comment ranges, niqqud in its own run) adds no character, so the word still matches.
- The XmlReader pass stays as the **reference** (`DocxSearchTextMode.ReferenceXmlReader`): `--search <docx>` compares
  every block and count of 10 queries x match case on / off (Hebrew plain + pointed, two words, gershayim, maqaf,
  English, one letter, absent, mixed) over the whole sample - identical - and `DocxSearchBytesTest` checks every
  split-markup case against both the expected hits and the reference. Notes are still read as XElement (unchanged).
- Same conditions as the profile: full scan 4.0-5.3 s (reference) -> 0.67-0.98 s; first batch of 500 3 ms;
  `--search` timing: frequent 981 ms (31,718 hit blocks), absent 672 ms; cold on-demand open + full scan 2.0 s (was 3.8).
  While the on-demand index is building the batches still read per-block ranges (now with the byte scanner).
- Piece verdict (`WordSearchPiece.Judge`, shared with .odt): bytes that end exactly at an anchor / the body end must come
  out Done; Stopped inside them (an extra block) or Done on bytes that run on means the scanner's blocks are not the
  index's - the piece is redone from per-block ranges, never kept. A count mismatch / stray close tag now fails from the
  piece's FIRST block and drops the piece's hits from there (before, hits of earlier blocks of the piece were kept).

### .odt / .fodt byte-level search (2026-11-03)

`OdtSearchTextScanner` + `OdtCompactBlockTable.ReadSearchBytes`, same model as .docx: a batch reads raw bytes from an
anchor (its scan state gives the frames open there - `OdtBodyBlockScanner.SearchFramesOf`) or from where the previous
batch stopped (offset + frames kept), in pieces of 1000 blocks. Block boundaries follow the body scanner's rule (text:p /
text:h / table:table at block level: office:text, section, numbered-paragraph, index-body, list item; lists, sections,
tracked changes, sequence decls, index templates are not blocks), names between blocks classified by the root's prefixes
like the body scanner, inside blocks by namespace like the reader. Text rules = `FeedOdf` exactly: paragraph text only,
white space collapsed with the block-wide "last was a space" state, text:s c, text:tab, text:line-break, p / h
separators, note-citation / tracked-changes / office:annotation / (notes off) note-body skipped. A start not at an anchor
or resume point reads per-block ranges up to the next anchor. `FeedOdf` stays as the reference (`OdtSearchTextMode`).
- Golden (`--search <odt|fodt>`, `OdtSearchBytesTest`): 10 queries x match case on / off on the LibreOffice conversions of
  the sample (.odt 121,650 blocks, .fodt): identical blocks and counts; batches of 37 = 5000; a start mid-document.
- Release, TieredCompilation=0, idle, 2 cores, best of 3 alternated, full scan of a frequent word in batches of 500:
  .odt 12.2 s -> 0.60 s, .fodt 11.2 s -> 0.42 s; first batch of 500 after a fresh open 35.6 -> 2.5 ms (.odt), 5.7 -> 1.4 ms (.fodt).
- Not done: the on-demand (still-building) index reads per-block ranges (with the byte scanner).
- **Search = rendered text** (review, 2026-11-03): svg:title / svg:desc of a draw:frame were found though never shown.
  Both the byte scanner and `FeedOdf` now follow `OdtBlockHtmlRenderer` (`WordXmlSearchText.IsHiddenOdf`, one rule set):
  inside a paragraph only the text namespace, draw:a and draw:frame render - svg:*, shapes, draw:image (and paragraphs
  inside it), controls, objects and every other namespace (loext:...) are skipped whole, as are text:ruby-text /
  text:hidden-text / text:hidden-paragraph; of a frame only its draw:text-box, of a text box only its text:p / text:h
  (a list or table inside a text box is not rendered). Character data counts only directly in paragraph content (not
  white space between a frame's / note body's children). `OdtSearchBytesTest.RenderedTextOnly` also compares with the
  rendered HTML. Left as is: text:number (rendered only when the paragraph has no list label).
  .docx checked the same way: wp:docPr / pic:cNvPr title, descr, name and VML alt are attributes (never text); text
  boxes count once (mc:Fallback skipped) - covered by `DocxSearchBytesTest`. Open .docx gaps (not drawings): w:t inside
  w:moveFrom and inside w:ruby is searched but the renderer does not show it.
- **Drift guard on a failing piece**: a piece that fails at block k (undefined entity, unterminated markup) keeps its
  hits before k only when the scanner's numbering is verified - block k and every hit block before it start where the
  index says (`WordSearchPiece.FallBackBlock`, one span scan, failure path only); otherwise the whole piece is read
  again from per-block ranges. Same for .docx.
- **Bounded buffers**: the search read buffer (both formats) drops back after a batch that grew
  them past 4 MB (`WordSearchPiece.NormalBufferBytes`); growth by doubling stops at that cap.

### .docx note bodies from bytes (2026-11-03) - removed 2026-11-11

`DocxNoteSearchTextScanner` fed note bodies into the block search from raw bytes; removed with the notes-in-blocks
search (see "Notes are searched apart" above). It had read each note range's raw bytes into one reused buffer with the
XElement path's rules (declining text boxes, drawings and malformed XML); a 100,000-footnote search went from 8.5 s to 1.0 s.
### Plain-text API: WordDocumentText (2026-11-13)

`WordDocumentText.GetText / GetNotes / GetTextWithNotes` (path or open document; C# only, no HTTP, no frontend) are a
thin layer over the search: each format's block scan (`SearchWith` / `SearchBlocksWith`, the same code the public
`Search` runs) and the shared notes scan (`WordDocumentNoteSearch`) are driven with a capturing matcher
(`WordDocumentSearchMatcher.ForTextCapture`). It matches nothing; the first character after a `Reset` opens a text entry
and `Count` becomes the entry's number, so every block / note with text comes back as a "hit" whose count names its
text. Fallbacks that re-feed a block (the byte scanners' FallBack / RedoPiece) just open a fresh entry; the batch's final
hit counts point at the right ones. Separators become line breaks. Differences from matching, capture only: characters
are kept raw (Hebrew marks and quote glyphs as written), and an HTML entity (MHTML, notes) is decoded instead of the
matcher's one sentinel character. .odt chart text joins its block's entry (`ResumeCapture`).
- Windowed as the search is: batches of 1000 blocks / 200 notes, one capture matcher per batch; only the returned
  string holds the whole text - the caller asked for it. GetNotes first finishes an on-demand index (`ScanAhead`, positions only).
- Notes are the notes search's text: each note's displayed HTML walked as the highlighter walks it (that is how the
  notes search reads them today); footnotes and endnotes are one list in body order, as the notes pane shows them.
- Cancellation: checked between batches (and passed to the open). The index cache is the opener's usual one.
- Harness: `DocumentTextTest` (in `--search` and the default run), one file per format: for words of the returned
  text, the whole-document Search / SearchNotes count equals the count in the text.
- Per entry (2026-12-02): `ReadBlocks` / `ReadNotes` (open document, bounded range) return one entry per block / note with
  its index (block index as RenderBlocks, note index as the notes pane) - the same capture, one pass, no extra reads - plus
  the batch's `ProvisionalIndexes` (text needing the final index while it builds). `NoteText` captures one note already
  rendered by RenderNotesForDisplay (a host that also wants its Label). For hosts that index or quote single blocks
  (KitveiHakodesh folder index).

### Search / text-only open: parts read on first use (2026-11-30)

The app's no-index folder search opens every file, runs `Search` then `SearchNotes` and renders one hit block for a
snippet; a CI run over test-data (5,316 files) put ~78% of that time in the OPEN. Measured first (Stopwatch around the
open's steps, `SearchOpenTest`, 292-file sample; local, noisy): .docx = zip directory for the decide ~35 ms, parts
~140 ms (settings + theme, styles, relationship maps, font table), in-memory index ~90 ms (of ~300 ms for 60 files);
.odt = styles for the index ~13%, index pass ~40%, the rendering style cascade ~18%, meta.xml + settings.xml ~5%,
connected shapes ~8%. The index pass, the style cascades, settings / theme / compatibility and the part names stay at
open: the index, the search scanners (fields, drawing text through the theme) and the notes search (rendered note
HTML) read them.

Read on first use instead of at open - the same values, so nothing is skipped on a claim that search does not need it:
- **.docx** (`DocxDocumentParts.Deferred`): the nine relationship maps (main / footnote / endnote: hyperlinks, images,
  related parts) and the embedded fonts (fontTable.xml + its .rels), read in one pass on the first lookup - a rendered
  link, picture, drawing, embedded font, or a search reaching a drawing (`FeedDrawing` -> `ReadRelatedPart`). The maps
  handed out at open are proxies (`DeferredMap`), so the renderer keeps its references. Word 2003 XML's on-demand ids
  wrap them as before. `Stylesheet` is built on first use. The index pass reads none of these (grep: only
  `DocxWindowedDocument` and the renderer do).
- **.odt / .fodt**: meta.xml / office:meta (fields, `ReadProperties`, the renderer's generator) and settings.xml's
  tab-stop setting (`OdtDocumentSettings`), read before the first render, search (computed fields read meta) or
  `ReadProperties`; the connected-shape table of a complete index, recorded before the first render or before the
  index is handed out / saved (`Index` getter; `CompleteIndexLocked` still records it at once); `Stylesheet`. Search
  does not route connectors (no rendering), so a search-only open never records them.
- .doc / RTF / txt / MHTML: unchanged (.doc search goes through the renderer, styles, list definitions and fields - all of
  it needed). `DocBinaryTextDecoder.DecodeDoubleByte` no longer takes a lock per character: the code-page tables map is
  copy-on-write (a table is published only once built), read without a lock.

Rules that keep the values identical: every deferred read runs under the document's read lock (the package stream is
shared; picture lookups run outside it, so the parts take the document's lock too), restores the stream position and
releases the file handle after; a file changed since the open is never read - `WordDocumentSourceChangedException`, the
host reopens (before, an in-memory document kept what it read at open). A stream that cannot be read again (a host's
`OpenFromStream` in-memory open disposes it) is read at open as before; only `WordDocumentFileStream` reopens.

Check: `--search-open <list|folder>` opens each file twice - everything read at open (`LoadsEverythingAtOpen`, test hook)
vs lazily with the search first - and compares search batches (hit blocks, counts, next block, end) for 8 queries x match
case (Hebrew plain + pointed, two words, English, absent, one letter), the notes search, GetText / GetNotes /
GetTextWithNotes, then rendered blocks (start, middle, end), notes, stylesheet, properties: 292-file sample, 0
differences. CI (`search-open-bench.yml`, input `base`): the same over the whole test-data folder, the base commit vs this
one hashed per file (`--search-open-dump`, public API only, so the older library runs it), and open-only / open + search
ms per format alternated (`--search-open-time`).
- CI run 46341520519 (2026-11-30, windows-latest, test-data 5,325 files, 5,189 opened; base c56f1ae vs 97c5a1a; best of 3
  rounds, two alternated rounds): eager vs lazy 0 differences; base vs this commit identical for every file (9 files with
  TIME / PRINTDATE fields show the clock's minute and were compared again back to back). Open-only ms, base -> this commit
  (round 1 / round 2): .docx 3798 / 3524 -> 3393 / 3124 (-11%); .odt 5781 / 5549 -> 5480 / 5370 (-4%); .fodt 1674 / 1605
  -> 1546 / 1528 (-6%); .doc, RTF, txt, MHTML unchanged (noise); all 11738 / 11134 -> 10921 / 10514. Open + search
  (a second open, then the whole body + notes for an absent word): .docx 4168 / 4170 -> 3956 / 3835 (-6%), the rest within
  noise. Most of the open is the index pass and the style cascades, which search needs.

## Bookmarks and in-document links in every format (branch work/bookmarks-all, 2026-10-29)

`IWordWindowedDocument.FindBookmark(name)` returns the block a bookmark marks; links render as
`href="#bookmark-<Uri.EscapeDataString(name)>"` (one helper: `DocxBlockHtmlRenderer.LinkTag` /
`BookmarkElementId`; field instructions parsed by `DocxBlockHtmlRenderer.HyperlinkFieldTag` for
.docx, .rtf and .doc alike). Same safety rule everywhere: only http(s), mailto, in-document anchors
and the library-app schemes become links. The app schemes are listed once, in `WordLibraryAppLink`
(otzaria, zayit, kitveihakodeshapp, seforimapp, plus Otzaria's book://<title>#heading and Zayit's
seforim://line/<id>), checked by scheme only: a Hebrew title in the host part is not a valid URI host.
Every reader (and the .txt/MHTML sanitizer) marks them `data-app-link`; `LibraryAppLinksTest` covers each format.

| Format | Bookmarks (source) | Index | Links |
|---|---|---|---|
| .docx | w:bookmarkStart (done earlier) | v10 | w:hyperlink, HYPERLINK, REF/PAGEREF/NOTEREF \h |
| .odt / .fodt | text:bookmark, text:bookmark-start, text:reference-mark(-start), text:name (ODF 1.3 part 3 6.2.1 / 6.2.2), captured by the body scanner | v4 | text:a xlink:href (6.1.8); text:bookmark-ref / text:reference-ref text:ref-name (7.7.5 / 7.7.6) |
| .rtf | {\*\bkmkstart name} (RTF 1.5 spec "Bookmarks"), captured by the parser | v3 | {\field{\*\fldinst HYPERLINK / REF \h}{\fldrslt}} (spec "Fields"; the HYPERLINK instruction itself is Word field syntax, not in the 1.5 spec) |
| .doc | SttbfBkmk + PlcfBkf (FibRgFcLcb97 pairs 21 / 22, LibreOffice ww8scan.cxx WW8Fib read order and WW8PLCFx_Book) - small tables read at open, CP -> block by the block index; nothing stored, no index change | v4 (unchanged) | 0x13 / 0x14 / 0x15 field marks in the text; the code collected, control characters (Word's 0x01 hyperlink-data mark) dropped |

- On-demand indexes (.docx, .odt) scan on only until the bookmark turns up (`WordDocumentBookmarkScanLookup`).
- `_GoBack` is skipped (.docx, .doc). Reference marks share the bookmark lookup (first name wins).
- Known limits (fixed 2026-11-04: .doc and .rtf now restore the fields open at a block start, see "Word fields"); .doc bookmarks in notes / headers are not targets; RTF bookmarks inside a
  footnote mark the block holding the note.
- Harness: `LinksAllFormatsTest` (odt, rtf), `DocBinaryLinksTest` (.doc written by LibreOffice from a
  small .odt; skipped without LibreOffice), in `--fidelity`.

## OpenDocument: huge styles.xml on the first open (2026-10-29)

A LibreOffice conversion of a Word file carries thousands of list styles (sample
dor-hamelaktim-shabbat.docx -> .odt: styles.xml 15.4 MB, 3,058 text:list-style x 10 levels, 5,716
style:style, 993 master pages). The first open built all of office:styles as one XML tree, built
every list style from it and inflated styles.xml again for the page setup: ~0.7-1.5 s before text.
Now `OdtPackage.ReadStyles` is one streaming pass: `OdtStylesListStyleFilterStream` cuts every
text:list-style (16.32) out of the bytes and parses it from its bytes (`OdtListStyle.Parse`; equal
level definitions parsed once), XmlReader sees the remaining 2.1 MB, the page setup is collected in
the same pass, and the on-demand open builds its rendering cascade from the filtered trees (no
serialise + parse). Allocation 134 MB -> 18 MB per open. Sample, warm, best of 10: ~700 ms -> 189 ms
to the first 40 blocks; `--fidelity` checks a synthetic 3,000-list-style file under 300 ms (104 ms)
and `--odt-first-open <path>` measures any file. All 30,580 list levels of the sample read the same
as the tree-based reading. Not done: a .fodt keeps its styles inside the body file and still captures
office:styles as a tree.

## Pictures, tables, list gaps (2026-11-03)

Sources: ECMA-376 Part 1 (DrawingML wp:inline / wp:anchor 20.4.2.x, tables 17.4.28 / 17.4.51), ODF 1.3 part 3 (20.414
table:align, 20.400 style:wrap, 20.298 style:horizontal-pos, 19.759 text:anchor-type - read in the OASIS HTML),
LibreOffice core master: writerfilter GraphicImport.cxx (wrapNone = THROUGH with every gap dropped; "when impossible to
wrap text on a side, remove the margin gap"), GraphicHelpers.cxx (wp:align left / right / center are physical),
ConversionHelper.cxx convertTableJustification (center, right = end = RIGHT), DomainMapperTableHandler.cxx (compatibilityMode
< 15: table edge = tblInd - first cell's left margin), DomainMapperTableManager.cxx (bidiVisual = RL_TB), rtftok
rtfdispatchvalue.cxx TRLEFT / PICWGOAL, rtfdispatchflag.cxx TRQ* / PNGBLIP / NONSHPPICT, rtfdocumentimpl.cxx (first cell
= cellx - trleft, goal size x scale), core/text/txttab.cxx NewTabPortion (a tab after a label goes to the next stop after
the label's END), core/text/txtfld.cxx (a bullet portion is the bullet character only).

- **The host must wrap the block HTML in `.word-document`.** Every rule of the stylesheet is scoped to it; the app page
  never had the class, so none of it applied (list labels were plain inline spans: min-width ignored = no gap; table
  borders / collapse, paragraph margins). The page now puts it on each block's text and each note body.
- **List labels**: a tab suffix keeps at least 0.25 em after a label wider than its gap (Word jumps to the next stop; the
  label's width is unknown server-side). ODF bullets drop num-prefix / num-suffix (LibreOffice writes the bullet as
  num-suffix too: labels came out doubled).
- **Pictures** (`WordPictureHtml`, shared): an `<img class="word-picture">` with a data: URI read on demand from the package
  when the block renders (never kept; .png / .jpeg / .gif / .bmp / .webp / .svg - EMF / WMF / TIFF keep a dashed box of
  the right size). Inline = in the line; square / tight / through = CSS float to wp:align's side with dist* as margins
  (none on the side without text); centred square and topAndBottom = block; wrapNone (in front / behind) = block without
  gaps. The page makes each block a formatting context (`display: flow-root`): a float never runs into other rows.
  .docx: `DocxDrawingStripper` keeps the layout as one `<fastDocViewPicture>` element (wp: / a: / r: prefixes as Word
  writes them); relationships of document / footnotes / endnotes. .odt: draw:frame + draw:image (package entry by path,
  or office:binary-data in .fodt), graphic styles now kept in the index (format 7). RTF: {\pict} / {\*\shppict} inline
  at \picwgoal x \picscalex (renderer sink only; index / search keep skipping). Not done: floating RTF \shp, VML
  w:pict images, .doc PICF pictures, posOffset relative to the page / margin (treated as from the column's left).
- **Tables**: .docx w:jc center / end, tblInd from the table's own start edge (a bidiVisual table starts at the right;
  `margin-inline-end:auto` so a table never takes the paragraphs' side), minus the cell margin before Word 2013. .odt
  table:align left / right / center / margins with fo:margin-left / -right (physical). RTF rows: 	rleft indent, 	rqc /
  	rqr, row width = last \cellx - 	rleft (index format 6: the snapshot carries them). The stylesheet's 2 pt table margin
  is gone (Word has none). .doc rows unchanged (full width).
- Checks: `--fidelity` PagePlacementFidelityTest (all formats); live `playwright/layoutCheck.mjs <file>` (label gaps, the
  column, tables, pictures, ignore-margins) and `playwright/notesLayoutCheck.mjs <file-with-notes>` (pane 25 %, notes
  column = text column).

## Re-shown windows: no needless re-inflation (2026-11-03)

Measured with `--reread <files>` (RereadCostTest: sidecar mode; 20 windows of 40 blocks from the middle read forward,
paged back, forward again; notes: a jump to the middle note window, 20 windows of 10 notes paged back, the jumped-to
window again; counters `DeflateRandomAccessStream.ProcessCheckpointResumeCount` / `ProcessBytesInflated`).
Checkpoint resumes / MB inflated, before -> after:

| | .docx (91.6 MB document.xml) | .odt (LibreOffice conversion of the same book) |
|---|---|---|
| body, first read (20 windows) | 7 / 3.26 -> 3 / 1.51 | 8 / 15.19 -> 3 / 5.77 |
| body, paged back | 18 / 5.99 -> 4 / 0.71 | 20 / 36.13 -> 0 / 0.00 |
| body, forward again | 18 / 5.99 -> 0 / 0.53 | 0 / 0.33 -> 0 / 0.00 |
| notes, jump | 1 / 0.21 -> 1 / 0.21 | 1 / 1.10 -> 1 / 1.10 |
| notes, paged back (20 windows) | 11 / 1.22 -> 3 / 0.32 | 6 / 5.18 -> 1 / 0.93 |
| notes, jumped-to window again | 0 / 0.00 -> 0 / 0.00 | 0 / 0.30 -> 0 / 0.16 |

What was wrong and what changed:

- **The docx fallback read was not retained.** When a span was already scanned and the ring held other bytes, a
  window's bytes came straight from the view and were dropped; the next window (which starts one block back, the
  neighbour read of `RenderBlocksLocked`) began outside the ring again and seeked back to a checkpoint.
- **The .odt ring restarted on any read that did not continue it exactly**, so a page back (a range just before
  the ring) re-inflated about one checkpoint span.
- Both tables now keep their bytes in one `WordIndexByteRing`: one contiguous range, extended at **either end**
  (append, prepend; full = the far end goes), restarted only by a read elsewhere. `Fill` serves a range from the
  ring and reads only the missing part from the view (up to where the ring begins), retaining it. A read or a span
  scan that starts a little past the ring's end (<= 64 KB: the next block of a window, the next span's anchor after
  bytes the previous scan had not reached) reads the gap first — the view is there anyway — so the range stays one
  piece. Bounds unchanged: .docx 512 KB, .odt 512 KB growing to 4 MB for a long read; a read longer than the ring
  keeps its last bytes.
- **SeekableDeflate: a seek back served from the inflater's history.** `DeflateRandomAccessStream` resumed from a
  checkpoint for any backward seek, even a few bytes. The inflater's output buffer always holds at least the last
  32 KB it delivered (`HistoryStart`; after a resume only from the checkpoint on, since a sealed window is sparse);
  a read at an offset in [HistoryStart, TotalOut) is now copied from there (`CopyFromHistory`) without moving the
  inflater, and the read after it continues inflating. Harness: back-seeks of 0, 1, 32 KB-1, 32 KB served with no
  resume, 32 KB+1 and before a resumed checkpoint correct either way.
- Remaining .docx body page-back resumes: 20 windows of this book are ~600 KB, more than the 512 KB ring; the
  earliest windows of the page back come from a checkpoint once. Raising the bound is a memory decision, not taken.

## Word save while we read: intermittent refusals are the environment (2026-11-03)

`--real`'s "file can be replaced (Word's save)" failed 2-5 times per run. `--coexistence-probe <file> <rounds>`
repeats copy + `File.Replace` with **nothing of ours open** (control) and with our document open: 4 of 60 and 3 of 60
refused, both with 0x80070497 (ERROR_UNABLE_TO_REMOVE_REPLACED), and the Restart Manager (RmGetList) found no holder
by the time it was asked — a transient handle on the freshly written 40 MB files from another process (a scanner or
indexer; Defender's real-time protection is off on this box, SearchIndexer runs). The exclusive-open check just
before the replace always passes, and our process was never among the holders. Not our handle. The test now names
the holders on a refusal, fails if our process is one of them, and retries (100 ms steps, up to 10 s) only while
others hold the files, as Word retries a save.

### Pictures by id, .doc pictures and rows, VML, RTF shapes (2026-11-03)

- **No bytes in the block HTML.** `<img class="word-picture" data-word-picture="ID" width height loading="lazy"
  decoding="async">` without src; `IWordWindowedDocument.ReadPicture(id)` reads that one picture (windowed). Ids:
  .docx `m:|f:|e:` + r:id (only image relationships resolve); .odt `p:` + package entry (picture extensions only) or
  `b:block:n` (office:binary-data, the block re-read); RTF `block:n` (the block re-parsed, only that picture's data
  decoded - a normal render decodes no picture data); .doc the PICF offset in the Data stream. The host maps the id to a
  URL: app dev = service `GET /fast-doc-view-picture/<doc>/<id>` (doc id = capability), hosted = RPC
  `fastDocViewPicture` -> object URL, demo = dev server `/api/documents/{id}/pictures?pictureId=`.
- **.doc**: 0x01 + sprmCFSpec + sprmCPicLocation (not sprmCFOle2 / sprmCFData) -> PICF (lcb, cbHeader, mm 0x64 / 0x66,
  dxaGoal x mx / 1000 less crops) -> OfficeArtSpContainer -> FBSE -> blip 36 bytes in (LibreOffice ww8par.cxx case 0x1,
  ww8par6.cxx Read_PicLoc, ww8graf2.cxx PicRead / WW8PicDesc, ww8struc.hxx WW8_PIC_SHADOW, msdffimp.cxx GetBLIPDirect /
  ReadCommonRecordHeader). PNG / JPEG only. Rows: sprmTJc / TJc90 & 3 (0 left, 1/3 centre, 2 right, physical), width =
  sprmTTableWidth (fts 3) else the rgdxaCenter span, indent = rgdxaCenter[0] moved by sprmTDxaLeft - dxaGapHalf, applied
  from the left (LTR, left) or right (sprmTFBiDi, right) as ww8par2.cxx LEFT_AND_WIDTH. LibreOffice-written .doc: mx
  overflows 16 bits for big upscales (wrtww8gr.cxx WritePICFHeader) - the test uses a small extent.
- **.doc floating pictures** (DocBinaryFloatingPictures, 2026-11-03): 0x08 + fSpec in the main text -> PlcSpaMom
  (FibRgFcLcb97 40) FSPA at that CP (26 bytes: spid, xaLeft..yaBottom, flags bx / by / wr / wrk / fRcaSimple) ->
  OfficeArtContent at fcDggInfo (index 50): BStore FBSEs (foDelay) and each DgContainer's SpContainer FSP spid + FOPT
  pib (260) -> blip in the Data stream, else WordDocument. Read from LibreOffice master: ww8par.cxx:3656 (case 0x8),
  ww8par.cxx:501 (streams), ww8graf.cxx:2605-2662 (Read_GrafLayer) and 2700-2745 (wr / wrk), ww8struc.hxx:903-964
  (WW8_FSPA), ww8scan.cxx:1808-1811 / 6117 / 6138, msdffimp.cxx:5967-6095 (GetCtrlData, BStore), 6215-6245 (FSP, FOPT),
  6414-6475 (GetBLIP), dffpropset.cxx:1128 (id & 0x3FFF). Id = "s" + spid. Wrap 1 = above and below, 3 = through,
  else square (wrk 1 = picture right); size from the FSPA; xaLeft kept as the offset when bx is column / margin.
  Not drawn: yaTop / page origin, header shapes (PlcSpaHdr); groups, shapes and text boxes: see .doc text boxes and shapes. Check: `--fidelity` DocBinaryFloatingPicturesTest (POI PngPicture.doc,
  FloatingPictures.doc, pictures_escher.doc). Golden dumps change only on those three files.
- **.doc / RTF floating text boxes, groups and shapes placed as Word places them** (2026-11-17): every drawing (a lone
  picture, a plain text box, a shape with text, a group) takes one placement, the same WordPictureLayout .docx drawings use.
  .doc (DocBinaryDrawnShapes.Placement, read from the shape's - or the group's own shape's - 0xF00B and 0xF122 property
  records): posh 0x038F (alignment, now for every wrap, not only square), posrelh 0x0390 over the FSPA's bx (ww8graf.cxx:2318-2320,
  2404-2410: 0 page text area / 2 column = the column, 1 page, 3 character; values past 3 read as 1, ww8graf.cxx:2352-2353) and
  the wrap gaps dxWrapDistLeft..dyWrapDistBottom 900..903 (msdffdef.hxx:261-264; ww8graf.cxx:2050-2062 uses them as the frame's
  LR / UL space). RTF already read posh / posrelh / dxWrapDist*. Gaps not in the file: Word 16 leaves left / right out when they are
  the default and reports 9 pt (114300 EMU) for them through COM, so both readers use 114300 (LibreOffice: 114935 for .doc,
  ww8par.cxx:1002-1009; none for RTF, rtfsdrimport.cxx:640-675). Fixture: test-data/word-shapes/make-floating-fixtures.ps1
  (Word 16 COM; `--floating`, also in `--fidelity`). Word's PDF of those files prints the wrap-none box at margin + offset as
  read, but every wrapped object (square, top and bottom - also in a one-shape .docx Word wrote itself) centred on the page
  whatever the file says - found later the same day: this Word opens documents in web layout (ActiveWindow.View.Type 6, also
  w:view web in its settings), which prints that way; the fixture script sets print layout (3) before saving and printing, and
  the checks now follow Word's PDF. Word 16 refuses Group() through COM on Word 2013 shapes (E_ACCESSDENIED), so the group fixture is made in Word 2003
  mode.
- **Vertical position from the paragraph or line** (2026-11-17, all three Word formats): WordPictureLayout.VerticalOffsetPt /
  LineAlignment become the float's margin-top, so it lands that far below where the browser anchors it and the text wraps around
  it there (a negative offset moves it up). .docx: wp:positionV (kept by DocxDrawingStripper as relativeFromV / alignV /
  posOffsetV; paragraph / line offsets, line top / center / bottom) and VML margin-top with mso-position-vertical-relative text /
  line. .doc: FSPA yaTop with by (bits 3-4) or posrelv 0x0392 = 2 / 3, posv 0x0391 1-3 against the line (msdffimp.cxx:5220-5223,
  ww8graf.cxx:2393-2420). RTF: \shptop with \shpbypara (default) or posrelv 2 / 3, posv. Word 16's PDFs (fixture tbdown,
  tbline*): the offset counts from the paragraph's top; a .docx line alignment uses the line's box (CSS 1lh), a .doc / RTF one the
  line's top edge (top below it, centre across it, bottom above it). A paragraph-relative float is marked (style
  `--word-float:paragraph`) and WordParagraphFloats.Hoist, run on each rendered .docx / .doc / RTF block, moves it to just
  after its <p> / <h1-6> tag, so its offset counts from the paragraph's top line as Word's does (fixture tblate: anchored at the
  60th word, Word's PDF 24 pt below the top line); line-relative floats stay on their line (tblateline); floats inside a text
  box or shape are not moved out of it.
- **VML** (w:pict / w:object): v:imagedata r:id (o:relid), shape style width / height / position /
  mso-position-horizontal / margin-left / mso-wrap-distance-*, w10:wrap type / side, read as oox vmlshapecontext.cxx and
  vmlshape.cxx lcl_setSurround / lcl_SetAnchorType (static = inline; no wrap = through).
- **RTF \shp** with a pib picture: \shpleft..\shpbottom size, \shpwr / \shpwrk (RTF 1.5 spec + rtfdispatchvalue.cxx), posh,
  dxWrapDist* EMU (rtfsdrimport.cxx); \shprslt skipped, \shptxt read (see RTF text boxes and shapes); no \shpwr = above and below (our choice). 	rleft is now
  a physical margin-left (RTF 1.5: "leftmost edge ... with respect to the left edge of its column").
- Not done: floating .doc pictures (0x08 + FSPA + drawing group, e.g. POI PngPicture.doc), DIB / metafiles, page-relative
  offsets.


### OpenDocument drawing (2026-11-04) - supersedes the shape parts of the 2026-11-03 section below

Sources: LibreOffice core master read 2026-11-04 (cited file:line in each class), ODF 1.3 part 3 (OASIS HTML).
- **One custom-shape engine for every format** (`Html/WordCustomShapeEngine.cs`, port of svx EnhancedCustomShape2d
  SetPathSize / GetParameter / CreateSubPath / CreatePathObj): every segment command incl. G (arc angle), Q, H..K, checkClosed,
  stretch points (nXRef / nYRef - msoRoundRectangle keeps circular corners), colour data (cube, can, ... faces), fill + stroke
  objects and SortFilledObjectsToBack. Formulas (`WordCustomShapeFormula.cs`) follow EnhancedCustomShapeFunctionParser's grammar;
  OfficeArt calculation records become formulas as GetEquation does, so .doc / RTF presets now share it (expected-value change:
  the RTF round rectangle 72 x 36 has 6 pt corners, not 12).
- **ODF geometry** (`Odt/OdtEnhancedGeometry.cs`): enhanced-path, equations by name, modifiers, text-areas, view-box,
  sub-view-size, mirror, text-rotate-angle; presets by draw:type merged per property (MergeDefaultAttributes); "rectangle" is a
  plain rectangle; an unknown type without a path draws nothing. 3-D extrusion (draw:extrusion="true", `OdtExtrusion`) is drawn as LibreOffice's
  EnhancedCustomShape3d::Create3DObject builds its scene: each outline object extruded (back z 0, front z depth), the scene matrix
  (centre, shape rotation, mirroring, rotation angles about the rotation centre, skew shear for parallel), parallel or perspective
  projection (viewpoint + origin), back faces culled unless double-sided, and one flat colour per face from solveColorModel with the
  two lights, soft lights, ambient brightness, diffusion, specularity, shininess and metal (lights as 8-bit colours). The faces replace
  the outline, back to front; the box is placed by its centre without rotating or mirroring again. Needs a real 3-D renderer, so
  approximated: Gouraud / Phong (flat colour per face instead), the z-buffer (painter's order by mean depth - differs only for concave
  outlines), lit bitmap / gradient textures (front face drawn with the unlit fill), wide-line contours (centre line extruded). Fill / caps follow the shape's fill style; a point at the viewpoint's depth is skipped; projection / shade-mode read in draw: or dr3d:. Checked by `fidelity-v1-odt-extrusion.fodt` (parallel, perspective, rotated, draft, unfilled, shaded) in --fidelity and live by `vue-demo/playwright/odtExtrusionCheck.mjs`.
- **Objects** (`Odt/OdtShapeBuilder.cs`): rect (draw:corner-radius only, as LibreOffice), circle / ellipse kinds, line, polygon,
  polyline, path (open = not filled), connector (svg:d when its ends match, else `OdtConnectorRoute` = ImpCalcEdgeTrack; ends
  glued to shapes are routed around those shapes: every shape with an id - LibreOffice writes one only on a shape something refers
  to - has its snap rectangle and draw:glue-points recorded at index time (`OdtConnectedShapeTable`, index format 10; the scanner
  notes the blocks holding one, they are read once when the index is final), so a shape in another block is never read at render
  time; a shape in other coordinates (another paragraph's anchor) is moved to where svg:x1/y1 or x2/y2 put the end; a shape not
  known yet on a first open = a free end, and its block is marked provisional (`WordDocumentBlockHtml.IsProvisional`):
  the app drops those blocks when the index completes and fetches the ones on screen again (`odtConnectorsCheck.mjs --first-open`). Word formats need no routing: LibreOffice turns a .docx wps connector into a routed
  ConnectorShape only inside a drawing canvas (oox/source/shape/WpsContext.cxx:585-592, one drawing = one block) and reads the
  .doc/.rtf solver container only for PowerPoint (filter/source/msfilter/svdfppt.cxx:1603-1606; ww8par.cxx / ww8graf.cxx never read
  it) - Word and LibreOffice draw those connectors from their own stored geometry, which we already do), measure
  (`OdtMeasureShape`; the server lays it out with a 0.5 em-per-character label estimate, the app page lays the dimension line and
  label out again with the label's measured size - `data-measure` inputs, vue-frontend `fastDocViewShapeText.ts`), caption (`OdtCaptionShape`), regular-polygon (not imported
  by LibreOffice; drawn per ODF 19.123 / 19.128 / 19.211), groups; draw:transform as a full matrix (rotate / skew / scale /
  translate / matrix).
- **Paint** (`Odt/OdtShapeStyle.cs`, `Odt/OdtFillPaint.cs`): LibreOffice's pool defaults when unset (fill solid #729fcf, line
  solid #3465a4 hairline, round join); gradients linear / axial / radial / ellipsoid / square / rectangular with border, centre,
  angle units, intensities, loext gradient stops, step bands; transparency gradients as SVG masks (also over picture fills);
  hatches single / double / triple with background; bitmap fills stretch / repeat / no-repeat with ref point, offsets, row /
  column shift; dashes (XDash::CreateDotDashArray, the pool's default dash), joins (none = segments stroked apart), caps,
  markers from draw:marker paths with width / centre and the notched-back rule. Automatic steps (0) are banded like a set count:
  calculateNumberOfSteps (colour distance x 127.5) bands per stop range, as the primitive decomposition draws them
  (drawinglayer texture.cxx; the Windows VCL path) - only the Cairo renderer draws them smooth. Unitless draw:angle of
  gradients / transparency gradients: tenths of a degree before ODF 1.2 and in ODF 1.2 written by OOo / AOO or LibreOffice
  before 7 (tdf#89475, GradientStyle.cxx:115-128), decided per document from meta:generator (meta.xml / office:meta, read at
  every open - a few hundred bytes - and classified as xmlmetai.cxx setBuildId + xmlimp.cxx DocumentInfo: `Odt/OdtGeneratorVersion.cs`).
  Checked in --fidelity by `fidelity-v1-odt-angle-*.fodt` / `.odt` (OOo 3.2 / LibreOffice 7.3 / no generator).
- **Text**: text areas with padding, vertical / horizontal alignment, writing mode; Fontwork through the shared
  WordOfficeArtFontwork (align from draw:fit-to-size / textarea-horizontal-align; LibreOffice does not use text-path-mode);
  text boxes: vertical alignment, painted fills, numbered lists and tables (a paragraph holding a box table becomes
  `div.word-paragraph-block` - a table inside a `<p>` is split by the HTML parser).
- **Shapes that grow with their text** (2026-11-04): a draw:custom-shape with draw:auto-grow-height (absent = on: the item pool's
  default, svdattr.cxx:247 - no import or Writer code sets another, see AutoGrowAttributes) carries `data-autogrow*` on its text box
  (text area in its own points, size, fo:padding, fo:min-width / min-height, alignment, its matrix, mirroring, turn,
  draw:text-rotate-angle). The app page (`fastDocViewShapeText.ts`) measures the text in the unturned area and resizes the shape as
  SdrObjCustomShape::AdjustTextFrameWidthAndHeight + ImpCalculateTextFrame do (grow or shrink; direction by text alignment; width
  too for no-wrap text), in the shape's own coordinates before its transform (a rotated rectangle moves with its turned top left,
  svdoashp.cxx:2420-2428), mirroring redone about the new centre; the outline stretches (non-scaling strokes). Every frame the page
  touches (`data-shape-page`) then takes the new bounds of all its shapes and dimension lines (groups grow by their members) and a
  contour wrap is swept again from the new outlines. Other objects (rect, ellipse ...) are not text frames in LibreOffice and never
  grow. Shape text boxes are not clamped by the stylesheet's `.text-box { max-width: 100% }` (a turned area is wider than its frame).
- **Dimension lines**: the arrows are the shape's own markers (their width and length reach the layout,
  sdrmeasureprimitive2d.cxx:150-170), drawn per piece end (help lines carry none); the page redraws the pieces with their markers
  and sizes the frame from the measured label. Checks: `--fidelity` OdtShapeTextFidelityTest, live
  `vue-demo/playwright/shapeTextCheck.mjs TestOutput/fidelity-v2-odt-shape-text.fodt`.
- **Not possible / not done, with reason**: contour-mode "full" and text on both sides of a float cannot be laid out in CSS (CSS Shapes 1 s.2); see "Two-sided and contour wrap (all formats)".
- **Wrap**: style:wrap-contour = CSS shape-outside polygon from the outline (1 pt sweep) with shape-margin; page-anchored objects
  at body level are their own paragraph blocks (index format 9, which also keeps every graphic property and drawing style).
- **Search**: shapes of every kind, lists / tables / sections in text boxes, lists in shapes, body-level drawings - once.
- Checks: `--fidelity` (OdtDrawingFidelityTest, OdtConnectorRouteTest, OdtMeasureCaptionTest; LibreOffice conversion compared),
  live `vue-demo/playwright/odtDrawingCheck.mjs`.

### OpenDocument text boxes and shapes (2026-11-03)

Sources read online 2026-11-03: ODF 1.3 part 3 (OASIS HTML): 19.759 text:anchor-type, 20.400 style:wrap, 20.298
style:horizontal-pos, 20.397 / 20.398 style:vertical-pos / -rel, 19.240 fo:min-height ("overrides the height of a text box
specified by the svg:height"), 20.118 draw:fill, 20.119 draw:fill-color, 20.167 draw:stroke, 20.408 svg:stroke-color,
20.410 svg:stroke-width, 19.127 draw:corner-radius, 19.229.3 draw:type ("shall not influence the geometry of the shape").
LibreOffice core master: xmloff XMLTextFrameContext.cxx:637-661 (SizeType::MIN only for text boxes), :950-1010 (fo:min-width
/ fo:min-height read as the size); xmloff sdpropls.cxx:99-119 (draw:stroke, stroke-dash, svg:stroke-width / -color,
draw:fill, fill-color, fill-gradient-name); xmloff GradientStyle.cxx:101-104 (start / end colour); svx
EnhancedCustomShapeTypeNames.cxx:36-38, 48, 101-104 (preset names) and EnhancedCustomShapeGeometry.cxx (round-rectangle
174-216, right-arrow 684-724, left 726-753, down 761-784, up 792-819, left-right 827-868, default adjustments 46-89).

- **Text boxes** (draw:frame + draw:text-box) are placed boxes through the shared `WordPictureHtml.OpenTextBox` /
  `AppendPlacement` (one placement model with pictures and .docx boxes; `OdtBlockHtmlRenderer.Placement`). Size = svg:width /
  svg:height; fo:min-height / fo:min-width on the text box, else in the graphic style (LibreOffice 25.x writes it there) =
  a minimum, the box grows with its text. fo:padding(-*), fo:border (first side), fill: draw:fill solid / gradient, else
  fo:background-color. Its paragraphs go through the normal paragraph renderer as block spans (`text-box-paragraph`; no
  `<p>` inside a `<p>`); lists / tables in a box are still not drawn (search skips them alike).
- **Placement**: as-char = in the line (inline-block); otherwise wrap left / right / parallel / dynamic / biggest = float,
  none = above and below, run-through = block without gaps (as pictures). horizontal-pos is physical (left / right / center /
  from-left + svg:x); without one (and no one-sided wrap) the box goes to the paragraph's start side, right in a
  right-to-left paragraph - our choice, the spec gives no default. LibreOffice writes an explicit from-left for every box it
  saves, so its files are physical. vertical-pos from-top with svg:y (relation paragraph / char / line) is added to the top
  gap; page / frame relations and other vertical positions are ignored (no page in the flow view).
- **Both-sides wrap is not possible in CSS.** CSS Shapes 1, section 2 "Relation to the box model and float behavior"
  (drafts.csswg.org/css-shapes, read 2026-11-03): "this does not allow content to wrap on both sides of a float"; "Left floats
  with a shape-outside still only allow content wrapping on the right side". Fallback: a centred object with text on both
  sides (style:wrap parallel / dynamic / biggest) floats flush to its side and the text runs along the other side (user,
  2026-11-04: never top-and-bottom); see "Two-sided and contour wrap (all formats)".
- **Shapes** (draw:custom-shape, draw:rect, draw:ellipse, draw:line, draw:g) are inline SVG in a placed box
  (`text-box word-shape`, positioned; the SVG fills it): bounding box from svg:x / y / width / height, a line's svg:x1..y2,
  a group around its drawn children (each child an absolutely placed part at its offset). Fill: none / solid / gradient
  (draw:gradient start -> end colour at draw:angle as one linear gradient: axial / radial / border / steps approximated; the
  angle's orientation is NOT source-verified); hatch / bitmap = none. Stroke: draw:stroke none / solid / dash (one fixed
  dash pattern; draw:stroke-dash styles not read), svg:stroke-color, svg:stroke-width (min 0.5 pt). Unset stroke = solid
  black and unset fill = none: our choice. Geometry: draw:rect (svg:rx / draw:corner-radius), draw:ellipse, draw:line, and
  custom shapes by draw:type - LibreOffice's presets rectangle, round-rectangle, ellipse, right / left / up / down /
  left-right-arrow at their default adjustments (the calculation slots of the arrows other than right-arrow are assumed like
  mso_sptArrowCalc, NOT verified; draw:modifiers and draw:enhanced-path are not evaluated). Any other type = a dashed box of
  the right size. A shape's text:p / text:h sit on top from the box's top with its padding (draw:textarea-vertical-align not
  read); the box grows when the text does not fit. Polygon, path, connector, control, object: still not drawn.
- **Search** = rendered text (`WordXmlSearchText.IsHiddenOdf`, shared by the byte scanner and the `FeedOdf` reference): new
  contexts Shape (custom-shape / rect / ellipse / line: only its text:p / text:h) and ShapeGroup (draw:g: only drawn shapes),
  so shape text is searched exactly once; text-box text as before; hidden text (text:hidden-text, ruby text) never.
  LibreOffice 25.x saves a source text:hidden-text as plain text (shown and found there).
- Index format 8 (odt): the reduced graphic styles keep the fill / stroke / padding / border / min-size / vertical-position
  properties, and office:styles keep draw:gradient (name, colours, angle). Windowed: a shape is read from its block's XML
  only when that block renders.
- Check: `--fidelity` OdtShapesFidelityTest - a hand-written .fodt with each object type and the same document saved by
  LibreOffice headless (converted into TestOutput, never committed): placement, sizes, look, group offsets, search counts.

## RTF / ODT / FODT: no needless re-reads (2026-11-03)

Measured with `--read-counts <files>` (FileReadCountTest: sidecar mode, reopened; counters
`WordDocumentFileStream.ProcessOpenCount` / `ProcessBytesRead` / `ProcessSourceChecks`). RTF = LibreOffice
conversion of the sample book (212 MB, 123,183 blocks). Before -> after:

| | .rtf book | .fodt | .odt |
|---|---|---|---|
| first window (30 blocks) | 0.264 -> 0.074 MB | same | same |
| random jump (30 blocks) | 0.283 -> 0.094 MB | same | same |
| notes, 10 pages of 10 | 99 opens / 99 stats -> 10 / 10 | 5 / 99 -> 4 / 10 | 1 / 99 -> 1 / 10 |
| full search, batches of 500 | 422 MB (2.0x file) -> 211 MB (1.0x) | same | same |

- **Resumable RTF span rescan** (`RtfRandomAccessIndexBuilder.ResumableSpan` / `ScanThrough`, model
  `MarkupSpanRescan`): the cached span's parser pauses right after the asked-for block ends
  (`RtfParser.RequestPause` / `Continue`; each `Fill` seeks, so the stream may be shared meanwhile) and
  resumes on the next request; the block count is checked when the span completes. A window at a span's
  start reads one 64 KB buffer, not the span's 256 KB.
- **RTF search in one parse**: the span rescan feeds the matcher as it finds the bounds
  (`RtfSpanSearch`, `RtfCompactBlockTable.Search`); a sequential batch resumes the paused rescan. Text that
  the index pass would only count is decoded for the matcher and counted by its byte length
  (`RtfParser.TextByteCount`), so block values do not change. Old path kept as the reference:
  `RtfWindowedDocument.SearchByBlockReparse`; `--rtf-search-golden <files>` (RtfSearchOnePassTest) checks
  stepped rescan = whole rescan and one pass = old path (8 queries incl. Hebrew plain / pointed, English,
  mixed; match case and notes on / off; batches 500 / 37 / 1; random starts).
- **Notes pages**: RTF and ODT/FODT `RenderNotes` run all the page's block runs under one lock, one source
  check and one release. Notes-only render: see "Notes-only render (2026-11-23)".
- Single-value lookups (`ListLabelOf`, `ListLevelOf`, `BlockKindOf`): no host loops over them
  (KitveiHakodesh Core calls none), so no batch API was added.
- Golden dumps byte-identical on .odt, .fodt, the .rtf book and the synthetic .rtf.

### Drawn shapes, groups, VML shapes (.docx, 2026-11-03)

- `DocxDrawingStripper.ShapeTree` copies, per drawing and at render time from the block's raw bytes, only the DrawingML a
  shape is drawn from, without prefixes, inside the `fastDocViewPicture` element: wpg:wgp / grpSp (grpSpPr), wps:wsp (spPr,
  style, bodyPr, an empty txbx marker), pic:pic (blip, spPr), xfrm, prstGeom / avLst, custGeom paths, fills, colours with
  their transforms, a:ln. Everything else (extLst, effects, 3-D) is dropped with its subtree. The w:txbxContent copies stay
  where they were (after the layout, in document order); a shape's n-th txbx marker = the n-th text box.
- `DocxShapeReader` -> `WordShape`s (Html/WordShapeHtml.cs, format-neutral) -> one frame placed by
  `WordPictureHtml.AppendPlacement`, one inline SVG, each shape's text in a box over its outline, group pictures by id at
  their box. One shape whose text grows (spAutoFit) keeps its text in the flow; the SVG stretches (non-scaling strokes).
- One plain rect text box (no wps:style, literal colours) keeps the old text-box rendering (CSS border / fill).
- Geometry (`DocxShapeGeometry`, 2026-11-03): every preset from ECMA-376 annex D presetShapeDefinitions.xml (LibreOffice's
  copy, embedded as a resource, parsed once on first use), the shape's avLst replacing the preset's adjust values by name;
  custGeom with avLst / gdLst guides. Every ST_GeomGuideFormula operator is evaluated with LibreOffice's meaning
  (customshapegeometry.cxx:71-90, :486-606), built-in names first (:180-372), the shape's own a:ext in EMU as w / h. Paths:
  both w and h set = that path's own space, otherwise the shape's EMU (customshapeproperties.cxx:236-244, svx
  EnhancedCustomShape2d SetPathSize :650-700); fill modes and stroke per path; moveTo / close / checkClosed as
  CreateSubPath builds the polygon (:2134-2236); arcTo angles are on the ellipse (lcl_getNormalizedCircleAngleRad
  :2051-2068), swAng clamped to +-360, a negative sweep reversed, drawn as LibreOffice's 30-degree Bezier pieces (basegfx
  createPolygonFromUnitEllipseSegment). Each a:path = one object: fill closes every subpath, even-odd (vcl skia kEvenOdd),
  darken / lighten brightness per GetColorData; stroke separately. A prst name that is no preset = a box.
- Colours (`DocxDrawingColor`): srgbClr / scrgbClr / hslClr / sysClr / schemeClr / prstClr (LibreOffice's preset table, so
  dkGray = A9A9A9, not CSS darkgray), every transform of color.cxx getColor :756-874 and alpha / alphaMod / alphaOff
  (:467-477) -> fill-opacity / stroke-opacity / stop-opacity.
- Fill: none, then the theme fill style fillRef idx names (fillStyleLst 1-999, bgFillStyleLst 1001+, past the end = the last,
  theme.cxx:41-55; phClr = the fillRef colour), then the shape's own over it (assignUsed), a:grpFill = the group's fill.
  Linear gradients span the box grown for the angle (gradienttools.cxx init1DGradientInfo), a:path circle = radial gradient
  of the box diagonal about the fillToRect centre (initEllipticalGradientInfo, fillproperties.cxx:528-551), rotWithShape="0"
  counter-rotated. Line: none, the theme a:ln lnRef idx names (all of it: width, fill, dash, cap, ends), then the shape's a:ln.
- Dashes: lclConvertPresetDash (lineproperties.cxx:60-84) dots / dashes / distance in line widths; a round or square cap is
  inside the length (0.99 moved from dash to gap, :451-462); a:custDash drawn stop by stop (d / sp in 1000ths of a percent or
  "n%"). Line ends: triangle / stealth / diamond / oval / arrow with sm / med / lg width and length, LibreOffice's marker
  outlines and sizes (lineproperties.cxx:223-367, minimum base 0.7 mm), placed and the shaft cut back as drawinglayer does
  (b2dlinegeometry.cxx:38-178, polygonprimitive2d.cxx:704-770), on every open subpath; headEnd = start, tailEnd = end.
- Groups: child at (x - chOff) * ext / chExt from the group's offset, chExt 0 = scale 1 (shape.cxx:1433-1456); rot / flipH /
  flipV per shape (transform2dcontext.cxx:48-49).
- VML (w:pict without v:imagedata): first v:rect / v:roundrect / v:oval / v:line / v:shape; fillcolor (default white),
  strokecolor (black), strokeweight (default 1 EMU = thinnest), filled / stroked, v:fill on, v:stroke dashstyle (as
  LibreOffice maps it to DrawingML presets, vmlformatting.cxx:565-597; a number list = dash / space pairs in line widths,
  W3C NOTE-VML), endcap, start / end arrows (block / classic / diamond / oval / open, :599-633), v:textbox inset (defaults
  0.1in / 0.05in, vmltextboxcontext.cxx:186-211), mso-fit-shape-to-text. v:roundrect arcsize = a fraction of half the shorter
  side, default 0.2 (W3C NOTE-VML; vmlshape.cxx:1066-1077 the same radius). Outlines are the rect / roundRect / ellipse
  presets. Placement as VML pictures.
- Layout (2026-11-04): the preset / custGeom text rectangle (a:rect) holds the shape's text, mirrored with the shape's flips
  (EnhancedCustomShape2d::GetTextRect); a vertical flip turns text 180 degrees (shape.cxx:1501-1515, svdoashp.cxx:1551-1566).
  Groups carry their rotation and flips to every child and its text box as Shape::createAndInsert does (flips toggled,
  rotation turned by the parent's orientation, centres mirrored and turned about the group centre), with MSO's width / height
  swap for children turned 45-135 / 225-315 degrees in a scaled group. wpc canvases: a group of their own size, the wpc:bg /
  wpc:whole background rectangle (WordprocessingCanvasContext.cxx). v:group: every child in the group's coordinate system
  (coordorigin / coordsize, lclGetAbsRect), nested groups, lines, pictures, text boxes in order.
- Fills: a:path rect / shape = LibreOffice's rectangular gradient (four edge regions with linear gradients, clipped); a:pattFill
  = LibreOffice's hatch for the preset (hatchmap.hxx) over the background colour; a:blipFill = an HTML picture layer between SVG
  layers, clipped to the outline, stretched by fillRect or tiled at the picture's original size (WordPictureSize: PNG pHYs,
  JPEG JFIF, BMP, else 96 per inch as graphichelper.cxx getOriginalSize).
  In a custom geometry each filled a:path shows the picture / pattern with the path's darken / lighten (2026-11-17): Word 16
  printed a 6-strip custGeom (norm, darken, darkenLess, lighten, lightenLess, none) with a 200,100,50 picture as 200,100,50 /
  120,60,30 / 160,80,40 / 222,162,132 / 210,130,90 / empty - the solid-fill rule channel by channel; a pct50 pattern changes
  both colours alike. Drawn as a black / white layer of opacity |brightness| over the picture in that path. LibreOffice
  leaves an OOXML bitmap fill unchanged there (EnhancedCustomShape2d.cxx AdaptObjColor :2425-2436 uses the MSO colour
  data, empty for OOXML shapes), so Word is the reference. Check: DocxDrawingLayoutFidelityTest rows 8-10.
- SmartArt (2026-11-04): drawn from its diagramDrawing part (the data part's dsp:dataModelExt relId, resolved against the
  drawing's own part as LibreOffice does) as shapes with their DrawingML text (DocxDrawingTextHtml, txXfrm box, bodyPr
  anchor); without a drawing part, an mc:AlternateContent shows its mc:Fallback picture. Pictures of the drawing part get
  "x:part#rId" ids.
- SmartArt without a drawing part (2026-11-18, DocxDiagramLayout): laid out from the data model (dgm:ptLst / cxnLst with its
  presentation points) and the layout definition (r:lo), styled from the quickStyle (r:qs) and colors (r:cs) parts, then drawn
  as a dsp:spTree by DocxShapeReader. Port of LibreOffice oox/source/drawingml/diagram (libreoffice-24-8:
  layoutnodecontext.cxx, layoutatomvisitors.cxx ShapeCreationVisitor / ShapeLayoutingVisitor, diagramlayoutatoms.cxx
  AlgAtom::layoutShape composite / conn / cycle / hierRoot / hierChild / sp / tx, LayoutNode::setupShape colours by style
  label); loops walk the data along their axis as LibreOffice master does (stepOfAxis, pointsAlongAxis, presentationForPass).
  LibreOffice's lin / snake / pyra place shapes far from Word (process nodes the full height, pyramid levels 3 pt wide), so
  those follow ECMA-376 21.4.2 instead: children sized by the node's own constraints (resolved until settled, a font size
  giving millimetres), lin scaled along the flow and centred, snake choosing the column count that gives the largest nodes,
  pyra levels k/n wide. Checked against Word's own drawing part of test-data/smartart-layouts (--smartart; Word 16 files made
  by scripts/make-smartart-layouts.ps1, stripped by scripts/strip-smartart-drawing.py): block list 0.0 pt, chevron 0.1,
  process 0.4, pyramid 0.0, vertical list 2.2; cycle 18 pt, horizontal list 77, hierarchy / org chart / stacked list
  87-190 (reported, not checked).
  2026-11-18 (second round): cycle and hierRoot / hierChild follow Word too. Cycle: node centres w + sibSp apart along the
  chord (radius (w + sibSp) / (2 sin(step / 2))), the ring fitted and centred, connectors on the chord middles turned
  along them (1.1 pt). Hierarchy: the whole tree from the outermost hierarchy node, a hierRoot = its box over its
  hierChild rows (sp below), a row = hierRoots sibSp apart, scaled to fit and centred (hierarchy and org chart 0.0 pt).
  Constraints resolve in one place (Resolve: in order, again until settled; "self" values such as sp / sibSp). Search:
  the scanner and the reference reader report a SmartArt as "dm lo"; without a drawing part the data points' text is
  read in data-model order when the layout part exists (what is drawn). The stripper keeps r:lo / r:qs / r:cs on the diagram element (no index change: the layout
  XML is stripped per render).
  2026-11-22 (third round): font-driven layouts and tree connectors. Text is wrapped by the theme minor font's own advance
  widths (Calibri hmtx, DocxChartFontWidths; line height 1.2207 em at Word's 90 %), not an average estimate. A lin row whose
  children's lengths come from the font size (horizontal / stacked bullet lists: h = k primFontSz) tries whole font sizes
  from primFontSz down until the row fits unscaled; a composite whose heights come from the font size caps each text child
  by its own "h <= k w" and takes the largest size whose text fits; that size then holds for every shape below (Fit). The
  ancestors' for="des" constraints size a lin's children too, and horzAlign / vertAlign place the row. Tree connectors
  (conn connRout bend, begPts bCtr, endPts tCtr) are routed after every shape is placed: bottom middle of the parent's
  srcNode shape (its box when unnamed), elbow bendDist (hierRoot "bendDist = 0.5 sp") above the end for bendPt end, top
  middle of the child's dstNode shape; drawn as a custGeom polyline as Word writes them (LibreOffice master does the same:
  oox/source/drawingml/diagram/diagramlayoutatoms.cxx:6118). forEach ch then self ptType="parTrans" (hierarchy1) walks to
  the transition into the node. --smartart: all ten layouts within 4 pt (hierarchy connectors 0.0, org chart 3.6,
  horizontal list 0.2, stacked list 0.0), and block list / horizontal list / stacked list at Word's font size. 
  2026-11-22 (fourth round): every layout at Word's autofit size (--smartart checks the size of every text shape, all ten
  layouts plus pyramid-4-levels-v1, a second pyramid fixture). What Word does, read from its drawing parts: (1) text fits
  the geometry's text rectangle (preset a:rect, Word's dsp:txXfrm: the circle's inscribed square, inside the chevron's
  points, inside a rounded rectangle's corners), not the box; (2) margins come from the tx node's chosen choose branch too
  (the chevron's lMarg 0.315); (3) a primFontSz op="equ" constraint of an ancestor (for des / ch, its forName and
  ptType) gives every shape it covers one size, the smallest that fits (hierarchy root and branches, org chart head and
  staff, each layout's whole node set); (4) a lin row's font-driven size only sizes the boxes, the text then steps down
  from it, and a child whose rule says h = INF grows to the height its text needs at that size (vertical bullet list: 39 pt
  text in boxes 0.52 x 50 mm high, spacers 0.08 x 39 mm); (5) runs carry kern="1200", so Calibri's own kern pairs count
  from 12 pt (DocxCalibriKerning, from calibri.ttf's kern table; "Branch A" 0.7 pt narrower decides 33 vs 32 pt); (6) a
  pyramid level's text lies in its trapezoid: the apex in its whole box, every lower level in the middle 65 % of its width
  (Word 16's txXfrm, 3 and 4 levels; written as dsp:txXfrm). The size searches (tx autofit, lin row, composite cap) are
  binary searches over whole sizes (fitting only gets harder as the size grows), and the data model's parOf links are
  indexed once (out of a point in source order, into a node, the parent of a node or transition) instead of scanned per
  step. LibreOffice (libreoffice-24-8 oox/source/drawingml/diagram/diagramlayoutatoms.cxx) tracks the shapes of a
  for="des" op="equ" primFontSz by forName in its lin algorithm (:1419-1430, getDiagramFontHeights) and turns on the
  text frame's AUTOFIT for tx shapes (:1732-1734), each frame shrunk on its own at render time; it has no text
  rectangle, kerning or grow-to-text step, so Word's drawings are the reference for (1) and (3)-(6).
  2026-11-22 (fifth round): real font metrics. Text is measured in the font Word draws each character with
  (DocxDrawingTextFonts): complex-script characters (Hebrew, Arabic, Syriac, Thaana, Thai) take the run's a:cs, else the
  theme's script font (the supplemental a:font for the character's script, e.g. the Office theme's minor "Hebr" = Arial),
  else a:cs of the theme, else Arial / Times New Roman; other letters the run's a:latin, else the theme's minor Latin font,
  else Calibri; spaces, digits and punctuation the slot of the strong character before them; a face without the glyph hands
  it on. Combining marks (niqqud) add no width. WordFontMetrics reads hmtx through the Windows cmap (format 4 / 12), the kern
  table's format 0 pairs and hhea ascender - descender + line gap (Word's line height for DrawingML text: Times New Roman
  1.1499 em, not its win metrics 1.1074 - times-block-list is 29 pt only with hhea) from the installed font file
  (WordFontFile, read only; which file: "Finding a font's file"), once
  per family per process; without a file, embedded tables for Calibri / Cambria / Times New Roman / Arial (DocxChartFontWidths,
  DocxCalibriKerning). Word evidence: with the theme's a:cs set to David and "Hebr" = Arial, Word sizes the Hebrew as Arial
  (hebrew-david-block-list 29 pt; David's metrics give 32), so the script font wins over a:cs, as in DocxTheme.FontFor.
  LibreOffice resolves +mn-cs to the theme's a:cs only and ignores the supplemental fonts in DrawingML text
  (oox/source/drawingml/theme.cxx:71-91 resolveFont, textfont.cxx:79-84, textcharacterproperties.cxx:105-114), and measures
  at render time with VCL fonts, so Word is the reference. Fixtures: scripts/make-smartart-hebrew-fixtures.py writes the
  texts (u-escapes) to smartart-hebrew-fixtures.json, make-smartart-layouts.ps1 -Fixtures builds them in hidden Word:
  Hebrew block list / niqqud block list / vertical list / process / horizontal list, mixed Hebrew-English block list, Times
  New Roman theme, David theme a:cs - all at Word's size (--smartart; before: 1-13 pt off).
  Live: vue-demo/playwright/smartartFontCheck.mjs <name>=<pt> ... opens the -nodrawing copies in the rig and reads the text size.
  2026-11-23 (sixth round): the fifth round's approximations closed, each proven by a fixture whose size moves without it
  (--smartart "each step is needed"; scripts/make-smartart-font-fixtures.py, u-escapes, built in hidden Word): (1) b / i runs
  are measured in the bold / italic font file (WordFontFile by head.macStyle; italic Times 22 -> 21 pt, bold Arial Hebrew
  32 -> 31); (2) a face without a kern table kerns through GPOS 'kern' pair adjustments, formats 1 and 2, through extension
  lookups (WordFontLayoutTables; Bahnschrift 23 -> 24 pt), and Word kerns Hebrew too (Hadassah Friedlaender 40 -> 43 pt);
  David has no kerning at all (GPOS mark only), so the brief's David example needed none; (3) complex scripts go through the
  font's GSUB (ccmp / locl, Arabic positional forms from Unicode 16 ArabicShaping.txt joining types, rlig / calt / liga /
  clig / mset; single, multiple, ligature, context and chained context formats 1-3) - Arabic in Arial 29 -> 42 pt; (4) East
  Asian characters take the a:ea slot: the theme's supplemental "Jpan" / "Hang" ... font first (Word draws Japanese in Yu
  Mincho even with a:ea = MS Gothic, Word's PDF names the font), then a:ea, then Windows' faces; Han follows the run's lang;
  Japanese / Chinese break between characters (default kinsoku); a line with East Asian text is 1.3 x the font's hhea
  height (Yu Mincho, Malgun Gothic, SimSun multi-line fixtures fit only with it); Office's cloud fonts
  (%LocalAppData%/Microsoft/FontCache/4/CloudFonts, read only) are searched, where Yu Mincho lives; (5) font lookups hold
  no lock of their own while reading files: one look-up per family and style, and metrics per family / style are Lazy entries of a ConcurrentDictionary. LibreOffice
  (oox/source/drawingml/textcharacterproperties.cxx, textfont.cxx) passes the faces to VCL and measures at render time,
  so Word's drawings are the reference.
  2026-11-24 (seventh round, shaping): (1) GSUB reverse chaining single substitution (type 8, through extension lookups)
  runs from the end of the text back, never nested (HarfBuzz OT/Layout/GSUB/ReverseChainSingleSubstFormat1.hh:111-160,
  hb-ot-layout.cc:1949 apply_backward); 'rclt' joins the default stage; Mongolian joins the cursive-joining scripts. No
  installed font's reverse rule changes a reachable text's width (Mongolian Baiti looks ahead to glyphs no text makes; Sans
  Serif Collection's are zero-width marks), so --smartart checks the lookup on glyphs against the font's own rule (1937 1937
  2508 -> 2520 2520 2508: only a reverse pass carries the change leftward). (2) WordIndicShaper: the Indic engine ported from
  hb-ot-shaper-indic.cc 11.2.1 (categories from its generated Unicode 16 table, syllable scanner of
  hb-ot-shaper-indic-machine.rl, base / reph / positions / masks of initial reordering, basic features one stage each, final
  reordering of pre-base matras, reph and pre-base Ra, init, presentation features with liga off) plus the Indic 'dist'
  GPOS spacing (single and pair adjustment); marks keep their advances (ZERO_WIDTH_MARKS_NONE); ZWJ / ZWNJ take no width.
  Indic characters now take the complex-script slot (theme "Deva" ... fonts, then Nirmala UI). --smartart: 29 Indic totals
  over Nirmala UI equal HarfBuzz's x advances (uharfbuzz), 25 of them differ without the engine; Kannada needed 'dist',
  Telugu the pre-base Ra move. (3) Synthetic bold / italic: LibreOffice keeps advances (vcl/source/font/
  LogicalFontInstance.cxx:471-479 NeedsArtificialBold / Italic only pick drawing; vcl/skia/x11/textrender.cxx:74-75
  setEmbolden), as we do; Word's own widening is open. Word fixtures for Indic and Gabriola bold / italic are written by
  scripts/make-smartart-shaping-fixtures.py but were not built (hidden Word automation was not permitted in this session).
  Built 2026-11-24 (hidden Word 16, make-smartart-layouts.ps1 -Fixtures; plus Sylfaen and Impact, regular and bold): Word does
  not widen a synthesized bold. Its PDFs draw the same glyphs filled and stroked (0.8 pt at 28 pt), and Sylfaen bold, Impact
  bold and Gabriola italic get Word's sizes from the regular advances (now in --smartart's checked list). Gabriola bold is the
  exception: Word draws its advances about 1.5 % narrower than the regular face's (drawn / hmtx 0.985 against 1.001 for
  regular) and its autofit gives 28 pt where the regular face gets 27; we give 27 (INFO, cause not known - found the same day, below). Kannada and Telugu
  sizes match Word's; Devanagari is 28 pt for Word's 27: our snake boxes are 0.2 pt wider than Word's (Word's 3-node block
  list is 2364168 EMU wide where the height allows 2366596, offset 1578 EMU from the top; process and cycle have the same few
  hundred EMU), and that word sits on the edge (6.0532 em x 28 = 169.49 pt in our 169.55 pt line, Word's line 169.35).
  Both closed 2026-11-24 (now checked in --smartart). (a) Gabriola bold is GDI's synthesized bold: GetCharWidth32W /
  GetTextExtentPoint32W at 4096 - 16384 px, weight 700 against 400, give every Gabriola advance x 0.9804 (= 1 / 1.02), and the same
  for MV Boli, Javanese Text, Mongolian Baiti, Microsoft Himalaya, Microsoft Yi Baiti, Segoe UI Historic, Segoe UI Emoji and Cambria
  Math; Sylfaen, Impact, Lucida Sans Unicode, Segoe UI Symbol, Webdings (all with an hdmx table) and Lucida Console, Ink Free (head.flags
  bit 4 "instructions may alter advance widths" clear) keep their advances (1.0003). So WordFontMetrics narrows a synthesized bold
  (no bold file in the family) by 1 / 1.02 when head.flags bit 4 is set and there is no hdmx table. At Word's twips GDI also adds
  about one twip per glyph (Word's bold / regular ratio 0.984 against GDI-at-twips 0.985); not modelled, the sizes match without it.
  LibreOffice keeps a synthesized bold's advances (LogicalFontInstance.cxx:471-479), so Word is the reference. (b) The snake's
  scale is quantized: Word resaved the Devanagari block list in seven frames (5274310 x 3076575 / 2000000 / 4000000 / 1000000 /
  2500000, 3000000 x 3076575, 6000000 x 3000000; test-data/smartart-layouts/snake-frame-1..6-v1.docx) and every node width is
  floor(scale x 2048) / 2048 x the constrained width (2-column height- and width-limited, 1 column, 3 columns where 1/3.2 is a
  step and the frame is filled exactly), within 1 EMU; DocxDiagramLayout.Snake does the same. LibreOffice's snake picks its grid
  by an aspect-ratio heuristic and no steps (oox/source/drawingml/diagram/diagramlayoutatoms.cxx:756-905). The lin / cycle slack
  (chevron 1545 EMU, process 4635) is the same rule (found 2026-11-24): the step is on the scale against the constrained size,
  not against the exact fit - chevron fits at 1/2.8 and Word takes 731/2048, process 1/3.8 -> 538/2048, cycle's node scale too.
  DocxDiagramLayout.SteppedScale now serves snake, lin and cycle; --smartart checks every layout but cycle (its node ring; connectors fixed 2026-11-24),
  the vertical lists and the hierarchies within 2.5 EMU of Word's drawing (44 layouts). LibreOffice's lin fit has no steps
  (oox/source/drawingml/diagram/diagramlayoutatoms.cxx:11763, :13089; no 2048 anywhere in the file).
- Charts: DocxChart draws c:chart from the cached values as SVG (bar / column clustered / stacked / percent, line, area,
  pie, doughnut, of-pie as a pie, scatter, radar, bubble, stock and surface as lines; 3-D kinds as 2-D), titles, axes,
  gridlines, legend, data labels; colours from the series / points or LibreOffice's chart style patterns
  (objectformatter.cxx). Layout and automatic axis scaling are our own. chartex charts (cx:chart: waterfall, treemap,
  sunburst, histogram, box and whisker, funnel, region map) show their mc:Fallback picture.
- chartex (2026-11-04, DocxChartEx): histogram (binning: size / count / Scott's rule, underflow / overflow), pareto,
  waterfall (subtotals, connectors), funnel, box and whisker (QUARTILE.EXC / .INC, 1.5 IQR whiskers, outliers, mean),
  treemap (squarified, banner / overlapping parent labels), sunburst, and region maps from a "clear" geography cache
  (Bing point-compressed rings; mercator / miller / robinson / albers). Only a region map cached as "binary" (format not
  specified, [MS-ODRAWXML] 2.24.3.29) shows its mc:Fallback picture. Search reads their document text (titles, legend,
  categories, data labels; not computed bin ranges).
- Pattern fills: the exact 8 x 8 cell of each prstPattern (GDI+ hatch bitmaps, Wine gdiplus brush.c), an SVG pattern of
  0.75 pt pixels, over the background colour; replaces LibreOffice's hatch approximation.
- WordArt (DocxWordArt): DrawingML a:prstTxWarp (wps:bodyPr) mapped to its WordArt shape type and adjust units as LibreOffice  does (presetgeometrynames.cxx, fontworkhelpers.cxx:95-148), VML v:shape types 136-175 with v:textpath; drawn by the shared  WordOfficeArtGeometry.Preset + WordOfficeArtFontwork.Apply in the run's w14:textFill / w:color (DrawingML) or the fill colour  (VML). Search: the DrawingML text box text once; the VML v:textpath string once (byte scanner, reference reader, and notes,
  where the note parser sees the stripped layout's textpathString); none inside mc:Fallback.
- Search: SmartArt shape text and chart text (title, axis titles, legend, category and data labels; not value-axis
  numbers) are fed after their block's text, once, by both the byte scanner and the reference reader (dgm:relIds /
  c:chart outside mc:Fallback); notes likewise.
- Search: shape text is w:txbxContent text, found once (mc:Fallback skipped by both scanner and reference).
- Checks: `--fidelity` DocxShapesFidelityTest and DocxDrawingFidelityTest; live `vue-demo/playwright/docxDrawingDetailsCheck.mjs TestOutput/fidelity-v1-drawing-details.docx` (every path parses, gradients resolve, markers measured at the line ends) (hand-worked values from the cited source:
  dashes, every line end, alpha, arcTo, path without w / h, every guide operator, darken / lighten, theme styles, grpFill,
  VML strokes); live `vue-demo/playwright/docxShapesCheck.mjs TestOutput/fidelity-v1-shapes.docx`
  (SVG boxes measured in the DOM, text once, no console errors).

### RTF text boxes and shapes (2026-11-03)

Sources read online 2026-11-03: "Word 97 RTF for Drawing Objects (Shapes)" (the RTF spec's shapes appendix,
techshelps.github.io/MSDN/SPECS/newrtf/word97rtffordrawingobjectsshapes.htm: \shp / \shpinst / \sp / \sn / \sv, \shptxt "must
come after all the other properties ... inside the \shpinst destination", \shprslt = the Word 6/95 copy, \shpgrp "can be
substituted for a {\shp} at any place", units: EMU, colours 24 bit, booleans 1 / 0, ShapeType table); LibreOffice core master
sw/source/writerfilter/rtftok/rtfsdrimport.cxx (defaults: fFilled on :199, white fill :360-363, black 0.75 pt line :382-384,
insets 91440 / 45720 EMU :113-124, BGR colours :459 / :476, fLine 0 = none :183-190, rotation 16.16 clockwise :245-249, group
child = relLeft.. in groupLeft.. scaled to the group's box :1036-1053, shapeType unset = rectangle :293-300, gtextUNICODE = the
shape's text :442 / :949-957); svx EnhancedCustomShapeGeometry.cxx (MSO outlines in a 21600 space, see `WordOfficeArtShapeTypes`).

- **One parse for all sinks**: `RtfParser.OpenShape` / `CloseShapeGroup` read \shp and \shpgrp in the index pass, the search and
  the renderer alike (no more `ReadShape` byte scan for the renderer only). Inside a shape \par / \sect / \cell / 
ow are
  `TextBoxParagraphEnd` - a block never ends in a shape, so block boundaries, snapshots and block values are unchanged; the
  index counts the shape as the 8-character placeholder it was. Text-box text is not the block's text (no heading text, length,
  list counting, \listtext label). \shprslt is skipped (the shape is read from \shpinst). Unknown words inside a shape (outside
  its text) are shape keywords and not audited.
- **Search**: \shptxt text (and gtextUNICODE) is fed to the matcher once, between separators (shape start / end, each box
  paragraph end), in `RtfSearchTextSink` and the one-pass `RtfSpanSearch` alike; `--rtf-search-golden` stays equal.
- **Renderer**: a lone pib picture keeps the old picture path (ids unchanged). A plain rectangle text box (shapeType unset / 1 /
  202, not rotated or flipped) = `WordPictureHtml.OpenTextBox` with the line as border, the fill, insets, fFitShapeToText = grows.
  Everything else = `WordShapeHtml` (one frame at the root placement, outlines in one SVG, each \shptxt over its shape, group
  pictures at their box); geometry by `Html/WordOfficeArtShapeTypes` (shared with .doc), adjustValue / adjust2Value honoured.
  Placement as RTF pictures. Text-box paragraphs = `text-box-paragraph` block spans.
- Check: `--fidelity` RtfShapesFidelityTest (hand-written .rtf; the .odt shapes fixture saved as .rtf by LibreOffice - its RTF
  export drops draw:g groups); live `vue-demo/playwright/rtfDocShapesCheck.mjs <file> <frames> <texts...>`.

### .doc text boxes and shapes (2026-11-03)

Sources read online 2026-11-03: LibreOffice core master sw/source/filter/ww8/ww8graf.cxx:852-945 (GetTxbxTextSttEndCp: lTxid
story / sequence, fReusable, break table, last mark dropped), ww8scan.cxx:5730-5760 (text-box story base CP), :5969-5976 (ccpTxbx),
:6138-6150 / :6208-6216 (PlcftxbxTxt index 56, PlcftxbxBkd index 75), :1866 (22-byte FTXBXS), ww8struc.hxx:967-975 (WW8_TXBXS),
ww8par.cxx:3594-3622 + ww8par.hxx:1737 (a 0x01 inside a SHAPE field result is skipped), fields.cxx:129 (field 95 = SHAPE);
include/svx/msdffdef.hxx (property ids, MSO_LineDashing, record types), include/filter/msfilter/escherex.hxx:83-99 (FSP flags),
filter/source/msfilter/msdffimp.cxx (line :903-1050 incl. dash patterns, fill :1313-1330, text insets :1474-1477, FitTextToShape
:1598, MSO_CLR :3420-3600, lTxid :5560), dffpropset.cxx (boolean groups :1146-1157, defaults table), svx
EnhancedCustomShapeGeometry.cxx (default filling / stroking tables :6155-6213); [MS-DOC] 2.8.30 PlcfTxbxBkd / 2.9.312 Tbkd (6 bytes).

- `DocBinaryFloatingPictures` now also maps spid -> its SpContainer (a group: its SpgrContainer) on the drawing walk it already
  made; `At` keeps lone pictures (ids unchanged), anything else at a 0x08 is `Drawing(cp)`: `DocBinaryDrawnShapes` reads that
  drawing's records only when its block renders (FSP type / flags, FOPT, ChildAnchor, FSPGR) into the shared `WordShape` model
  (`WordOfficeArtShapeTypes` outlines, dashes, default fill / stroke tables; `WordShapeGroups.Turn` for group rotation / flips,
  shared with RTF). Text: lTxid -> `DocBinaryTextBoxStories` -> a CP range of the text-box story, rendered by the normal
  paragraph renderer as `text-box-paragraph` spans. Plain rectangle text boxes use `WordPictureHtml.OpenTextBox`.
- **Search**: the text-box story was never searched before (the one-pass cursor reads the main text only). Now each block's
  anchored drawings feed their text-box ranges after the block text (`TextRangesIn`), in the one-pass and the block-range
  path alike - each story part once, at its shape's anchor.
- Checks: `--fidelity` DocBinaryShapesFidelityTest (the .odt shapes fixture saved as .doc by LibreOffice: every box text shown
  and found once, no placeholder; POI Bug41898.doc and LibreOffice tdf112618 / tdf76349 / shapes-line-ellipse.doc); live
  `vue-demo/playwright/rtfDocShapesCheck.mjs` on the LibreOffice .doc.
- Not done yet (next): the full MSO preset table (only the outlines in `WordOfficeArtShapeTypes` are drawn; other types are a
  box of their size), custom geometry (pVertices / pSegmentInfo), gradient / pattern / picture fills (fillType), WordArt text
  (gtextUNICODE complex property in .doc), header / footer shapes (PlcSpaHdr), text-box tables drawn as paragraphs, system
  colours (the defaults are used), RTF fillType gradients.

### OfficeArt presets and line ends for RTF and .doc (2026-11-04)

- **Every MSO preset**: `scripts/generate-officeart-shapes.py` copies LibreOffice's svx EnhancedCustomShapeGeometry.cxx tables
  (GetCustomShapeContent: 190 types - vertices, segments, calculation records, default adjust values, coordinate size) into
  the generated `Html/WordOfficeArtShapeDefinitions.cs`; `Html/WordOfficeArtGeometry.cs` evaluates them as LibreOffice does
  (EnhancedCustomShape2d.cxx GetEquation :88-330 and CreateSubPath :2078-2690, svdoashp.cxx lcl_ShapeSegmentFromBinary
  :96-165, tools poly.cxx arcs :246-330) into the shared `WordShapePath` model; adjustValue .. adjust10Value honoured. Types
  without a table (e.g. 0 = not primitive) stay a box. Regenerate:
  `python scripts/generate-officeart-shapes.py <EnhancedCustomShapeGeometry.cxx> <include/svx/msdffdef.hxx> FastDocView/Html/WordOfficeArtShapeDefinitions.cs`.
- **Line ends** (both formats): MSOLINEEND 1-5 ([MS-ODRAW] 2.4.16; 6 / 7 "MUST be ignored"; the RTF shapes page's list
  numbers the open arrow 6 and its lineDashing list skips 5 - both disagree with [MS-ODRAW] / msdffdef.hxx, which are followed),
  width / length 2.4.17 / 2.4.18, drawn with LibreOffice's binary arrow geometry (msdffimp.cxx:786-900 GetLineArrow: 2 pt
  minimum, factors 2 / 3 / 5, open arrow 3.5 / 4.5 / 6, diamond and oval centred) through the shared line-end drawing
  (`WordShape.HeadMarker` / `TailMarker`). .doc: only with fArrowheadsOK (line booleans 0x10, msdffimp.cxx:1063).
- RTF fill default now follows the OfficeArt table too (a line is not filled: LibreOffice makes it a LineShape).
- Check: `--fidelity` WordOfficeArtGeometryTest (every table finite) and RtfShapesFidelityTest outlines (ellipse, triangle,
  round rectangle, diamond, smiley, arrow, line + arrow end).
- **Colours** (both formats, 2026-11-04): `Html/WordOfficeArtColor` resolves MSO_CLR as msdffimp.cxx:3420-3640 - scheme colours
  (no palette in Word) = the property default, system colours = LibreOffice's standard StyleSettings values
  (vcl settings.cxx:497-559) or another property (0xF0..0xFF), then gray / darken / lighten / add / subtract / black-white /
  inverts; a system colour that names another system colour keeps Word's manager default white (ww8par.cxx:500-501).
- **Fills** (both formats): `Html/WordOfficeArtFill` follows msdffimp.cxx ApplyFillAttributes / ImportGradientColor /
  ApplyRectangularGradientAsBitmap - solid; shade 4 / 7 / 8 linear or axial (focus 40..60) with LibreOffice's colour swaps
  (angle >= 0, focus 0, negative focus, axial) and the box grown to the turned extent (basegfx gradienttools.cxx
  init1DGradientInfo); shade shape 6 rectangular (aspect-corrected, getRectangularGradientAlpha) and shade centre 5 as the
  bitmap LibreOffice renders (rectangles shrinking toward fillToRight / fillToBottom, fillShadeColors) - both drawn in 64
  steps; fill / back opacity as stop opacity; pattern 1 = the fill blip's DIB pixels (black = back colour); texture 2 /
  picture 3 = the fill blip by id through the shared picture-fill layer (`WordShapeHtml` FillPictureId / FillPicture; tiled at fillWidth / fillHeight for a
  texture). .doc fill pictures have ids "sf" + BStore index; RTF fill picts count among the block's pictures.
- **Own geometry**: .doc pVertices / pSegmentInfo / pFormulas (complex FOPT data read as dffpropset.cxx does, incl. the
  6-byte array header fix) and RTF pVerticies / pSegmentInfo / geoLeft..geoBottom, evaluated by `WordOfficeArtGeometry.Custom`
  (binary segment encoding msdffimp.cxx:2267-2390, binary angle-ellipse rule).
- **WordArt**: .doc gtextUNICODE / gtextFont / gtextSize (complex strings) and RTF gtext* are the shape's text, centred in
  its font and size, searched once; with the text-effect bit (.doc gtext booleans 0x4000, RTF fGtext) the outline is not drawn
  and the text takes the fill colour (LibreOffice renders Fontwork instead of the outline). Its layout: "Text effects on their outlines" below.
- Checks: RtfShapesFidelityTest blocks 8-9; DocBinaryShapesFidelityTest (the RTF fixture and a Fontwork .fodt saved as .doc
  by LibreOffice).
- **Tables inside text boxes** (both formats): .doc text-box story paragraphs in a table are grouped up to their row-end mark
  and drawn by `RenderRow` as in the body; RTF \cell / \row inside {\shptxt} are `TextBoxCellEnd` / `TextBoxRowEnd` (never a
  block end) and the renderer draws the box's own table rows; the box's \trowd does not replace the outer row definition
  (saved and restored around the text box).
- **.doc header / footer shapes**: `DocBinaryWindowedDocument.HeaderDrawings` reads PlcSpaHdr (FibRgFcLcb97 41) with the header
  text-box story (PlcfHdrtxbxTxt 58, PlcfHdrtxbxBkd 76, after the main text-box story by ccpTxbx; ccpHdrTxbx at 0x68), anchors
  counted from the header story's start (ww8par.cxx:3656 / ww8graf.cxx:2605-2620). Ready for the paged view: `AnchorCps`,
  `Drawing(cp)`, `At(cp)`; the flow view shows no headers, so they never reach the body or its search
  (DocBinaryShapesFidelityTest: a LibreOffice-saved header with a text box and an ellipse).

### RTF audit at 0 (2026-11-04)

- `--rtf --corpus` (test-data's 715 RTF files) now reports 0 unhandled control words. Words LibreOffice's tokenizer does not
  know (damaged input, other tools' words, wrongly cased ones - control words are case sensitive) are ignored as LibreOffice
  ignores them (rtftokenizer.cxx:2169-2175 "unknown keyword"); the audit tells them apart with
  `FastDocView.Tests/LibreOfficeRtfKeywords.cs` (generated by `scripts/generate-libreoffice-rtf-keywords.py` from rtftokenizer.cxx)
  and prints them separately. Real words without a visible effect here are listed in `RtfFormattingAudit.IgnoredByDesign` with
  the LibreOffice source that shows why (no dispatch case, paged-layout only, vertical text, Word 6 drawing objects).
- `\lbrN` is now rendered: the next `\line` clears left / right / both floats (rtfdispatchvalue.cxx:1779-1800 LBR -> w:br clear),
  kept in two state bits, reset by `\plain`.

### Text effects on their outlines (WordArt / Fontwork, RTF and .doc, 2026-11-04)

- `Html/WordOfficeArtFontwork.cs` lays text effects out as LibreOffice's EnhancedCustomShapeFontWork.cxx does: the outlines are
  the shape's evaluated sub-paths; odd count = single-line mode (one area per outline), even = pairs (upper, lower); lines are
  shared out over the areas in order; a line's height is the shape's height / the most lines in an area; its width is fitted
  to the outline length (SVG textLength, lengthAdjust spacingAndGlyphs). Single-line: SVG textPath turns every glyph along the
  outline with its centre on it (several lines: the outline moved along its normals). Pairs: the text runs halfway between the
  two outlines (fraction-by-length), sized to their mean gap.
- The text-effect shape draws only its text, filled with its fill (gradients too); the outline is not drawn. Search unchanged
  (.doc gtextUNICODE and RTF gtext text are still fed once).
- **2026-12-28, the page finishes text effects with the browser's font metrics: paged-view/src/fontwork.ts** (`layoutFontwork`, used by the Pages view's and the app's other view; it was
  the app's fastDocViewFontwork.ts, which bent a picture of the text and had no line round the letters). The writer marks each line with data-fontwork-* attributes
  (`WordShapeHtml.AppendTextOnPaths`); without the script the midline layout above remains. As EnhancedCustomShapeFontWork.cxx: the lines of a text area are set together at one size, aligned
  within the widest, and every point of their letters goes between the two outlines (`GetTextAreaOutline`, `FitTextOutlinesToShapeOutlines`); all letters are one path with the shape's fill and
  line (`CreateSdrObjectFromParagraphOutlines`). A browser gives no glyph outlines, so the lines are drawn once in a canvas of at most 200,000 pixels and their edges followed (marching
  squares, a part of a pixel exact). Sharp at every zoom, so nothing is done again on zoom or on another screen.
- **What fills the shape** (`WordTextEffectFit`; all measured in Word's prints, scripts/word-stamp-probe.ps1 and word-stamp-formats-probe.ps1):

| In the file | Word | LibreOffice | Here |
|---|---|---|---|
| `trim="t"`, gtextFShrinkFit 1; DrawingML and ODF always | the letters fill the shape; lines a font line height apart | the letters fill it; lines one em apart (`GetTextAreaOutline`, nSingleLineHeight) | as LibreOffice |
| no trim | the font's em fills it: one em less the descent above the first baseline to the descent below the last, as wide as the text runs on | the shape is made as high as the text's proportions ask (vmlformatting.cxx `TextpathModel::pushToPropMap`) | as Word: the size in the file stays |
| `fitshape="f"`, gtextFStretch 0 | not stretched: the lines are shared out over the outlines, their em centred on them, at the one size at which the widest fills its outline | not read: as above | as Word |
| gtextFStretch left out | the shape type's own: on for types 136 - 175, off for others (Word saves an inline text effect as type 100) | not read | as Word |
| a narrower line | centred | VML: at the left (24.2.7 as run) | centred |

- Not drawn as Word: an arch in the text that Word saved as .doc or .rtf comes as a shape of its own whose angles are formulas, and the whole ellipse is drawn; LibreOffice 24.2.7 draws
  it so too. An inline text effect in .rtf is a metafile there, shown as a missing picture (LibreOffice shows nothing). Bold and italic of `v:textpath` are not read, nor by LibreOffice.
- Work: once for each shape put in a page or read in the continuous view, by its own letters (about 5 ms between two outlines, 0.2 ms on a path); nothing on scrolling or zooming.
- Checks: `--fidelity` (DocxWordArtFidelityTest, DocBinaryShapesFidelityTest with `fidelity-v1-fontwork-curved.fodt`, RtfShapesFidelityTest); paged-view/playwright/fontworkCheck.mjs on
  scripts/make-fontwork-cases.py (19 cases against Word's print; `Pages view checks`, floats job).
- **2026-11-04, the fill spans the text's own bounds**: LibreOffice puts all glyph outlines of a text effect into one path
  object with the shape's fill (EnhancedCustomShapeFontWork.cxx:1096-1130 CreateSdrObjectFromParagraphOutlines), so its
  gradient spans the text, not the shape's box. The page copies the paint over the union of the letters and the single-line
  text boxes (linear gradients laid out again at their angle, rectangular shades mapped, patterns keep their tile); live check
  on the inflate fixture (its gradient runs from the ink's top to its bottom).

## Word fields (all formats) (branch work/word-fields, 2026-11-04)

One engine in `Fields/` for .docx, .doc and .rtf; each format only finds the field marks:

| Format | Begin / separator / end | Flags | Open fields at a block start |
|---|---|---|---|
| .docx | w:fldChar begin / separate / end (any run, any paragraph), w:fldSimple w:instr | w:dirty, w:fldLock; w:ffData form state | open-field stacks, and the counters worked out from the counted-field records (index format 36, "Counted fields" below) |
| .doc | 0x13 / 0x14 / 0x15 in the text | PlcFld per story (FibRgFcLcb97 16 / 17 / 18 / 48 / 57 / 59, ww8scan.cxx WW8Fib read order): fResultDirty 0x04, fLocked 0x10, fPrivateResult 0x20 (POI FLDAbstractType.java:34-41; LibreOffice ww8par5.cxx:1628); FFData at the code's 0x01 data location + 68 (PICF, ww8graf2.cxx:442-457; ww8par3.cxx:2127-2240) | rebuilt per block from PlcFld (`DocBinaryFields.OpenAt`: parent chain, code re-read); counters computed once on first need |
| .rtf | {\field ... {\*\fldinst} {\fldrslt}} | \fldlock, \fldpriv (\flddirty is a formatting mark in RTF 1.5 "Fields", not a recalculation); {\*\formfield} \fftype \ffres \ffdefres {\*\ffl} {\*\ffdeftext} (RTF 1.5 "Form Fields"; LibreOffice rtfdispatchvalue.cxx:1426-1455) | anchor heads carry the open fields + counters, span rescans track them per block (index format 7) |

- `WordFieldStack` decides what shows: codes never; a nested field's result inside a code is part of that code
  ({ IF { = 2+2 } = 4 ...}); a cached result once; a page-number field (PAGE, PAGEREF, NUMPAGES, SECTION, SECTIONPAGES)
  is a placeholder `<span class="field-page-placeholder">#</span>` (PAGEREF \h still links); XE / TC / TA / RD / SET /
  ASK / PRIVATE / NEXT / NEXTIF / SKIPIF / PRINT show nothing; a private result (.doc fPrivateResult, RTF \fldpriv - Word
  marks form fields so) never shows. Computed: a field with no result, a dirty one that is not locked (.docx w:dirty, .doc
  fResultDirty) and the fields Word draws from their code (EQ, MACROBUTTON, GOTOBUTTON, LISTNUM, AUTONUM*, ADVANCE,
  FORMCHECKBOX, FORMDROPDOWN, SYMBOL - their result text is empty in Word 16). Locked = never recomputed.
- Search reads exactly that: a cached result once, computed text, never codes, placeholders or hidden fields. Every
  reader runs the same stack: .docx byte scanner + reference XmlReader (notes with fields go to the parsed path), .doc one
  pass + per-block ranges, .rtf span search + per-block reparse.
- Computed (Word 16 on the dev machine is the reference: COM Fields.Add + Update; values in WordFieldsFidelityTest):
  `=` formulas (17.16.3; -2^2 = 4; the default result rounds to max(2, decimals written); table cells A1 / A1:B2 / RnCn /
  LEFT / RIGHT / ABOVE / BELOW; bookmarks; Word's error texts), IF, COMPARE (wildcards), QUOTE (an unquoted number is a
  character code), SYMBOL (symbol fonts through U+F0xx), MERGEFIELD «name», DATE / TIME (the system culture's short
  patterns), CREATEDATE / SAVEDATE / PRINTDATE and AUTHOR ... NUMWORDS / DOCPROPERTY / DOCVARIABLE / INFO / FILENAME /
  FILESIZE from the document's properties (docProps core / app / custom + settings docVars; OLE SummaryInformation +
  DocumentSummaryInformation, PIDs from POI PropertyIDMap.java; RTF {\info} \userprops \docvar), SEQ (\r \c \h \s, counted
  at index time), AUTONUM* and LISTNUM (one counter / one level set shared by all list names, as Word 16 counts), REF
  (bookmark text), form fields (checkbox ☒ / ☐, drop-down entry, text default), MACROBUTTON / GOTOBUTTON text
  (GOTOBUTTON links), EQ as MathML Core (\a \b \d \f \i \l \o \r \s \x), ADVANCE \l / \r as a gap.
- Switches: \* Arabic ArabicDash alphabetic / ALPHABETIC roman / ROMAN Ordinal OrdText CardText DollarText Hex hebrew1
  (up to 392) hebrew2 (one ת per 22 - Word's field rule, not the list rule) Upper Lower FirstCap Caps; a \* number format
  wins over \#; \# pictures (0 # x . , - + 'text', ; sections, half away from zero); \@ date pictures.
- Computed from the index too (2026-11-04): REF \n \r \w as Word 16 writes them (COM: a list "%1)" "%2)" "%3)" at 2) b) i)
  → \n "i)", \w "2)b)i)", \r "i)" both from inside 2)b) and from outside the list; a trailing period dropped, "1." → "1").
  .docx builds the full context in the list counter (each level's own lvlText with the counters; an upper level already in a
  deeper level's text, %1 in "%1.%2.", is not repeated); .rtf walks back over the blocks' list levels to the nearest
  paragraph of each upper level; .doc builds it like .docx in its list counter during the span scan (each level's
  xst with the counters; a level a deeper xst holds as a placeholder, rgbxchNums, is not repeated) - no index change, the
  span anchors already carry the counter state (fields-lists-v1.doc, Word 16 via COM, same values). \p writes
  "above" / "below", or Word 16's Hebrew "מעל" / "מתחת" when the document is right-to-left (Word follows the field's text
  language; the readers know the document's direction, not each run's language, before any text). NOTEREF (\f \p);
  STYLEREF (back from the field's block, then forward - flow view has no page for Word's page-relative search or \l; Word's
  Hebrew error when no paragraph has the style; .docx by the index's per-block style ids and w:name, .doc by each
  paragraph's istd and STD name, .rtf by each block's first-paragraph \sN from the span scans and its \stylesheet name);
  TOC (\o / \n levels, built from the index's headings inside the field's block, page numbers as placeholders, \h entries
  link "#block-<index>" - the app's FastDocViewPage jumps there like a bookmark); INDEX (XE "main:sub", \t, \e, \f; entries
  collected at index time: .docx format 15, .rtf format 8, .doc read once from PlcFld) and TOA (TA \l by \c category);
  BARCODE as POSTNET bars in SVG (Wikipedia "POSTNET" from USPS Publication 25) and \f A-E as Facing Identification Marks
  (A 110010011, B 101101101, C 110101011, D 111010111, E 101000101 - Wikipedia "Facing Identification Mark" from the USPS
  Domestic Mail Manual 708.9 / 202); ADVANCE \u / \d raise / lower the paragraph's later runs (position: relative) - \x / \y
  are page positions (paged view TODO).
  A TOC without a result elsewhere: LibreOffice shows one empty line and builds nothing (.docx: DomainMapper_Impl.cxx handleToc /
  StartIndexSectionChecked / PopFieldContext; .doc: ww8par5.cxx Read_F_Tox, nLRes < 3; run with 24.2). Word (run 51505431946,
  scripts/word-toc-without-result-probe.ps1, messages off): the field alone an empty line; with settings.xml w:updateFields the list, built
  on opening, then an empty paragraph; with w:dirty on the field the same. Ours builds it always.
- RTF 
 \w walk back at most 4096 blocks and stop at another list's paragraph (\ls per block from the span scans);
  STYLEREF looks at most 4096 blocks each way - every block read is a span rescan (no per-style table in the index).
- RTF field lookups read through a second block table whose rescans compute no fields: a lookup runs while the document's
  table is mid-rescan and must not re-enter it.
- .docx lookups cannot re-enter a scan (checked 2026-11-04): a span scan only feeds the scanner and the list labeller (no
  fields); a render reads its blocks' XML whole before any field computes, and search feeds its own buffer - a lookup's
  rescan touches only the scan chunk and the ring. Harness: REF \w to far spans, more spans than the cache holds, random
  window order and search (DocxListLookupsAcrossSpans).
- Bookmark lookups during a render never scan on: while the first open is still indexing, a bookmark not found yet is
  unknown (the field shows nothing until the index completes), not missing. .doc SEQ \s heading positions are read once.
- Still not computed: INCLUDETEXT / INCLUDEPICTURE (never fetched), USERNAME / USERINITIALS / USERADDRESS without an
  argument (Word's user settings, not the document's). DATE \h / \s: Word 16 on a Hebrew system wrote the same Gregorian
  date with \h. Number words are English (Word 16 wrote English CardText for Hebrew text too); DollarText's "and" follows
  Word's UI language (the Hebrew UI wrote "ו-"; we write "and"); error texts are Word 16's Hebrew ones.
- RTF REF without a result reads from {\*\bkmkstart} to {\*\bkmkend} (on into later blocks when the bookmark spans them).
- **Paged view TODO**: PAGE / NUMPAGES / SECTION / SECTIONPAGES / PAGEREF placeholders get their numbers when the paged
  view lays out pages.
- Index format 36 is this one's (counted fields). The Layout tab's branch (`wip/layout-tab-2`) has a 36 of its own (a gutter at the top of the page): merged after this, it takes 37.
- Pages kept drawn (`PagedView`): a block or a note that an edit elsewhere reaches (`isReached`: `showsCounter`, `readsOtherBlocks`) is drawn anew on a page that stands, the
  rest of the page keeps its elements (keptPagesCheck "a counter and a note that reads the text, on a page kept"). PAGED_LAYOUT_VERSION stays 46, not released yet.
- Counted fields (2026-12-25, index format 36): the index keeps one record per SEQ / AUTONUM / LISTNUM field and per heading (an empty one too:
  it starts SEQ \s over; before its own fields), what it does to the counters (`WordFieldCount`), in body order beside the note and bookmark records
  (DocxBlockRecordTree). Before, every block after the first SEQ held the counters as text in its open-field entry, so each edit of a heading or
  a field paragraph anywhere after one caption read the whole body again.

  | | VS Code (textModelTokens.ts, tokenizer states) | LibreOffice (DocumentFieldsManager.cxx) | Ours (DocxCounterStates) |
  |---|---|---|---|
  | What is kept | the end state of every line (`TokenizationStateStore`) | a sorted list of all fields, made again from the field types at every update (docfld.cxx `SwDocUpdateField::MakeFieldList`, called with bAll = true), each field with its value | a record per counted field; the counters every 256 of them |
  | State at a place | the line's | the value in the field | from the last kept state on, at most 256 records; the first time after an edit that moved the counters, the records since it |
  | After an edit | lines after are invalid until an end state equals the old one | `UpdateExpFields`: every field again | the counters after the changed blocks compared with the old: the same = done, the kept states shifted; else as below |
  | The rest | `DefaultBackgroundTokenizer`, when idle, until a state is as before | the idle job (DocumentTimerManager.cxx `DoIdleJobs`), all fields | nothing waits: the kept states after the edit are dropped and made again by the first question there; no idle count |
  | How the edit says it | `onDidChangeTokens` with the lines | a flag, set when a changed paragraph holds a field or is a heading (`SetFieldsDirty`) | `DocxBlocksChange.Counted` of the edit, its undo and its redo: from the first block that shows another number to the last, looked for in the next 512 records, else to the end; a kept block is read again when it is in there and shows a counter (`ShowsCounter`) |
  | References (REF) | none | after the numbers, all of them, in the same idle job (`DoIdleJobs`: `UpdateExpFields`, `UpdateTableFields`, `UpdateRefFields`) | `IsReadElsewhere`: the kept blocks with a field that reads other blocks, above the edit too |

  LibreOffice does: an edit marks the fields dirty (DocumentFieldsManager.cxx `DocumentFieldsManager::SetFieldsDirty`: looks at the changed nodes only),
  the values are counted when idle (DocumentTimerManager.cxx `DocumentTimerManager::DoIdleJobs`, case IdleJob::Fields -> `UpdateExpFields`).
  SEQ without a name has no counter (Word 16: "Error! No sequence specified.", probe run 51444830166, case counters).
  Word 16 as measured (word-automation-probe run 51491980241, part counting, case by case; `RunWordCases`):
  - \s belongs to the field that has it: it starts over when a heading of its level or a higher one stands between it and the last SEQ of the name, with \s
    or without (seq-level-of-one-field, seq-levels). \c beside \s says nothing. A state so holds, per name, the highest heading since its last field.
  - A heading comes before its own fields (seq-in-heading, seq-in-heading-after-captions). LibreOffice's `SwNode::FindOutlineNodeOfLevel` (docnode/node.cxx)
    finds the paragraph itself too, but its import of a .docx reads no \s (DomainMapper_Impl.cxx `CloseFieldCommand`, FIELD_SEQ: "TODO \s isn't handled").
  - \h hides the number, not beside a \* format; MERGEFORMAT and CHARFORMAT are none (seq-hidden). Not measured: \h with Upper, Lower, Caps, FirstCap (shown here).
  - { SEQ name bookmark } shows the counter at the bookmark and does not count; 0 before the first field of the name; without the bookmark
    "Error! Bookmark not defined." (counter-at-bookmark), here only where the file holds no result: Word's Hebrew wording was not seen, a saved result has it. Measured with a bookmark around the number; around more, the bookmark's end is taken (not measured). LibreOffice reads
    "name bookmark" as one name of its own (FIELD_SEQ again).
  - A tracked deletion: a deleted row's fields do not count (seq-in-deleted-row, the changes shown; hidden the case could not read them); a heading whose
    paragraph mark is deleted starts nothing over (seq-after-deleted-heading). Find reads no deleted row, as none is drawn.
  - A REF shows its bookmark's number as counted, not as saved, before and after it alike (ref-to-moved-caption).
  Find runs its counters over a piece of 1000 blocks: it is told of the headings in it; before, a number after \s could be found where another was drawn.
  For a name no field outside the edit has, no counted field is told, only `IsReadElsewhere` (a { SEQ name bookmark } counts nothing and may stand anywhere); for a heading nothing when no field has \s.
  What is saved: an edit writes its own paragraphs only, so the other captions and the references keep the results they were saved with, and the file can hold older numbers than the page shows.
  Word 16 with such a file: it prints an unlocked SEQ and REF counted again, whatever was saved; right after opening only DATE, TIME, SAVEDATE and IF held new values (field-stale-result, run on the
  development PC 2026-11-30, "Product rule: show what Word PRINTS"). Not verified in a GitHub run, nor what Word itself writes to the other captions when one is deleted and the document saved.
  Work: an edit that leaves the counters alone (letters, Enter, a paste without a caption) reads the state after its blocks, at most 256 records from a kept one; one that moves them walks at most 512
  records more; what is read again is the kept blocks that show a counter in the range. The first question far below walks the records since the edit once (10,000 captions: `RunKeptStates` prints it).
  A SEQ's range is told without its name: kept blocks between that count only another label are read again too (the work is that of the kept blocks, not the document's).
  The first edit that changes a counted field after the index is made counts the names once, one walk of the records (`CountUses`).
  Known differences: LibreOffice does them all in one idle pass, `UpdateExpFields` (every field in document order), then `UpdateRefFields`.
  - REF and { SEQ name bookmark } in a note: `SwGetRefFieldType::UpdateGetReferences` (reffld.cxx: GatherFields, then UpdateField on each) updates every reference field there is, wherever it stands. Here a note
    tells that a field in it read the body (`WordDocumentNoteHtml.ReadsOtherBlocks`); after an edit that tells something elsewhere (the rule of `DocxBlocksChange.Reaches` for a block that reads others) the page reads
    again the notes it keeps that do, no other. Read by one such edit: those notes, each with its target's block; the page's walk is over the notes it keeps (at most 800), and the pages showing one are laid out again.
    `RunInNotes`: 2 of 100 notes on 1,000 and on 50,000 paragraphs; none after a letter. Not told: a note open for typing, until it is closed.
  - REF in a header or footer: the new number when it is drawn again.
  - A REF to a bookmark around another REF: the same single loop, each `SwGetRefField::UpdateField` taking the target's text as it is then, no second pass; here it is read again with every other block that reads elsewhere.
  - A letter typed inside a bookmark, a caption's text too now that captions are edited: a REF to that bookmark keeps the old text until it is drawn again; the caption's number is told. Told, each letter
    in a bookmarked caption would read again every kept block with a field that reads elsewhere (`IsReadElsewhere` names no bookmark), not the references to that one alone.
    LibreOffice does: `DoIdleJobs` again, `UpdateRefFields`, all of them when idle.
  - A bookmark in IF or a formula: a formula field is worked out again in `UpdateExpFieldsImpl`, hidden text there too by its condition (`SwHiddenTextField::SetValue`, `Evaluate`); here when it is drawn again.
  A damaged record in the index file: `InvalidDataException`, the index is made again.

  Harness `--field-counters`: a letter in a heading, a caption and a reference far below one caption reads the body 0 times; 10,000 captions on
  50,000 paragraphs; Word's cases; references; random fields, headings, tables, edits, undo and redo against a fresh scan at every block.
  Cost of the list (GitHub, Linux, run 51454550856): 10,000 counted fields and 1,000 headings among 50,000 blocks against the same bytes with a field
  that does not count: scan 31.2 / 29.6 ms, held 7566 / 7208 KB, Find 32.6 / 27.2 ms.
- Harness: `--fields` (seconds; also in `--fidelity`): WordFieldsFidelityTest (switches, formulas, counters, .docx render
  + both search readers), WordFieldsOtherFormatsTest (test-data/word-fields/fields-v1.doc / .rtf saved by Word 16 with
  make-fields-fixtures.ps1, and hand-written RTF: no \fldrslt, \fldlock, \fldpriv, \formfield, counters across index
  anchors).

## Two-sided and contour wrap (all formats)

User decision 2026-11-04: text on both sides of an object (.docx wrapText bothSides / largest, VML side both / largest,
.doc FSPA wrk 0 / 3, RTF \shpwrk 0 / 3, ODF style:wrap parallel / dynamic / biggest) has NO top-and-bottom fallback.
CSS cannot put text on both sides of a float (CSS Shapes 1 s.2), so the object floats flush to its side (left / right as
placed; centred = left, our choice for the tie), its horizontal offset dropped, and the text wraps fully along the other
side. A one-sided wrap (left / right only) floats opposite its text and keeps its offset. `WordPictureLayout.TextSides` +
`WordPictureHtml.AppendPlacement` / `FloatsRight`. .doc reads the side from posh (0x038F in the 0xF122 record,
msdffimp.cxx:5199-5216; inside / outside as on an odd page). An object placed by its offset alone (no alignment) floats to the nearer edge of its section's text width (page width
minus margins and gutter, already in every index - `WordDocumentSection`, `WordDocumentPageSetup.TextWidthPointsAt`; the
renderer gets it per block as `ColumnWidthPt`): right when its centre lies right of the column's centre. A centred object's
centre is the column's own - the tie, left. Multi-column sections are not split: the flow view shows one column at the
full text width, so that is the width the reader sees. Offsets from other origins are converted to the column first (`WordPictureOffsetOrigin`, `WordPictureHtml.ColumnOffset`):
from the page edge (.docx relativeFrom page / leftMargin / insideMargin, VML page / left- / inner-margin-area, ODF
horizontal-rel page / page-start-margin, RTF \shpbxpage / posrelh 1, .doc bx 1) less the column start = left margin +
gutter; from the right margin area (rightMargin / outsideMargin, right- / outer-margin-area, page-end-margin) plus the text
width. Inside / outside are taken as an odd page. A character / frame origin is not converted (left). The column start is
stored per section next to the text width (index formats: .docx 16, RTF 9, ODT 11; .doc reads its SEP at open).
Not done: a right-to-left section's gutter on the right (w:rtlGutter / 
tlgutter) - the gutter is always counted on the left.

Contour wrap = CSS `shape-outside:polygon(...)` from `WordPictureContour.ShapeOutsideCss` (the outline's extreme on the
text side per 1 pt row, at most 2000 rows; gap on the text side as shape-margin; through drawn as tight - a float keeps
its text on one side). The contour:
- .docx wp:wrapTight / wp:wrapThrough wp:wrapPolygon (ECMA-376 Part 1 20.4.2.16-18), VML wrapcoords (tight / through);
  Word's 21600 x 21600 space over the object ([MS-OI29500] as quoted by LibreOffice WrapPolygonHandler.cxx:120-129).
- .doc FSPA wr 4 / 5 (ww8graf.cxx:2721-2725 bContour): pWrapPolygonVertices 899 (msdffimp.cxx:5574-5605, 8-byte int32 or
  4-byte int16 pairs), else the drawn shapes' own outline (`WordShapeHtml.Outlines`); a lone picture without one: its box.
- RTF \shpwr 4 / 5 with pWrapPolygonVertices "8;n;(x,y);..." (rtfsdrimport.cxx:856-885), else the shape's outline.
- "Through" is a contour wrap in Word, like tight plus the polygon's holes: ECMA-376 wp:wrapThrough (Part 1 20.4.2.17),
  MS-DOC FSPA wr 5 "wrap tightly, but allow holes" (as quoted by Apache POI fspa_type.xml from the Word 97-2007 binary
  spec; LibreOffice ww8graf.cxx:2721-2725 the same), RTF \shpwr 5 "Wrap through" (Word 97 RTF for Drawing Objects). All
  three are drawn as contour wrap. LibreOffice differs for RTF only: it reads \shpwr 5 as THROUGH = text over the object
  (rtfdispatchvalue.cxx:1255-1257). Holes cannot be laid out in CSS (one side per float), so through = tight here.
- ODF style:wrap-contour: draw:contour-polygon / contour-path, else a shape's own outlines. The page re-sweeps the
  contour when a shape grows with its text (vue-frontend fastDocViewShapeText.ts `contourPolygon`, same format).
LibreOffice's extra 15-twip shift of Word polygons (WrapPolygonHandler.cxx:99-114) is its own guess and not applied.
Checks: `--fidelity` WrapSidesAndContourFidelityTest (synthetic .rtf, picture-wrap-polygon.docx / .rtf, tdf128501.doc),
PagePlacementFidelityTest (centred wrapSquare floats left), OdtShapesFidelityTest / OdtDrawingFidelityTest (ODF).

## Error handling (2026-11-04)

- Open failures are classified by `WordDocumentOpenFailures.Classify` (encrypted, corrupt, online-only, not-found,
  unsupported format, access-denied); encrypted files throw `WordDocumentEncryptedException`, cloud placeholders
  `WordDocumentOnlineOnlyException`. Hosts map the class to their own translated message.
- `WordDocumentBlockRenderGuard`: a window whose render throws a content error is rendered again block by block;
  blocks that still fail become the "unsupported" placeholder, reported once per document through
  `BlockRenderFailed`. IO errors (file changed / gone), cancellation and OOM are never swallowed.
  Harness: `CorpusRegressionTest.RunOpenFailureClasses` / `RunMalformedBlock`; live: `playwright/errorsCheck.mjs`.
### Production fixes (2026-11-04)

- **.docx w:moveFrom / w:ruby: search = what is rendered.** w:moveFrom (a tracked move's source) is hidden by the renderer
  (Word's final view) and now skipped by every search path too (byte scanner, reference reader, note scanners). w:ruby used to
  render nothing; it now renders as HTML `<ruby>base<rt>guide</rt></ruby>`; search feeds the base only (w:rt skipped, as
  text:ruby-text already is in .odt). The note byte scanner leaves notes with w:moveFrom / w:rt to the parsed path.
  Check: `DocxFidelityTest.MoveFromAndRubySearch` (body + note).
- **ODT office:binary-data without '=' padding** (LibreOffice's tdf145542 .fodt files) gave a picture id whose read failed
  (404, broken image in the page): the head check decoded 16 characters, the read decoded the whole and threw. Both now decode
  as LibreOffice does (comphelper/source/misc/base64.cxx `Base64::decodeSomeChars`, read online 2026-11-04: non-alphabet
  characters skipped, complete 4-character groups decoded, an unfinished last group dropped).
  Check: `OdtDrawingFidelityTest.UnpaddedBinaryPicture`.
- **Notes pane for .rtf / .odt / .fodt**: RenderNotes = the blocks' notes verified for all three (`NotesWindowTest` now
  includes a synthetic .fodt) and live in the notes pane. Notes-only render: done 2026-11-23 (below).


## Notes-only render (2026-11-23)

Goal (user): notes (pane, notes window, tooltip, jump to a note) as instant as body text - a notes page in the same ms
range as a body window of the same size, cold and warm. Harness: `--notes-speed [files]` (many-notes synthetic .docx /
.odt / .fodt / .rtf, 40 000 blocks, plus the files given; `FDV_NOTES_SPEED_ONLY=.odt` limits the synthetic set). It prints,
per file, every note in pages of 20 vs a body window of 20 blocks at each page's start, 200 random single notes vs 200
random single blocks, the first page after a fresh open (cold) for both, and a SHA-256 over every note (kind, number,
label, HTML): equal before / after = byte-identical. `NotesWindowTest` (in `--fidelity` and `--real`) still checks every
windowed note equals the note the blocks deliver.

- .docx / .doc were already notes-only (each note read from its own part / CP range). They are faster than body windows.
- .rtf: `RenderNotes` sets `RtfBlockHtmlRenderer.IsNotesOnly`: a top-level body paragraph is not built (same state changes:
  link reopened, first-paragraph flag, baseline shift, drop-cap hand-over), the drop cap carried in from the block before a
  run is not parsed (one extra block per run before) and the body HTML is not float-hoisted. Notes are built in their own
  flow and never read the body's output.
- .odt / .fodt: `OdtBlockHtmlRenderer.IsNotesOnly`: a plain paragraph (only text, spans, spaces, tabs, line breaks,
  bookmarks and notes; no hidden-paragraph condition, no drop cap) renders only its notes, in document order, with the
  paragraph's direction set as the full render sets it. Anything else (fields, links, drawings, tables, lists) takes the
  full render, so field counters and the note order stay exactly as before.
- Measured (net10, low priority, best of 3, noisy laptop; ms; notes vs body window of the same size):

  | file | notes pages of 20 (before -> after) | body 20 blocks at the same places | 200 single notes / blocks | cold 20 notes / 20 blocks |
  |---|---|---|---|---|
  | .docx synthetic (2400 notes) | 381 -> 93 (unchanged code, noise) | 309 | 78 / 976 | 1.4 / 5.3 |
  | .odt synthetic (4003) | 666 -> 201 | 200 | 342 / 201 | 3.2 / 2.8 |
  | .fodt synthetic (4003) | 553 -> 411 | 322 | 489 / 434 | 2.8 / 3.4 |
  | .rtf synthetic (3203) | 415 -> 293 | 278 | 716 / 825 | 15.7 / 8.7 |
  | .doc sample (239) | 177 -> 77 (unchanged code) | 61 | 151 / 1406 | 4.1 / 11.0 |
  | .docx sample (234) | 79 -> 52 (unchanged code) | 130 | 159 / 1895 | 5.7 / 23.7 |

  The same notes through the old path (the blocks' body render, one call per run): .rtf 2401, .fodt 711. Hashes equal
  before and after on all six files. Open: the .rtf cold first page (one parse per note block, 20 runs) stays about 2x a
  cold body window.
- Not changed: the sparse runs of a page (one block run per note) - the byte ring already joins near reads.


### Notes in the shipped configuration (2026-11-23)

`FastDocView.ColdBench.exe --notes [--runs N] <files>` (AOT, as shipped) times the note paths beside their body equivalents,
each probe in a fresh process after the index completed: cold = first call, warm = median of 20 at random places (same
seed both sides); the file is read once first so no probe pays the disk. Probes: note1 vs block1 (the note's own block),
tooltip (index by kind + number, then the note for display), notes20 vs noteblocks20 (the page's own note blocks through
the body path - the exact equivalent) and body20 (20 blocks where the page starts).

Measured (AOT, 5 runs, ms cold / warm):

| file | note1 | block1 | tooltip | notes20 | noteblocks20 | body20 |
|---|---|---|---|---|---|---|
| .odt synth | 1.67 / 1.45 | 1.68 / 0.92 | 1.57 / 1.31 | 1.92 / 1.56 | 2.27 / 2.00 | 1.95 / 1.54 |
| .fodt synth | 3.62 / 1.00 | 3.64 / 1.03 | 3.79 / 1.07 | 4.27 / 2.18 | 5.72 / 4.25 | 4.41 / 1.92 |
| .rtf synth | 7.81 / 1.05 | 7.64 / 1.05 | 7.80 / 1.05 | 8.47 / 1.53 | 11.81 / 5.30 | 9.03 / 1.28 |
| .docx synth | 0.93 / 0.24 | 4.69 / 3.57 | 0.93 / 0.24 | 1.63 / 0.63 | 10.09 / 7.66 | 5.50 / 4.90 |
| .doc sample | 0.74 / 0.56 | 30.81 / 0.78 | 0.77 / 0.51 | 4.20 / 5.27 | 29.90 / 10.80 | 27.98 / 2.41 |
| .docx sample | 1.97 / 0.83 | 38.60 / 4.98 | 2.76 / 1.07 | 7.92 / 1.87 | 86.54 / 14.04 | 42.76 / 6.80 |

- Against the exact equivalent (the same blocks) every note path is as fast or faster, cold and warm. The round-1 gaps
  (.odt single note, .rtf cold page) were measurement order: the first probe of a file paid the disk / JIT.
- Still above body20: .odt / .fodt / .rtf warm notes pages (+0.1 to +0.3 ms) - inline notes: the 20 holding paragraphs lie
  over ~200 blocks, and the compact table rescans the blocks between them to find their bounds (render-only, both are equal);
  .doc sample pages (5.3 vs 2.4 warm) - its notes are longer than 20 body paragraphs (each note is read from its own CP range).
  Removing the rescan needs per-note-block byte ranges in the index (format bump) plus a field-free direct render: not done.
- Fixed: .odt while the on-demand index builds, NoteReferences / RenderNotes converted (and copied) every known reference on
  every call; now each is converted once. Output unchanged (`--notes-speed` hashes equal on all six files).
- Closed (same day, index formats .odt 27 / .rtf 27): each note-holding block's values are stored at index time
  (`OdtNoteBlockTable` / `RtfNoteBlockTable`: byte range, kind, list label (+ level / layout on .odt), field state, and on
  .rtf the parser snapshot, interned). The compact tables answer those blocks from there first, so a notes page reads only
  its own blocks' bytes, no span rescan. Values are the index pass's own: `--notes-speed` hashes equal on all six files.
  AOT `--notes`, 5 runs, ms cold / warm (noisier machine than the table above; body20 beside it):
  .odt notes20 2.81 / 1.38 vs body20 5.63 / 4.57; .fodt 2.90 / 1.73 vs 6.22 / 3.74; .rtf 1.55 / 0.69 vs 19.05 / 2.84
  (rtf note1 0.51 / 0.35). Every note path is now at or under body20 on these formats.
- .doc sample notes page (5.41 warm vs body20 3.18): measured, not overhead. The 20 notes carry 44 575 HTML / 11 535 text
  characters, the 20 body blocks 8 244 / 941 - 5.4x the HTML, 12x the text. Per HTML character the notes path is ~3x
  cheaper (0.12 vs 0.39 us). `--notes` now prints the median HTML / text characters of notes20 and body20. Not changed.

Explicit document colours (run colour, underline colour, run / paragraph / cell shading, highlights) are written as
`light-dark(original, darkVariant)` by `WordHtmlColor.Css`; the page's `color-scheme` picks one, so the HTML and the
index cache stay theme-independent and a theme switch re-renders nothing. The dark variant keeps hue and chroma and
inverts CIELAB lightness, `L' = min(110 - L, 100)` (Chromium's dark mode, `dark_mode_color_filter.cc`
`LABColorFilter::InvertColor`; Word's own dark mode also shifts document colours rather than inverting them, but its
formula is not published). Auto colours are never written and inherit the page text colour. The stylesheet's own
colours are `var(--fdv-*, Word's value)`: `--fdv-text`, `--fdv-link`, `--fdv-muted`, `--fdv-muted-strong`,
`--fdv-rule`, `--fdv-table-border`, `--fdv-frame-border`; a host maps them to its theme. Not remapped: shape / text-box
fills and the text inside them (OfficeArt), which would need the fill and text remapped together.
Update (same day): shapes, text boxes, drawings, charts and SmartArt are covered too. Hosts pass every block and note
HTML through `WordHtmlColor.ThemeAwareMarkup` at their transport (Core's `FastDocViewOpenDocuments`, the dev server):
one pass over the tags rewrites each bare hex colour and each named paint colour (fill / stroke / stop-color /
colour properties; the 16 HTML names VML uses) to `light-dark()`, so a fill, its line and the auto text on it are
remapped together. Text content, `url(#id)`, `href="#id"` and values already in `light-dark()` are kept; pictures are
`<img>` and never change (as in Word). The renderers keep writing plain colours, which the fidelity harness checks.
Live (2026-11-04, shapes / ODT / RTF / chartex / SmartArt fixtures): fills and strokes remap, HTML identical across
themes. Known: saturated mid-lightness fills (pure red, accent blue) stay mid-lightness under L' = 110 - L, so light
auto text on them is about 2-2.6:1 - the same as Chromium's own dark mode.
Update 2 (same day): the rewrite is an allowlist - only fill / stroke / stop-color / flood-color / lighting-color /
color / bgcolor attributes and colour properties (color, background*, border*, outline*, column-rule*, text-decoration*,
text-emphasis*, shadows, SVG paint) inside style="" and <style> sheets; data-*, title, alt and every other attribute
are copied. The renderers never write <style> (MHTML's are dropped by MarkupBlockRenderer), but the sheets are handled
anyway. A shape / text box whose first solid fill is better read with dark text once remapped (WCAG contrast of #000
vs #d4d4d4 against the dark variant) gets class dark-text-on-fill = light-dark(currentColor, #000): red 2.59 -> 5.46:1,
SmartArt accent blue 2.03 -> 5.71:1 (live). It runs in the library's one host output path,
RenderBlocksForDisplay / RenderNotesForDisplay (WordWindowedDocumentHostExtensions), used by Core and the dev server;
the renderers keep plain colours because that raw output is what the fidelity harness compares with Word.

## Fields over a partial index (2026-11-04)

- A field that reads a list the on-demand index is still building - REF / NOTEREF to a bookmark not found yet, TOC
  (headings), INDEX / TOA (XE / TA entries), STYLEREF not found backward - shows nothing instead of Word's "not found"
  error and marks its block provisional (`WordFieldContext.UsedIncompleteIndex`, reset per block; .rtf and .docx). The
  page fetches provisional blocks again once the index is complete. .docx drops its note-HTML cache on completion.
  .odt follows the same rule (OdtFieldComputer, 2026-11-17), .doc is always complete, .txt / MHTML have no fields.
- Theme colours: `url(...)` / `light-dark(...)` are skipped to their matching parenthesis; rgb() / rgba() / hsl() /
  hsla() (MHTML) get the same light-dark pair as hex colours, alpha kept on the dark side.
- Checks: StreamingFormatsIncrementalOpenTest (early REF to a late bookmark, RTF on demand), DocxThemeAndUnderlineTest.

## Torat Emet book files read as .txt (2026-11-05)

`Markup/ToratEmetFormat.cs` + scanner / index / document hooks. Index format 7 (head: `ToratEmetHead` = head end offset + key/value pairs, saved after the headings).

- Detection (index pass, on the detection sample, single-byte / UTF-8 only): line 1 starts with `&` and holds a known `&Key=` (a `&word=` that is not a known key stays inside the value: CosmeticsType holds `=` and `&`), and a `$ ` line within 100 lines. Anything else is a plain .txt, unchanged (regression: `ToratEmetTest.RunNotTheFormat`).
- The head = line 1 plus the following lines that are clearly metadata (blank, `// ...`, `[Section]`, `key=value`, a copy of the `&Key=` line, even inside tags). It is ONE block (block 0): the scanner does not start a block before the head end and treats its `<` as text (line 1 holds unbalanced tags). Block 0 draws a small header: ForcedBookName (else the first `$` title), SpecialTitle, author (RavMechaber / Mehaber), source (TextSource). A text line before the first heading is not metadata and is shown.
- Marks at a line start followed by a space: `$` h2, `#` h3, `@` and `^` h4, `~` h5 (heading entries of the TOC, all five, whatever LastLevelIndex says: 240 books with LastLevelIndex=2 have `~` as their only structure); `!` hidden, the rest of the line shown. The mark is read across fed pieces (state machine in the scanner), the heading text is recorded without it; the first `$` heading is recorded as ForcedBookName when set (TOC root).
- Tags: only b i u big small sup sub br are drawn (bare, own renderer, never raw HTML); every other tag and the size macros (`<90>`, `<SZ:150%%>`, `<TF>` ...) are dropped with their text kept; the scanner keeps only the whitelist on the open-element stack. `//` lines in the body stay visible (they are config text of the "mix" files, 419 lines).
- Search matches block text without the mark and tags; never the hidden head.
- Checks: `ToratEmetTest.Run` (with `--text`), `--torat-emet <folder> [--torat-emet-sample N | --torat-emet-stats]`.

### Torat Emet update (2026-11-05, index format 10; supersedes the detection, level and `!` bullets above)

- **Detection** (`ToratEmetFormat.TryReadHead`, only the detection sample, so first open / one pass / saved index always agree; the result is stored in the sidecar and never re-decided):
  (a) line 1 starts with `&` and holds a known key (`wrap` and `rav` count, case-insensitive): a book when a heading mark line (`$ # @ ^ ~` and a space) is within the first 200 lines, or when line 1 holds only `wrap` / `rav` options (hidden head, plain text). No `$` title is needed. 200 lines because in 687 user books with a line-1 option the first mark is within 31 lines except one at line 101 (53 KB in); the whole 128 KB sample is searched (not 32 KB). Books folder: all 1,524 key books have a mark within 25 lines.
  (b) no line-1 metadata: a book only when the FIRST line that is not blank and not a `//` comment (within 100 lines) is a `$ ` title AND an `@`, `#` or `~` line follows. A README with a `$ cmd` line further down stays plain. All 12 real user books of this kind still match. The head is empty (`HasHead` false): block 0 is an ordinary line. A line 1 that starts with `&` but holds no known key stays plain .txt.
  Plain .txt stays plain: a markdown `# Title`, `$` only, a key line without marks (unless wrap/rav only), a one-line `&wrap=1`.
- **No `$` title**: no root heading; `DocumentTitle` is null (the host uses the file name); the contents list the headings that exist.
- **Levels** (user, 2026-11-05): `$` h1, `#` h2, `@` and `^` h3, `~` h4 (index heading levels 1-4).
- **`!` label lines**: `! {X}` loses the mark; its line break goes and the next line joins it with one space as ONE block (no block for the label alone). The label stays alone when it is the last line, the next line is blank, or the next line starts with a mark and a space (heading or another label). The scanner holds the decision (`_labelState` 2/3/4, one held byte) across fed pieces; a span point is never taken while it is open. A label before a long line merges with the first piece only.
- **PutNewLinesAsIs** (user decision 2026-11-05, overrides Config.txt default 1): only an explicit `1` keeps the file's lines; `0` AND absent normalize: blank and whitespace-only lines are no blocks (the open block restarts at the next line; the previous block absorbs the blank bytes and the renderer trims them; a label waits across the blank run for its text). Data (Books): key 0 in 497 books (16.8% blank lines), 1 in 216 (34.8%), absent in 819 (46.1%); user books: absent in all 1,523 (49.8% blank), now normalized (1.32M blocks for the 1,523 user books). Meaning of 0 vs 1 is our reading of the name and the data (the original program is closed): confirm.
- **LastLevelIndex** (Config.txt: "~ (paragraph prefix) - lowest level, appears in index only if LastLevelIndex=1"; default 0): a `~` line is a contents entry when the value is 1 or more (2 treated like 1: its extra meaning is unknown); absent or 0 hides tilde lines from the contents (still drawn as h4). EXCEPT when that would leave the contents with nothing besides the `$` title (or nothing at all): then the tilde headings are included anyway, so a book is never un-navigable. The decision is made when the index pass finishes (while a first open is still partial, the tilde entries may be missing and appear at the end). A book without line-1 metadata keeps `~` in the contents. Data: absent 285 / 0: 18 / 1: 136 / 2: 1,094 books.
- Blank-line counts (user books / Books, lines after the head): blank 1.39M of 2.80M / 1.35M of 2.93M (absent-key books); runs of 2: 80k / 61k, runs of 3: 191k / 10k, 4+: 2k / 3k; whitespace-only lines 180 / 3,369; trailing-space lines 389k / 242k; tab lines 405 / 6,161; NBSP lines 966 / 31; lines holding only tags 1,745 / 3,541 (kept: an explicit `<BR>` line is intent).

| Key | Meaning (source) | Treatment |
|---|---|---|
| `wrap` (line 1) | `&wrap=1`, documented first-line option, no description found | parsed (`IsWrap`), shown nowhere; makes line 1 a book marker |
| `rav` (line 1) | `&rav=<author>` documented option | parsed (`Rav`); also a book marker |
| `UniqueId` | book id (BooksConfig.txt) | parsed, hidden |
| `ForcedBookName` | book name | applied: document title, TOC root text of the `$` title, header |
| `SpecialTitle` | extra title line | shown in the header |
| `RavMechaber` / `Mehaber` | author | shown in the header (`Author`); `Mehaber` parsed |
| `TextSource` | source | shown in the header |
| `LastLevelIndex` | see above (Config.txt) | applied |
| `PutNewLinesAsIs` | see above | applied (explicit 1 = as is; 0 / absent = blank lines dropped) |
| `SearchInTitles` | default 1; the program's search scope | parsed (`SearchInTitles`), not used (UI of the original program) |
| `PasukIndMode` | default 0; verse index display | parsed, not used (no documentation) |
| `GroupId`, `Group`, `ChainFolderName`, `HiddenFromIndex`, `MixedDisplay` | library tree / grouping / mixed-text display of the original program | parsed and exposed on `ToratEmetHead`, not used (program UI only) |
| `CosmeticsType` | `#key=value` display options | `#repN` rules, `#prN` / `#suN` / `#bsN` heading frame and size applied (see "Torat Emet display rules"); the rest parsed only |
| `Haskamot`, `FilesGotFrom`, `Comments`, `ParagraphPrefix`, `CreateIndex`, `SourceUrl`, `CommentSZ` | free text / options | parsed (`Get`), not shown |


Every key is kept in `ToratEmetHead.Metadata` (also `key=value` head lines), typed accessors for all of them. Sources: `Config.txt` `[BooksParameters]` and the comment under `[General]`, `BooksConfig.txt`, data counts above. The public repos ToratEmetInWord/ToratEmetInWord and JewishOfficeAddIn only list the keys (metadata lines are skipped when building / searching); no semantics there.
Things the format simply does (left as is): a `!` label followed by another label does not merge (each label merges only with a text line); a line holding only tags such as `<BR>` is kept as a line (explicit intent); a mark-only line such as `# ` is a (blank) heading line; with no line-1 metadata a blank FIRST line stays as an empty block 0; `wrap` has no documented effect, it is parsed (`IsWrap`) only.
- Checks: `ToratEmetWidenedTest` (with `--text`): detection and plain regressions, labels (all line endings, first open, saved index), label / blank-run boundaries at the two feed-piece ends (every shift of the interesting bytes), PutNewLinesAsIs 0 / 1 / absent, LastLevelIndex, all keys. Corpus detection (`--torat-emet-stats`): MyBooks 11 -> 698 of 1,523; Books 1,543 -> 1,546 of 1,553.

## Torat Emet first-open timings (2026-11-05)

Library API (`WordWindowedDocumentOpener.Open` with `IndexesOnDemand`, a fresh index folder, then `RenderBlocksForDisplay(0, 40)`, then `ScanAhead` to the end),
not the service path. OS file cache WARM (files were read once before). Machine shared with other work, so a run varies by 2x; ms are min/median/max of 3 files
(the first file in a process also pays ~150-250 ms JIT, left out). The plain rows are the same books with the head and the marks stripped, in a path without the
folder word. Heap = managed heap after a full GC with the document open (1.3-2.1 MB everywhere).

Classes: small 1-5 KB, median 65-111 KB, large 1.2-2.0 MB, largest = the three biggest files of Books (5.7-7.2 MB, mishna_brura 27,495 blocks),
MyBooks largest = the three biggest of MyBooks (8-19 MB).

| class (ms) | open | first window | rest of index | reopen |
|---|---|---|---|---|
| small, before = after | 1/1/2 | 0/0/1 | in the open | 1/1/5 |
| median, before = after | 3/4/6 | 1/2/6 | in the open | 3/5/10 |
| large, before (8 MB rule) | 14/45/433 | 2/6/14 | in the open | 25/33/271 |
| large, after (2 MB rule) | 9/21/22 | 1/1/2 | in the open | 8/19/31 |
| largest, before | 66/193/344 | 2/4/4 | in the open | 65/95/218 |
| largest, after | 5/5/7 | 2/2/2 | 77/82/114 (pulled) | 2/3/12 |
| MyBooks largest, before | 5/35/64 | 1/2/2 | 0/31/416 | 3/29/31 |
| MyBooks largest, after | 4/4/31 | 1/1/1 | 38/40/45 | 1/1/1 |
| plain .txt of the same size, after (largest / MyBooks largest) | 6/7/12 / 4/4/38 | 2/4/10 / 1/1/1 | 71/83/186 / 30/33/49 | 2/2/7 / 1/1/1 |

Findings. (1) The Torat Emet handling costs nothing measurable against a plain .txt of the same size (marks, heading levels, head parsing are inside the one scan).
(2) The scan runs at ~50 MB/s, so a .txt under the 8 MB sidecar threshold was opened by ONE blocking pass: the largest books took 120-240 ms before the first window
(344-523 ms on a cold first run) and saved no index, so a second open paid it again. `WordIndexPolicy.PlainTextSidecarThresholdBytes` (2 MB) now makes .txt / web
archives open on demand from 2 MB: the open returns in 5-7 ms, the first window in ~2 ms, the rest of the index is pulled as the reader asks and saved; a reopen is 2-12 ms.
(3) Every normal book (up to ~2 MB) opens and shows text in under 25 ms. Earlier live-check numbers (largest 111 ms, Sfat Emet 197 ms) were this blocking pass.

## Torat Emet note lines in the header (2026-11-05, index format 14)

- A short plain line right after the `$` title that is in a data list (`ToratEmetNotes.Data.cs`, the texts found as such a line in at least 3 books of the
  corpus, normalised: tags removed, white space collapsed, trailing punctuation dropped) is a NOTE: it joins the one header line after the source
  (`name . special title . author . source . notes`) and is not a block. Regenerate the list with `scripts/analyse-torat-emet-notes.py --emit-cs`.
- Decided on the detection sample only (same bytes for a one-pass open, an on-demand first open and a rebuild): within the first 5 non-blank lines after the
  title, only blank / comment / other note lines between, at most 120 characters, and a section heading (`# @ ^ ~`) later in the sample. A book with only a
  title, or whose heading is past the sample, keeps every line as text. Only books with line-1 metadata have a header to hold notes.
- The index carries the note byte ranges with the head (sidecar format 14). The scanner drops the bytes of a note as they are fed (so a block never starts
  inside one, and no span anchor is taken inside one); a block that contains a note range in its byte span is decoded without it.
- Search does not read the header (before and after), so a note is not searchable; it is a header line like the name, author and source.
- Heading gap: the page gives every `.text-line` a zero-width-space `::after` (an empty run keeps a line's height). After a block-level heading it made a whole
  extra line (about 25 css px) - the "empty line after a heading". Torat Emet heading wrappers switch it off; the heading's own bottom margin is `.2em`.

## Torat Emet bracket runs (2026-11-29, index format 19)

- User: a run of one bracket shows ONE bracket: `((`/`(((` -> `(`, also `)) [[ ]] {{ }} << >>` and the ornate / full-width forms (U+FD3E/F, U+FF08/9, FF3B/D, FF5B/D, FF1C/E).
  `ToratEmetFormat.CollapseBracketRuns`, applied in `MarkupWindowedDocument.DecodeBlock` (the one block text: drawing, search, GetText) and on the heading text in the
  scanner (contents). Per block, a copy only when the block has a run. Tags / comments / macros are copied as they are (same tag test as `RenderInline`): a `<` that opens
  a tag is syntax, so `<<k>>` stays "<" + dropped tag + ">" as before; a tag between two brackets does not end a run (the heading text has no tags).
- NOT collapsed: brackets doubled inside a CosmeticsType `#repN=` FROM (`#rep={{=  _nbsp;(^^}}=)`, `{{{{=BB`, `<<<<=` ...): those runs are the book's markup (`ToratEmetHead.RuleBrackets`), drawn by the rules (2026-11-29, below). Order: collapse first, then the rules (collapse never touches a rule bracket; the rules' own output, " (" next to a "(", is drawn as written).
  `#rep2=[[[=   (^^]]]=)`, `{{{{=BB^^}}}}=EE`, `<<<<=` (removed) ...): those runs are the book's markup (`ToratEmetHead.RuleBrackets`); the rules themselves are not applied (open item).
- Corpus (Books + MyBooks, 3,076 .txt, text outside tags): runs of ( 29k, [ 186k, { 144k, < 6k. In books with a rule for that bracket: ( 17k / 43 files,
  [ 148k / 223, { 85k / 141, < 5.6k / 22 (kept). Without a rule: ( 12k / 139 files, [ 38k / 106, { 59k / 53, < 614 / 2 (collapsed). No ornate / full-width /
  guillemet brackets in any file. Runs reach 5-6 (`[[[[[`, `(((((`).
- Untouched: the line marks (`$ # @ ^ ~ !` are no brackets), a leading `! {verse}` label (copied as written), the head / option line (block 0). Interleave merge: call `CollapseBracketRuns(line, sourceHead.RuleBrackets)` on each source book line, never on the merge file's Prefix / Suffix HTML or INI lines.
- Search for a Torat Emet block now matches `ToratEmetFormat.ShownText` (the drawn text): a literal `<` / `>` (no tag) is text, as drawn (FeedHtml on the raw markup skipped it).
- Check: `--torat-brackets` (also in `--fidelity`), fixtures `test-data/torat-emet-brackets/` (written by Python with \u escapes).

## Torat Emet display rules (2026-11-29, index format 20)

`Markup/ToratEmetDisplayRules.cs`, compiled once per head (`ToratEmetHead.DisplayRules`). No viewer documentation found (web search; the install's Config.txt names the key only), so the meanings are INFERRED from the 1,490 Books files that carry CosmeticsType.

- Options: `#` + key + `=` (a `#` not followed by a key and `=`, like a colour `#A83963` inside a TO, stays in the value; the old `Split('#')` broke those).
- `#rep`, `#rep2` .. `#repN` (229 / 220 / 229 ... books; keys up to rep444): `FROM=TO` pairs split by `^^`, FROM ends at the first `=` after its first char. ONE pass per key, keys in numeric order, pairs in order, plain ordinal replace. Evidence: no key holds a FROM that starts / ends another FROM of the same key, 93 such pairs are in different keys (`[[` in #rep, `[[[` in #rep2); later keys rewrite earlier output (`{{{{=BB` in #rep, `BB=<b ...>(` in #rep7: 8 books). Empty TO removes. `_nbsp;` / `_nbsp` = no-break space, `''` = `'`. TO is HTML through the usual whitelist (b i u big small sup sub br; others dropped, text kept); script / style in a TO removed with their text (ExpandCollapse calls). `#rep20xxx`, `#jjjj` = disabled copies, ignored.
- `#pr1-5` / `#su1-5`: heading prefix / suffix for $ # @ ^ ~: br / p = line break, hr = rule (`hr.te-rule`), center = centred heading; other tags and text not drawn. `#bs1-5`: heading size in px, drawn as N/16 em.
- Not applied: ip / ix / is (contents pane), cp / cs, rlp / rls / rnp / rns, MIXn (values like `0,1,50`, no RGB; only inside dropped style attributes), FONTn, nik, sem, sil, rus, dii, rnft, irfb, eoi, ec2, sp, ti2, orp, mxp, inp / ins, bp, ap, ft, wp. Rule tags opened on one line and closed on the next (`{{{=<div>` ... `}}}=</div>`) are per line (the scanner's open-tag carry does not see them).
- Where: `MarkupWindowedDocument.DecodeBlock` (drawing, search, GetText; never block 0 / the head), the line mark and a leading `! {verse}` label copied as is; heading text in the scanner (contents, tags of the TO dropped). Interleave: each source applies its own head's rules; the alignment reads blocks WITHOUT rules (`ReadBlockContents`), Prefix / Suffix / INI never see them.
- Check: `--torat-rules` (fixture `test-data/torat-emet-display-rules/`, `scripts/make-torat-emet-display-rules-fixture.py`). Live: Rashi Bereshit (`#rep={{=<b><i>...`) no `{{`, bold drawn, heading rules, text in 354 ms, appCheck all passed.

## Torat Emet interleave files (2026-11-29)

`Markup/ToratEmetInterleaveFile.cs` (detect + INI), `ToratEmetInterleaveAlignment.cs` (on-demand index + sidecar), `ToratEmetInterleaveFrame.cs`
(Prefix / Suffix), `ToratEmetInterleaveDocument.cs` (the `IWordWindowedDocument`). Opened from `WordWindowedDocumentOpener` when a .txt is one.

- Format (all 93 `*Interleave*.txt` of the Books folder; no documentation of the viewer found, so every meaning below is INFERRED from the files):
  line 1 option line with `MixedDisplay=2` (all 93; we treat any non-0 value with a `[General]` section and a `[File1]` FileName as an interleave file),
  `LastLevelIndex=2` (all), `$ title`, then INI. `[General]`: FilesNumber (2-12; sections past it are ignored), CommonPrefix (`<BR><BR>` / empty),
  CommonSuffix (`<br>` / `<br><br>`), CommonMiddle (always empty). `[FileN]`: Title, FileName (same folder), Prefix (`<span style=''color=#..; font-size:N%;
  font-family:FONTn''>` - quotes doubled inside the quoted value), Suffix (`<small>(name)</small><BR><BR></span>`), Zoom (0 = user, 200 on File1 of the
  shnayim mikra files), SmallFactor (always 0; "number of small commands to add before"), Protected (always 0), Reshape (1 on the repeated verse of
  shnayim mikra; comment "Remove Ole Text"). Applied: CommonPrefix before the first part of a verse, CommonMiddle between parts, CommonSuffix after the
  last; Zoom > 0 and SmallFactor as a font-size of the part (SmallFactor = 1/1.2 per step); Protected and Reshape parsed only.
- Sources align by the base book's `~` chapter headings (key = letters and digits of the text) and `! {verse}` labels (Hebrew numeral or digits). A source
  unit behind the base (lower verse, a chapter the base passed, or a lower chapter number with the same stem) is skipped; one ahead waits. Survey (python,
  line based, same rules): 191,443 of 191,537 source verse units align; no missing files; no duplicate base verses.
- Output blocks: base blocks outside a verse as the book draws them (block 0 = the view's header: ForcedBookName and source of the interleave file);
  per verse one block per source that has it: frame + the source's own `RenderBlocks` HTML. Each source is a normal `MarkupWindowedDocument` (same
  pipeline, `CollapseBracketRuns` with ITS head's rules); Prefix / Suffix / Common* never go through it - they go through the web-archive sanitizer
  (`MarkupBlockRenderer.Render`) after mapping `color=` -> `color:`, dropping `FONTn` / `COLORn` and font-size under 50% (0% / 1% in the files).
- Windowed: sources open on demand whatever their size (`OpenInterleaveSource`, their own sidecars); the alignment advances only as far as asked
  (100 output blocks at open) and is saved as a sidecar (`policy.IndexPathFor(interleave file)`, valid while the file and every source keep length + time).
  A window renders only its own source ranges; the source file handles stay open for one request only (`WordDocumentFileStream.BeginHold/EndHold`).
- Search and GetText feed each block's drawn HTML (`FeedHtml`), so frames like "(Rashi)" are found as shown; the header is not searched (as a book).
- Missing source: a note block after the header ("missing file: title (name)"), the rest shown; all sources missing = a clear FileNotFoundException.
- Timings: not measurable on the shared PC (ColdBench children at Idle priority took 0.6-25 s for PLAIN books); measure in CI before claiming numbers.
  Harness (loaded PC, warm): Genesis z_Interleave (12 sources) first open 350-500 ms, first window 12 ms; reopen 55-60 ms + 60-75 ms window.
- Speed (2026-11-29, CI workflow "Torat Emet interleave speed": ColdBench --table, AOT, fresh process per open, synthetic Genesis-like fixtures
  from `scripts/make-torat-emet-interleave-bench.py` - 12 sources with the real line counts, label density and sizes; medians of 9, ms):
  | | cold open | cold paint | warm open | warm window | warm paint |
  |---|---|---|---|---|---|
  | plain base book | 8.6 | 9.0 | 8.6 | 0.3 | 8.9 |
  | z_Interleave before | 44.7 | 45.2 | 8.0 | 9.7 | 17.7 |
  | z_Interleave after | 31.0 | 31.5 | 8.0 | 1.8 | 9.7 |
  Where it went: every source's first block read rescanned span 0, whose first piece is the whole 128 KB detection sample (twice per source cold:
  the open's index pass fed the whole sample, then the first read rescanned it). Now both feed that piece in steps (4 KB, doubling) and stop at
  the blocks asked for (`MarkupIncrementalIndexBuilder` sample feed; `MarkupSpanRescan.FeedPlainTextPiece`); the scanner gives the same values
  whatever the cuts (`ToratEmetNotesTest` scanner split check), anchors and progress still come at the sample's end, output hashes identical.
  Left: one encoding detection per source on its 128 KB sample (Notepad++ / uchardet, 1-5 ms each, ~20 ms of the cold open) - needed for each
  file's code page; a faster detector is TextEncodingDetection's work. The warm open (12 sidecars + the alignment) equals a plain book's.
- Live (vue-demo on own ports, loaded PC): Genesis z_Interleave text shown after 2.2 s wall (cold page + cold index), index complete 1.5 s later, 10,147 blocks, jumps and reload exact, no console errors.
- Check: `--torat-interleave [BooksFolder]` (fixtures `test-data/torat-emet-interleave/*-v1.txt`, `scripts/make-torat-emet-interleave-fixtures.py`).

## Emphasis marks, underline colour, borders and shading in .doc / RTF / ODT (2026-11-09)

- Emphasis marks: .doc sprmCKcd 0x2A34 (kcd 1 dot, 2 comma, 3 circle, 4 under dot), RTF `\accdot` `\acccomma` `\acccircle` `\accunderdot` `\accnone`
  (LibreOffice rtfdocumentimpl.cxx:2174-2200), ODT `style:text-emphasize` (txtprhdl.cxx:907-950; dot / disc = filled dot, accent = sesame) all reuse the
  .docx `EmphasisMarkCss`. LibreOffice varies .doc kcd 1 / 2 by language (ww8par6.cxx:4942-4997); we draw them as Word and the .docx path do.
- RTF `\ulc` -> `UnderlineColorHex`; `\chbrdr` + `\brdr*` -> the run border; `\brdrt/l/b/r` and `\box` -> paragraph borders (`\brdrl` / `\brdrr` = the physical left / right, as .docx w:left
  and .doc brcLeft); modifiers go to the last border named, as LibreOffice putBorderProperty does; cell / row / page / between / bar
  borders swallow their modifiers (not drawn). `\brdrw` twips, 0.5 pt when absent. Not drawn: `\brsp` spacing, shadow, border groups (each paragraph is boxed alone).
- RTF shading is real shading now (was drawn as highlight): `\chcbpat`/`\chcfpat`/`\chshdng` and `\cbpat`/`\cfpat`/`\shading` mixed as w:shd
  (`WordShadingColor.Mix`; it wins over `\cb`); a `\bg*` / `\chbg*` pattern counts as 33.3 %. LibreOffice reads only `\cbpat` / `\chcbpat` (the fill): the pattern words follow the RTF 1.5 spec and Word.
- RTF index format 10 (the group state grew). Test: `FormattingMarksFidelityTest` (`--fidelity`) over test-data/word-formatting/marks-borders-v1.doc / .rtf
  (Word 16, make-marks-borders-fixture.ps1), hand-written RTF and .fodt.

## Second production review (2026-11-09; index formats .docx 17, .doc 8, RTF 11, ODT 12)

- **Formula fields**: nesting deeper than Word's own limit gives Word's "too complex" error (about 27 levels, measured in
  Word 16 via COM); cell ranges are clamped to the table; DollarText spells the whole part and rounds cents without a carry.
- **EQ** is walked with an explicit stack and its markup kept as a fragment tree written once (50,000 nested \f or groups render in about a second, no stack overflow; copying each level into its parent was quadratic, 150 s; Word itself defines no
  depth). Options may stand apart from their switch (`\a \co2 (..)`, which Word accepts); `\co` larger than the element count
  is one row. Checks: `WordFieldsFidelityTest` (EQ nested, EQ \a).
- **Contour wrap** polygons are written as percentages of the float's box, so a float drawn narrower than its size (narrow
  window) keeps its outline; the gap stays in points (shape-margin). The app's shape-text page script writes the same form.
- **Gutter placement**: a right-to-left gutter (w:rtlGutter, \rtlgutter, sprmSFRTLGutter 0x322A) narrows the text but does
  not move the column; gutter at top (w:gutterAtTop, \gutterprl, Dop iGutterPos) takes nothing from the width; ODT's
  loext:margin-gutter is already inside fo:margin-left and is no longer added twice (sources in `WordDocumentPageSetup.GutterPlacement`).
  Stored section widths change, so the four index formats were bumped and old sidecars rebuild.
- **RTF \posrelh3** handled. Harness: the failure count is atomic and every exit path returns non-zero on any FAIL (read the
  harness's own exit code, never a pipe's).

## Drop caps and automatic hyphenation (all formats, 2026-11-09; RTF index format 12)

- **Drop caps**: .docx w:framePr dropCap / lines / hSpace (LibreOffice DomainMapper.cxx:1022-1049, DomainMapper_Impl.cxx:2693-2730),
  .doc sprmPDcs 0x442C (fdct = low 3 bits, lines = low byte >> 3) + sprmPDxaFromText 0x842F (ww8par6.cxx:2461-2487, ww8par.cxx:4040-4060),
  RTF \dropcapli / \dropcapt (LibreOffice reads neither: rtfdocumentimpl.cxx:4236 lists the sprm but no keyword sets it; Word 16 is the reference),
  ODT style:drop-cap lines / length / distance (xmloff txtdropi.cxx ProcessAttrs: lines below 2 = none). `WordDropCapHtml`: a span with
  --drop-cap-lines, drawn as a float N line heights tall; "margin" pulls it into the margin. CSS initial-letter was measured live first:
  Chromium computes it on the span but draws a normal-size letter (7.6 px wide, one line tall), so it is not used.
  Word keeps the initial in a framed paragraph of its own: that block renders empty and the next paragraph draws it (the .docx neighbours,
  the .doc block before, RTF PendingDropCap / IncomingDropCap with one extra block read before a window). The initial runs lose the size and
  raised position Word gives them to fill the frame (LibreOffice resets CharHeight / CharEscapement the same way). ODT: only the first text
  node of the paragraph is wrapped (a drop cap split across spans is not joined).
- **Hyphenation**: .docx settings w:autoHyphenation + pPr w:suppressAutoHyphens (SettingsTable.cxx:422, DomainMapper.cxx:2034), .doc Dop byte 5
  bit 0x10 fAutoHyphen + sprmPFNoAutoHyph 0x242A (ww8scan.cxx:7662, ww8par6.cxx:5393), RTF \hyphauto + \hyphpar0 (rtfdocumentimpl.cxx:2359-2368),
  ODT fo:hyphenate on the paragraph text properties (txtprmap.cxx:345). Drawn as CSS hyphens:auto with lang from the paragraph language (.docx w:lang,
  .doc sprmCRgLid0, RTF \lang / \deflang through `WordLanguageIds`, ODT fo:language + fo:country): Chromium hyphenates only text whose language it
  knows. Hebrew has no hyphenation dictionary, so this matters for LTR text only.
- Test: `DropCapsAndHyphenationFidelityTest` (`--fidelity`) over test-data/drop-caps-hyphenation/drop-caps-hyphenation-v1.docx / .doc / .rtf / .odt
  (Word 16 via COM, make-drop-caps-hyphenation-fixtures.ps1).

## List numbering and bullets: audit and Word-verified number formats (all formats, 2026-11-09; RTF index format 13)

Audit (yes / partial / no per .docx | .doc | RTF | ODT):

| Feature | .docx | .doc | RTF | ODT |
|---|---|---|---|---|
| Number formats (ST_NumberFormat / MSONFC / \levelnfc(n)) | partial: 37 of Word's 60 styles exact, rest decimal | same table | counted labels use the .doc table (a saved \listtext is used only without a resolvable list) | partial: 1 a A i I, hebrew1 / hebrew2 |
| Start at (w:start, LVLF iStartAt, \levelstartat, start-value) | yes | yes | yes | yes |
| lvlRestart (after a higher level / never) | yes | yes (fNoRestart + ilvlRestartLim) | yes: \levelnorestart = never (RTF has no limit level; Word prints it so) | yes (nested-list rules) |
| lvlOverride / startOverride (LFOLVL, \lfolevel) | yes | yes | yes (start-at; a \listlevel inside \lfolevel replaces the level) | text:start-value on the item |
| Restart at a section break | n/a: Word has no such list setting (restart per section exists for pages, line numbers and notes only) |
| Continue a list across other lists | yes (shared abstractNum) | yes (lsid) | yes (\listid) | yes (continue-numbering / continue-list) |
| isLgl | yes | yes | yes (\levellegal) | n/a |
| Suffix tab / space / nothing | yes | yes | yes | yes (label-followed-by) |
| lvlJc, level indents / tab | yes | yes | yes (\leveljc) | yes (label-alignment) |
| Label rPr (font, size, colour, b, i, u) | yes | yes (grpprlChpx) | yes (\listlevel group: \f \af \fs \afs \cf \b \i over the mark); a saved \listtext copy is used only without a resolvable list | yes (text:style-name) |
| Legacy numbering (w:legacy) | yes (legacySpace / legacyIndent) | yes (LVLF 0x40, dxaSpace / dxaIndent) | yes (\levelold \levelspace \levelindent) | n/a |
| Style-linked numbering (pStyle in lvl, numStyleLink / styleLink) | yes | yes (rgistdPara) | yes (\liststyleid: an empty linked list draws the style list's levels) | n/a |
| Symbol-font bullets | yes | yes | yes | yes (text-properties fo:font-family / style:font-name) |
| Picture bullets (numPicBullet, \listpicture, list-level-style-image) | yes (VML / DrawingML) | yes (_PictureBullets) | yes (\listpicture) | yes (package picture) |
| Bullet colour and size | yes (level rPr) | yes | yes (\cf \fs on counted labels) | ignored, as LibreOffice prints |

- **Number formats**: `DocxNumberingDefinitions.FormatNumber` gained ordinal, cardinalText, ordinalText, decimalFullWidth(2), decimalHalfWidth,
  hindiNumbers, thaiNumbers, ideographDigital / japaneseDigitalTenThousand / taiwaneseDigital / koreanDigital2, decimalEnclosedCircle(Chinese) /
  Fullstop / Paren, ideographEnclosedCircle, ideographTraditional / Zodiac / ZodiacTraditional, numberInDash, russianLower / Upper (29 letters),
  thaiLetters (LibreOffice defaultnumberingprovider.cxx:103 less U+0E24 / U+0E26), arabicAlpha / arabicAbjad (defaultnumberingprovider.cxx:89 / :96,
  with Word's ZWNJ after / before each letter). Word repeats the letter past the end of an alphabet (aa, bb), LibreOffice counts (aa, ab): Word wins.
  hebrew2 in a list is Word's field algorithm (one tav per full 22, then the letter: 27 = tav he), not a repeated letter; Word's ListString starts it
  with U+200F, which is not drawn. MSONFC -> name is one table (`DocBinaryListDefinitions.NumberFormatName`), the .docx numFmt Word 16 writes for
  each code; RTF uses it too, with 8 / 9 = none (rtfdispatchvalue.cxx:39-50 getNumberFormat).
- **Script formats** (`Html/WordListNumberScripts`, 2026-11-10): counting words (japaneseCounting / Legal, chineseCounting / Thousand /
  LegalSimplified, taiwaneseCounting / Thousand, ideographLegalTraditional, koreanCounting / Legal, thaiCounting, vietnameseCounting,
  hindiCounting), kana orders (aiueo, iroha, half and full width), ganada / chosung, koreanDigital and Word's custom formats (.docx
  numFmt custom w:format: Greek numerals, Turkish / Bulgarian letters, 001 / 0001 / 00001) now match Word. Tables from LibreOffice
  (bullet.h kana / Hangul, numberchar.h CJK digits + multipliers, defaultnumberingprovider.cxx Korean legal words, Greek gr_smallNum,
  Bulgarian letters); the rules from Word 16's ListString (make-list-formats-words.ps1: values 1..129 + large starts per format), since
  LibreOffice draws all six counting formats as one NUMBER_LOWER_ZH (ConversionHelper.cxx:592-598) and has no Thai / Vietnamese / Hindi
  counting. Word's rules: "one" before ten / hundred is dropped in Japanese / Korean counting (before thousand only in the leading four
  digits; Korean also before a lone myriad: 10000 = man), only for 10..19 in Chinese / Taiwanese counting, never in the legal formats;
  zero runs are written once in the Chinese "thousand" and legal formats (U+96F6, U+3007 in chineseCountingThousand); chinese /
  taiwaneseCounting go digit by digit with U+25CB from 100; chineseLegalSimplified's myriad is U+842C; Greek thousands take a comma
  (LibreOffice U+0375) and the upper koppa is U+03DE; Word's Bulgarian has 29 letters (LibreOffice's table lacks the short i); the
  Hindi words are Word's own 1..99 (CLDR differs at 6, 15...). Word refuses start values past 1000 (Vietnamese) / 9999 (Hindi, Greek);
  beyond those the words recurse (unverified - Word can only reach them by counting). Word saves its custom formats in .doc / RTF as
  decimal (nfc 0, \pntext 1.) and shows 1. itself on reopening, so only .docx keeps them. .odt: LibreOffice's num-format names for the
  kana / Hangul / zero-padded orders map to the same tables; its CJK counting, Greek and Bulgarian names: see the next item.
- **.odt / .fodt number styles as LibreOffice** (`Html/ListNumberingTypes`, 2026-11-13): every type of LibreOffice's numbering
  provider (i18npool defaultnumberingprovider.cxx:1078 aSupportedTypes, 72 incl. num-letter-sync) prints as LibreOffice prints it. A
  style:num-format longer than one letter is the provider's identifier (makeNumberingIdentifier :1160: a fixed symbol, else the labels
  for 1, 2, 3 + ", ..."; unknown = ARABIC, xmluconv.cxx:652); "a" / "A" count aa, ab unless style:num-letter-sync="true" (then aa, bb,
  stored as the identifiers "aaa" / "AAA"). Ported: makeNumberingString (:642) with its letter walks (lcl_formatChars 1/2/3: bijective,
  capital + small, repeated), toRoman (thousands as repeated M), Greek with U+0375 and myriads, Persian words, Korean legal words, the
  bullet.h tables (circled numbers to 50 then decimal, heavenly stems / earthly branches not cycling, kana / Hangul cycling); the native
  numbers of nativenumbersupplier.cxx: AsciiToNative (:187, NATNUM5 zh / zh-TW, NATNUM8 ja / ko, NATNUM11 ko - e.g. Japanese
  traditional 10 = one zero, digit by digit inside a group of four), AsciiToNativeChar (Korean / Arabic / Persian / Devanagari digits)
  and the Hebrew gematria (:1055 makeHebrewNumber: 15 / 16 = tet vav / tet zayin, 1000 = the word thousand, 2000 = bet + thousands, no
  geresh); the spelled-out NATNUM12 types follow libnumbertext's Soros rules (data/en.sor: "One hundred one", "One thousand and one",
  "Twenty-first", "21st"; zh.sor: 10 = shi, 110 = yi bai yi shi, zero runs once; hu_Hung.sor: Old Hungarian numerals). A Soros call
  strips its argument's leading zeros. Locale: as Writer, the paragraph's language at its first character (sw ndtxt.cxx:3405 GetLang(0), thints.cxx:3557: the
  script of the first strong character picks fo:language / style:language-asian / style:language-complex; a span opened there
  wins; the label's own text style does not count). Native Numbering / full-width follow nativenumbersupplier.cxx
  getLanguageNumber (:537; mn and pa-PK become the Locale "qlt" in isolang.cxx:1015, so ASCII); the text numbers run the
  libnumbertext module of that language (Html/NumberText = LibreOffice 26.8's share/numbertext, no sk). The scanner draws the
  label once the first strong character is seen; reopened spans scan with the index's style sections (format 17 keeps the
  Asian / complex language attributes). Verified: make-list-languages.py (75 locales incl. he, ar, fa, th, Indic, CJK; a digit
  first, a span first, an empty paragraph) - all 18,170 labels equal soffice's; Hebrew / Arabic checked in the PDF by code point.
  Verified: test-data/odt-lists/make-list-formats.py writes one list per type with 163 start values (1..130, round numbers, to 32767),
  soffice prints it to PDF and text, and the harness (--list-formats) compares all 11,736 labels: equal. The PDF agrees with the text
  export for every one-line label except Myanmar / Tibetan, where pdftotext's extraction of the shaped glyphs differs.
  Shared with Word where both draw the same: lowerLetter / upperLetter (repeated), roman, ordinal, decimalZero, 001 / 0001 /
  00001, hindiNumbers, koreanDigital / koreanDigital2, kana / Hangul orders and Korean legal 1..99 now call ListNumberingTypes; the
  rest stay Word's own (Word's hebrew1 cycles after 392, hebrew2 repeats tav, circled numbers stop at 20, heavenly stems cycle,
  Russian / Thai / Arabic letters repeat, Greek uses a comma, counting formats have Word's own rules).
  Large numbers (Word 16.0.17932 opening hand-written w:start values, run 51191559073, scripts/word-list-label-limits-probe.ps1): a letter
  stands at most 30 times, then the format starts again (a..z after 780, Russian and Turkish 870, Thai 1230, * † ‡ § 120; the Bulgarian letters are taken to do
  the same, not measured), hebrew2 and
  the Arabic letters after 392 as hebrew1, roman numerals after 32,767 (4000 = MMMM): 1,000 is "lllllllll", 32,767 is "g". So no label grows with
  the number (`DocxNumberingDefinitions.CycleOf`). LibreOffice repeats without a limit (`lcl_formatChars1`); .odt lists still do.
  A level without w:lvlText, or with an empty one, has no label in Word, a bullet's too (same run).
- **Symbol-font bullets** (`WordSymbolFontBullet`): Symbol is recoded with LibreOffice's Adobe Symbol table (unotools fontcvt.cxx:707
  aAdobeSymbolToAppleSymbolTab) and drawn in the text's font; Wingdings / Wingdings 2 / 3 / Webdings keep their U+F0xx code and their font, as Word
  draws them and as w:sym already did - LibreOffice's tables for those fonts (fontcvt.cxx:185-482) target OpenSymbol's private-use area (197 of 224
  Wingdings codes), which a browser cannot draw. Any other font: a plain bullet. RTF levels now keep their \f (index format 13).
- Test: `ListNumberFormatsFidelityTest` (`--list-formats`, in `--fidelity`) over test-data/word-lists/list-formats-v1-a / -b .docx / .doc / .rtf
  (Word 16 via COM, make-list-formats-fixture.ps1: every WdListNumberStyle x 13 start values, Word's ListString saved beside). Word 16's RTF writer
  leaves an empty `{\*\pn` group open for MSONFC 36 and up (52 unclosed groups in -b; Word 16 itself refuses to reopen the file, error 5151).
  Fixed: `\pn` is now a pass-through destination as in LibreOffice (rtfdispatchdestination.cxx:505-507; text falls to the body,
  rtfdocumentimpl.cxx:1695-1697), so those paragraphs keep their text and are checked again. Symbol / Wingdings
  bullets: DocxFidelityTest list labels.
- Drop caps (.doc): notes referenced inside the initial now come with the paragraph that draws it, not the empty frame block.

## RTF list overrides, list style links, restart limits; label colour / size (2026-11-16; RTF index format 20)

Fixtures: test-data/word-lists/make-list-overrides.py (.docx -> Word 16 .rtf -> counted / emptied variants; Word 16's print of
both .rtf files in list-overrides-v1.expected.txt), list-bullet-look-v1.fodt. Check: ListOverridesFidelityTest (--list-bullets, --fidelity).

- Restart limit: Word 16 saves w:lvlRestart 1 on level 3 as `\levelnorestart` alone - RTF has no limit-level word (not in the
  1.9.1 spec, not in LibreOffice's keyword table) - and printing that .rtf never restarts the level (2.1.4; the .docx prints 2.1.1).
  The counter already did that; nothing more to read.
- `\lfolevel` holding `\listoverrideformat {\listlevel ...}`: the level replaces the list's for that override (label text, format,
  start, character formatting); its `\levelstartat` is also the override's start-at. LibreOffice: rtfdocumentimpl.cxx:3713-3724
  (a LISTLEVEL popped into an LFOLEVEL becomes LN_CT_NumLvl_lvl), :3727-3736 (LFOLEVEL -> LN_CT_Num_lvlOverride). Word: (e) (f) (g).
- `\liststyleid N` on a `\list`: linked to the list style whose `\listid` is N (that list carries `{\*\liststylename}`). Word 16
  writes the levels into both lists; with the linked list's levels removed it still prints the style's levels, and counts the linked
  list apart from the style's own list (I) II) on the style's list after III) IV) on the linked one, then V) again).
  LibreOffice reads neither word (rtfdispatchvalue.cxx has no case for them; LISTTEMPLATEID is dropped at :1073-1075). A paragraph
  style's `\ls` alone does not number a paragraph in Word 16's print (Word writes `\ls` on every list paragraph), so it is not read.
- Label colour / size: RTF counted labels already took the level's `\cf` / `\fs` (CountedLabelCss); now checked against Word's print.
  ODT: xmloff reads fo:color / fo:font-size % in the level's style:text-properties into BulletColor / BulletRelSize
  (xmlnumi.cxx:613-631, :518-526) but Writer never draws them: sw/source/core/text/txtfld.cxx:569-600 builds the bullet font from
  the paragraph font plus the character style; text:bullet-relative-size is not read at all. soffice's PDF of
  list-bullet-look-v1.fodt: both labels black 12 pt. FastDocView ignores them too.
- `{\listtext}` (2026-11-16, RTF index format 21): Word ignores the saved label when it opens an .rtf and re-counts (Word's own
  save of the restart-limit file says 2.1.1, it prints 2.1.4; a probe whose {\listtext} said "1." in Courier New printed in the
  level's font). LibreOffice skips the group too (rtfdispatchdestination.cxx:496-500: "Should be ignored by any reader that
  understands Word 97 through Word 2007 numbering"). So the index stores the counted label for every list paragraph and the
  renderer draws it, dropping the saved copy; the copy stays where nothing was counted (no resolvable \ls, rows) and for a
  picture bullet. The label font is the level's (list-bullets-v1.rtf: "1." in Times New Roman = \af0 in Word's PDF, not the
  copy's Arial).

## Picture bullets, ODT symbol bullets and label styles (2026-11-09; index formats .docx 19, ODT 14)

- **Picture bullets** are a label text of their own (`WordListLabelHtml.PictureLabel`: U+FFFC, width/height, U+0001, picture id) drawn as an
  `<img class="word-picture word-picture-bullet">` through the picture endpoint, never the bytes. Size (all formats): **the label's font size less 2 pt**, whatever the font,
  ratio kept, bottom on the baseline (`height:max(calc(1em - 2pt),1px)`). Measured in Word 16 (PDF export, PyMuPDF, the 2:1 bullet of
  list-bullets-v1.docx at each size): 8 -> 6.0, 10 -> 7.9, 11 -> 9.1, 12 -> 10.05, 14 -> 12.0, 18 -> 16.1, 24 -> 22.05, 36 -> 34.1, 48 -> 46.1 pt; Times
  New Roman / Courier New at 11 / 36 pt the same as Arial. LibreOffice ignores the font: a fixed 14 pt height (NumberingManager.cxx:917-926,
  ww8par.cxx:5355-5362; RTF via the .docx path, rtfdocumentimpl.cxx:3853-3864) - Word is the reference.
- .docx: w:numPicBullet (VML v:shape style width/height + v:imagedata r:id, or DrawingML wp:extent + a:blip r:embed) read once from the head of
  numbering.xml (CT_Numbering puts them first), w:lvlPicBulletId on the level (LibreOffice NumberingManager.cxx:864-933); picture id "x:" numbering part
  "#" r:id, resolved through numbering.xml's relationships.
- ODT: text:list-level-style-image xlink:href (package picture, "p:" id) with fo:width / fo:height on style:list-level-properties
  (xmlnumi.cxx:285-287, :486-509, :604-611); embedded office:binary-data stays a plain bullet. All three list-style parsers (DOM, XmlReader, byte walk) read it.
- ODT symbol-font bullets: the level's style:text-properties fo:font-family (or style:font-name, taken as the family) goes through
  `WordSymbolFontBullet` as in .docx (xmlnumi.cxx:579-583, :645-694). ODT label style: text:style-name (xmlnumi.cxx:276-278) applied over the paragraph's
  run formatting; both ride in `OdtListStyle.Level.Layout` after U+0001.
- ODT bullet style:font-name (2026-11-16) is a font-face-decls name, not a family: `OdtListStyle.ResolveFontNames` looks it up
  (svg:font-family; an undeclared name stays the family, as for runs) when the cascade hands the list style out - the styles.xml
  byte filter can parse a list style before the XmlReader has read the declarations. fo:font-family still wins (xmlnumi.cxx:645-694:
  font-name first, then fo:font-family over it). Check: `RubyAndBulletFontFidelityTest` (bullet-font-name-v1.fodt / .odt;
  LibreOffice's PDF draws Wingdings U+F0A7 and SymbolMT U+F0B7).
- .doc / RTF ruby (2026-11-16): Word 16 saves a phonetic guide as `EQ \* jcN \* "Font:F" \* hpsN \o\aX(\s\up N(guide),base)` in both
  (checked with SaveAs2; no sprmCFRuby, no RTF ruby destination). `Fields.WordFieldRuby` recognises the form as LibreOffice does
  (ww8par5.cxx:2746 Read_SubF_Ruby) and draws `<ruby>base<rt style="font-size;font-family;ruby-align">guide</rt></ruby>`, the
  .docx markup; jc and .docx w:rubyAlign map to ruby-align alike (ww8par5.cxx:2832-2851, DomainMapper.cxx:3905). Any other EQ stays
  MathML. Check: `RubyAndBulletFontFidelityTest` (test-data/word-ruby/ruby-v1, Word's PDF: guide in Arial at hps/2 pt).
- .doc / RTF ruby text with brackets, commas, backslashes (2026-11-17): Word writes guide and base into the EQ code unescaped,
  and its own EQ parser (Word 16 PDFs of test-data/word-ruby/ruby-escapes-v1 and ruby-escapes-probe-v1) ends the guide at the
  first comma, takes the rest as the base, drops every ")" and keeps "(" and backslashes as text - a backslash escapes nothing
  (a backslash-comma still splits). `WordFieldRuby` follows Word, not LibreOffice (which cuts at the first / last ")"). An unquoted
  multi-word Font: option runs to the next switch (Word draws the guide in it; LibreOffice keeps one word). Not handled: in the
  guide-comma case Word draws the guide's second piece in the guide font on the base line; it is drawn in the base font here.
- Ruby, the rest (2026-11-17): (a) .doc / RTF: the guide's rest after a comma, up to its first ")", is drawn on the base line in
  the guide's font and size (`WordFieldRuby`, ruby-docx-commas-v1.doc.pdf). (b) .docx: Word prints its own w:ruby through EQ-like
  rules too, a little differently: guide and base each end at their first ")", and a comma in the guide puts "rest,rest" on the
  base line in place of the base, the rests in the guide's runs and the comma in the base's (`DocxRubyText`, a per-ruby copy of
  the two small elements; Word 16 PDFs of ruby-escapes-v1.docx and ruby-docx-commas-v1.docx). LibreOffice keeps the text as
  written (DomainMapper.cxx:4587). Check: `RubyAndBulletFontFidelityTest` (54 ruby cases).
- Ruby edges (2026-11-17, hand-written test-data/word-ruby/ruby-edges-v1.docx + Word's .doc / .rtf / PDFs; Word's UI keeps only the
  EQ result, so these forms come only from other writers): Word drops every ")" and keeps the text after it, tabs, note marks and
  bookmarks ("ab)c" tab "d" prints "abc d"), in .docx as in .doc. The earlier "cut at the first )" and "rest,rest" readings came
  from Word's UI having already stored the cut text. A comma guide's rest + "," come before the base itself (its marks and
  bookmarks kept). Search and GetText feed the base the same way in both readers (DocxRubyText.SearchRest, then the base without
  ")"). Copied w:t map back to their originals for paragraph-end trimming. ";" separates nothing in Word
  (ruby-edges-semicolon-v1.rtf: "(g;6);b;6)" prints "g;6" over ";b;6"); LibreOffice's ";" fallback is not followed. (A note mark
  inside a .doc / RTF ruby's EQ code is drawn since 2026-11-17, next entry.)
- .doc / RTF note marks and tabs inside a ruby (2026-11-17): the note reference inside the EQ code (.doc 0x02, an RTF
  \chftn {\footnote} inside \fldinst) becomes `WordFieldRuby.NoteMarkPlaceholder` in the code; the renderers swap it for the
  note's numbered mark in the field's HTML (.doc: DocBinaryFieldReader.InstructionNoteCps + AppendNoteMark; RTF: the parser
  keeps such a note instead of skipping it, so the index numbers it and the block carries it, and the renderer queues its
  mark). Word's PDFs of ruby-edges-v1.doc / .rtf: "abc" then mark 1, "3,base" then mark 2; notes 1 and 2 in order. A tab in a
  .doc field code stays a tab (it read as a space).
- RTF notes inside any field (2026-11-23): test-data/word-ruby/note-in-field-v1.rtf (hand-written; `--ruby`, NoteInField)
  checks a note in a plain EQ code ( fraction: mark in the numerator), in a ldrslt (mark between the result's runs),
  in a non-EQ code (MERGEFIELD: then a mark after the result; since 2026-11-24 no mark, as Word - below), numbering 1-4 with a body note, the
  notes pane and SearchNotes. Already right, no code change; LibreOffice resolves {ootnote} in any destination, field code
  included (sw/source/writerfilter/rtftok/rtfdispatchdestination.cxx:265-317, no FIELDINSTRUCTION check). Where Word puts
  a non-EQ code's note mark is not checked against Word (needs a Word-saved probe).
  Checked 2026-11-24 (save-note-in-field.ps1: Word 16 opens the RTF, saves its PDF and its own .docx, then the .docx's PDF):
  Word draws NO mark for a note in a non-EQ field's code - note-in-field-v1 case C prints "case C:  tailC", and
  note-in-field-code-v1 (locked fields) "case G: quoted tailG" and "case H: last tailH" - while the notes are numbered and
  listed (i - iv). The RTF
  renderer now drops such marks when the field ends (a non-EQ code places none); .docx already drew none. (Word also leaves
  out the locked MERGEFIELD result of case F, whose name follows the note; we draw it.)
  Word's rule, found 2026-11-24 (test-data/word-ruby/note-in-field-keyword-v1.rtf from scripts/make-note-in-field-keyword-fixture.py,
  19 cases; save-note-in-field.ps1 -Doc saves Word's .docx, .doc and the three PDFs and lists Field.Type): a note reference before
  the code's first token or touching its end with no space ("MERGEFIELD{note} name", "{note}MERGEFIELD", " MERGEFIELD{note}",
  "MERGE{note}FIELD", "{note} MERGEFIELD", "EQ{note} ...", "PAGE{note}") leaves the field with Field.Type -1 (wdFieldEmpty) and
  Word shows nothing - no result, locked or not, no mark - in .rtf, .docx and .doc alike. After the keyword and a space or tab
  ("MERGEFIELD {note}name", "MERGEFIELD\t{note}name") the field keeps its type and its result. "=" is a keyword by itself
  ("={note} 1+2": type 34, result shown). An empty code ({ }) is type -1 too and shows nothing, locked or not. An unknown keyword
  (XYZFIELD) is type 3 (REF) and a locked one shows its result. Inside an EQ's arguments the mark is drawn in place (case P).
  Implemented once for all formats in WordFieldInstruction.Parse (a note placeholder in or before the first token: no name) and
  WordFieldEvaluator.DisplayOf("") = Hidden; the .docx renderer now puts a placeholder in the code for a w:footnoteReference /
  w:endnoteReference there too (and swaps it for the mark in an EQ), and the .doc renderer drops unplaced code-note marks at the
  outermost field end instead of drawing them (Word draws none). LibreOffice builds the command from the instruction text only
  (sw/source/writerfilter/dmapper/DomainMapper_Impl.cxx:6886-6905 AppendFieldCommand, :8276 splitFieldCommand), so it keeps the
  type and draws the result: Word is the reference. appCheck: the note-jump checks follow the clicked reference's own note (a note
  whose reference is in a field code has no mark in the text by design) and accept a note near the end that lands as high as the
  pane can scroll.
  Follow-up 2026-11-24 (search / GetText = what shows, one field-type decision): the search readers now route a note reference
  in a field code exactly as the renderer does - a placeholder in that code (DocxSearchTextScanner, the reference XmlReader
  WordXmlSearchText, DocxBodyBlockScanner's open-field record; .doc and RTF already put one there) - so WordFieldInstruction
  decides the type once for rendering, search and GetText; such a note is no separator in the search text (it draws no mark).
  Before, .docx search read "resA" of a field Word hides and RTF / .docx GetText split a line at every code note.
  DocumentTextTest checks GetText, the search and the rendered text against Word's PDFs of note-in-field-keyword-v1 in
  .rtf / .docx / .doc exactly (EQ case P: the overstrike is drawn but an EQ drawing is not search text, as before).
  .docx index format 24 (the open-field record carries the placeholder). Code-note marks are now per field in every format:
  a field's own code notes (those met between its begin and its separator) go to its output and the unplaced ones are dropped
  at its separator / end; notes met in a nested result inside a code belong to the outer code (.doc used one queue cleared at
  the outermost end, RTF too; .docx dropped an outer code's notes at a nested field's end).
  Codes that start with a switch (2026-11-24, test-data/word-ruby/field-leading-switch-v1.rtf from
  scripts/make-field-leading-switch-fixture.py, Word 16 Field.Type of .rtf / .docx / .doc and their PDFs): "\* MERGEFORMAT",
  "\* MERGEFORMAT MERGEFIELD name", "\h REF bm", "\@ "d MMMM" DATE", " \# "0" = 1+2" are type -1 and show nothing, locked or
  not. A backslash right before a keyword is skipped ("\MERGEFIELD name": 59, result shown); before a non-keyword ("\hREF bm",
  "\*MERGEFORMAT", "\M name") the field is type -1. A quoted keyword ("MERGEFIELD" in quotes) keeps its type. LibreOffice skips
  the leading backslash always and takes the first token as the type even when it is a switch (DomainMapper_Impl.cxx:6119-6128,
  :6143-6146): Word is the reference. A no-type field nested in a code adds nothing to it (case I, EQ \o({MERGEFIELD{note} n},b)
  draws "b" with the EQ's own note ii; WordFieldStack.Route: Suppressed). RTF (2026-11-24): a {\field} inside a {\*\fldinst} is a nested field (RtfParser: the outer code so far goes to the
  sink, the capture pauses until the nested group closes; a \par there is no block end); case I matches Word in all three formats.
- .doc (render time, no index change): sprmCPbiGrf 0x4888 bit 0 + sprmCPbiIBullet 0x6887 (4 bytes) in the LVL grpprlChpx (ww8par3.cxx:808-819,
  :839-845; writer wrtw8num.cxx:355-358) name picture N of the paragraph holding the "_PictureBullets" bookmark, counted from the bookmark start
  (ww8par.cxx:5302-5348); that paragraph's runs are read once per renderer, the id is the PICF offset as for any inline picture. Hidden (vanish)
  inline pictures are no longer drawn (the _PictureBullets pictures are hidden). .doc list labels now draw in the paragraph mark's character
  formatting under the level's grpprlChpx (LibreOffice sets APPLY_PARAGRAPH_MARK_FORMAT_TO_NUMBERING for .doc, ww8par.cxx:1955).
- RTF (index format 14): {\*\listpicture} {\pict} groups are numbered from 0 in file order (rtfdispatchdestination.cxx:131-133,
  rtfdocumentimpl.cxx:3853-3864); the index keeps each one's body offset, type and goal size (bytes read on demand: id "lp:N"); \levelpicture N
  (rtfdispatchvalue.cxx:130-132) makes the level label a picture label. Word's flat {\listtext} copy of the bullet is drawn as that picture bullet
  (the label is stored beside the \listtext for picture bullets only).
- Test: `ListBulletsFidelityTest` (`--list-bullets`, in `--fidelity`) over test-data/word-lists/list-bullets-v1.docx / .odt (all checks) and .doc / .rtf (picture bullets) (make-list-bullets-fixture.ps1:
  Word 16's ListLevel.ApplyPictureBullet does nothing through COM, so add-picture-bullet.py writes Word's numPicBullet markup and Word re-saves the file).

## List labels: Latin or complex-script set, mark formatting (2026-11-09; index formats .docx 20, ODT 15)

- **Measured in Word 16** (PDF export of list-bullets-v1.doc / .docx, PyMuPDF; right-to-left paragraphs, mark sz 11 / szCs 12, level b + red):
  the number "1." draws in the complex-script set (Arial 12, red, **not bold** - the level set only b / sprmCFBold / \b, not
  bCs / sprmCFBoldBi / \ab); Symbol / Wingdings bullets draw at 11 pt and picture bullets at 11 / 24 less 2 pt (the Latin size).
  Rule (`WordListLabelScript`, all four formats) = LibreOffice's number portion (sw/source/core/text/porfld.cxx:222-316
  SwFieldPortion::CheckScript): complex-script characters -> complex set; else in a right-to-left paragraph a label with no strong
  left-to-right character (digits, punctuation, U+2022) -> complex set; else Latin. A symbol-font code (U+F0xx, private use) is strong
  LTR, so a recoded Symbol bullet stays Latin (.docx: level CSS flag; ODT: Layout flag "L"); pictures are Latin.
- Cause of the 12 pt labels: .doc and ODT runs in a right-to-left paragraph take the complex-script set (sprmPFBiDi / the ODT
  cascade set the run's direction), so the label got szCs. The label now picks its own set.
- .docx: the level CSS is stored for both sets (index 20); the mark's toggles are resolved again for the label's set.
- ODT: loext:marker-style-name (the paragraph mark's automatic style, LibreOffice ListAutoFormat: xmloff txtparai.cxx:1650-1652,
  :1765-1771) now formats the label under the level's text:style-name, which wins item by item (sw txtfld.cxx:334-383
  checkApplyParagraphMarkFormatToNumbering). The ApplyParagraphMarkFormatToNumbering setting is not read (LibreOffice writes the
  attribute only for Word imports). A label takes only the complex variants (style:*-complex) when it is complex - no fallback to fo:*.
- .doc: the document's default fonts come from the STSHI (ftcAsci at Stshif 12, ftcBi at 18, else ftcOther; LibreOffice
  ww8scan.cxx:6918-6930, ww8par2.cxx:3714-3726) instead of a fixed Times New Roman: the label's complex-script font is Arial, as Word draws it.
- RTF: Word's flat {\listtext} / {\pntext} label picks its set the same way; the group starts with \plain, so its complex-script
  font / size / bold are the reset ones unless \af / \afs / \ab set them. A Symbol bullet there is recoded (`WordSymbolFontBullet`) and
  drawn in the text font; Wingdings keeps its code and font.
- Test: `ListBulletsFidelityTest` now runs every check on .doc and .rtf too (the skip is gone), plus the picture bullet's label size
  (11 / 24 pt) and the symbol bullets' 11 pt in all four formats; the numbered label is checked red, complex size, not bold.
- Not done (body runs: fixed, see the next section; counted RTF labels and legacy numbering: fixed, see "Label formatting without \listtext;
  Word 6 levels"): a .doc bullet whose Wingdings font is set only by sprmCFtcBi.

## Body text: Latin or complex-script set per run (2026-11-09; index format .docx 21)

- **Measured in Word 16** (PDF export of test-data/word-script/body-script-v1.*, make-body-script-fixture.ps1; right-to-left
  paragraph, sz 11 / szCs 16, Courier New / cs Arial): the Hebrew words and the digits draw in Arial 16, "English" in Courier New 11.
  Word wrote w:rtl / sprmCFBiDi / \rtlch on the Hebrew runs (digits inside them) and nothing on "English": the set is the run's own.
- .doc: sprmPFBiDi no longer sets the paragraph's run formatting right-to-left (it did since the first commit); a run is complex
  only by its own sprmCFBiDi, as .docx w:rtl (LEARNINGS 2026-10-28/29). The samples render the same (Hebrew runs carry sprmCFBiDi).
- ODT has no per-run flag: LibreOffice splits each paragraph by script (i18nutil/source/utility/scriptchangescanner.cxx:233-305:
  right-to-left text and weak text in an embedded run without a strong LTR character -> CTL, #i16354# / #i89825#; porlay.cxx:1466-1490
  SwScriptInfo::InitScriptInfo uses it). `WordTextScript` does that per text piece (an LTR run in an RTL paragraph = from a strong
  LTR character to the last one before the next RTL letter, with the digits after it; the mirror in an LTR paragraph);
  OdtBlockHtmlRenderer wraps a piece in the other set. ODT text styles now keep the western and complex weight / posture apart
  (`HasComplexScriptBoldItalic`); while no complex weight / posture is set the complex text keeps the western one, as before.
  Limit: the split is per text node - an LTR run broken by a span is judged in pieces.
- .docx and RTF already drew by the run's flag (w:rtl, 
tlch); checked by the same test.
- A bullet whose symbol font is set only for complex script (w:rFonts w:cs / sprmCFtcBi / ListLevel.Font.NameBi = Wingdings):
  the label is Latin (its U+F0xx code is strong LTR, WordListLabelScript), so Word looks the code up in the Latin font; Word 16's PDF
  shows no glyph at all (Courier New has none). LibreOffice also takes the bullet font from the Latin CharFontName only
  (writerfilter dmapper/NumberingManager.cxx:271-273). All formats draw a plain U+2022 in the text font (the WordSymbolFontBullet rule
  for a symbol code in a non-symbol font); .docx no longer falls back to w:cs for the bullet font (index 21: labels are stored).
- Test: `BodyScriptFidelityTest` (`--body-script`, in `--fidelity`) over body-script-v1.docx / .doc / .rtf / .odt.
- Counted RTF labels and legacy numbering: done, see the next section.

## Label formatting without \listtext; Word 6 levels (2026-11-10)

- RTF labels counted at index time (no \listtext / \pntext) draw with the paragraph mark's formatting (the state at \par) plus the
  level's own character words in its \listlevel group (\f \af \fs \afs \cf \b \i, per Latin / complex-script slot), in the set the
  label picks (WordListLabelScript; a symbol-font bullet is Latin). LibreOffice: rtfdocumentimpl.cxx:2322 and rtfdispatchvalue.cxx:203 /
  :770 put these in the level's table sprms (its rPr; \cf is not, rtfdispatchvalue.cxx:834-841). Word 16 reference: re-saving
  list-bullets-nolisttext-v1.rtf (Word's list-bullets-v1.rtf with every flat label group removed, strip-list-labels.py) writes
  "1." as \b\f37\fs22\cf6 = mark \f \fs + level \b \cf, the bullets in the level's font; its complex-script font comes back as
  \af0, so the bare file is not checked for Arial. RTF index format 15.
- Word 6 / 95 levels: .docx w:legacy (legacySpace / legacyIndent, ECMA-376 17.9.10), .doc LVLF flag 0x40 with dxaSpace at 16 and
  dxaIndent at 20 (LibreOffice ww8par3.cxx:672-674, :691-692; [MS-DOC] 2.9.150 names those fields dxaIndentSav / unused2), RTF
  \levelold \levelspace \levelindent. LibreOffice drops w:legacy (NumberingManager.cxx:119-120) and uses dxaIndent only as the list
  tab position (ww8par3.cxx:976-979), so Word 16 is the reference: legacy-lists-v1 (make-legacy-lists.py + make-legacy-lists-fixture.ps1,
  text positions in legacy-lists-v1.expected.txt) shows no tab after the label - the text starts at the furthest of the start indent,
  label start + legacyIndent and label end + legacySpace. Drawn as a label box min-width max(hanging, legacyIndent) whose label is padded
  by legacySpace (WordListLabelLegacy). Test: LegacyListsFidelityTest (in --list-bullets).

## RTF tables: merges, nesting, cell borders (2026-11-10)

- The row definition is a list of `RtfCellDefinition` (right edge, \clcbpat + \clshdng fill, \clmgf / \clmrg / \clvmgf / \clvmrg,
  \clvertalt / c / b, \clbrdrt / l / b / r) plus the row's \trbrdrt / l / b / r / h / v; it is part of the parser snapshot
  (index format 16). LibreOffice: rtfdispatchflag.cxx:702-730 (CLBRDR*, RTFBorderState::CELL), :804-845 (merges, CLVERTAL*),
  rtfdispatchvalue.cxx:477 (CLSHDNG), :927 (CLCBPAT); LibreOffice does not read \trbrdr* - Word writes both, Word is the reference.
- {\*\nesttableprops} fills its own nested row definition (LibreOffice rtfdispatchdestination.cxx:192-200 keeps it apart the same
  way); Word writes it right before its \nestrow. Nested rows wait in their level and are drawn as one table (real rowspans) when
  the cell around them goes on - all inside the outer row's block.
- Outer rows stay one block each: a cell merged down is drawn without the line between rows. Which cells the next row continues
  needs that row, so the index pass records it (`RtfRandomAccessIndex.MergedRowBlocks` / `MergedRowCells`, by \cellx edge).
- Borders: a cell's own border, else the row's (outer sides; \trbrdrh / v inside), else no line (Word draws none; \brdrtbl = none).
- Fixtures: test-data/word-tables (make-tables-fixtures.ps1, Word 16); checks: `--tables` (part of `--fidelity`).

## .doc tables: merges, nesting, cell borders (2026-11-10)

- Row facts come from the row-end paragraph's PAPX: sprmTDefTable cell edges + TC80s (tcgrf: fFirstMerged / fMerged,
  fVertMerge / fVertRestart, vertAlign; four Brc80), sprmTTableBorders (else sprmTTableBorders80) as the table's six borders,
  sprmTSetBrc80 / sprmTSetBrc applied after the definition. LibreOffice ww8par2.cxx WW8TabBandDesc::ReadDef :1081-1187,
  ProcessSprmTSetBRC :1208-1275, ProcessSprmTTableBorders :1277-1311, :1949-1967 (order), :2222-2246 (a TC border of type 0
  takes the table's: outer on the first / last row and cell, else inside), :3116 (vertAlign); ww8struc.hxx WW8_TCell :526-555.
  LibreOffice reads the merges and vertAlign from the TC only (not sprmTVertMerge / sprmTVertAlign); Word 16 writes both.
- Nesting: sprmPItap (+ sprmPDtap) is a paragraph's depth; sprmPFInnerTableCell ends a nested cell, sprmPFInnerTtp a nested row
  (and its cell, ww8par.cxx:3686 tdf#106799); only sprmPFTtp ends an outer row = a block. Nested tables are drawn inside their
  cell when a shallower paragraph follows, as one table with rowspans.
- Rows merged down: found at index time (`DocBinaryBlockIndex.MergedRowBlocks` / `MergedRowCells`, index format 10); first /
  last row of a table from the block kinds around the row.
- RTF: two nested tables with no paragraph between are ONE table in Word 16 (COM: Cell.Tables.Count = 1, 2 rows) - kept so.
  A text box inside a nested row definition no longer overwrites it (the parser saves both definitions around a text box).
- Live: vue-demo/playwright/tablesCheck.mjs (merged look, nesting depth, computed borders, vertical-align) on tables-v1.rtf / .doc.
  Row height (	rrh / sprmTDyaRowHeight) is not drawn, so vertical alignment is checked as computed style only.

## Table row heights, border colours, joined tables (2026-11-10)

- Row height: .doc sprmTDyaRowHeight / RTF 	rrh (twips, > 0 at least, < 0 exact; LibreOffice ww8par2.cxx:3150-3162,
  rtfdispatchvalue.cxx:437-451) and .odt style:row-height (exact) / style:min-row-height (LibreOffice xmlitemm.cxx:131-132),
  drawn by WordTableRowHeight like .docx w:trHeight: the tr gets the height, an exact height clips single-row cells.
  RTF index 17 (	rrh in the snapshot), .odt index 16 (row properties kept in the style sections).
- .doc column order is sprmTFBiDi only (ww8par2.cxx:1871-1872), not the row-end paragraph's direction: Word 16 reports
  tables-v1.doc tables 1, 2, 4, 5 left to right and 3 right to left (make-tables-extra-fixtures.ps1 -> tables-extra-word.txt).
- Explicit no border: Word 16 saves brcNil (FF FF FF FF) in the TC and reports LineStyle 0 - no line, the table's border does
  not show. LibreOffice falls back to the table border only for brcType 0 (ww8par2.cxx:2226); brcNil is drawn as none.
- Colours outside the ico palette: Word 16 writes sprmTBrcTopCv / LeftCv / BottomCv / RightCv (0xD61A-0xD61D, a COLORREF per
  cell) next to the TC's nearest ico; LibreOffice ignores them (ww8par6.cxx:6345-6348); Word shows the COLORREF, so we do.
  Word 16 does not write sprmTSetBrc / sprmTSetBrc80; the test rewrites the Cv sprms of a copy into them.
- Two tables with no paragraph between: Word 16 joins them (Tables.Count 3 -> 2, the joined table has 4 rows), so they are one
  table here too: inside lines where they meet, each row with its own definition.

## ODT charts drawn from their sub-documents (2026-11-10)

- A draw:frame's draw:object that points at a chart sub-document ("./Object N" -> "Object N/content.xml"; in .fodt the
  office:document inside the draw:object) is drawn as SVG instead of its ObjectReplacements preview picture. Not a chart (a
  formula, a spreadsheet: checked by reading content.xml only up to office:body's first child) -> the preview picture, as before.
- One model, one renderer: `Odt/OdtChart.cs` translates chart:chart into the DrawingML chart vocabulary (namespace-free
  c:chartSpace) and hands it to `DocxChart.Read` / `Svg`, so .docx output is untouched. Every attribute it reads is cited to
  LibreOffice's import (xmloff/source/chart SchXMLTools.cxx:136-149 classes, PropertyMaps.cxx:95-111, 168-175, 247-248,
  SchXMLSeries2Context.cxx:324-328, 469-471, 572-643 domains, SchXMLAxisContext.cxx:575-594, SchXMLChartContext.cxx:1129-1140,
  SchXMLPlotAreaContext.cxx:467 wall) and to chart2 defaults (ColumnChartType.cxx:116-119 gap 100 / overlap 0,
  ConfigColorScheme.cxx:135-139 fallback colours).
- Data come from the chart's own table:table (cell ranges "local-table.$B$2:.$B$4"); bubble = values are sizes, first
  domain y, second x; scatter = first domain x, later series reuse the first series' domain.
- Windowed: the sub-document is read only when its block is rendered or searched (short shared open of the package, the
  last 16 charts kept). Search: block bytes holding a "prefix:object" tag are re-read after the batch's scan and their chart
  texts (title, axis titles, categories, legend, data labels) fed to the matcher; hits merge with the block's own.
- Fixture: test-data/odt-charts/odt-charts-v2.odt made by LibreOffice through UNO (scripts/make-odt-charts.py); compared
  with LibreOffice's own PDF export of it. Layout and automatic scaling are DocxChart's (not chart2's), so positions differ
  from LibreOffice's; bars, slices, colours and texts match.
- Harness: OdtChartsFidelityTest (--fidelity), the .odt and the LibreOffice-saved .fodt.
## Equations as MathML (2026-11-10)

- One converter, `Html/WordOfficeMathHtml.cs`: OMML (m:oMath / m:oMathPara) -> MathML Core, per ECMA-376 Part 1 22.1.2 and
  Microsoft's OMML2MML.XSL mapping, checked against LibreOffice's OMML import (starmath/source/ooxmlimport.cxx: handleF 604,
  handleNary 739, handleD 511, handleAcc 355, handleBar 447 (default bottom), handleR 863, handleRad 993, handleGroupChr 681).
  MathML Core gaps: no menclose (border box = CSS-bordered mrow, strikes = gradients), no mathvariant but "normal" (styled
  letters -> U+1D400 block, holes from Letterlike Symbols), no columnalign (CSS text-align on mtd), no bevelled mfrac (skewed
  fraction = raised numerator / lowered denominator). Combining accents are drawn as their spacing forms. Display math
  (m:oMathPara) = a block line per equation, text-align from m:jc (centerGroup = center), inline math display style off.
- .docx: rendered where the paragraph has them (body, notes, tables, text boxes). Search: the byte scanners read m:t
  like w:t (the note scanner hands a note with math to the parsed reader, which reads m:t).
- .rtf: {\mmath} is captured as bytes by the parser (RtfParser.CaptureGroup) and rebuilt as OMML (`Rtf/RtfOfficeMath.cs`):
  {\mX} = m:X, value groups = m:val (LibreOffice rtfdispatchdestination.cxx:537-578, rtfdocumentimpl.cxx:3316-3370);
  \mscrN / \mstyN / \mjcN numbers taken from Word 16's own output (LibreOffice reads none of them). {\mmathPict} skipped.
  The index pass still counts an equation as an embedded object (same block bounds); renderer, reference search sink and
  span search read the text.
- .doc: Word 16 writes no OLE equation and no math stream: each equation becomes an inline picture whose OfficeArt shape
  has the equationXML property (MS-ODRAW 2.3.2.10, opid 0x030C, in the tertiary FOPT 0xF122): a UTF-8 WordprocessingML 2003
  document with the m:oMathPara, NUL-terminated. Verified by saving via COM and dumping the Data stream. LibreOffice ignores
  it (shows the picture). Drawn instead of the picture; search reads it at the picture's 0x01.
- .odt / .fodt: a draw:object whose content.xml root is MathML math (LibreOffice Math, starmath/source/mathml/mathmlexport.cxx),
  or the math inline in a flat file's draw:object, is written out through an allow-list (`Html/WordMathMlHtml.cs`):
  semantics -> first child (StarMath annotation hidden), mstyle -> mrow with mapped variant / colour, mfenced -> fences.
  Read when the block is rendered or searched (last 16 kept), like charts; formula text joins the chart-text search pass.
- Fixtures: test-data/word-math, math-v2 (scripts/make-math-base-docx.py writes one paragraph per OMML element; make-math-fixtures.ps1
  has Word 16 add a table cell, footnote and text box equation and save .docx / .rtf / .pdf / .doc - .doc last, since saving
  as .doc turns the open document's equations into pictures; Word 2013+ compatibility is set or .rtf gets pictures too),
  test-data/odt-math (scripts/make-odt-math.py, LibreOffice UNO, with LibreOffice's PDF). Harness: OfficeMathFidelityTest
  (--math, in --fidelity). Live: vue-demo/playwright/mathCheck.mjs (MathML laid out with non-zero size).

### Equations, second pass (2026-11-10)

- One text extractor for search, `WordOfficeMathHtml.SearchText` (parsed readers: .docx notes, .doc, RTF): m:t, w:sym (as
  drawn), w:br in a math run = a space, and an m:eqArr row's own '&' dropped - the renderer's rules. The .docx body byte
  scanner keeps a per-depth kind (m:r / m:e / m:eqArr) to apply the same rules without parsing.
- m:argSz (22.1.2.6) -> scriptlevel on the argument's mrow (-1 -> +1). m:grow (22.1.2.40): delimiters stretch unless
  grow is off; an n-ary operator with grow on is a stretchy, symmetric mo.
- Breaking (22.1.2.15 brkBin, 22.1.2.16 brk): MathML Core cannot break a line, so a display equation's own row is cut
  before each top-level binary / relation operator into consecutive display-style math elements joined by U+200B (the
  browser wraps there only when the line is full, as Word does); a run with m:brk forces a <br>. Nested structures are
  never cut. Not done: Word's continuation indent (m:wrapIndent).
- RTF: an equation in a field's code is neither shown nor searched (the parser does not treat a field instruction as a
  text destination, so the {\mmath} group is skipped for all sinks); one in the result is both. Test: hand-written RTF.
- Geometry against Word's PDF: scripts/compare-math-geometry.py (PyMuPDF text positions of each "case X:" line) against
  vue-demo/playwright/mathGeometry.mjs (the live rig's math boxes, px * 0.75), math-v2.docx, 36 equations, tolerance +-25%:
  - before: 16 outside. Fixed from the numbers: an inline fraction is full size in Word (m:smallFrac off): its
    height was 0.62 of Word's, now 0.99 (mfrac displaystyle); undOvr limits of an inline n-ary go beside the operator
    as in Word (sum height 1.51 -> 1.09); matrix column gap (width 0.65 -> 1.02).
  - after: widths median 1.12 of Word's, 29/36 within 25% (out: fractions 1.28-1.35 - MathML's fraction padding on narrow
    one-letter fractions, sum 1.45 / product 1.26 / lim 1.37 - script limits and operator spacing, argSz 1.42 on the
    hand-written case Word drops). Heights median 0.85, 27/36 within 25%: the PDF's glyph boxes are font boxes
    (ascent + descent), the browser's math box is tighter, so single-line heights read ~0.8 by method, not layout.
    Baselines (distance from the box top) agree within 1-3 pt except where the height differs.

### Equations, third pass: m:mathPr and Word's sizes (2026-11-10)

- `Html/WordOfficeMathSettings.cs`: m:mathPr (22.1.2.62) from settings.xml (DocxCompatibilitySettings.Math) and RTF
  {\mmathPr} (read in the header pass into RtfDocumentTables.MathProperties, index format 18; numbers per Word 16's
  math-v2.rtf). A .doc stores none (defaults). Applied: mathFont (font of the math element), brkBin before / after (where
  the wrap point is cut), smallFrac (display fractions small), dispDef off (display equations without display style),
  lMargin / rMargin (padding), defJc (oMathPara without m:jc), wrapIndent (a hanging indent: continuation lines start
  that far in), wrapRight (text-align-last right), intLim / naryLim (n-ary limit place without m:limLoc).
- From Word's PDF (PyMuPDF span sizes): an inline equation's fraction is at script size (8.4 pt in 12 pt text), so
  the second pass's displaystyle on inline fractions was wrong (its height match was the measuring method) - reverted;
  fraction padding removed (UA 1px each side); operators in scripts (limits, sub / sup) set without spacing, as Word
  (and TeX) do; a linear / skewed fraction's slash tight; delimiters stretch only around content taller than a line
  (Chromium's stretched Cambria Math "(" is 9 pt against Word's 5.3 pt).
- Result (math-v2.docx, 36 equations, +-25%): widths median 1.10, 34/36 within (one-letter fractions 0.90, sum 1.20,
  product 1.18, lim 1.00, skewed 0.99, linear fraction and delimiters within); out: the 2x2 matrix 1.33 and the growing
  integral 1.27 - stretched glyph variants in Cambria Math. Heights median 0.85, 30/36 within (font boxes against
  math boxes, see above).

### Equations, fourth pass: stretched widths, repeat breaks, wrapRight (2026-11-10)

- Stretched operators: Word uses Cambria Math's MATH size variants, barely wider than the base ("(" 5.9 pt around a 2x2
  matrix, 5.0 unstretched; growing integral 9.7 pt). LibreOffice uses no variants: SmMathSymbolNode::AdaptToY
  (starmath/source/node.cxx) scales the glyph height and keeps its width. Chromium's stretched Cambria Math glyphs measured
  in the live rig are wide whatever the height ("(" 9.0 / 5.3 unstretched, "{" 8.3 / 4.5, integral 15.8 / 9.8, sum 34.5 /
  15.8; maxsize, lspace / rspace and form change nothing). So a stretched operator in Cambria Math sits in an mpadded of Word's
  width (its unstretched width, x1.11 for delimiters as Word's "("), centred (WordOfficeMathHtml.AppendStretched; the
  measured widths are a table there). Result: matrix 1.33 -> 1.13, growing integral 1.27 -> 1.10, parentheses 1.11; all
  36 widths within 25% (heights 28/36: the measuring method, see the third pass).
- brkBin repeat (22.1.2.15) and wrapRight (22.1.2.121) depend on where the browser wraps: the library cuts after the
  operator and starts the next piece with a hidden copy (brkBinSub "-+" a plus, "+-" the line ends with a plus), and marks
  the block; the app's fastDocViewMath.ts (v-fast-doc-view-math) shows a copy only where its piece starts a line, top down
  (a shown copy only moves later breaks), and for wrapRight right-aligns the block while keeping the first line where its
  alignment puts it - repeated until the lines settle, again on resize. An equation block is dir="ltr": in a right-to-left
  paragraph its pieces flowed from the right. Live check: vue-demo/playwright/mathBreaksCheck.mjs on math-settings-v1.docx
  (scripts/make-math-settings-docx.py).

### Equations, fifth pass: MATH-table variants, nested arrays, one-pass page layout (2026-11-11)

- Html/WordMathFontVariants.cs is generated (scripts/generate-math-font-variants.py, fontTools) from the OpenType MATH
  table (MathVariants: vertical size variants with their advance heights / widths, and the widest assembly part) of the math
  fonts Word offers here: Cambria Math (cambria.ttc) and DejaVu Math TeX Gyre. A stretched delimiter / n-ary operator mo
  carries its font's variants (data-variants); the page (fastDocViewMath.ts) reads the height the browser stretched it to
  and narrows it with equal negative margins to the variant Word picks: the smallest at least 1.2 x that height for a
  delimiter, 0.7 x for an n-ary operator, else the assembly. The factors are fitted to Word 16's PDFs of 3-, 5- and 10-row
  brackets ( [ { | and growing integrals in both fonts (test-data/word-math/brackets-*-v1, make-math-brackets.ps1).
  An mpadded around the mo is not usable: Chromium then stops stretching it (a "(" around ten rows stayed one line tall).
- Nested equation arrays (Word 16, eqarr-nested-v1.pdf): '&' inside a nested element (a delimiter, a script base) is shown
  as text; an array inside an array row aligns at its own marks. The renderer already did exactly this; now tested.
- The page directive measures once per render: writes that change what is measured (reset, every repeat copy shown),
  one read pass over all stretched operators and equation pieces, then the writes; line breaks are simulated from the
  measured piece widths (greedy fill), so showing repeated operators needs no second measurement.

### Equations, sixth pass: run-time MATH reader, Word's variant rule (2026-11-11)

- Html/WordMathFontReader.cs reads the installed font's OpenType MATH table at run time (OpenType 1.9 MATH:
  MathVariants -> vertical coverage, MathGlyphConstruction variant records and GlyphAssembly parts; with head, cmap
  4 / 12, hhea / hmtx). Fonts are found by name (name IDs 1 / 4 / 16) in the Windows font folders (system and per user,
  .ttf / .otf / .ttc), scanned once; each font read once and kept. Its output equals the fontTools tables for both fonts
  (harness check); the generated WordMathFontVariants.cs is the fallback when no file can be read (another OS, WASM).
- Word's rule, from its PDFs (brackets-*-v1): matrix rows are one font line apart (Cambria Math 1.171 em = hhea
  ascent+descent; DejaVu 1.2 em), and the delimiter Word picks is the smallest variant covering max(0.901 H, H - 0.5 em)
  of the content's ink height H - TeX's \delimiterfactor 901 / \delimitershortfall 5pt (tex.web make_left_right, as KaTeX
  src/delimiter.ts makeLeftRightDelim reproduces it: max(maxDistFromAxis / 500 * 901, 2 * maxDistFromAxis - 5 pt),
  maxDistFromAxis = max(height - axis, depth + axis); read 2026-11-11, tex.web itself is blocked here),
  with H measured symmetric about the math axis (MATH AxisHeight). For a 3-row matrix in Cambria Math: ink 3.0 em ->
  needs 2.7 -> variant 2.956 (Word's), 5 rows: needs 4.83 > 4.336 -> assembly (Word's). DelimitedSubFormulaMinHeight
  (1.465 / 1.333 em) only decides whether a delimiter stretches at all. The browser gives box heights, not ink (a row box
  is a full line, 1.17 em, where the digit ink is 0.66 em), so applying the rule to browser boxes picks a size too large;
  the page keeps the factors fitted to the same PDFs (1.2 x box height for delimiters, 0.7 x for n-ary), 30/30 within 15%.

### Equations, seventh pass: TeX's rule applied, n-ary confirmed (2026-11-11)

- The page now applies the rule above directly (fastDocViewMath.ts): the content's ink extent from its tokens' boxes and
  the browser's text metrics (canvas measureText actualBoundingBox ascent / descent, the token's baseline from its box),
  the axis at the middle of the stretched operator, then the smallest variant covering max(2d x 0.901, 2d - 0.5 em),
  else the assembly. The fitted 1.2 / 0.7 factors are gone. Growing n-ary operators follow the same rule: Word's
  integrals over 3-, 5- and 10-level fractions are 12.4 / 15.6 / 14.7 pt in Cambria Math and 8.0 / 8.5 / 8.5 pt in DejaVu,
  ours 12.4 / 15.6 / 14.7 and 8.3 / 8.5 / 8.5.
- Matrix rows are one math-font line apart, as in Word's PDFs (m:rSpRule single, 22.1.2.90): the row height is the
  font's hhea line height, read by WordMathFontReader.LineHeight (1.173 em Cambria Math, 1.2 em DejaVu Math TeX Gyre).
- 30 cases (( [ { | and integrals at 3 / 5 / 10 rows, two fonts): 29 within 15% of Word's PDF; out: the 3-row brace in
  Cambria Math (7.1 pt for Word's 4.8: the content's ink reads just above Word's 2.971 em variant, the next one is
  wider). The 3-row parenthesis in Cambria Math is 1.12 for the same reason.


### Equations: delimiters around a matrix take Word's variant (2026-11-25)

- The one case out in brackets-cambria-v1 (the 3-row brace, 1.48 x Word's width; the 3-row parenthesis 1.12) was not a
  boundary rounding: Chromium lays a matrix row out ~1.32 em tall (the font's box; the library's `mtr` height 1.173 em is
  only a minimum), so the 3 rows' ink read 3.26 em, and 31.7 px above the axis against 20.6 px below (the browser's baseline
  sits high in its row). TeX's rule on that gives 3.57 em -> the 3.685 em variant. Word 16's PDF (PyMuPDF accurate glyph
  boxes): the content is 3.02 em of ink (two line pitches of 1.18 em + the digits' 0.65 em), centred on the delimiter within
  0.27 pt, and the delimiter is the 2.96 em variant - TeX's rule on Word's own ink: max(0.901 x 3.02, 3.02 - 0.5) = 2.72 em.
- fastDocViewMath.ts (app) `matrixInkHeight`: when a matrix is all of a stretched operator's content, its ink height is
  Word's - the first row's ink above its baseline + one math line (the mtr height) per row gap (more when two rows' ink would
  meet) + the last row's ink below - centred on the axis; other content keeps the browser's ink about the axis.
- Result (vue-demo/playwright/mathStretchCheck.mjs + scripts/compare-math-stretch.py): 30 of 30 within 15%, 29 at 1.00 (the
  DejaVu integral over 3 levels 1.04); math-v2 geometry: the matrix's width 1.12 -> 1.06 of Word's, nothing else moves.
  Not done: the browser's taller matrix rows themselves (matrix height 1.32 of Word's).
- LibreOffice gives no variant reference: Math scales a brace glyph to the body's height plus a percentage
  (starmath/source/node.cxx:1284-1293 SmBraceNode::Arrange, :1322-1323 AdaptToY), with no OpenType size variants.

### EQ field: spacing options (2026-11-23)
- ECMA-376 Part 1 17.16.5.20: \a \vsN / \hsN add N points between rows / columns; \s \aiN / \diN add N points above / below the line.
  Drawn as CSS padding (MathML Core keeps the CSS box model): the cells of row 2+ / column 2+ get the UA padding
  (0.5ex / 0.4em) plus N pt; \s puts padding on its mpadded (one element) or its stack mtable, so the line grows.
- LibreOffice gives no reference: Read_F_Equation (sw/source/filter/ww8/ww8par5.cxx:2719-2744) reads only EQ \o
  (combined characters / input) and \* ruby (Read_SubF_Ruby); other EQ codes keep their field result.
- Settled in Word 2026-11-24 (test-data/word-fields/eq-layout-v1.*, make-eq-layout-fixture.ps1, Word 16's PDF; --fields
  EquationLayoutFidelityTest over the .docx / .doc / .rtf Word saved): \o draws its elements centred on each other by default
  (W and i: centres 159.47 / 159.56 pt), \al from one left edge, \ar to one right edge, the field as wide as the widest element
  in any order (an inline CSS grid, one cell for all, baseline aligned - Chromium lays out a MathML element with another display
  as CSS). \i puts its limits above and below the symbol for the integral too, also with \fc / \vc; only \in puts them to the
  right. \b with only \lc draws only the left bracket, with only \rc only the right one (\lc\{ a left brace alone); no option draws
  ( ). Bracket sizes: Word builds them from Symbol pieces covering the content's line boxes (a fraction 46 pt, 3 rows 68 pt,
  5 rows 114 pt at 20 pt text; rows of \a one 1.18 em line apart), the size MathML's stretchy operators take from the content.
- Test: --fields (WordFieldsFidelityTest, EQ \a \vs6 \hs4, \s \ai12 \di3, \s \ai2 on a stack).
## Web archive pictures (2026-11-10)
Word's "Single File Web Page" writes each picture twice: VML (`<v:imagedata>`) and an `<img>` fallback inside
`<![if !vml]>`, which is what a browser shows. The renderer skips the VML copy and draws the `<img>` through the picture
pipeline (id "mh:" + src, width/height from the tag). `ReadPicture` reads only part headers until the part whose
Content-Location is the src (or ends with "/" + src) or whose Content-ID is a `cid:` src, then decodes that one body
(RFC 2557). Test: `--mhtml-pictures` (in `--fidelity`), fixture test-data/word-mhtml/pictures-v1.mht from Word 16.

## Chart parts: log scales, secondary axis, error bars, trend lines, stock marks, 3-D box, saved positions (2026-11-10)

- One renderer (DocxChart) for .docx and ODT; OdtChart maps the ODF parts into DrawingML. Sources (LibreOffice master):
  log scale ScaleAutomatism.cxx:294-330 (a tick per power of the base); error amounts StatisticsHelper.cxx:45-70, 179-187
  (population variance; standard error = deviation / sqrt n), drawn at each point VSeriesPlotter.cxx:940-1010; trend R squared
  = 1 - SSE / SST PolynomialRegressionCurveCalculator.cxx:81, the "R^2 = " line VSeriesPlotter.cxx:1536; candlestick white /
  black boxes and range line CandleStickChart.cxx:226-260; ODF names PropertyMaps.cxx:93, 95, 204-229, 302-307 (LibreOffice
  reads the positive error from chart:error-lower-limit - kept), SchXMLSeries2Context.cxx:334, 735, SchXMLRegressionCurveObjectContext.cxx:81-136,
  SchXMLPlotAreaContext.cxx:467-489.
- Positions: ODT charts follow chart:coordinate-region (the plot without its labels; c:layoutTarget inner) or chart:plot-area,
  and the legend's svg:x / svg:y; .docx follows c:manualLayout with its layoutTarget (inner was read as outer before). Measured on
  odt-charts-v2: the first chart's plot left edge is 55.0 pt, LibreOffice's 55.0 pt (harness check, tolerance 0.6 pt). The
  LibreOffice-written .docx has no c:manualLayout, so Word and this library both lay it out automatically; compared by eye with
  Word's PDF export (COM ExportAsFixedFormat) - same bars, scales, error bars, boxes; label positions are ours.
- 3-D: no projection; a back wall, side wall and floor box around the 2-D drawing (depth 8 % of the plot), floor colour from
  c:floor / chart:floor.
- Trend lines span the data's x range (no forward / backward extrapolation); equations read "y = " (.docx, as Word) or
  "f(x) = " (ODT, as LibreOffice).
- Fixture odt-charts-v2.odt (17 charts; scripts/make-odt-charts.py, LibreOffice UNO; the equation is written into the chart XML
  because UNO's equation properties are not reachable from Python) and odt-charts-v2.docx (LibreOffice's own .docx export of it).
- Fix: the ODT chart cache is cleared and the read refused (WordDocumentSourceChangedException) when the file was replaced.

## Chart 3-D projection, trend options, error ranges, LibreOffice / Word text layout (2026-11-10)

- 3-D (DocxChart.ThreeD.cs): c:view3D as oox maps it (plotareaconverter.cxx:262-323: bars rotY 20 / rotX 15 defaults, perspective
  halved, parallel when right-angled or 0; pies rotX - 90 elevation; flat shading, ambient #CCCCCC + light #666666 from (0.2, 0.4, 1),
  pies #B3B3B3 / #4C4C4C), camera distance from the perspective (ThreeDHelper.cxx:605-645). Right-angled axes = oblique (front faces
  flat). Columns: walls, floor, gridlines, labels and boxes painted far to near, back faces culled (as OdtExtrusion,
  defaultprocessor3d.cxx:348-431). Pies: tilted disc, darker rim. ODT: dr3d:vpn gives rotY = atan2(x, z), rotX = asin(y) (the fixture's
  scene exports to docx as rotY 25 / rotX 10, matching), dr3d:projection, chart:right-angled-axes, ambient and first light colour.
- Trend lines: c:forward / c:backward, c:intercept (fit of the other powers to y - intercept); ODT regression-extrapolate-*,
  regression-force-intercept / intercept-value (PropertyMaps.cxx:222-234). Error amounts: .docx c:plus / c:minus numRef caches; ODT
  error-category cell-range with error-upper-range / lower-range over the chart's table (PropertyMaps.cxx:239-240).
- Text: sizes from a:defRPr / a:rPr sz (ODT fo:font-size mapped in). Automatic value scale: ticks one label height apart, at most 10,
  interval 1 / 2 / 5 x 10^n (LibreOffice VCartesianAxis.cxx:1559-1612, ScaleAutomatism.cxx:43-49, 851-940: plus one interval past
  20/21; Word: +5 % headroom, measured 40 -> 45, 3 -> 3.5, 7 -> 8, 10 -> 12, 8 -> 9). midCat lines on the category ticks. LibreOffice
  gaps measured from its PDF: value labels 0.7 x size from the axis, baseline 0.08 x size above the tick, bar value labels 0.7 x size
  higher, axis title 0.5 x size lower, subtitle as its own object.
- Measured (scripted, gs txtwrite of LibreOffice's and Word's PDFs vs our SVG text, relative to each chart's title, 230 texts):
  ODT vs LibreOffice median 0.4 pt x / 0.3 pt y (mean 7.0 / 2.6; outliers are legend keys and horizontal-bar labels); .docx vs Word
  median 2.6 / 2.4 pt (mean 7.4 / 4.4) - the LibreOffice-written .docx has no c:manualLayout and Word sizes the plot itself.
- Fixture odt-charts-v3 (19 charts: + 3-D pie, cell-range errors; trend line extended 1 forward / 0.5 back through 0).

## Chart: 3-D lines / areas / horizontal bars, ODT light, crowded labels, Word's automatic layout (2026-11-10)

- 3-D lines are ribbons and areas slabs, one depth row per series (back first); horizontal 3-D bars are boxes with the value along x.
  Face culling is tested against the camera point for each face (Projection.FacesViewer), not only the turned normal, so faces near
  the frame edges are right under strong perspective. The ODT scene's first enabled dr3d:light direction shades the faces; its
  dr3d:shade-mode gouraud is drawn flat.
- Crowded category labels (chart2 VCartesianAxis.cxx:513-575, 720-960): line breaks where allowed (ODF text:line-break; Word always)
  into the tick distance less 5 %, given up when one word does not fit; then staggering (only with loext:try-staggering-first) or a
  45-degree turn; then every n-th label. In the fixture LibreOffice turned the "Wrapped Labels" chart (the word "Mountain" is wider
  than its slot) while Word wrapped them - both reproduced. Text widths: 0.55 x size per character (Liberation Sans), 0.5 (Calibri).
- Word's automatic layout, measured on Word's PDF of odt-charts-v4.docx (no c:manualLayout): about a third of the title size more
  below the title, 10.8 pt to the bottom edge, ticks one label size apart, value labels 2 pt from the axis, category labels a third
  of the size lower, data labels 0.23 x size lower, legend text 1.4 pt right and 1.3 pt lower; stacked columns list the legend top
  down (both Word and LibreOffice).
- Measured (230 -> 292 texts, 24 charts): ODT vs LibreOffice median 0.4 pt x / 0.3 pt y; .docx vs Word median 1.9 / 1.0 pt (was
  2.6 / 2.4). The x gap left: Word's plot width and legend width (our legend width is a character estimate).

## Chart: Word plot / legend widths, Gouraud pie rims (2026-11-10)

- Word's horizontal auto layout, measured on Word's PDF of odt-charts-v5.docx (29 charts; new: long legend names, bottom legend,
  wide values, a small chart, six series): legend text right-aligned near the chart edge, the plot 23 pt left of the legend text,
  value labels 6.2 pt left of the plot. Text widths follow the chart's a:latin typeface: Arial-like class widths (the fixture's
  charts are Arial), Calibri at 0.9 x those when the chart names none (from memory, unchecked). Result: .docx vs Word median
  1.0 pt x / 0.9 pt y (was 1.9 / 1.0); ODT vs LibreOffice unchanged at 0.4 / 0.3.
- Gouraud (ODF dr3d:shade-mode gouraud / phong): pie rims lit per vertex with the rim's turning normal and interpolated, as
  drawinglayer's Gouraud path does (defaultprocessor3d.cxx:383-417), as an SVG linear gradient per band. Boxes and ribbons
  have one normal per face, so smooth and flat shading are the same for them.

## Chart text widths from the fonts themselves (2026-11-10)

- Word layouts measure text with the chart font's own advance widths: DocxChartFontWidths.cs is generated by
  scripts/chart-font-widths.py from the hmtx tables of Calibri, Cambria, Times New Roman and Arial (Windows font files; metric
  twins Carlito / Tinos / Liberation Serif / Liberation Sans / Arimo map to them). Calibri is the default (no typeface, or a theme
  font "+mn-lt"). The earlier remembered class widths are gone.
- New fixture test-data/odt-charts/word-chart-fonts-v1.docx, made by Word through COM (InlineShapes.AddChart2, clustered columns,
  Word's default data): Calibri, Cambria, Times New Roman, Calibri with the legend below. Measured against Word's PDF of it: 25
  matched texts (the value labels; Word's default category and series names are right-to-left in this locale and do not match as
  lines), median 1.9 pt x / 0.4 pt y (Calibri 1.9, Cambria 2.3, Times 1.8 pt, a constant offset of the value labels: Word's own
  charts sit the labels about 2 pt further left than the LibreOffice-written ones the gaps were measured on). The 29-chart
  LibreOffice-written .docx: median 1.0 / 0.9 pt (unchanged).

## Chart value labels without tick marks; right-to-left names (2026-11-10)

- Word puts value labels 8.2 pt from the plot when the axis has no tick marks (c:majorTickMark none, Word's own charts) and 6.2 pt
  with outside ticks (the LibreOffice-written ones) - measured on both PDFs; this was the 2 pt offset on Word-made charts.
- A chart text whose first strong character is right-to-left is drawn with direction rtl (Word's PDF puts the trailing number of a
  Hebrew name at its left end), keeping its anchor's physical edge. Hebrew widths come from Arial's hmtx (Word draws the Hebrew
  names in ArialMT: Office's default complex-script font), generated with the other tables by scripts/chart-font-widths.py.
- The comparison builds PDF lines from x-sorted characters and matches texts by their sorted characters, so right-to-left names
  match whatever their order. Word-made fixture (Hebrew Word default data): all texts median 0.3 pt x / 0.6 pt y; the 28
  right-to-left names 0.9 / 0.6 pt; the LibreOffice-written .docx 1.0 / 0.9 pt.

## Charts in .doc and RTF: embedded Excel chart objects (2026-11-11)

- What Word 16 writes (scripts/make-word-binary-charts.ps1, Word COM: column, bar, line, pie, area, scatter, 3-D column with
  ASCII data, saved as .docx / .doc / .rtf / PDF; test-data/word-charts-binary/word-charts-binary-v1.*): every chart but the
  line chart becomes an "Excel.Chart.8" OLE object (CLSID 00020821-...). .doc: ObjectPool/_<id> storage with a Workbook
  stream; the EMBED field's separator 0x14 carries sprmCFOle2 and sprmCPicLocation = <id> (e.g. 1855890659), the 0x01 in
  the result is the preview PICF (Data offset). RTF: {\object\objemb\objw\objh{\*\objclass Excel.Chart.8}{\*\objdata hex}
  {
esult preview}}; objdata = [MS-OLEDS] 2.2.4 header + the same compound file. Word 16 saved the line chart as a plain
  picture (no EMBED field, no object) in both formats. No OOXML chart part inside the objects.
- The Workbook holds globals (FONT table), a chart sheet substream (BOF 0x0020) and the data sheet. The chart substream ends
  with its own value cache after the chart records ([MS-XLS] SIIndex 0x1065: 2 = categories as LABEL, 1 = values as NUMBER,
  row = point, column = series), which ExcelBinaryChart reads instead of evaluating the CHSOURCELINK formulas against the
  sheet (LibreOffice's way, xichart.cxx:744-768). Exact colours come from CHESCHERFORMAT (OfficeArt fillColor 0x0181 /
  lineColor 0x01C0, e.g. 4472C4), the CHAREAFORMAT RGB being only a palette approximation. CHBAR overlap is the negated
  DrawingML overlap (xichart.cxx:2407; Word: BIFF 27 = c:overlap -27). The legend is written not docked (mode 7): its side
  comes from its rectangle.
- Records are mapped to a namespace-free DrawingML chartSpace and drawn by DocxChart (the OdtChart adapter pattern); the
  .doc reader reads one object per rendered / searched block (16-chart cache); RTF captures the {\object} group only.
- Measured vs Word's PDF of the .docx (ExportAsFixedFormat; SaveAs2 to PDF writes chart text as outlines): 24 texts in 6
  charts, median 6.6 pt x / 3.2 pt y (scripts/compare-chart-text-positions.py). The .docx charts are closer (0.3 / 0.6 pt):
  the BIFF frame positions (CHFRAMEPOS, CHAXESSET rect) are not applied yet.

## Charts in .doc and RTF: positions, labels, trend lines, error bars, formats (2026-11-11)

- Fixture v2 (test-data/word-charts-binary): no chart is inserted through Word or Excel any more (Excel's UI popped up).
  scripts/make-word-binary-charts-v2.py edits the Word-made v1 .docx chart XML (a point label, a linear trend line, fixed y
  error bars, value axis 0.0, no category labels, a red title); scripts/save-word-binary-charts.ps1 only opens it in Word and
  saves the PDF (first: once saved as .doc / .rtf the charts print their text as outlines), .doc and .rtf.
- The line chart: Word 16 saved its own default line chart (AddChart2 xlLine / xlLineMarkers) as an Excel chart object in
  both formats (word-line-chart-v1.doc / .rtf, drawn as a line chart), but saved the v1 / v2 fixture's line chart as a
  plain picture both times. So it depends on the chart, not on its type; the earlier note was wrong to say Word always does.
- BIFF8 as Word writes it: a trend line or error bar is its own CHSERIES with CHSERPARENT (1-based parent) and
  CHSERTRENDLINE (type, order, intercept NaN = none, equation / R squared flags, forecasts) or CHSERERRORBAR (one record per
  direction: y+ and y- with source 2 = fixed, value 0.5); they are joined to the parent as c:trendline / c:errBars and not
  drawn as series. A single point's label: CHTEXT + CHOBJECTLINK 4 with the point index (0xFFFF = whole series) -> c:dLbl
  (now read by the renderer, 21.2.2.47). Axis number format: CHFORMAT 0x104E = index of a FORMAT record (0xA4 = "0.0").
  Text colour: CHTEXT RGB when the automatic bit is clear (the title's is drawn; the renderer gained a title colour).
  Labels off: CHTICK label position 0 -> c:tickLblPos none; DocxChart now hides tick labels for it (and ODT's
  chart:display-label false) while keeping the axis and its title.
- Saved positions: CHFRAMEPOS in CHAXESSET (modes 2 / 2, chart units / 4000; LibreOffice xichart.cxx:4030-4046 sets it
  as the diagram including axes) and in CHLEGEND (top left, :2610-2620). Applied to DocxChart as c:manualLayout they made
  things worse against Word's PDF (21 texts: automatic 7.4 / 2.6 pt median x / y; outer plot rectangle 8.5 / 7.5; inner
  16.9 / 19.6; legend alone 7.6 / 20.3), so they are read but not applied (ExcelBinaryChart.UsesSavedPlotPosition).
- .doc search skips equations and charts in hidden text (sprmCFVanish resolved as the renderer does).

## Charts in .doc and RTF: layout inputs, colours, error bars (2026-11-11)

- Layout: the .doc / RTF model compared with the same chart's .docx model (fixture v3, Word's PDF of the .docx): same fonts
  (Calibri 14 / 9), sizes and data; the chart size differs by about 1 pt (preview picture 416.2 x 243.4 pt vs the .docx
  extent 415.3 x 242.25). The chart language was missing: it is kept in Office's CrtMlFrt DrawingML records (0x08A5,
  a:endParaRPr lang he-IL) and is now passed on as c:lang. Medians (21 texts, centred texts only): .docx 6.5 / 2.6 pt, .doc
  6.3 / 3.8, RTF 6.3 / 3.8. So the remaining gap is the shared renderer's automatic layout on this right-to-left fixture
  (Word: value labels 0..6 at -182..194 pt from the title, ours -185..202; category labels 7 pt further left), not the .doc
  input; the 0.3 / 0.6 pt figure was another fixture. Word runs a legend row right to left in a he-IL chart (North rightmost):
  done from c:lang. Saved positions: LibreOffice applies CHFRAMEPOS when CHPROPS has USEMANPLOTAREA (0x10; xichart.cxx:
  3973-3977) - Word's records have it - but here they measured worse (see the earlier section), so they stay off.
- Colours: CHTEXT, CHTICK (labels: RGB at 20, flags 24, index 26), CHLINEFORMAT, CHAREAFORMAT keep an RGB and a palette
  index; LibreOffice reads the index (xichart.cxx:453-499, 951-968, 3194-3209; palette xistyle.cxx:158-190, default table
  xlstyle.cxx:44-88). Office 2007+ writes the nearest palette colour into both (legend 00B050 saved as 339966), so the RGB is
  used and the palette only when the RGB is empty. Renderer: axis label and legend colours from their c:txPr.
- Error bars: one c:errBars per direction; plus and minus joined only when their source and value match; custom amounts
  (source 4) are the error series' own column of the value cache, as c:plus / c:minus. Fixture v3: the scatter chart's first
  series has custom plus x bars and fixed both-way y bars (8 bars drawn).
- .doc search: hidden-text check resolves the whole paragraph (fast-saved files take the Prm of the piece with the mark).

## Chart layout: bottom legends, right-edge labels, horizontal-bar legend order (2026-11-11)

- scripts/compare-chart-text-positions.py now compares every text at its anchor (start / end edges, not only centred ones)
  and pairs only spans inside the chart's own box. Word PDFs: test-data/word-charts-binary/word-charts-binary-v3.pdf, and
  for the older fixtures Word's PDFs of odt-charts-v5.docx and word-chart-fonts-v1.docx (kept outside the repo).
- What carried the v3 gap (Word-made charts, bottom legends; the older fixtures have right legends): (1) the legend row -
  Word puts the name 10.7 pt after the entry's start and the next entry 14.4 pt after the name (we used 15.4 / 22) and the
  row 1.8 pt lower; (2) a tick label centred on the plot's right edge (a horizontal bar chart's last value, an area chart's
  last category) keeps 10.8 pt plus half its width to the chart edge; (3) clustered horizontal bars list their series last
  first (stacked ones do not: odt-charts-v5). The right-to-left legend reversal of the previous pass was wrong (it was this
  bar-chart rule) and is removed; c:lang is still read but not used.
- Medians (x / y): v3 .docx 2.44 / 1.84 -> 1.21 / 1.42, .doc 2.08 / 1.31 -> 1.40 / 1.31, RTF 2.09 / 1.36 -> 1.42 / 1.36;
  odt-charts-v5.docx 0.73 / 0.40 and word-chart-fonts-v1 0.68 / 0.16 unchanged. Left: vertical charts with a bottom legend
  sit about 4 pt lower in ours (an extra gap above Word's legend that the LibreOffice-written v5 chart does not have - not
  understood yet), 3-D value axes (Depth Column Chart: ticks spread up to 30 pt), the scatter x axis over text x values (Word
  0..6, ours 0..4), and Word's trend line legend entry ("Linear (North)", localized) that shifts the row.

## Chart layout: error bar extents, text x values, trend line legend names, 3-D label colours (2026-11-11)

- Word scales a value axis over the error bars' ends (Word's PDFs: odt-charts-v5 "Error Bars" / "Range Errors" ticks to 8
  and 4; word-charts-binary-v3 scatter x to 6 from x 1..4 with a custom +0.8): DataRange / the scatter x range now include
  fixed, percentage and custom ends (Word layout only). Text x values on a scatter chart are 1..n, scaled as a value axis
  with Word's headroom.
- Word's trend line legend entry: c:name, else "type (series)" in Office's interface language - both Word PDFs (one chart
  en-US, one he-IL) show the Hebrew name a Hebrew Office writes, so it is not in the file. Rendered from the reader's
  CurrentUICulture (Hebrew linear name read from the PDFs; the other names from memory, unchecked).
- .doc / RTF: CHLABELRANGE without EXC_CHLABELRANGE_BETWEEN (xichart.cxx:2992-2998, xlchart.hxx:436) = c:crossBetween
  midCat (area charts); the category / x cache is taken only from drawn series' columns - an error bar series has its own
  column (its custom amounts, read as LibreOffice reads them: the error series' own value link, xichart.cxx:1706-1714,
  1948); text x values give no xVal numbers. 3-D tick labels use their axis' colour.
- Medians x / y: odt-charts-v5 0.73 / 0.40 -> 0.65 / 0.30; word-chart-fonts-v1 0.68 / 0.16; v3 .docx 1.21 / 1.58 (was
  1.21 / 1.42: the new trend legend entry is English here, Word's Hebrew, so its row shifts), .doc 1.40 / 1.31, RTF 1.42 /
  1.36. Not done: the ~4 pt lower plot of vertical charts with a bottom legend (no stored difference found between the
  Word-made and LibreOffice-written files: both legendPos b, overlay 0, no manualLayout; the LibreOffice one has a filled,
  bordered legend), the 3-D value-axis spread (Depth Column Chart, up to 30 pt).


## Picture cropping in every format (2026-11-12)

- One model, `WordPictureCrop`: fractions of the picture's own width / height cut from each side, negative = empty padding
  (Word's crop "fill"). `WordPictureHtml` draws a cropped picture as a box at the shown size with overflow hidden and the
  whole picture inside at width box / (1 - left - right) and the box's aspect, pulled by the left / top crop - all in percent
  of the box, so it shrinks with a narrow column. The served picture stays the whole one.
- Word 16's PDF (test-data/word-picture-crop/picture-crop-v1.pdf) bakes a cut into the image (140 x 70 of 200 x 100 px) and draws
  a padded one whole at its scale, offset inside the bigger clip box (+15 / +7.5 pt) - the model above.
- Where each format keeps it: .docx a:srcRect l/t/r/b in 1000ths of a percent of pic:blipFill (LibreOffice
  fillproperties.cxx:108-117, misccontexts.cxx:445); VML v:imagedata croptop... "Nf" = N / 65536 (vmlshapecontext.cxx:460-464,
  vmlshape.cxx:118-128; a plain fraction is read too); .doc: Word 16 writes the OfficeArt cropFromTop/Bottom/Left/Right (256-259,
  signed 16.16, msdffdef.hxx:131-134) in the inline picture's own SpContainer and leaves the PICF crop fields 0 (the size comes
  from mx / my) - read as LibreOffice reads OfficeArt pictures (ww8graf2.cxx:524-685, ww8graf.cxx:2166-2222, whole parts >= 50
  dropped), else the PICF dxaCrop* over the goal size (ww8graf2.cxx:303-318, 431); floating shapes the same properties.
  RTF \piccropl/t/r/b in twips over \picwgoal, taken off before \picscale (rtfdispatchvalue.cxx:1193-1204,
  rtfdocumentimpl.cxx:1163-1171) - the shown size was the uncropped goal before. Word's RTF rounds \picscale to whole percents
  (99 for 99.94), so its padded picture is 1 % smaller. ODF fo:clip rect(top, right, bottom, left) on the frame's graphic style,
  lengths over the picture's own size from its header (xmloff XMLClipPropertyHandler.cxx:60-107). LibreOffice sizes a PNG
  without pHYs at the screen's dpi, so its fo:clip lengths depend on the machine: the fixture PNG carries 96 dpi.
- Harness: `--picture-crop` (also in `--fidelity`): box, whole width and offset of the three pictures in .docx / .doc / .rtf /
  .odt against Word's PDF, the served bytes uncropped, a VML crop.

## Chart layout: bottom legend room, 3-D value axes, Hebrew trend names (2026-11-12)

- Bottom legends (Word layout): probes made from word-chart-fonts-v1 and odt-charts-v5 (legend filled and bordered or plain, 9 / 10 pt
  legend, chart border on / off; Word only opened them and exported PDFs) moved nothing - no stored field drives it. The rule is
  sizes: the legend baseline sits 10.3 pt + the font's usWinDescent x size above the chart's bottom (relative to the title; Calibri 550,
  Arial 434, Times 443, Cambria 455 / 2048, read from the font files and generated into DocxChartFontWidths), and the bottom text
  row's baseline 19.4 + 0.8 x (legend size - 9) pt above the legend's. Our category labels are drawn a third of their size below the
  room kept for them, so vertical charts reserve that third too; with no category labels the axis keeps 2 pt more. The earlier
  1.8 pt row shift fitted only the Word-made files, which is why the LibreOffice-written chart looked different.
- 3-D value axis (Depth Column Chart): the spread was the scale, not the projection - Word adds no 5 % headroom to 3-D charts (data
  to 5: axis 0..5 by 0.5; a 2-D chart goes to 6). Labels stay on the front-left edge (the back-wall edge measured worse: max 19 pt);
  their gap from the axis follows the 2-D rule (8.2 pt without tick marks, 6.2 with). Max dy 29.9 -> 6.8 pt.
- Trend names: Word's PDF of a chart with all six types (Hebrew Office 16): polynomial and moving average were wrong (now
  U+05E4 05D5 05DC 05D9 05E0 05D5 05DE 05D9 05D0 05DC 05D9, and "2 " + U+05EA 05E7 05D5 05E4 05EA + moving average); the others
  matched. English stays from memory. Word also showed R squared on trend lines with no c:dispRSqr (resolved below, 2026-11-12).
- Harness: --chart-html <file> <out.html> writes a document's blocks for scripts/compare-chart-text-positions.py; Hebrew trend name
  checks run with --charts / --fidelity.
- Medians x / y: v3 .docx 1.21 / 1.58 -> 0.95 / 0.35, .doc 1.40 / 1.31 -> 1.39 / 1.12, RTF 1.42 / 1.36 -> 1.42 / 1.17,
  odt-charts-v5.docx 0.65 / 0.30 -> 0.62 / 0.29, word-chart-fonts-v1 0.68 / 0.16 unchanged; ODT (LibreOffice layout) untouched.

## Chart: trend label defaults, 3-D scale on nine charts (2026-11-12)

- Trend lines: c:dispEq / c:dispRSqr are shown unless val is false. Word 16's PDFs of probes made from word-charts-binary-v3
  (chart1's trend line replaced): neither element -> both lines for linear, exp, log, poly and power; <c:dispRSqr/> without val ->
  shown; val="0" -> hidden; c:trendlineLbl alone changes nothing; moving averages never show either. ECMA-376 Part 1 21.2.2 (dispEq, dispRSqr)
  are CT_Boolean (val defaults true) and give no default for an absent element; Word treats absent as true. LibreOffice the same:
  oox seriesmodel.cxx:90-91 (both default !bMSO2007Doc), seriescontext.cxx:332-335 (getBool(val, !bMSO2007Doc)),
  seriesconverter.cxx:738-745. LibreOffice keeps them off for files Office 2007 wrote (app.xml version 12); not followed (no
  Office 2007 here to check).
- 3-D value scale confirmed on nine probes (3-D columns with negatives / 0.02..0.37 / 1200..48000, horizontal 3-D bars 90..860 and
  with negatives, 3-D lines and areas, with and without rAngAx): every tick set matched Word's (no 5 % headroom, e.g. data 48000 ->
  axis to 50000 where 2-D goes to 55000). LibreOffice adds an interval only with m_bExpandIfValuesCloseToBorder
  (ScaleAutomatism.cxx:929-940), which is a 2-D choice; its 3-D labels are placed from scene points (VCartesianAxis.cxx:1135-1145).
- Fix: 3-D category labels sit where the category axis crosses the value axis (zero, clamped), not under the floor - Word put them
  on the zero plane for columns, bars and areas with negatives (was up to 38.6 pt / 146.5 pt off); oox axisconverter.cxx:99, 492. c:crosses min / max and
  c:crossesAt are not read (zero is assumed), nor maxMin orientation in 3-D.
- Errors vs Word (texts relative to the title): 3-D columns / bars 80 texts median 1.25 x / 1.70 y pt, max 6.2 / 9.7. 3-D lines /
  areas 54 texts median 19.4 / 2.9, max 27.9 / 14.1: Word's line / area scene is about 24 pt wider at the left and its slots 8 pt
  wider - the series-depth / frame fit for lines and areas, not the scale; left open (UNSUPPORTED).

## Chart: Word's 3-D line / area scene, axis crossings (2026-11-13)

- Fixtures: test-data/word-charts-binary/word-charts-3d-rows-v1 and word-charts-crosses-v1 (.docx written from word-charts-binary-v1
  by scripts/make-word-charts-3d-crosses-v1.py, Word 16 saved PDF / .doc by scripts/save-word-charts-3d-crosses.ps1); about 40 more
  probes (1-6 series, 2-8 categories, depth, gap depth, hPercent, rotX / rotY, perspective 0-200, chart heights) measured from the
  PDFs' text and the scene picture's alpha bounds. LibreOffice reads no hPercent / depthPercent (oox plotareaconverter.cxx:262-323),
  so Word is the reference.
- Word's 3-D line / area scene, width 1: depth = series x depthPercent / categories (gapDepth only thins the rows); height = base x
  hPercent, base = floor((categories + series) / 2) / categories, and with no c:hPercent (automatic) the plot's height / width in
  its place. Right-angled axes draw the depth sin(rotY) across and sin(rotX) up (3-D columns keep |cos rotX|). The plot is 2.8 pt
  further in at the left and 7.15 pt at the right than the 2-D plot; the value axis ticks over the front height, one per 1.55 label
  sizes; category labels a third of their size lower. Perspective: field of view = c:perspective degrees over the scene width, eye
  aimed a quarter of the depth in (fitted; good to about 3 pt at perspective 10-30, poor at 60+).
- Before / after vs Word (labels): right-angled 30.5 / 0.2 pt x, perspective 24 / 3 pt; all seven fixture charts median 0.30 x /
  0.57 y (was 19.4 / 2.9).
- Axis crossings: c:crosses / c:crossesAt (oox axisconverter.cxx:484-500; xichart.cxx:3058-3083, 3150-3161 for BIFF8; xmloff
  XMLAxisPositionPropertyHdl.cxx for ODF chart:axis-position). The category axis's crossing is a value: its line and labels sit
  there (Word: labels above an axis at the maximum, 12.5 pt room at the top; none kept below when it is not at the bottom), bars and
  areas grow from it. The value axis's crossing is a category (1-based; a slot's left edge, midCat its tick): its labels sit left
  of it, right of it at the last category; no room kept on the left (11 pt from the chart edge). Word's PDF of the crosses fixture:
  median 1.16 x / 0.24 y, max 5.4 / 4.4. Excel ignores the value axis crossing in 3-D (xichart.cxx:3058-3062), so .doc does too.
  Scatter / bubble axes still stay at the edges.

## Chart: scatter / bubble crossings, bubble axis room; perspective camera search (2026-11-13)

- Scatter / bubble: the x axis (axPos b / t) crosses at a y value, the y axis (l / r) at an x value (autoZero = 0, min / max = the
  scale's ends, crossesAt). Word scales numeric x values like text ones (5 % headroom: x -2..5 -> -3..6 by 1), keeps the first and
  last x labels 10.8 pt + half their width inside the chart, and puts the x labels a third of their size lower; bubble charts
  widen both axes by each bubble's radius at an eighth of the span (x -2..5, y -5..4.5, sizes 1..4 -> -4..7, -8..8). Fixture
  word-charts-scatter-crosses-v1 vs Word's PDF: median 0.13 / 0.30 pt, max 1.4; v3's scatter chart 0.95 / 0.41 (was up to 7.2 / 3.7).
- Perspective 3-D lines / areas (not solved): Word's scene picture covers only the drawn faces (walls, floor, data - not the box's
  near top corner), which the fits now respect. A pinhole camera after the rotation fits each probe to 0.6-1.6 pt rms with its own
  distance and aim point, but no shared rule was found: the aim moves from the front, 60-80 % up (perspective 10-30) to the back,
  near the floor (100-200), and with the scene depth at perspective 30; fixed aim points, absolute aims, eye-on-the-bounding-box
  axis, perspective before / after the elevation, and free height / depth all left 2-6 pt. The fitted distance at perspective 30 is
  about 0.5 / tan(15 deg) of the width. Left at the 2026-11-13 camera (median about 3.5 / 2 pt).

## Chart trend line names in an English interface (2026-11-16)

- Word 16 with Office's interface language switched to English (HKCU LanguageResources UILanguageTag en-us, restored after)
  printed a chart with all six trend types and no c:name as: Linear, Expon., Log., Poly., Power, "3 per. Mov. Avg." - each
  followed by " (series)". Identical to the English set DocxChart.TrendLineName already used (it was from memory). Harness:
  RunTrendNamesEnglish (--charts / --fidelity).

## Chart: Word's 3-D perspective camera, measured from wall corners (2026-11-16)

- Fixtures: test-data/word-charts-binary/word-charts-perspective-v1-1..5 (.docx from scripts/make-word-charts-perspective-v1.py,
  PDFs by scripts/save-word-charts-perspective.ps1): 29 minimal 3-D line charts, one parameter varied at a time (perspective
  0/15/30/60/90/120/240, rotX 0/30/60/-20, rotY 0/45/80/160, depthPercent 50/200/500, hPercent 50/100/200, two chart sizes, some
  combinations), no axes / title / legend, walls filled red / green / blue. Word draws the scene as one picture covering the plot
  area (chart inset about 11 pt); scripts/measure-word-chart-perspective-walls.py takes each face's corners (largest-area
  quadrilateral on the coloured region, about 0.2 pt) and scripts/word_chart_camera_fit.py holds the fitting helpers.
- Scene confirmed: width 1, depth = series x depthPercent / 100 / categories, height = floor((categories + series) / 2) /
  categories x hPercent / 100, or x plot height / plot width with no hPercent (all 29 probes within 1 %).
- Camera (solved, 0.1-0.8 pt rms per probe with 4 free numbers): a pinhole whose axis goes through the plot area's centre, vertical
  field of view = c:perspective / 2 degrees over the plot area's height, i.e. eye distance = plot height / 2 / tan(perspective / 4
  deg) in POINTS, independent of the scene's size (Epage x tan(p/4) = 109-111 pt for a 220 pt plot, 64 for 128, 138 for 278).
  [MS-OI29500] 2.1.1516: Office writes twice the angle. Perspective 0 = parallel, box centred, 5.5 pt / 3.3 pt inside the plot.
- Not solved: where the scene sits. With the screen plane through the box centre the scale equals the parallel fit's when height
  limits it, a bit less (0.99 .. 0.82 at perspective 15 .. 120) when width limits it, and the scene is shifted across the view by
  tens of points; the limiting side touches (left 5.5 pt), but the free direction is NOT centred (bbox off-centre by up to 8 pt
  vertically, 15-23 pt horizontally at rotY 50-80). Rules tried: centred projected box (median 2.1 pt rms, max 5-40 pt at rotY 50+ /
  strong perspective), drawn-faces-only box (2.9), fixed scene aim point with touch fit (10.5), one / two / three pass fits (2.4-2.7).
- A renderer trial of the camera + centred fit (kept out): wall corners 7.0 / 10.3 pt (median / median max) vs 9.1 / 17.4 before on
  the probes, but most of it is our plot rectangle with deleted axes (8.8 pt chart inset vs Word's 16.4); on word-charts-3d-rows-v1's
  labels it moved Line3D Persp from 3.5 to 6.5 pt (uniform x shift: the label rectangle was tuned with the old camera). Next: calibrate
  the 3-D plot rectangle against Word's scene picture bounds, then switch the camera.
- Follow-up (same day): our 3-D rectangle (the right-angled fill rectangle) vs Word's scene picture: Word's perspective box fits
  about 3.5 pt further in on every side (word-charts-3d-rows-v1: plot area 19.6..404.2 x 37..196.9 pt from the chart corner; ours
  21.6..402.2 x 35.7..196.1). With that and the camera + centred fit, labels vs Word: Line3D Persp 3.5 / 1.5 -> 0.75 / 0.6 pt,
  Area3D Persp 3.2 / 0.8 -> 0.6 / 0.8, but Line3D Deep (rotX 30, rotY 40, perspective 60, depth 200) 8.6 / 19.8 -> 20.9 / 11.4
  (max dx 12 -> 22), so the camera is NOT switched (rule: every chart improves or holds). Placement residual pattern (fitted vs
  centred projected box, bbox centre - plot centre): in the non-limiting direction only; vertical (width-limited) -1.5 / -3.6 /
  -7.9 / +1.2 / +3.6 pt at perspective 15 / 30 / 60 / 90 / 120 (rotX 15, rotY 20), -3..-4.5 for depth 50..500; horizontal
  (height-limited) -15 pt at rotY 80, -13 / -30 at rotX 40 rotY 50 perspective 60 / 120, -11 at perspective 90 with hPercent 200.
  Not explained by a fixed anchor point (best corner: 10.8 pt median), the drawn faces' box, or one- to three-pass fits.
- Shown series axis (c:serAx): Word keeps the series names' room right of a 3-D line / area plot (Line3D SerAx: plot 34.3 pt
  narrower = widest name + 5.75 pt); the labels themselves are not drawn yet. Labels 6.7 / 1.8 -> 2.1 / 2.3 pt.

## Charts: series axis labels, .doc / RTF exact colours and deep 3-D columns (2026-11-17)

- Fixture word-charts-seraxis-v1 (scripts/make-word-charts-seraxis-v1.py rewrites chart XML; save-word-charts-seraxis.ps1 lets
  Word save PDF, .doc, .rtf): 3-D standard columns, lines, areas with a shown c:serAx, right-angled and perspective; two charts
  in non-palette colours. Word's .doc drops the 3-D line chart's object (6 of 7 charts are BIFF8 objects).
- Series axis labels: left-aligned (anchor start: their left edges step evenly along the depth, their centres do not), 10 pt right
  of the floor's right edge at each row's centre depth, the axis's own size and colour. Word lays 3-D standard columns out
  exactly like its 3-D lines (same value / category label places in the PDF), so they now share that path. Medians vs Word's
  PDF: .docx 1.1 / 0.5 pt, .doc and .rtf 1.6 / 1.1 pt (were 2.5 / 1.0 and 8.0 / 2.8). Tried and rejected: narrowing the scene until
  the farthest name ends at the plot edge (perspective scenes 20 pt too wide); the fixed room (widest name + 5.75 pt) stays.
- BIFF8: CHCHART3D flag 0x0002 (EXC_CHCHART3D_CLUSTER) clear = one depth row per series (LibreOffice Is3dDeepChart,
  xichart.hxx:1013; Z axis xichart.cxx:3596) -> c:grouping standard for bars, and the AXIS type 2 block -> c:serAx.
  CHCHART3D eye distance is c:perspective 1:1 (Word saved perspective 30 as 30; it was doubled after LibreOffice's 0..100 scale,
  xichart.cxx:2465, which drew .doc perspective scenes 20-50 pt off).
- Exact text colours: Office 2007+ keeps DrawingML beside the BIFF8 records - TextPropsStream 0x08A5 (FrtHeader 12, dwChecksum 4,
  cb 4, a:txPr; [MS-XLS] 2.4.325) in an axis / legend / default-text block, RichTextStream 0x08A6 (same layout, a:richFrt) in a
  title's TEXT block, ShapePropsStream 0x08A4 (with wObjContext, so the XML at 24), continued in ContinueFrt12 0x087F (12-byte
  header; 2.4.62). Measured: axis 8A4F1C saved as TICK 993300, legend 2F6EA8 as 666699, title 7A2E9B as 333399; the XML has the
  exact ones. Read: the first a:defRPr / a:rPr solidFill; schemeClr tx1 / bg1 resolve to black / white with their modifiers (the
  default 595959 grey, saved as 333333), other scheme colours need the zipped theme (CrtMlFrt) and keep the record colour.
  Word writes no TextPropsStream for the series axis: it takes the exact colour of an axis with the same TICK colour.
  LibreOffice reads none of these records. Series fills were already exact (CHESCHERFORMAT).

## Charts: theme colours in .doc / RTF, series names fitted in right-angled scenes (2026-11-17)

- Theme: Word draws a chart's scheme colours from the document theme. Its .doc / .rtf keep that theme twice: the workbook's
  Theme record (0x0896: FrtHeader 12, dwThemeVersion 4, a zipped theme package, continued in ContinueFrt12; [MS-XLS] 2.4.326)
  holds Office's DEFAULT theme, while a CrtMlFrt record (0x089E, continued in CrtMlFrtContinue 0x089F, 2.4.70 / 2.4.71) in the
  chart substream holds a zipped package with theme/theme/themeOverride1.xml - the document's colours (word-charts-theme-text-v1:
  accents 1F8A70 / 9C27B0 / C2185B / 3949AB / E65100, dk2 5D4037). The same CrtMlFrt holds a second package (chartLegacyPb.xml), so
  the entries are found by their local file headers, not the central directory. Text streams are coloured after the record pass
  against override, else workbook theme: all six texts match Word's PDF in .doc and .rtf (accent2 lumMod 75 % = 751D84 etc.).
- Right-angled scenes with a shown series axis: Word fits the scene with its names. Width-limited: the scene narrows until the
  farthest-reaching name ends 7.2 pt inside the plot edge; height-limited: scene and names are centred together. The fixed room
  (widest name + 5.75 pt) stays for perspective scenes. word-charts-right-angled-v1 R 20 30 S names 8-10 -> 3 pt; seraxis medians
  .docx 1.09 -> 0.53, .doc/.rtf 1.6 -> 0.7 pt. Probes at rotX 25-30 / rotY 45: both rules within 1 pt of each other in total
  error, because the base scene there is already 3-5 pt narrower in Word with no series axis (R 30 20) - that model gap is
  deferred (UNSUPPORTED).
- net48: the library builds on origin master (529873b's NetFrameworkCompilerShims covers Queue.TryDequeue; DocxRubyText no longer
  uses Math.Clamp).

## Vertical cell text, RTF border details and groups, ODT drop caps over spans (2026-11-16; index formats RTF 22, ODT 18)

- Cell text direction in every format goes through the .docx mapping (`DocxTableFormatting.TextDirectionCss`): .doc reads
  sprmTTextFlow (0x7629: itcFirst, itcLim, grpfTextFlow) and otherwise the TC's tcgrf bits 2-4 (fVertical 0x4, fBackward 0x8,
  fRotateFont 0x10 = [MS-DOC] TextFlow 1 tbrl / 3 btlr / 5 tbrlv), as LibreOffice ww8par2.cxx ReadDef :1190-1205 and
  ProcessDirection :1408-1423; RTF \cltxlrtb / \cltxtbrl / \cltxbtlr / \cltxlrtbv / \cltxtbrlv as rtfdispatchflag.cxx :486-500
  (ST_TextDirection names); ODT style:writing-mode / loext:writing-mode on the cell (xmlitemm.cxx :280-282, xmlimpit.cxx
  :1008-1032: bt-lr, tb-rl90 from loext). Word's PDF of borders-cell-direction-v1: Down / Asian text runs (0,1), Up (0,-1).
- RTF \brspN (twips, rtfdispatchvalue.cxx :1049-1055 -> w:space) is the padding between the text and that border, \brdrsh
  (rtfdispatchflag.cxx :1288-1290) a box-shadow as wide as the line (Word's PDF: a 0.5 pt band right and below the box), \brdrbtw
  the between line (:766-787). The shared `WordParagraphFormatting` carries the spacing (null = the old 1 pt / 4 pt padding) and
  the shadow; the .docx path does not fill them yet.
- RTF border groups: a paragraph is one block, so the index pass compares each body paragraph's borders (lines, spacing,
  shadow, between) and indents with the paragraph block right before it and stores the blocks joined to the next one
  (`RtfRandomAccessIndex.BorderJoinedBlocks`, delta varints); the renderer sets IsBorderJoinedAbove / Below as the .docx path
  does (LibreOffice frmtool.cxx SwBorderAttrs::JoinWithCmp :2566-2582). A partial index lists a join once the next block is
  known. Inside a cell, a text box or a note the row / shape is one block, so the renderer joins them itself: the last
  bordered paragraph written to the same place has its open tag re-drawn (RtfBlockHtmlRenderer.JoinBorderGroup). Word's PDF of
  borders-cell-groups-v1: one box around both cell paragraphs and both text-box paragraphs.
- ODT drop caps take the paragraph's first style:length characters (or its first word) across text nodes, spans and text:s
  spaces; each piece keeps its span's look but the paragraph's size, and the initial is inserted at the paragraph's start.
  A tab, line break or note ends it (txtdrop.cxx SwTextNode::GetDropLen :157-165). LibreOffice's PDF of drop-cap-spans-v1:
  "Abc" over a red and a bold span, "Word" split by a span, "X" before a tab.

## Web archive sheets resolved inline; ODT script split per paragraph (2026-11-16)

MHTML: the head `<style>` sheet is never sent to the page. `WebArchiveStylesheet.Parse` checks it at index time (the
index stores the checked text, format 16): selectors must fit a small grammar (type, .class, #id, descendant, `>`,
:link / :any-link, :first-child; :visited is dropped because a printed link is unvisited; :hover, attribute / sibling
selectors and pseudo-elements drop the selector), declarations must be whitelisted print properties with safe values
(no url(), image(), expression, behavior, binding, var(), escapes, '@', "fixed"; no position / top / left / z-index /
content / table-layout). `MarkupBlockRenderer.Render` keeps the open elements (html / body implicit under them) and
writes each element's matched declarations, by specificity then order, before its own style="" - which passes the same
check. Class and id match case-insensitively (Word's HTML has no doctype: quirks mode). body / html rules give only their
inherited declarations to `.word-document`. Verified against Word 16: a .docx with a custom paragraph style (Courier New
20 pt bold red centred), Heading 1 and a character style (green italic 16 pt) saved as .mht (SaveAs2 9) and as PDF
(SaveAs2 17): PyMuPDF reads the same fonts, sizes, colours and centring as the inline styles we write. Test:
`WebArchiveSheetAndOdtScriptTest` (in `--fidelity` and `--mhtml`).

ODT: the Latin / complex-script split (WordTextScript) now runs once over the paragraph's whole text, as LibreOffice's
SwScriptInfo::InitScriptInfo does over the text node (sw/source/core/text/porlay.cxx:1368, 1467-1469), not per text node;
notes, frames and shapes stand as one neutral anchor character. LibreOffice 25 PDF of the test's .fodt: " 2024" after
"English" (italic span) is LiberationSerif 11 pt (Latin), "Eng" + span "lish" both 11 pt, ", " after them David 16 pt -
the same split we draw.

Update (2026-11-16, same day): every CSS length from a web archive (sheet rules and the element's own style="", one
shared check: WebArchiveStylesheet.ParseDeclarations -> WebArchiveCssLength.Clamp) is kept in bounds so nothing moves
text out of the document area: margins / padding 0..10 in (0..50 %), text-indent -1.5..10 in, width / height 0..20 in
(0..100 %), font size 1..400 pt, line height up to 400 pt or 10x, letter / word spacing -20..100 pt, borders / rules /
gaps 0..72 pt, offsets (vertical-align, shadows) +-200 pt; em / ex / ch measured at a 12 pt font. A token in range is
kept as written; calc() and other functions in a length drop the declaration. Word's own fixture
test-data/word-mhtml/class-styles-v1.mht + .pdf (make-class-styles-fixture.ps1) is checked in WebArchiveSheetAndOdtScriptTest.
Update 2 (same day): margins may be negative down to -1 in (-15 %): Word writes a table's margin-left:-5.4pt so its cell
text lines up with the body text (and its table-indent field goes to about -1 in). test-data/word-mhtml/table-margin-v1.mht
+ .pdf (make-table-margin-fixture.ps1, Rows.LeftIndent -5.4): Word's PDF has the body text at 90.05 pt, the cell text at
90.29 pt and the table border at 84.7 pt; the live rig draws the cell text 1 px from the body text, the border 8 px left.
Padding stays >= 0.

## OpenDocument fields (2026-11-17)

What LibreOffice recomputes when it prints, measured: a .fodt with a wrong saved text ("XX") in every field exported to PDF by
soffice 25.8 (TestOutput/fidelity-v1-odt-fields.fodt, OdtFieldsFidelityTest holds the printed values). Recomputed: text:sequence,
variable-set / -get, user-field-get, expression, conditional-text, hidden-text, sequence-ref / bookmark-ref / reference-ref /
note-ref, chapter, date / time (not fixed: now; fixed: date-value in its data style), title / subject / description / keywords /
initial-creator / creation-date / modification-date / user-defined / file-name. Kept: author-name (with or without fixed),
sender-*, text-input; page-number / page-count / references by page need pages (paged view): since 2026-11-30 they are
page placeholders that show the saved text in the flow view ("Headers, footers and page fields: .odt / .fodt").

- Sources: sw/source/core/fields/reffld.cxx SwGetRefField::UpdateField :512-760 (formats: Content = the paragraph,
  CategoryAndNumber = min / max of the number and the first occurrence of the sequence name, CaptionText from
  GetReferenceTextPos (expfld.cxx:1013-1062: one non-alphanumeric character and the blanks after it skipped), Numbering =
  the number, Bookmark = start to end or to the paragraph end, footnotes = GetViewNumStr, UpDown = "above" / "below",
  not found = "Error: Reference source not found"); DocumentFieldsManager.cxx UpdateExpFieldsImpl :1060-1110 (a sequence's
  counter is set to 0 when the outline node of its level changes, then name=formula is calculated); expfld.cxx SetChapter
  :644-668; chpfld.cxx ExpandImpl :104-121 and ChangeExpansion (FindOutlineNodeOfLevel); calc.cxx (the formula language).
- Windowed: the values of sequences / variables / user fields (OdtFieldState) are part of the scanner's scan state, so the
  index's span anchors carry them and a span rescan gives every block's start values; the renderer replays the block's own
  sequence / variable-set steps in document order (OdtFieldComputer.BeginBlock), the same steps the index pass took. Sequence
  ref-names and note ids are kept in the bookmark table under U+0001 prefixes (no XML name holds U+0001). A reference reads
  its target block (one block, windowed); a chapter field reads its heading block. Index format 21.
- Data styles: number:date-style / number:time-style are kept in the style sections (whole, whitespace kept: a number:text
  of blanks); without one, LibreOffice's defaults as printed: date M/D/YY, time HH:MM:SS, creation / modification date
  MM/DD/YYYY. Document information is read from meta.xml / office:meta at open (small, not the body).
- Follow-up (2026-11-17, probe fidelity-v1-odt-outline.fodt printed by soffice): text:outline-style numbers every text:h outside a
  list that is not a list header (1. / (1.a) / (1.b) / 2. / 3.; start-value and restart-numbering followed); the counters
  ride in OdtFieldState (scan state), the label is the heading block's list label (OdtListStyle.OutlineStyleName in the
  used list styles). Chapter fields: number = prefix + number + suffix, plain = without (chpfld.cxx ExpandImpl), name after
  a space; a sequence with display-outline-level prints chapter + "." + number (expfld.cxx SetChapter); a reference's
  "chapter" = the plain number ("1.a"). A true text:hidden-paragraph drops its paragraph. Statistics fields print
  meta:document-statistic (999 printed for a short text), so they come from meta.xml, not from a count.
- Search reads what is shown: OdtSearchTextScanner (and the reference reader) number the computed-field elements of a block
  in document order (skipped regions included) and ask the document for each one's shown text (OdtFieldComputer over the
  block, read only when it holds such a field). Hidden paragraphs (2026-11-17): both readers number every text:p / text:h
  of the block in document order (the block itself 0, skipped regions included), mark the matcher where each starts, and
  when a paragraph holding its own text:hidden-paragraph closes, ask the document whether it is hidden (the renderer's
  OdtFieldComputer.IsParagraphHidden per paragraph) and roll the matcher back - hits and captured text - so a hidden
  paragraph inside a table cell is neither found nor in WordDocumentText, while its cell's other paragraphs are.

## Picture effects (.docx) and shapes in web archives (2026-11-17)

- `DocxDrawingStripper.PictureEffects` copies a plain picture's a:blip effect children (grayscl, biLevel, lum, duotone,
  clrChange, alphaModFix with their colours), pic:spPr a:effectLst a:softEdge and a:scene3d a:camera a:rot into the layout as
  `<effects>`; a picture without effects keeps its one-element layout. `DocxPictureEffects` reads them into the format-neutral
  `WordPictureEffects`, which `WordPictureHtml` draws as one SVG filter (sRGB, named by a hash of its primitives, written just
  before the picture so every rendered block carries its own), opacity, a soft-edge mask and a CSS rotation. Per block, at
  render time: nothing at index time.
- Measured on Word 16's PDF of test-data/word-picture-effects/effects-xml-v1.docx (Word draws every effect into the PDF
  image): grey = Rec. 709 luminance of the sRGB values; biLevel = that luminance against thresh; lum = half the brightness
  before the contrast and half after (LibreOffice fillproperties.cxx:834-836 says the same), slope 1 + c below 0, 1 / (1 - c)
  from 0 up; duotone = linear sRGB mix by the luminance; clrChange = the exact colour only (a PNG; 252,0,0 is not 255,0,0).
  Browser vs Word on the swatch: 0-2 levels for all of these; soft edge within ~30 (Word's fall-off: half at ~0.9 rad,
  gone at 1.73 rad); duotone with satMod 400 % ~15 (Word does not clip the colour before mixing).
- Artistic effects (a14:imgProps) need nothing: the a:blip r:embed is Word's drawing of the effect; the a14:imgLayer r:embed
  (an hdphoto .wdp) is the original for editing. LibreOffice does the same (misccontexts.cxx ArtisticEffectContext keeps the
  layer only for round trips).
- 3-D rotation: orthographic, as CSS rotateX / rotateY / rotateZ without perspective (rot lon 40: 138 pt shown vs Word's 139 pt).
  Perspective cameras (perspectiveRelaxed lat 30: Word 191 x 111 pt, we 180 x 104) and lighting are not drawn.
- Web archives: Word writes every VML shape twice: the VML in `<!--[if gte vml 1]>` and a browser fallback in
  `<![if !vml]>` (a positioned table: filled / bordered cells holding the shape's text, `<img>` pictures of ovals, lines and
  pictures with their effects drawn in). The scanner already drops the VML comment and keeps the fallback, which is what a
  browser prints; `PictureEffectsFidelityTest` pins it (vml-shapes-v1.mht).

## Tab layout (2026-11-17)

Tabs are laid out in the page, per paragraph, after its block renders (`paged-view/src/tabs.ts` `placeTabs`, for the Read view too; the app runs it:
`features/fast-doc-view/fastDocViewTabs.ts`, the `v-fast-doc-view-tabs` directive on the block and note bodies). The library only writes data, so the windowed model
holds: no whole-document layout, the HTML of a block is the same as before plus one attribute.

- `WordParagraphFormatting.TabStopsAttribute`: `data-tabs="D S F R;pos a l;..."` (pt) - default interval (.docx
  w:defaultTabStop, .doc Dop dxaTab, RTF `\deftab`, ODT style:tab-stop-distance), start indent, first-line indent,
  R = 1 when default stops count from the indent (ODT unless settings.xml TabsRelativeToIndent=false), then the stops from
  the text area's edge (ODT stops are shifted by the indent on the server) with alignment l/c/r/d/b and leader d/h/u/H/m.
  Left out when the browser's tab-size 36pt already lands where Word does (no stops, no indent, 720-twip interval).
- RTF: `	x` / `	b` with the pending `	q*` / `	l*` words (LibreOffice rtfdispatchflag.cxx:214-260,
  rtfdispatchvalue.cxx:1056-1068) are kept by the parser, cleared by `\pard`, and stored in each block's snapshot - Word writes
  them only when they change, so a block starting after a plain `\par` inherits them (index format 24).
- .doc: TBD leader 4 = heavy, 5 = middle dot (LibreOffice ww8par.cxx Read_Tab draws 3 and 4 as "_" and drops 5).
- Client pass: wraps each tab character in an inline `.tab-space` span (the text keeps its tab; an inline span keeps the
  tab's bidi class, a segment separator - an inline-block is a neutral and put "44" of a right-to-left TOC line on the wrong
  side), zeroes them, measures every tab and (only for right / centre / decimal stops) the text after it in one layout, then
  sets each width as end padding. Stop choice and widths follow txttab.cxx NewTabPortion / PreFormat / PostFormat (see
  SUPPORTED-FEATURES note 6). Widths are pt in the paragraph's own coordinates: a zoom needs no new pass; a width change
  re-runs it in the next frame (ResizeObserver; inside the callback a row height change would be an observer loop).
- Turned text (2026-12-28; a cell, frame or text box with a turned writing-mode): the same rules along the line, as txttab.cxx NewTabPortion does after `SwitchHorizontalToVertical`; boxes are read
  along and across the line (`flowOf`, `boxOf`). Before, they were read as level ones: a right stop's tab was nearly as wide as nothing. Leaders, underlines and bar stops use the line's sides too.
  Not covered: text turned by a CSS transform (a rotated box), and a paragraph's left and right borders in turned text, written as the page's left and right (`WordParagraphFormatting`).
- Two faults in level text found by the same check: a bar stop's line was taken for text, so a right, centre or decimal stop in its paragraph missed its place; under a zoom a paragraph's
  border and its space were not scaled (at 150 % the text after a tab was up to 5 pt off).
- Check: `paged-view/playwright/tabsCheck.mjs` (page-checks.yml): 15 paragraphs, both directions, two zooms: each stop holds its text, and the three turned modes give what level text gives.
- Verified: test-data/tab-stops/tab-stops-v2 (.docx generated, .doc / .rtf by Word, .odt by LibreOffice), the text after
  every tab within 2 pt of Word's PDF (.docx / .doc / .rtf) and LibreOffice's (.odt): `vue-demo/playwright/tabStopsCheck.mjs`.
- Cost (87 MB .docx sample, 81 of 99 rendered paragraphs carry tabs): about 0.2 ms per tabbed paragraph (one extra layout
  of those paragraphs), measured over all rendered blocks at once 2-18 ms; .doc sample 1 ms.
- Speed (2026-12-28, Linux, Chromium). Rounds = about half the lines that a tab moved text on, each a layout of the paragraph. For every right, centre or decimal tab the
  whole paragraph was walked for the decimal point; now only for a decimal stop, from its tab to the next (`decimalRange`). One paragraph of n tabs, right stops: 400 tabs 351 -> 100 ms, 1,600 tabs
  26.4 -> 1.5 s; left stops as before (1.5 s for 1,600). Real documents (the corpus, 2,923 of them with tabs, 4,782 paragraphs): 4,216 take one round, 490 two, 47 three, 29 four to
  fourteen; the slowest paragraph 3.6 -> 3.2 ms. Above 16 ms only three big tables (45 KB to 2.5 MB of HTML, 17-37 ms, 1-3 rounds): not the rounds, their size. The same place for every tab
  and line, before and after: the corpus at three widths (22,362 tabs) and 6,000 random blocks (77,101 tabs; rtl, all alignments, w:ptab, text boxes, notes, fields).
- Not built, since no real document needs it: lines placed once, as LibreOffice does (txttab.cxx `SwTabPortion::PreFormat` / `PostFormat`, as the line is formed). The browser breaks our lines, so it would be
  today's rounds on a hidden copy of about eight lines at a time, their widths kept, the next piece from the first line that is not final, all widths written at once; a paragraph of up to eight lines
  its own piece; beside a float, whose line widths a copy does not see, the whole paragraph as today.
### Picture effects follow-up: soft edges, duotone clipping, perspective cameras (2026-11-17)

- Fixture effects-3d-v1.docx (make_3d.py; Word's PDF effects-3d-v1.pdf): soft edges 5 / 10 / 20 pt and 10 pt on a half-size
  picture, duotone with satMod, perspective cameras at several sizes, aspects and fields of view.
- Soft edge: Word's mask is a Gaussian edge, sigma 0.33 rad on every picture size; its half-alpha line sits 0.865 / 0.845 /
  0.927 rad in for rad 5 / 10 / 20 pt (mean of four edges; the edges of one picture differ by up to 0.3 pt - Word's pixel grid).
  The CSS gradient samples the CDF every 0.1 rad.
- Duotone: Word resolves satMod without clipping the saturation, clips the colour to RGB, then mixes (C0504D satMod 300 %
  -> 255, 0, 0; clipped saturation would give 255, 15, 15). DocxDrawingColor.Resolve(unclampedSaturation) does that for
  duotone colours only; shapes keep LibreOffice's clipping until a Word sample says otherwise.
- Perspective: fitting a pinhole camera to Word's outlines gives a distance that does not scale with the picture (90 x 60 to
  180 x 120, square, tall): about 1555 pt for lon and 1095 pt for lat at fov 45, 655 pt for lon at fov 90 - i.e. 645 / tan(fov/2)
  and 452 / tan(fov/2). CSS: scaleY(1/r) perspective(645/tan) rotateX rotateY scaleY(r), r = 645 / 452, so rotateX sees the
  vertical distance. Word's lat / lon turn the near edge the other way round from CSS rotateX / rotateY.
- Lighting: a turned flat picture comes out 0-10 levels brighter (threePt rig from the top: lat 30 +8, lat -30 0, lon 30 +9,
  orthographic lon 40 +6); not drawn.


### Tab layout follow-ups (2026-11-17)

- RTF: a group scopes its tab stops like the rest of the paragraph state - the list each group started with is put back
  at its '}' (shared arrays, no copy for a group that changes nothing).
- Lines: after the widths are set, a tab (or the text after it) that landed on another line is laid out again from there
  on its new line; a left stop at or past the line's end sends the tab to the next line (a `span.tab-break` before it;
  txttab.cxx PreFormat bFull: Width() <= X + PrtWidth()). Each round fixes one more tab, so it ends; no timers.
- Bars: measured from the same origin as the tabs; inside a bordered paragraph the box's start padding moves the line in
  with the text (Word draws the border in the indent; here it sits inside the box).
- Decimal stops take the point only from the run text after the tab: note marks, field placeholders, shapes, text boxes,
  list labels, cells, equations and super / subscripts are skipped.
- The width watch records the width the pass used, so a resize right after a block mounts is not missed.
- Verified: test-data/tab-stops/tab-stops-v2 (adds a bordered paragraph with a bar and a tab on a wrapped line) within 2 pt
  of Word's and LibreOffice's PDFs, bar lines included.
- The wrap break is not text: `span.tab-break` is empty and its break is CSS generated content (`::before { content: "\A";
  white-space: pre }`), so copying a paragraph with a wrapped tab gives exactly its text (one tab, no line break) - a `<br>`
  copied as a newline. Checked live with the clipboard (tabStopsCheck.mjs).
- RTF windows: a block that starts inside a group carries, in its parser snapshot, the tab stops each open group started with
  (index format 25), so that group's '}' puts back the stops from before it, not the window's own. Harness: a window that
  starts past a span anchor inside the group (tab-stops-group-v2.rtf).


### Tab layout: decimal symbol, underlined tabs (2026-11-25)

- Decimal symbol (Word 16 probe, hidden Word, test-data/tab-stops/tab-stops-decimal-v1 from scripts/make-tab-stops-decimal-docx.py,
  PDF by scripts/save-tab-stops-decimal.ps1): "12.34", "12,34" and "1.234,5" in en-US, de-DE and default-language runs, in
  documents with en-US / de-DE defaults, with and without settings w:decimalSymbol "," / "." - every one aligned on '.' (the
  system symbol here), "12,34" as on a right stop. Word reads the system's decimal symbol (Region settings), nothing in the file.
  LibreOffice the same for a stop without its own character (editeng/source/items/paraitem.cxx:1008-1011 SvxTabStop::fillDecimal:
  SvtSysLocale's separator; .docx import sets none, sw/source/writerfilter/dmapper/DomainMapper.cxx:5280-5297), and uses
  w:decimalSymbol only for formula fields (DomainMapper_Impl.cxx:7257-7264). OpenDocument names it per stop: style:char,
  ',' when missing (xmloff/source/style/xmltabi.cxx:54, :92-94).
- `WordParagraphFormatting.SystemDecimalSymbol` (the host's current culture: on Windows the user's Region override; WASM '.')
  and `WordTabStop.DecimalCharacter` (ODT style:char); data-tabs adds the character's UTF-16 code to a decimal stop only when it
  is not '.' (`200 d  44`), so '.' systems get the same HTML as before. The page's pass looks for that character.
- Underline (same fixture, Word's PDF rectangles): a tab in an underlined run is underlined across its whole width - a
  trailing tab, a tab after plain text (only the tab), double, under a dot leader, at a default stop; w:u words leaves the tab
  bare. A laid-out tab's width is end padding, which never carries a text decoration, so the pass marks the span
  `data-underline` with the run's computed line style / colour / thickness (CSS variables) and the stylesheet draws them under
  no-break spaces in an absolutely placed `::after` clipped to the span (`TabLeaders.Spaces`) - same font, so the same offset
  and thickness as the run's own underline. A tab at a default stop is the browser's own tab and is underlined as text.
- Verified live: vue-demo/playwright/tabDecimalUnderlineCheck.mjs - separators and text ends within 2 pt of Word's PDF, every
  underline range within 2 pt, and a .fodt (written by the harness) whose ',', '.' and missing style:char stops each put their
  own character on the 144 pt stop. Harness: TabStopsFidelityTest.RunDecimalAndUnderline (data-tabs with '.' and ',' system
  symbols, style:char, tabs inside the underlined run, outside with w:u words).

### Picture effects: light rig and small soft edges (2026-11-17)

- effects-light-{persp,ortho,extra,soft}-v1.docx / .pdf (make_light.py; Word 16 printed them from a hidden instance).
- Light rig (threePt, top): with an orthographic camera every channel is 1.043 x in + lift, uniform over the picture
  (error under 1 level); lift by lat alone: -60 44, -45 64, -30 53, -15 24, -5 10, 0 5, 5 3, 15 2, 30 8, 45 21, 60 29; by lon
  alone: -60 0 .. -30 0, -15 1, -5 4, 0 5, 5 7, 15 9, 30 8, 45 4, 60 1 (negative = 360 - angle). Both axes turned is not the
  sum (lat 30 + lon 30: 1; -30 / -30: 7): drawn as the flat 5. Perspective cameras add up to ~5 levels across the picture.
  Drawn as a linear transfer at the end of the picture's SVG filter.
- Soft edges never shorten the radius: Word's mask is the picture rectangle inset by the half-alpha distance and blurred, so
  on a small picture the two edges overlap (rad 20 on 40 x 40 peaks at 9 / 255, on 60 x 40 at 30; rad 40 on 180 x 120 at 237).
  The gradient is now that two-sided formula, in percent of the side, with stops every 0.1 rad from each edge: never crossing.

## 3-D shapes: scene3d / sp3d, bevels, OfficeArt 3-D (2026-11-17)

- .docx shapes with a:scene3d / a:sp3d become an `OdtExtrusion` scene (Html/WordShape3D.cs): LibreOffice's mapping
  (oox/source/drawingml/scene3dhelper.cxx, master 2026-11-17: camera presets :69-160, angles :175-286, depth :299-327, projection
  :329-376, when a scene is made :378-444, materials :940-960) drawn by the ODT extrusion projection. LibreOffice draws no bevel:
  bevels are our own faces (OdtExtrusion.Bevel: bands inset along the outline by the bevel's width, raised along the preset's
  profile, one flat face per edge and step: angle / slope 1 step, curved profiles 6). A bevel makes a scene even with a front camera.
- The drawing stripper keeps a:scene3d, a:camera, a:rot, a:lightRig, a:sp3d, a:bevelT / B, a:extrusionClr, a:contourClr on shapes
  (render-time only, no index change).
- Lighting is Word's, not LibreOffice's two-light model: the rig table of scene3dhelper.cxx :475-640 ([MS-OI29500]) turned into the
  shape's frame by V = (-Ly, -Lx, Lz); a face = colour x (ambient + sum of level x cos to each light) x the material's diffuse share
  + a lift. threePt on a front face gives 1.043, Word's measured picture gain (3a569fa). Lift by material from Word's PDF: warm matte
  5, legacy matte 0, legacy metal 10 at 0.667 diffuse. The lights stay with the shape (own normal): keeping them with the viewer
  measured much worse on turned shapes (60-110 levels). Flat material is unlit.
- Word 16 measurements (test-data/word-shapes-3d, make-shapes-3d-fixture.ps1, 12 shapes): extents within 0.47-0.6 pt for 10 of 12
  (perspective + bevel triangle 2.3 pt; contour not drawn 2.3 pt); centre colours 1-6 levels except the turned green-sided shape
  (13) and the balanced rig (19). Word prints .docx 3-D shapes as pictures (one image per shape in the PDF).
- .doc / RTF: Word 16 saves a modern 3-D format with f3D off (only the 3-D style's skew / view point / parallel flags) and prints it
  flat; we read f3D like msdffimp.cxx:1675-1960 and draw legacy 3-D when it is on. LibreOffice's RTF import reads no 3-D property
  (rtfsdrimport.cxx), so the RTF names are the [MS-ODRAW] names Word writes (c3D*, f3D, fc3D*; booleans with their use bits).
  shapes-3d-on-v1.rtf (make_rtf_3d.py: f3D on) printed by Word: legacy outlines within 0.5 pt; Word prints legacy 3-D as vectors,
  lit darker than LibreOffice's model (front 93 vs 144 grey) - left as LibreOffice draws it.

## 3-D shapes: contour, bevel plane, Word's highlight, legacy lighting, MS-ODRAW defaults (2026-11-17)

- Contour (a:sp3d contourW / contourClr): the outline grown by half the width, its back pushed back by the width, drawn before
  every other face (OdtExtrusionSource.Colour / Thicken, Face.Behind): only its rim shows. shapes-3d-v1 shape 11: 0.5 pt.
- The front bevel's top is the shape's own plane (the scene is moved back by its height): the turned perspective shape with a
  6 pt bevel went from 2.3 pt to 0.75 pt; sinking the bevel into the extrusion changed nothing.
- Word's highlight: Phong, power 8 (warm matte, LibreOffice's nSpecularPower), strength 75.7 levels times each light's level,
  viewer = (sin lon cos lat, -sin lat, cos lon cos lat) in the shape's frame. Fitted on the 17 picture-light angles of
  effects-light-*-v1 (RMS 0.49 levels; Blinn best 4.5), it predicts the turned front of shape 5 (19 vs 18.5) and its green side
  (124 = Word). Balanced's extra lift is half its ambient as white (0.13: 7.6 + 16.6 = 24.2 vs 24.5). Flat material: unlit + 5.
- Legacy (.doc / RTF f3D) lighting from Word's print of shapes-3d-on-v1.rtf (vector faces, exact colours): front 0.766, top 0.594,
  right 0.880 of the fill = ambient 0.305 + key 0.58 x cos (harsh, at (50000, 0, 10000)) + fill 0.58 x (1 + cos) / 2 (soft, at
  (-50000, 0, 10000)); exact to a level on all three. Lights stay with the viewer. All 12 shapes 1-2 levels.
- Booleans per [MS-ODRAW] 2.3.15.15 / 2.3.16.28 (learn.microsoft.com, read 2026-11-17): a bit counts only with its fUse bit;
  defaults fc3DParallel 1, fc3DKeyHarsh 1, fc3DFillHarsh 0, fc3DRotationCenterAuto 0, f3D 0. LibreOffice reads the bits without
  the use bits (default 0 = perspective): with the spec's parallel default the shapes 5-11 of the RTF fixture went from 8 pt off to
  0.5 pt.

## 3-D shapes: every bevel preset, band shading, shapes with holes or several parts (2026-11-18)

- Profiles: ECMA-376 (20.1.10.9 ST_BevelPresetType) only names the 12 presets; LibreOffice draws no bevel (oox
  shape3dproperties.cxx:287-369 passes bevelT / bevelB / contourW on as grab-bag attributes only). So every preset but angle is
  Word's own, measured from Word 16's print (make-shapes-3d-bevels.ps1, sample_bevels.py): per 1/48 of the width a slope (band
  colours of shapes-3d-bevels-v1 inverted through the threePt rig) and a height (edge-on silhouette of shapes-3d-bevels-edge-v1).
  WordShapeBevel.Measured holds the tables; divot steps 40-41 refitted to 45 degrees against the left / top / right bands.
- Shading: each band is shaded along the profile's own normal (the measured slope scaled by height / width), not the chord between
  its ends. Straight outlines get the profile in full (48 steps, slopes within 3 degrees merged); outlines of many edges get at
  most max(6, 1200 / edges) bands. All 12 presets: median 2-5 levels, 90th percentile 3-12 against Word (single anti-aliased edge
  points up to ~100).
- Holes and parts: every closed ring of a cap is bevelled into the material (an even-odd hole's bands grow outward) and the cap
  keeps its holes; the contour grows every outline and shrinks every hole by half its width. shapes-3d-parts-v1 (donut, frame,
  no-symbol, divide sign; contour and bevels): all 8 extents within 0.6 pt of Word's print.

## Cold first open (2026-11-22)

`--cold-bench [--runs N] <files>` times a cold first paint: a fresh process per run (nothing JIT-warmed), an empty
sidecar cache, open as the dev server / app service does (`WordWindowedDocumentSet`, on demand) + summary + first 40
blocks rendered for display. `FASTDOCVIEW_COLD_WARM=1` with `--cold-open <file> <cache>` repeats the open in the same
process, splitting JIT from the work itself.

What was on the paint path, and the fixes:
- .doc built its whole block index at open (40 MB sample: ~2 s cold). The block scan is now resumable
  (`DocBinaryBlockIndexBuilder` over `DocBinaryPieceTable.CharacterChunks`, the very chunks a one-go pass reads): the open
  returns after 256 blocks, windows read a partial index, `ScanAhead` goes on, the sidecar saved at the end is
  byte-identical to the one-go build (`--streaming-incremental` checks it on the sample).
- RTF and .doc below the sidecar size also open on demand (no sidecar saved): a 7 MB RTF paid a 400 ms whole pass.
- Flat OPC skipped every part's data byte by byte to find its closing tag; now a vectorised search per chunk.
- .fodt: the scanner tokenised every tag of the style sections (a LibreOffice conversion has 15 MB of list styles before
  the body) and parsed them as XML trees. While a section is captured with no child open it now jumps to the section's
  closing tag, and captured sections go through `OdtStylesListStyleFilterStream` like styles.xml. A section whose XML is
  broken marks the scan malformed (its tags are no longer tokenised).
- ODT list styles with equal bytes after the start tag share one parsed object.
Most of what is left in a JIT host is JIT itself (~950 methods compiled at Tier0 on a first open, hot loops at Tier0
speed); ReadyToRun or the AOT service removes it. Measured on a loaded machine (numbers vary ~30%).

### Round 2: the shipped configuration (2026-11-22)

The app hosts FastDocView inside the KitveiHakodesh service, which ships native AOT (`PublishAot` in
KitveiHakodeshService.csproj, published by Build/build.ps1 `PublishKitveiHakodeshService`): no JIT. `FastDocView.ColdBench`
is published the same way (AOT, invariant globalization, workstation GC, GCConserveMemory 9) and times a cold first paint
per file in a fresh process (`dotnet publish -c Release -r win-x64`, then `FastDocView.ColdBench.exe --runs 3 <files>`).
That is the gate now; the JIT numbers of round 1 were mostly JIT.

What was left on the paint path in AOT, and the fixes:
- Zip packages: `ZipEntryLocator.Locate` read every entry's local header (a seek per part; ~40 ms for the 1,040-part
  sample, paid by format detection and every part lookup). The central directory is read in one block; only the match's
  local header is read.
- .docx: styles.xml is cut into its styles (`DocxStylesPartSlices`, the numbering slicer's walk); a style is parsed when
  first looked up. Falls back to the whole parse for a part the walk cannot follow.
- .odt / .fodt: list styles keep their bytes until a list uses them (`OdtListStyle` levels parsed lazily); the list-style
  filter parses an element from the chunk instead of copying the rest of the chunk per element; style:style elements are
  cut from the bytes too and parsed on first lookup (`OdtStyleCascade.AddUnparsedStyle`); the first open's rendering
  cascade is a view over the indexing cascade that filters a style when first used (`OdtStyleCascade.ForRendering`); the
  index's sections carry the cut styles in one extra section, in cut order. .fodt page setup comes from a byte search for
  office:automatic-styles / office:master-styles (`OdtFlatPageSetupReader`) instead of tokenising the 17 MB head.
- Word 2003 XML: no pass over the body at open. Relationship ids of hyperlinks and pictures are made from the target /
  picture name (base64url), resolved when looked up (`IDocxOnDemandRelationships`); a body picture's w:binData is found by
  a forward search from where the last one stopped; the notes parts always exist; the block splitter finds `</w:body>`
  itself. `DerivedPartMethod` 0xF004 invalidates sidecars made over the older translation.
- RTF: object groups are captured and chart objects scanned with vectorised runs (a chart object carries megabytes of
  preview hex): a chart costs ~2 ms instead of 10-25 ms.
Charts are not deferred to a second fetch: with the reads above a chart in the first window costs ~2-5 ms, below the cost
of a second round trip; deferring would need the page to refetch before the index completes (it refetches provisional
blocks only after).
appCheck "same first visible block after reload" on .doc / .odt / .fodt was not a shift: rows are 34.55 px tall,
readFirstVisible compares the rounded offsetTop + offsetHeight with scrollTop, so a row edge within a pixel of the viewport's top
reads as either neighbour (master before the cold-start work, 50f892e, failed the same way on .odt / .fodt). Measured with
getBoundingClientRect, the block's top moves 0.46 px (.odt / .fodt) and 0.79 px (.doc) over a reload. appCheck now compares the
saved block's sub-pixel top in the viewport before and after (1 px).

Review of round 2 (2026-11-22), fixed with checks (`--cold-lazy`, in `--fidelity`; SeekableDeflate.Tests `ZipEntryLocatorTest`):
- styles.xml slicer: a top-level element under another prefix (or the default namespace) of the main namespace, a w:style whose
  styleId has another prefix, and an XML declaration naming an encoding other than UTF-8 were cut wrongly (the style missing, the
  names decoded as UTF-8); the part is now parsed whole for those.
- .odt style:name / list style names cut from bytes were HTML-decoded (literal tabs and line ends kept); now decoded as the XML
  parse does (`WordDocumentXml.DecodeAttributeValue`: each literal tab / line end a space, the five entities and character references).
- Word 2003 XML: the on-demand relationship maps remembered resolved ids in a Dictionary written from several threads (picture ids
  are looked up outside the read lock); they now remember nothing (an id resolves by a base64 decode).
- Zip: a Zip64 extra field shorter than it claims, or a local header offset past the file, threw argument errors; now bad data.
- ColdBench under `dotnet <dll>` put its cache beside dotnet.exe and started the child without the dll.
Checked and not bugs: data descriptors, repeated names (first wins, as before), a short recorded directory size, basedOn loops,
latent styles, repeated style ids, Word 2003 files without notes, an element left open at the body's end.

## Picture light rig with both axes turned; 3-D chart scene findings (2026-11-24)

- Fixture test-data/word-picture-effects/effects-light-two-v1.docx (make_light_two.py from effects-light-ortho-v1.docx, chart-free;
  save-light-two.ps1 lets a hidden Word 16 print the PDF): swatch-v1.png with an orthographic camera at lat x lon = -45 .. 45 by 15
  (no 0) plus 0 / 0. Lifts read by mapping each printed picture back onto the swatch (corner quad, or for lat / lon +-45 the
  rotation itself), out = 1.043 x in + lift on unclipped pixels: gain stays 1.04 everywhere. The lift is not a sum of the axes:
  lat -45 with lon -15 / 0 / 15 lifts 35 / 64 / 82; lat 15 with any lon about 0-3; lat -30 lon -30 6.3, lat 30 lon 30 0.3
  (first read as 7 / 1). A Phong fit of the threePt rig ([MS-OI29500] table, scene3dhelper.cxx:647-652) to the one-axis lifts
  left 8 levels rms, so the grid itself is used: bilinear over the grid with the one-axis tables as its middle row and column,
  clamped past 45 degrees. LibreOffice turns a 3-D picture into an extruded custom shape only when it has an extrusion effect
  (oox shape.cxx:1363-1392, scene3dhelper.cxx:381-444) and lights it with its own model; an orthographic picture stays flat.
- 3-D chart perspective placement (word-charts-perspective-v1 wall corners, scripts/measure-word-chart-perspective-walls.py):
  the automatic height is base x plot height / plot width (base = floor((categories + series) / 2) / categories), not the plain
  ratio. With the camera of 2026-11-16 the box keeps the PARALLEL fit's scale (fit 0.1-0.8 pt rms with only an x / y / z offset):
  height-limited scenes sit with their centre on the screen plane, width-limited ones are pushed back (y0: the front face lies on
  the screen plane and touches both sides). In the limiting direction the projected box touches as in the parallel view; in a
  width-limited scene the left edge stays put and the right edge falls 0.5-5 pt short. The free direction stays unexplained:
  the box bbox is off-centre by 0.3-0.5 of the box centre's own offset (y80 -15 pt, rotX 40 rotY 50 perspective 120 -30 pt).
  Rules tried and rejected (median / max rms): centred 8-corner bbox 2.1 / 16 (same as 2026-11-16), drawn faces 2.9, a one-step
  centring 2.6 / 38, fit on the eye axis then translate 2.7 / 17, camera-aligned 3-D bounding box 16, eye moved instead of the box
  4-90, parallel placement + lateral eye 2-40.
- Right-angled scenes at rotX 25-30 (word-charts-right-angled-v1): Word's front is about 2 % smaller (R 30 20: value labels 3.1 pt
  further in, both ends). Tried depth across sinY cosX, sinY / cosX, sinY / cosY and depth up tan X, sinX cosY, sinX / cosY: each
  helps one chart and costs others (sinY cosX: R 30 20 3.05 -> 0.9 pt, C 25 35 S 4.0 -> 0.8, but R 20 30 max 1.1 -> 5.6), so the
  oblique stays sinY / sinX; more probes are needed.

## 3-D chart scene: dense Word probe grid, placement still open (2026-11-24)

- Fixture test-data/word-charts-scene-grid (scripts/make-word-charts-scene-grid.py writes the .docx directly, no Excel;
  scripts/save-word-charts-scene-grid.ps1 prints each with a hidden Word 16, one Word per file because a second Open in the same
  hidden instance hung): 616 wall-box line3D probes (floor red, back green, side blue), rotX 0-80 by 5 x rotY 0-90 by 10 x
  perspective 30 / 60 / 120 at 415 x 242 pt, perspective 0 on rotX by 10 x rotY 0/30/60/90, plot aspects 300 x 300, 415 x 150,
  250 x 350 (rotX 10/30/50, rotY 20/50/80, perspective 60/120), depth 200 and hPercent 200. Corners by
  measure-word-chart-perspective-walls.py (third argument grid), camera fit by scripts/word_chart_scene_grid_fit.py.
- The 2026-11-16 camera holds on the grid: 539 of 616 probes fit within 1 pt rms (421 within 0.5) with only the box offset free
  (parallel-fit scale, eye distance = plot height / 2 / tan(perspective / 4) in points). Misses: rotY 90 (side wall edge-on, the
  face matcher fails) and rotX 0 with small rotY (floor nearly edge-on, 2-3 pt).
- The principal point is the plot centre (a free principal point stays within 0.3-1.6 pt of it on strong-perspective probes), and
  the box is really off the axis: an on-axis perspective image fitted in 2-D (LibreOffice's way, see below) misses by 4-22 pt rms.
  So Word places the box in 3-D, off-centre; the offset is well determined (0.2-0.7 pt for 0.3 pt corner noise).
- Scale and depth are nearly interchangeable (a free scale moves 0.82-1.09 at the same rms), so "parallel scale" is a gauge,
  not a finding. In that gauge: height-limited scenes with weak perspective keep the box centre on the screen plane; with stronger
  perspective it is pushed back by an amount that depends on rotX and perspective but not on rotY (rotX 10: -82 pt at 60, -169 at
  120); eye distance / box half-diagonal clusters near 3.0 / 2.0 / 1.45 at perspective 30 / 60 / 120 on the 415 x 242 rows, but over
  the whole grid it spreads 3.3-4.5 / 1.9-2.5 / 1.2-1.6, so it is not the rule. The lateral offset at the screen plane goes as
  1 / eye distance (rotX 0 rotY 40: offset x eye distance -18.6 / -18.2 / -19.7 thousand pt^2 at 30 / 60 / 120) but its constant
  is not bbox centring (ratio 0.7-1.9 across probes).
- Rules tried and rejected on the grid: fixed anchor point on the camera axis (best, the back-wall centre, median 4.2 / max 16.6 pt),
  per-axis plane anchors, hidden wall thickness around the box (3.2 pt rms of the free centre), stretched fit box, a separate
  fitting eye distance, one-step centring, camera-aligned 3-D bounding box front face, mean of corners, face-subset bboxes.
- LibreOffice (chart2/source/view/diagram/VDiagram.cxx:409-423 adjustPosAndSize_3d): the scene's 2-D snap rectangle (perspective
  included, via E3DModifySceneSnapRectUpdater, :394-400) is scaled keeping its aspect and centred in the plot; automatic 3-D
  aspect at :261-375. That is the centred-bbox rule Word does not follow.
- Renderer unchanged (no rule improves every probe and fixture); the gate of 1 pt is not met. Next: fit the placement as a
  function of the camera-space box extents per limiting direction on the grid data already measured.

## 3-D chart scene round 3: types, right-angled walls, rotY 90, placement still open (2026-11-24)

- Specs read: [MS-XLS] 2.4.46 Chart3d (pcDist = field of view, pcHeight / pcDepth = height / depth as a percentage of the 3-D
  plot area's WIDTH, f3DScaling = automatic height, fWalls2D); [MS-OI29500] 2.1.1572 view3D, 21.2.2.41 depthPercent and
  21.2.2.83 hPercent (percent of the 3-D plot area width; automatic height = plot height / width), 21.2.2.136 perspective
  (Office writes twice the angle; 0 means 0.1 degrees), 21.2.2.206 thickness (percent of min(height, width) of the 3-D chart),
  21.2.2.155 rAngAx. None of them says where the box is placed.
- Corner matcher (scripts/word_chart_camera_fit.py): faces thinner than 12 pt are matched one way (each measured corner's distance
  to the model outline), and at rotY 90 Word moves the BACK WALL to the floor's front edge (z 0; walls_for). Grid probes rotY 90 /
  rotX 0 within 1 pt: 20 -> 74 of 78 (the last four 1.0-1.1 pt). Renderer: back wall (and its gridlines) at the front for rotY
  90..270 (not for right-angled axes).
- Per type (test-data/word-charts-scene-types, scripts/make-word-charts-scene-types.py / word_chart_scene_types_fit.py, 218
  probes): Word's camera with the parallel scale and a free box offset fits every wall-box type: columns clustered / stacked
  (depth = depthPercent / categories, height = plot aspect), standard columns, areas standard / stacked, surface, lines: 138 of
  140 within 1 pt (the two misses are perspective 0, 1.27 pt). Horizontal bars: depth = depthPercent / categories x height, and
  Word paints the FLOOR fill on the x 0 face (under the bars' bases) and the side wall's fill underneath: 8 of 8 within 0.7 pt.
  Renderer: horizontal bars swap the two fills; c:sideWall spPr is now read (falls back to c:backWall). Pie not probed.
- Right-angled (rAngAx 1; 50 line + 20 clustered column probes, rotX 0-45, rotY 0-60): the oblique is exact: depth across =
  sinY, up = sinX (0.99-1.01), for columns too (the renderer keeps sinY |cos rotX| for columns: the Depth Column Chart fixture
  measured worse with sinY, 0.86 -> 1.34 pt). Front size: the box fits as if its depth were 1.04 x (or the extent +3.3 pt x sin):
  front width 389.0 / 364.5 / 344.2 / 328.6 / 317.5 pt at rotY 0 / 15 / 30 / 45 / 60 for any rotX. Tried in the renderer
  (depth x 1.04 in the fit): R 30 20 3.05 -> 1.15 pt, C 25 35 S 3.97 -> 2.33, but R 20 30 S dy 0.18 -> 0.80, Col3D SerAx R dy
  0.26 -> 0.94, R 15 40 max dx 0.9 -> 2.3; constant +0.0085: smaller gains, still mixed. Not shipped (the gate: no fixture worse).
  Word's right-angled scene picture is cropped to the drawn faces, so its aspect is not the plot's.
- Placement (perspective, grid data): with the box centre on the screen plane (eye distance E from it) and the parallel scale,
  height-limited scenes are centred vertically and their horizontal offset is X = V / E with V a function of the rotation only
  (rotX 30: -8.5 / -12.4 / -15.5 / -18.1 thousand pt^2 at rotY 30-60, the same at perspective 30 and 60; e.g. rotX 30 rotY 40
  -1.24 / -1.24 / -1.27 at 30 / 60 / 120). It is not bbox centring of any corner subset (best 5.7 pt median), not V = first-order
  shift of the x-extreme corners (ratio 1.1-3.2), not the plot aspect; at perspective 120 with rotY 70+ it breaks from V / E. An
  8-term quadratic in corner products fits the perspective-30 rows to 0.1 pt median but is an overfit, not a rule. Renderer
  placement unchanged; 1 pt gate not met for perspective scenes (Line3D Deep 8.6 / 19.8 pt median, Persp rows 3.2-5.0 pt dx).
- Harness: scripts/chart3d_fixture_check.py (per-chart text medians vs Word's PDF for the 3-D fixtures); live check
  vue-demo/playwright/chart3dWallsCheck.mjs. All fixtures unchanged by this round's renderer edits (identical medians).

## 3-D chart scene: LibreOffice's placement and camera (2026-11-24)

- Decision (user, 2026-11-24): where Word's rule cannot be found, use LibreOffice's. Three rounds found neither Word's placement of
  a perspective scene nor its right-angled front size, so the renderer now places every 3-D scene as LibreOffice does; Word's
  measured box sizes (width 1, height / depth per type, NOTES 2026-11-13 / 2026-11-24) stay, because they are Word's rule.
- LibreOffice's pipeline, read from source (chart2 master): oox maps c:view3D (plotareaconverter.cxx:262-323: perspective / 2 into
  0..100, parallel when rAngAx or 0); the scene turns about its volume centre (VDiagram.cxx:552-555) and the camera sits on the axis
  through it at (0, 0, distance) (svx scene3d.cxx:209-229, camera3d.cxx); distance = PerspectiveToCameraDistance (ThreeDHelper.cxx:
  635-645, 0.75..20 volumes, :605-609) in units of the largest box extent (aspect normalised to max 1, VDiagram.cxx:271-277,
  377-383); the projection is a frustum over the content range (viewcontactofe3dscene.cxx:179-221), i.e. a pinhole; the 2-D box of
  the eight projected corners (E3DModifySceneSnapRectUpdater, VDiagram.cxx:395-401) is scaled keeping its aspect and centred in the
  plot (adjustPosAndSize_3d, VDiagram.cxx:409-423). Right-angled axes: shearXY(rotY rad, -rotX rad) (VDiagram.cxx:556-557,
  b3dhommatrix.cxx:218-230), angles clipped to 90 / 45 degrees (ThreeDHelper.cxx:598-602, ThreeDHelper.hxx:59-60), and an automatic
  height from the oblique (VDiagram.cxx:290-330); otherwise the automatic height uses the Z angle of the elevation / rotation
  conversion (VDiagram.cxx:331-374, ThreeDHelper.cxx:105-280). Pie: preferred volume 1 x 1 x 0.10 (PieChart.cxx:252-257), elevation
  rotX - 90, the invisible walls kept "as dummy object for correct scene dimensions" (VDiagram.cxx:483-489), so the whole volume is fitted.
- Word's camera on top of LibreOffice's placement was tried first (eye distance plot height / 2 / tan(perspective / 4) points at the
  parallel scale, eye on the axis through the box centre, then LibreOffice's fit): grid medians 2.5 / 5.6 / 19.0 pt at perspective
  30 / 60 / 120 (LibreOffice's camera 7.2 / 12.1 / 25.4), but at strong perspective Word's eye falls inside wide boxes (Word pushes
  its box back, the unknown rule), which needs a guard and leaves 130 pt misses. Not consistent, so LibreOffice's whole pipeline is
  taken (camera distance included). Scene-only numbers (Word's plot rectangle, its 5.4 / 3.3 pt parallel inset; scratch evaluation of
  the grid / types corners): old renderer camera 4.4 / 12.8 / 107 pt, LibreOffice 7.2 / 12.1 / 25.4 pt median rms at perspective
  30 / 60 / 120 (max 280 -> 83).
- Rejected from LibreOffice (measured worse than Word's found rules, so Word's stay): its automatic box sizes (bars Z = rows /
  categories, lines / areas Z = 0.2 x rows, height from the Z angle): parallel walls 36 pt median vs 0.4 with Word's sizes; its
  right-angled shear in radians: 3.8-4.0 pt vs 2.5-3.1 with Word's sinY / sinX; its right-angled automatic height: 40 pt vs 3.
  Right-angled scenes therefore change nothing (Word's oblique, LibreOffice's centred fit as before).
- Renderer (DocxChart.ThreeD.cs Projection): rotation about the box centre for every type (3-D lines / areas / standard columns
  aimed a quarter of the depth in and Word's fitted field of view are gone), LibreOffice's camera distance for every perspective
  scene (a corner guard keeps the eye in front of the box: not in LibreOffice); 3-D pie drawn as LibreOffice's volume through the
  same projection and fit (was a tilted ellipse with a 12 % rim). Shared by .docx, .odt (OdtChart) and .doc / RTF (ExcelBinaryChart).
- Residuals vs Word, walls end to end (scripts/chart3d_walls_vs_word.py on word-charts-scene-grid / -scene-types, our plot rectangle
  included: for these axis-less probes it is about 7.6 pt wider per side than Word's 11 pt-inset picture, so parallel probes are
  already 6.9 pt rms): grid median rms before -> after 8.2 -> 10.4 (perspective 30), 15.0 -> 14.4 (60), 112 -> 29 (120); max 216 -> 89.
  Types, perspective median: columns clustered / stacked 14.6 (unchanged; they had LibreOffice's camera), horizontal bars 17.1
  (unchanged), standard columns / lines / areas / surface 58 -> 13.4, stacked areas 73 -> 38 (Word draws them in one row, we in
  one row per series); right-angled unchanged (lines 4.4, columns 9.0). Labels (scripts/chart3d_fixture_check.py): right-angled
  and 2-D charts identical; perspective charts worse: Line3D Persp 3.5 / 1.5 -> 4.8 / 8.4, Area3D Persp 3.2 / 0.8 -> 5.1 / 7.6,
  Line3D Deep 8.6 / 19.8 -> 21.7 / 20.9, Line3D SerAx 2.1 / 2.3 -> 3.6 / 7.5, SerAx P (.docx / .doc / .rtf) 3.5-5.0 / 0.8-1.2 ->
  6.2-8.2 / 7.6-8.3 pt. 3-D pie: no Word probe.
- Harness: RunScenePlacement (--charts / --fidelity) locks the walls of one chart per type (perspective 30 and 120, parallel,
  right-angled) and the 3-D pie of odt-charts-v5 (.odt, .docx) within 0.05 pt; the perspective label checks of RunCrossingsAndRows /
  RunSeriesAxes now lock our positions and state Word's.

### EQ search text, RTF nested fields, SmartArt cycle connectors (2026-11-24)

- EQ: hidden Word 16 (test-data/word-fields/make-eq-search-text-fixture.ps1, eq-search-text-v1.word-find.txt): Range.Text (codes
  hidden), Find and the plain-text save give NO text for any EQ drawing (\f \r \o \a \b \s \x \i \l). A phonetic guide is the
  exception: Word saves it to .docx as w:ruby, and Find matches guide + base as one run with the text around it ("gdbase",
  ":gd", "base tail", never "basegd"). WordFieldRuby.ToHtml(code, out searchText) gives that text and WordFieldEvaluator's EQ
  returns it searchable, so search and GetText (one path) read it in .doc / RTF; other EQs keep no text. A guide with a comma
  before its ")" gets none (Word's Find matched only its parts one by one). LibreOffice Read_SubF_Ruby (sw/source/filter/ww8/
  ww8par5.cxx:2746) imports it as ruby; no search rule there. .docx w:ruby: the scanner and the reference reader now feed a
  plain guide (no comma) before its base too. DocumentTextTest: GetText exact + 16 Find words, all three formats.
- SmartArt cycle2 connectors: Word 16 drawings of 3-8 nodes in five frames (test-data/smartart-layouts/cycle-*-v1) all draw the
  arrow 0.5300 of connDist (the way between the two nodes' edges along the chord), from 0.2200 to 0.7500 of it; h stays 1.35 x
  the stated w. LibreOffice leaves the same 0.47 free but evenly, 0.235 at each end (oox/source/drawingml/diagram/
  diagramlayoutatoms.cxx:5554-5555). DocxDiagramLayout.Cycle uses Word's split (stated begPad / endPad win). The 1.1 pt is gone (cycle-v1: 97 EMU);
  the node ring itself is still up to 0.35 pt off in other counts (cycle-8-nodes: nodes 49.1 pt for Word 49.2), so cycle stays
  in the 4 pt tolerance set.

## 3-D chart scene: Word's camera with LibreOffice's placement, bare plot, stacked areas in one row (2026-11-24)

- Decision (user, 2026-11-24, after 11fca6c): ship the mix - Word's camera (eye distance = plot height / 2 / tan(c:perspective / 4)
  points, NOTES 2026-11-16) taken at the parallel fit's scale and put on the axis through the box centre, with LibreOffice's
  placement on top (projected 8-corner box scaled and centred, VDiagram.cxx:409-423). Switch, by geometry only: Word's camera while
  its eye distance is at least the box's diagonal, i.e. the box's bounding sphere (radius half the diagonal) stays inside a 60-degree
  cone from the eye (asin(1/2) = 30 degrees each side); nearer than that the image is too strongly distorted (Word pushes its box back
  by a rule not found) and LibreOffice's whole pipeline is used (its own camera distance, 11fca6c). Tried and rejected: the switch at
  the eye in front of every corner (perspective-120 p90 61 pt vs 46) and at the bounding sphere itself (p90 57).
- Bare plot (Word's rule, found): a 3-D chart with no title, legend, saved layout, axis labels or axis titles has its plot - Word's
  scene picture - 11.0 pt inside the chart's left edge, 10.8 below the top, 11.1 inside the right and bottom edges (word-charts-scene-
  grid / -scene-types, four chart sizes, every type, within 0.1 pt), and the scene box fitted 5.4 / 3.3 pt inside it (parallel probes,
  0.4 pt median). Ours was the 2-D margin (6 pt, plus the 3-D line 2.8 / 7.15 pt shifts): 7.6 pt wider per side. Charts with axes keep
  their calibrated rectangle with no inset: an inset there moved the perspective fixtures' labels 2-6 pt away from Word.
- Stacked / percent-stacked 3-D areas: one depth row (box as clustered columns: depth = depthPercent / categories, height = the plot's
  proportions), each series a slab laid on the ones below (running totals; percent: of each category's total). Word's PDFs of the
  area-stacked type probes; LibreOffice stacks them in one z slot too.
- Before (bfc11f4) / 11fca6c (LibreOffice) / now, walls rms in pt (scripts/chart3d_walls_vs_word.py, our full output):

  | probes                         | median bfc11f4 / 11fca6c / now | p90                 | max                 |
  |--------------------------------|--------------------------------|---------------------|---------------------|
  | grid perspective 30 (170)      | 8.2 / 10.4 / 2.5               | 13.9 / 15.3 / 13.0  | 33 / 48 / 20        |
  | grid perspective 60 (205)      | 15.0 / 14.4 / 5.7              | 38.5 / 26.8 / 24.4  | 61 / 67 / 63        |
  | grid perspective 120 (205)     | 112 / 29.2 / 25.4              | 189 / 50.5 / 45.7   | 216 / 89 / 83       |
  | grid parallel (36)             | 6.9 / 6.9 / 0.42               | 8.4 / 8.4 / 0.54    | 8.9 / 8.9 / 1.2     |
  | types perspective (134)        | 23.8 / 16.0 / 10.8             | 204 / 47.2 / 41.8   | 215 / 75 / 53       |
  | types stacked areas, persp (18)| 73.4 / 37.6 / 12.4             |                     |                     |
  | types parallel (14)            | 7.0 / 7.0 / 0.48               |                     | 32 / 32 / 1.3       |
  | types right-angled (70)        | 4.6 / 4.6 / 2.8                |                     | 10.4 / 10.4 / 7.6   |

- Labels vs Word's PDFs (scripts/chart3d_fixture_check.py, median dx / dy, max dx / dy), bfc11f4 -> now: Line3D Persp 3.5 / 1.5 ->
  0.2 / 0.5 (max 3.9 / 2.9 -> 0.6 / 1.1); Area3D Persp 3.2 / 0.8 -> 0.3 / 0.6 (max 4.6 / 3.0 -> 7.5 / 2.5); Line3D SerAx 2.1 / 2.3 ->
  0.5 / 0.5; Line3D Deep 8.6 / 19.8 -> 14.7 / 10.8; Col3D SerAx P .docx 3.5 / 0.8 -> 1.7 / 0.8 (max 4.8 -> 8.9), .doc / .rtf 3.9 / 1.1
  -> 2.5 / 1.4 (max 5.5 -> 8.6); Area3D SerAx P .docx 5.0 / 0.8 -> 3.0 / 0.9 (max 6.0 -> 14.0), .doc / .rtf 5.0 / 1.1 -> 3.7 / 1.5
  (max 6.8 -> 13.5). Right-angled and 2-D charts identical. Left: the category labels of perspective scenes spread 3 % narrower than
  Word's (the last one 7-14 pt short), the cause of the larger maxima.
- Harness: RunScenePlacement locks the walls per type (now including stacked areas in one row) and the 3-D pie; label checks re-locked
  (Line3D SerAx back within 1.5 pt of Word).
### Ruby guide size and search marks, cycle ring, cold-open check (2026-11-24)

- rubyCheck.mjs on ruby-v1.docx "failed" (guides 6 pt): not a regression. The .docx rt markup is the same since the check was
  written (b3ea119); the check read the rt's own size, while .docx puts w:sz on a span inside it. The span was right for four
  guides; guide3 has no w:sz and was drawn at the browser's rt default (half the base, 6 pt) where Word draws 12 pt. The .docx
  rt now gets w:hps / 2 pt (a run's w:sz still wins; LibreOffice sets hps as the rt runs' height:
  sw/source/writerfilter/dmapper/DomainMapper.cxx:2426-2430), and the check reads the guide text's own size.
- Ruby search, hidden Word 16 Find (2026-11-24, ruby-edges-v1 and ruby-docx-commas-v1, .docx / .doc / .rtf alike, codes hidden):
  a guide with a comma is read as written - "g,3", "before g,3", "g,3 after", "g,1,2" found; "base", ",base", "3,base", "g3"
  not (the base, its note mark included, is skipped). DocxRubyText.SearchText and WordFieldRuby.ToHtml's search text follow it
  in all three formats (before: .doc / RTF had no text for such a ruby, .docx read "3,base"). A ")" inside a plain base
  (hand-written forms only): Word's Find stops the base at its first ")" ("g0ab" found, "abc" not); WordFieldRuby's search text
  does the same in .doc / RTF (search and GetText, one path; DocumentTextTest.CheckRubyBaseBracket), the drawing keeps the whole
  base. .docx w:rubyBase is read whole.
- searchCheck "each Enter advances exactly one match" (both samples): the app's WindowedScroller reported the browser's
  scrollend of its own anchor hold (rows mounting after a search landing re-wrapped the content above) as moveend('reader'),
  which re-armed the search's first step, so the next Enter re-anchored onto the same match. The scroller now reports a
  scrollend only when a scroll that was not its own hold came first (app WindowedScroller.vue, hasMovedSinceMoveEnd).
- The guide's rest after its comma is now a span.ruby-guide-rest (WordFieldRuby.GuideRestClass) in all three formats, so the
  app can read it. The app's highlighter (vue-frontend fast-doc-view/fastDocViewSearchHighlight.ts) lays each ruby out in
  reading order (guide, then base - or guide, comma, rest for a comma guide, the base hidden), finds the matches with the shared
  highlighter, then splits every mark at every tag into a first mark plus search-match-continued parts sharing data-search-part
  (first marks numbered in reading order; setCurrentMark follows the number and makes the parts current). This also marks a
  match over several runs in full: before, the page's parser closed the mark at the first </span>. Live:
  vue-demo/playwright/rubySearchCheck.mjs (eq-search-text-v1 and ruby-edges-v1, three formats).
- SmartArt cycle ring: no Word rule found. Node sizes in five Word drawings are floor(fit x 2048) / 2048 of the stated width
  (361, 519, 468, 232) except cycle-8-nodes (242.5 / 2048 = 485 / 4096); the radius is 0.008-0.21 % larger than (w + sibSp) /
  (2 sin(step / 2)) and the ring fills the frame to 0.005-0.06 % short. Tried: positions at the exact fit, at the stepped scale,
  filled to the frame, LibreOffice's iterative fit (diagramlayoutatoms.cxx:10178-10190, |fit - 1| < 0.001, no steps) with stepped
  or plain nodes and sibSp from the node or the scale, 1/4096 steps: none gives all five within an EMU. LibreOffice's fit alone
  is further from Word on cycle-v1 (node 267 EMU) than ours (0), so cycle keeps our model and stays in the 4 pt set.
- appCheck "text shown in under 2 s wall": 255-368 ms in four cold opens (both samples, twice) on the rig, with another
  session's runaway `find /` using a core; the earlier failure was load, not the code.

## 3-D chart: Word's perspective plot rectangle; series-depth probes; charts-only live check (2026-11-24)

- Perspective scenes with axes: Word's scene picture (its plot) in its PDFs of word-charts-3d-rows-v1 / word-charts-seraxis-v1 starts
  0.84 pt right of the 2-D plot's left edge and ends 11.1 pt inside the chart's right edge (as a bare plot), less half the last
  category label when labels sit on the ticks (areas, 16.4 pt) and less the widest series name + 5.75 pt with a series axis; it
  matches the picture within 0.1 pt on four of five charts (Col3D SerAx P 4.9 pt short). Right-angled charts keep their rectangle.
- Series-depth probes (test-data/word-charts-scene-series, make-word-charts-scene-series.py, 32 wall-box line3D charts, 1 / 2 / 3 / 5
  series, perspective 30 / 60, rotX 15 rotY 20 and 30 / 40, depth 100 / 200, printed by a hidden Word 16): with Word's camera and
  LibreOffice's placement the walls are 1.7-9.5 pt rms at perspective 30 and up to 34 pt at perspective 60 with deep scenes
  (rotX 15 rotY 20). Per probe the best eye-distance factor (0.9-1.35) and box-centre shift (-0.35..+0.35 depth) scatter with no
  rule in series count or depth, so nothing is applied; Word's perspective placement of deep scenes stays open. Also rejected:
  the eye a quarter depth nearer (bare grid perspective 60 median 5.7 -> 11.0 pt), the scene top-aligned when width-limited
  (Line3D Deep unchanged), label anchors off the floor edge, a wider fit rectangle or aspect width, a scaled eye distance.
- appCheck.mjs counted a document as shown only once a row had text; a charts-only file (types-003.docx: 25 blocks, 24 charts,
  no text) never qualified though the page had drawn everything. It now also accepts a row with a drawing (svg / img).

## Picture colour effects in .doc / RTF (2026-11-25)

Word 16 saves its grey / black and white / washout / brightness-contrast pictures to .doc and RTF as the OfficeArt picture
properties pictureContrast (0x0108), pictureBrightness (0x0109) and the Blip Boolean flags (0x013F: fPictureBiLevel bit 1,
fPictureGray bit 2, use bits 16 higher; Word writes 0x60004 grey, 0x60006 black and white); RTF names them in {\*\picprop}
(inline) or the shape's {\sp} (floating). Measured: Word prints the same pixels for one picture saved as .docx, .doc and RTF
(effects-com-v1-doc.pdf / -rtf.pdf against effects-xml-v1.pdf, within 1-2 levels), so `WordPictureEffects.FromOfficeArt`
maps them onto the .docx effects (contrast below 0x10000 = raw / 0x10000 - 1, above = 1 - 0x10000 / raw; brightness / 32768;
grey + bilevel = black and white at 50 %), as LibreOffice reads them (msdffimp.cxx:3906-3962; RTF rtfsdrimport.cxx:892-910,
contrast and brightness only). Harness: PictureEffectsFidelityTest.DocAndRtf - every .doc / RTF picture carries the very
same SVG filter as its .docx twin (inline and floating). Not read: pictures inside a drawing group, picture bullets.

## 3-D shapes: bevel bands on curved outlines shaded per edge (2026-11-25)

Before: an outline of many edges (an oval: hundreds) got at most max(6, 1200 / edges) bands, profile steps of similar slope merged
into one flat shade, so a point inside a merged band could be off by up to ~60-100 levels. Now each edge's band carries the lit
colour of every profile step it covers (`Face.Stops`, lit by the same `Lit` as the face: Word's Shader or LibreOffice's lighting)
as an SVG linear gradient across the band (user space, outline-side edge middle to inner-side edge middle, `WordShape3D.BandGradient`;
one stop per step middle, stops the neighbours already give within 6 levels dropped, Douglas-Peucker over sRGB as SVG mixes it).
Only bands merged past the straight-outline tolerance (3 degrees) get one, so rectangles are unchanged. With the shading carried by
the gradient the geometry needs fewer bands: max(2, 300 / edges) (heights between band edges are straight).
LibreOffice has nothing to compare (it draws no bevels: oox shape3dproperties.cxx:287-369 only keeps bevelT / bevelB as grab-bag);
Word 16 is the reference: shapes-3d-bevels-oval-v1.docx (every preset on a 150 x 110 pt oval, 24 pt bevel, threePt rig;
make-shapes-3d-bevels-oval.ps1, sample_bevels_oval.py: 48 steps inward along the normal at 8 directions).

| | median | 90th percentile | 99th | HTML (12 ovals) | render |
|---|---|---|---|---|---|
| flat bands (before) | 6 | 26 | 54 | 1331 KB | 176 ms |
| per-edge gradients | 4 | 11 | 27 | 2383 KB | 304 ms |
| edge runs (2026-11-25, below) | 4 | 11 | 27 | 733 KB | 85-120 ms (best of 5 opens; flat bands 84-171 ms the same way) |

Edge runs (2026-11-25): an oval flattens to ~150 edges that turn ~2.4 degrees each, and a strip per edge multiplied the faces and
their gradients (3,648 gradients, 1.85 MB of the 2.4 MB). `OdtExtrusion.EdgeRuns` joins consecutive edges whose inward normals stay
within 3 degrees of the run's mean into one strip (outline-side points forward, inner-side back), lit and shaded along that mean;
a corner past the limit always starts a run, so straight outlines keep one face per edge. A step's two gradient stops share their
normal and are lit once. Accuracy against Word is unchanged at 3 degrees (4 and 2 degrees: 90th 12 / 11 with 1.0-1.25 MB); more bands
per run cost time without accuracy. Harness: the oval check now also keeps the HTML below 1,000 KB and times the best of five opens.

Per preset (median / 90th): every preset within 5 / 13 (before 8-12 / 21-37 for the curved profiles). Harness:
Shapes3DFidelityTest.OvalBevels (gradients evaluated as SVG does). Remaining: the worst points are Word's anti-aliased edge and
profile corners (as on rectangles).

### East Asian text: Asian size / bold / italic, RTF runs, East Asian layout, matrix row pitch (2026-11-25)

- One path (WordEastAsianText.SwitchCss): an East Asian stretch opens one span with the East Asian face and, where they
  differ from the run, its size (em, relative) / bold / italic. ODT fills them from style:font-size-asian / -weight-asian /
  -style-asian (xmloff txtprmap.cxx:212-223 CharHeightAsian / CharWeightAsian / CharPostureAsian; LibreOffice draws per
  script portion, porlay.cxx:1363). LibreOffice 25's PDF of test-data/odt-east-asian/odt-east-asian-variants-v1.odt: Han
  20pt / 18pt / 12pt as set, fo:font-size does not reach the Asian size. While no Asian weight / posture is set in the
  chain the Western one applies (as for the complex-script set).
- Word 16 (hand-written RTF, test-data/rtf-east-asian, its own PDF): CJK in an \rtlch / complex-script run takes the
  \dbch\af face, else \stshfdbch (Word's own RTF writes no East Asian font in such runs; reopened it draws SimSun), and the
  Latin size / bold (\fs after \rtlch sizes only the complex-script text). The same model holds for .docx / .doc (w:sz,
  not w:szCs), so SwitchCss applies the Latin size / bold / italic to East Asian characters of any right-to-left /
  complex-script run. RTF parser: \dbch\af sets the East Asian face; \dbch\f too in a left-to-right context and, after
  \rtlch, while none is set (Word; LibreOffice sends both to eastAsia only, rtfdispatchvalue.cxx:739-756); \loch / \hich
  clear \dbch but do not change the \rtlch slot (Word: \rtlch\loch\af still names the complex-script face; LibreOffice
  differs, rtfdocumentimpl.cxx:2255-2290). Word's reader carries some of this state between run groups for orders it
  never writes (A8 drew differently after another run): only Word's own orders and stable ones are in the fixture.
  Index format 28 (snapshot + header tables).
- eastAsianLayout / fitText (.docx, .doc sprmCFELayout 0xCA78 / sprmCFitText 0xCA76, sprmids.hxx:366-368): Word 16 on
  this machine (editing languages en-US, he-IL; no East Asian) prints them as plain text, glyph origins as unformatted
  (test-data/word-east-asian-layout, also with compatibilityMode 15 and w:lang eastAsia ja-JP). Followed: nothing added.
  LibreOffice draws two lines in one / rotated (ww8par6.cxx:3660). With East Asian editing enabled Word may lay them out;
  not measured (that needs the user's Office language settings changed).
- Matrix row pitch (app fastDocViewMath.ts matrixRowShifts): the library's mtr min height made Chromium place rows ~1.32 em
  apart; the rows are now laid out without it (the pitch is kept as data-pitch-em) and padded above to Word's pitch from
  their baselines: one more read when a render holds a matrix. Measured (vue-demo/playwright/matrixPitchCheck.mjs):
  1.226 em (Cambria Math, Word 1.18) and 1.248 em (DejaVu, Word 1.2); math-v2 matrix height 1.03 of Word (was 1.32);
  brackets 30 of 30 still 1.00.

### Web archive selectors, embedded fonts, Word 2003 XML separators, matrix pitch (2026-11-25)

- Corpus pass (`--corpus ../test-data`, skipped last round): ALL PASSED, 0 crashes; every failure is a clear damaged /
  encrypted / not-a-document error.
- Web archive sheets (Markup/WebArchiveStylesheet.cs). Word's print ignores attribute selectors, sibling combinators,
  structural pseudo-classes, pseudo-elements and every @media block, print included; plain class rules before and after them
  still apply (test-data/word-mhtml/css-selectors-v1.mht printed by Word 16, make-css-selectors-fixture.ps1 ->
  css-selectors-v1.pdf). Edge's print applies all of them (css-selectors-v1-edge.pdf, msedge --headless --print-to-pdf).
  Word's own archives never write them, so they come from browser-saved pages: those follow Edge. LibreOffice's HTML import
  reads CSS1 only: element, element.class, .class, #id joined by spaces, one trailing :pseudo, no attribute / sibling
  selectors, @media or ::pseudo-elements (sw/source/filter/html/parcss1.cxx:809-958, ParseSelector).
  Model, per element and windowed: each selector is cut into prefixes (compound + combinator); an element's matched prefixes
  come from its parent's state when it opens - child from the parent's, descendant from ancestors' (union kept only for
  prefixes a descendant combinator reads), adjacent / general sibling from the parent's previous child / all earlier
  children (kept only for prefixes a sibling combinator reads), :nth-child / -of-type from the parent's child counts. The
  index pass (MarkupBlockScanner) runs the same matcher when the sheet needs structure (sibling combinators, child-index
  pseudo-classes) and records per block the state of body and of the open elements (BlockStructures, not interned: kept in
  the anchors' snapshots, rebuilt by span rescans - nothing per block in the index). The renderer composes them into the
  block's open tags (WithStructure: <fdv-root data-fdv-s> and data-fdv-s on each entry), reads them back and never writes
  them out. Later-sibling pseudo-classes (:last-child, :only-child, :nth-last-*, :last-of-type, :empty) are resolved when the
  parent's children end in the block, or at its end: the next block's stack depth says which open elements go on (the next
  block's first start tag is a child of its deepest one). Pseudo-elements: the element gets data-wa-pe="rule ids" (::before
  / ::first-letter / ::first-line only where it starts, ::after where it ends); the page stylesheet carries
  `.word-document [data-wa-pe~="N"]::before { ... }` in cascade order; content keeps strings (escapes decoded, re-escaped)
  and quote keywords. @media: print / all, not screen, orientation portrait, color 8, Letter less Chromium's 1 cm margins.
  Search and GetText render the block once more with a "shown" builder (hidden subtrees out, generated text in) - one path
  with the drawn HTML. Index format 17.
  Cold first paint (--cold-bench, 3-5 runs, idle machine noisy): Word archives unchanged (class-styles-v1 148 -> 160 ms,
  noise); a 27 MB browser archive with a structural sheet (css-selectors body x 20000) 179-210 -> 231-302 ms (the matcher's
  first JIT and state per element in the first 64 KB); .docx sample 368-435 -> 320-408 ms (noise).
- Embedded fonts (.docx; Docx/DocxEmbeddedFonts.cs): fontTable.xml w:embedRegular / Bold / Italic / BoldItalic
  (ECMA-376 Part 1 17.8.3) by r:id with w:fontKey; the key is the GUID's hex pairs from last to first, XORed over the first
  32 bytes (17.8.1; LibreOffice FontTable.cxx:280-293, embeddedfontsmanager.cxx:283-296). The stylesheet gets one @font-face
  per face (local(full name) first, then url("fdv-font:o:<part>")); ReadPicture("o:<part>") serves the face de-obfuscated
  (font/ttf). The app (useFastDocViewEmbeddedFonts) takes the rules out of the scoped sheet and registers a face with the
  FontFace API only when local() fails, after the text is shown. Word 2003 XML carries no font data: Word 16 saving with
  EmbedTrueTypeFonts on writes <w:embedTrueTypeFonts/> and nothing else (test-data/word2003-fonts/embedded-font-v1.xml;
  the same document as .docx has its two Caladea odttf parts; make-embedded-font-fixture.ps1); LibreOffice's WordML import (filter/source/xslt/import/wordml/
  wordml2ooo.xsl:72-90) reads only the font names.
- Word 2003 XML note separators (w:docPr/w:footnotePr|endnotePr/w:footnote|endnote type separator /
  continuation-separator): dropped like .docx separator notes (Word's notes pane shows the notes only; the flow view has no
  page bottoms). LibreOffice ignores them too (wordml2ooo_page.xsl:64-75, commented out). A custom separator's text is
  neither shown nor found (EmbeddedFontsAndNoteSeparatorsTest, .docx and 2003 XML).
- Matrix row pitch (app fastDocViewMath.ts): Chromium lands a padded row ~0.85 px lower than its padding, so the first
  shift overshot to 1.226 em; one more read takes the measured excess off each row's padding. Now 1.166 em (Cambria Math,
  Word 1.18) and 1.194 em (DejaVu, Word 1.2); brackets 15 of 15 and 15 of 15 still within 0 % (compare-math-stretch.py).

### Web archive selector matcher: first paint back to the old time (2026-11-25)

- eed80af's matcher made the 27 MB browser archive with sibling / structural rules (css-selectors body x 20000) paint in
  231-302 ms (JIT cold) vs 179-210 before; in a warm loop the index pass's Open was ~6 us per element (open 22-25 ms vs 10-16).
- What it cost and the fix (WebArchiveStylesheet, MarkupBlockScanner): (1) the index pass matched every prefix of every rule
  for every element although later elements only read the prefixes a combinator looks back at - now it matches only those
  "source" prefixes (Open sourcesOnly) and keeps the element's inputs (WebArchiveMatchContext: element, index, type index,
  the parent's arrays as they were) to work out the full match only when the state is written out (an element open at a
  block start: anchors, rendered blocks); (2) the selector state was serialized to text at every block start - now a frozen
  snapshot (WebArchiveMatch.Freeze, copy-on-write type counts) written only when asked (WebArchiveStructure); (3) LINQ /
  HashSet / Dictionary per element (Union, Filter, CountChild, type counts) replaced by sorted-array merges and small
  arrays; (4) attributes read once per element in one pass, id / class / href only when a rule needs them, AttributeValue
  without a string per attribute name; (5) the sheet parsed once per document (ParseShared / Normalize keep the last one),
  not per span rescan and partial index. Output is unchanged: the serialized states equal the eager ones (review), the
  windowed css-selectors checks (shuffled windows = continuous read) pass.
- Measured on a loaded machine (other sessions at 50-100 % CPU, so only paired runs mean anything): warm in-process loop
  (60 opens + first window, second half) paint min 14.4-17.4 ms vs 13.7-18.3 before eed80af (eed80af itself 24-28);
  open min 8.9-14.0 vs 11.5-15.3. AOT ColdBench medians on quieter moments: 15-23 ms vs 11-20 before (eed80af 18-30).

### Web archive later-sibling pseudo-classes across blocks (2026-11-25)

- :nth-last-child / :nth-last-of-type / :last-of-type / :only-of-type (and :last-child, :only-child, :empty) used to resolve
  only when the parent's children ended in the block being drawn; a parent going on into the next block, or an element that
  itself spans blocks, left them unresolved (one-block windows drew them differently from a long read).
- Model (MarkupBlockScanner, WebArchiveElementEnds): when the sheet has a later-sibling pseudo-class in some subject compound,
  the index pass marks every element open at a block start as spanning blocks and, when it ends (end tag, implied end, body
  end or end of text), records its end facts keyed by path (child index under each open ancestor from body; "" = body):
  element children in all, per type, and whether it has content. Only spanning elements are recorded, so the table is as
  small as the open-tag stacks; no whole-document pass, nothing per block. Span rescans never record. The renderer looks up
  the parent's end (later siblings) and, for a spanning element, its own end (:empty). Index format 18 (pairs after the
  document CSS in the header strings).
- While a first open is still indexing, an end not reached yet is unknown: that element is drawn from the block alone and the
  block is provisional (see below), drawn again once the index completes.
- A path is used only when the renderer's tree matches the index pass's: a reopened element without its stored state, or an
  element under an open p / li / dt / dd / td / th / tr / option that the index pass ends implicitly (MarkupBlockScanner
  PopForStart; the renderer nests it), gets no path - unknown, never another element's end (review finding).
- Reference: test-data/word-mhtml/css-crossblock-v1.mht printed by Edge headless (css-crossblock-v1-edge.pdf); every
  colour / weight / style / the :empty border in the harness matches it, in memory, on demand and sidecar, one-block windows
  read back to front. Word's print ignores these selectors (see above), so browser archives follow Edge.
- Cold first paint, AOT ColdBench, 27 MB structural archive (css-selectors body x 20000), 5 runs x 2 rounds, paired:
  8506804 11 / 15 ms median, this change 13 / 14 ms (noise).

### Charts in .doc / RTF: the chart's own size, 3-D depth, hidden series axis (2026-11-25)

- Size: a BIFF8 chart keeps its own rectangle in CHCHART ([MS-XLS] 2.4.43, 16.16 fixed point; word-charts-binary-v3 415.49 x
  242.24 pt), the size Word gives the same chart in its .docx (extent 415.30 x 242.25), while the .doc / RTF object box (objw /
  objh, preview picture) is about 1 pt larger. LibreOffice reads the rectangle (sc/source/filter/excel/xichart.cxx:3876-3880) but
  lays the chart out in the object box (:4245); Word is the reference: the chart is laid out at its own size, centred in the box,
  unscaled (only when the two are within 2 %).
- 3-D depth: CHCHART3D pcDepth (offset 8, after pcHeight; xichart.cxx:2433-2442 reads it as mnRelDepth and does not use it) is
  c:depthPercent (3d-rows "Area3D Flat": 60, as in the .docx).
- Hidden axes: an axis whose own line format (CHAXISLINE 0 + CHLINEFORMAT) lacks EXC_CHLINEFORMAT_SHOWAXIS 0x0004 is hidden with
  its labels (xlchart.hxx:266, xichart.cxx:3341 EXC_CHPROP_SHOW) -> c:delete 1. Word writes its deep 3-D charts' series axis so
  (the .docx has serAx delete 1); without it the renderer kept room for series names and narrowed the plot. This was the 3d-rows x
  regression of the size change (0.42 -> 0.91): the size fix moved every label but the scenes were still the wrong scenes.
- Scatter charts over text x values pass them as text (c:xVal c:strRef, points 1..n), and custom x error amounts come from the
  error series' column of the category cache (Word leaves the value link empty; its .docx has c:plus 0.2 0.4 0.6 0.8).
- Measured (scripts/compare-chart-text-positions.py vs Word's PDFs of the .docx twins; median x / y pt, before -> after; mean |x|):
  binary-v3 .doc 1.39 / 1.12 -> 1.03 / 0.34 (RTF the same; mean 5.66 -> 1.64), 3d-rows .doc 0.42 / 1.33 -> 0.24 / 0.52 (mean
  6.39 -> 0.88), right-angled 0.26 / 1.10 -> 0.29 / 0.34 (mean 2.32 -> 0.98; 42 texts closer, 21 up to 0.4 pt further, now the
  .docx's own positions), seraxis 0.86 / 1.17 -> 0.91 / 0.47 (mean 1.99 -> 1.87), theme-text 1.39 / 1.14 -> 0.93 / 0.50. Every
  .doc / RTF text now sits where the .docx twin puts it (within 0.25 pt) except where the files' data differ: Word's .doc of
  word-charts-crosses-v1 / scatter-crosses-v1 keeps the workbook's positive values (the .docx has negatives) and 3d-rows
  "Line3D SerAx" has English names in the .doc and Hebrew in the .docx; the charts Word saved as pictures have no twin.
- Harness (--charts): v3 .doc / RTF laid out at the saved size and the scatter axes 0..6; 3d-rows .doc depth 60 % scene and the
  hidden series axis at Word's positions.

### Provisional web-archive blocks on a first open; refreshed blocks stay on screen (2026-11-25)

- MarkupBlockRenderer.Render reports usedUnknownEnds: a deferred start tag whose sheet has a later-sibling pseudo-class and no
  known end (parent's or its own, LaterFacts null), or an ::after on an element whose end the partial index has not reached
  (NextBlock.Unknown). MarkupWindowedDocument marks such a block provisional (WordDocumentBlockHtml.IsProvisional) only while
  the index is still being built; on a complete index an unknown end stays unknown (a path the renderer cannot match), so it is
  never provisional and never refetched in a loop. Same one refresh path as notes / fields / ODT connectors / RTF + .doc
  awaiting-next rows: the page refetches provisional blocks when the scan reports the index complete (no timer).
- App page: the refresh used to DROP provisional blocks from the cache, so a row on screen lost its content until the refetch
  came back and the reader moved (live: 32 rows). The cache now marks them stale (FastDocViewBlockCache.markStaleWhere):
  still drawn, missing to the next fetch, replaced in place; the scroller's update hooks hold the reader's row through the
  height change (live: paragraph 201 at the top edge, offset -0.44 -> -1.5 px, whole-pixel scrollTop).
- Partial-index-dependent output, all on this path: .docx fields over a partial index + notes past the last read section;
  .rtf fields + the last known table row; .doc the last known block (a following row's merged cells, the table's end); .odt
  connectors glued to unknown shapes + fields; web archives later-sibling pseudo-classes + ::after (this change). .txt has
  none. Search over a partial index joined this path later the same day (next section).
- Harness (--mhtml / --fidelity): css-provisional (40,000 paragraphs in one div, on demand): block 0 provisional without
  :nth-last-of-type(N), final with it after the index completes; nothing provisional on a complete index. Live:
  vue-demo/playwright/provisionalStylesCheck.mjs (400,000 paragraphs, cold sidecar open, scroll to block 200): style arrives
  after completion, the on-screen blocks are refetched, reading position kept, no console errors.
- Cold first paint, ColdBench 400,000-paragraph archive, 5 runs x 2 rounds: 77dadc1 212 / 222 ms median, this change
  205 / 182 ms (noise).

### Search over a partial index: provisional blocks searched again (2026-11-25)

- WordDocumentSearchBatch.ProvisionalBlocks: the scanned blocks whose SEARCHED text used what only the final index knows -
  the same facts that mark a rendered block provisional, read from the same code: .docx / .rtf / .doc the field context's
  UsedIncompleteIndex (reset per block in the search loops; DocxSearchFields, RtfSpanSearch.BlockEnded, the .doc block loop),
  .odt the computed-field pass (ComputeSearchFields: OdtFieldComputer.UsedIncompleteIndex), web archives the renderer's
  usedUnknownEnds (the shown-text pass is the renderer itself). Empty once the index is complete (never refetched in a loop).
  Not text-changing, so not reported: .rtf / .doc last-row-awaiting-next (borders / rowspan only), .odt connectors (geometry).
- Host: the app's search (useFastDocViewSearch) keeps a run's provisional blocks and, when the document reports the index
  complete (the same signal that marks provisional blocks stale - no timer), searches them again in runs of adjacent blocks
  and replaces their counts in one step (SearchMatchIndex.withRowsRecounted: 0 drops a row); a step that arrives after
  completion is recounted at once. The current match stays the same match, or moves to the next one when its occurrence is
  gone. A new query or clear drops the old run's set. Notes search (SearchNotes) is not covered: a note's own fields over the
  partial index have no per-note provisional flag yet (.docx drops its note cache on completion; a notes search run before
  then is not redone).
- Found on the way: web archive search ignored later-sibling outcomes even on a COMPLETE index - the shown text was written
  with the start tag's style, Redraw fixed only the HTML (a :nth-last-of-type display:none paragraph was still found, a
  ::before string never). MarkupBlockRenderer.Render now reads the shown text a second time with Redraw's styles (by
  drawn-element ordinal) when Redraw changed any; only blocks with such deferred elements pay the second pass.
- Harness (--search, --fidelity): ProvisionalSearchTest - web archive (::before + display:none on :nth-last-of-type over a
  40,000-paragraph div, plus unaffected text), .rtf REF / .odt bookmark-ref / .docx REF to a bookmark 20,000 paragraphs on:
  partial hits, the provisional list, and partial hits with the provisional blocks searched again = the complete index's hits
  exactly. App vitest: useFastDocViewSearch.test.ts (recount, late step, clear), searchMatchIndex withRowsRecounted.
- Live (vue-demo/playwright/provisionalSearchCheck.mjs, cold sidecar first opens, search typed at once): 400,000-paragraph
  archive "Zebra" (::before on :nth-last-of-type(n+2)): count 0 while the index built, settled to 399,998 = the service's
  count over the complete index (the hidden paragraph excluded), Enter steps one match at a time; "Quokka" (hidden) settles
  to 0; sample .docx: 30,794 while building, settled to 52,949 = service, Enter steps with the .current mark on the right
  occurrence; no console errors. The highlighter cannot mark ::before text (CSS, not DOM text): marks are checked on the .docx.

### Notes over a partial index: provisional per note, searched again (2026-11-25)

- WordDocumentNoteHtml.IsProvisional: a note drawn while the index builds with what only the final index knows. Read from
  the same flags as blocks, per note: .docx the field context's UsedIncompleteIndex around the note's render plus the
  unknown-section note label (_usedUnknownNoteSection; a section's footnotePr / endnotePr come at its end), the flag kept
  with the cached note HTML (the cache is dropped on completion); .doc the field context around RenderNote; .rtf the field
  context from FootnoteStart to the note's end; .odt OdtFieldComputer.UsedIncompleteIndex around the note body. Each saves
  the block's flag, clears it for the note and merges it back, so the block's IsProvisional still covers its notes.
  .txt (Torat Emet header notes are header lines, not notes) and web archives have no notes.
- One path for the notes search: WordDocumentNoteSearch reads the notes pane's own rendering (RenderNotesForDisplay), so a
  provisional note names itself in WordDocumentSearchBatch.ProvisionalBlocks (note indexes) - no second flag source.
  Empty once the index is complete.
- App: FastDocViewNote.provisional (service FastDocViewOpenDocuments.Notes / blocks' notes; searchNotes forwards
  ProvisionalBlocks). The notes pane (useFastDocViewNotes) marks provisional notes stale on the same index-complete signal
  as the text's blocks (and after a fetch that lands after completion), bumps refetchVersion (the pane's rowSourceVersion):
  still drawn, fetched again in place. The notes search gets isIndexComplete like the text search, so useFastDocViewSearch
  recounts its provisional notes exactly as it recounts blocks. Dev server: /api/documents/{id}/search-notes; the demo API
  had no searchNotes (the notes search failed in the demo) - added.
- Harness (--search, --fidelity): ProvisionalSearchTest.RunNotes - .rtf / .odt / .docx, a plain note and a note whose REF
  reads a bookmark 20,000 paragraphs on: the pane draws only the REF note provisional, the notes batch names exactly it,
  the note re-rendered on the complete index is final and shows the bookmark's text, and partial hits with the provisional
  notes searched again = the complete index's notes hits. .doc shares the code shape but has no generated sample.
- Found on the way: an RTF REF with an empty saved result ({\fldrslt }) shows nothing even on a complete index (the
  saved result wins); the harness sample has no result group, as the body sample.

### Empty saved field results print computed (2026-11-25; fixes the "found on the way" above)

- Word 16 (test-data/word-fields/save-field-empty-result.ps1: hidden Word opens the hand-written field-empty-result-v1.rtf
  and .docx from scripts/make-field-empty-result-fixture.py, lists Field.Type / Locked / Result, saves Word's .doc of each
  BEFORE its PDF, then the PDFs): on screen (Range.Text, no update) an empty result ({\fldrslt }, w:fldChar separate
  right before end, 0x14 0x15) and a missing one both show nothing; Word's print (PDF export) computes every unlocked
  field, an empty or missing result alike: REF (with / without \* MERGEFORMAT, \h, \* Upper, a bare bookmark name),
  PAGEREF, NOTEREF, STYLEREF, SEQ (counted), REF to a missing bookmark = Word's "reference source not found" error.
  Locked fields print nothing. Same in .rtf, .docx and .doc. (Word's PDF export also recomputes a non-empty unlocked
  result: case Q "OLD" prints BOOKTEXT - followed since 2026-11-30, next section.)
  Word's RTF import drops the bookmark around a note reference, so NOTEREF there prints "bookmark not defined" (not checked).
- WordFieldStack: a separated field whose result had no content by its end (`Field.HasResultContent`, set by Route when a
  reader routes content - text, a tab, a picture / br as ""; a null Route() after an end is not content; a field restored
  at a block start counts as having content) is computed at End, unless locked, private or already replaced (placeholder,
  hidden, computed at the separator); inside another field's code its text joins that code. The SEQ value counted at the
  separator is kept (`Field.CountedValue`). One place for all formats, so GetText and search read the same text.
- LibreOffice: .docx / .rtf (writerfilter) make REF / PAGEREF / STYLEREF real Writer reference fields
  (sw/source/writerfilter/dmapper/DomainMapper_Impl.cxx:8803-8880) and set a saved result only when it is not empty
  (:9491-9496), so Writer shows the computed reference; .doc Read_F_Ref builds an SwGetRefField
  (sw/source/filter/ww8/ww8par5.cxx:2155, :2215) that Writer computes.
- Check: DocumentTextTest.CheckFieldEmptyResult (--search): the four files, every case, GetText = rendered text, search counts.
- Content = text, tabs, line breaks and note marks in every reader (renderers and searches alike); a saved result that holds only a picture, an equation or a paragraph mark counts as empty in .docx / .rtf and is computed (.doc routes its paragraph mark as content). Not checked against Word.

### Stale saved field results print computed (2026-11-30)

Product rule: show what Word PRINTS. Word's print / PDF export computes some unlocked fields again over a saved result.
- Probe: test-data/word-fields/field-stale-result-v1 (.rtf / .docx from scripts/make-field-stale-result-fixture.py, every saved
  result "OLD" + letter; save-field-stale-result.ps1: hidden Word 16, Word's .doc of each saved first, PDFs with Options.
  UpdateFieldsAtPrint off - Word's default - and on (*.print-update.pdf); the option is restored after the run).
  Ran once on the dev PC's hidden Word (2026-11-30); from now on Word runs only in GitHub Actions: rerun it there
  (scripts/ask-word.sh), never locally.
- Option off (what the reader follows), same in .rtf, .docx and both .doc: printed computed - REF (plain, \* MERGEFORMAT,
  missing bookmark = "reference source not found"), PAGEREF, NOTEREF, STYLEREF, SEQ (and \c), DATE, TIME, PRINTDATE (the print
  time, to the minute: Word records the print first), SAVEDATE, IF, NUMPAGES / SECTION, AUTONUM / LISTNUM. A locked REF keeps
  "OLDC". Printed as saved: CREATEDATE, =, DOCPROPERTY, TITLE, AUTHOR, NUMWORDS, FILENAME, FILESIZE, MERGEFIELD, QUOTE, TOC,
  DOCVARIABLE, USERNAME, INCLUDETEXT, HYPERLINK.
- Option on: also =, DOCPROPERTY, TITLE, AUTHOR, NUMWORDS, FILENAME, FILESIZE, MERGEFIELD, QUOTE, USERNAME, DOCVARIABLE (empty),
  CREATEDATE and TOC (rebuilt) print computed; INCLUDETEXT / HYPERLINK still saved. Not followed (not Word's default).
- Word on open (Range.Text before any print): DATE, TIME, SAVEDATE and IF already hold the new value in .rtf and .docx.
- \* MERGEFORMAT: the new text prints in the saved result's format (bold red "OLDi" -> bold red BOOKTEXT); without it in the
  field's own format (case j plain). The reader writes the computed text in the field's own run format either way (UNSUPPORTED).
- Code: WordFieldEvaluator.IsRecomputedAtPrint (the list above minus IF, plus a bare "{ bookmark }"; IF is left out: its value is
  the plain branch text, a saved IF result may hold links / pictures / nested fields / paragraphs, and Word updates IF on open); WordFieldStack.Finish computes those
  at the separator like a dirty field: a non-empty computed value replaces the saved result, None (source not in the document,
  or a lookup the first-open index cannot answer yet - UsedIncompleteIndex, the block is provisional and drawn again) keeps it.
  One place for every format, so GetText, search and the renderer agree.
- Block starts inside a result: .doc and .rtf replay the separator with the real lock state; the .docx open-field stacks now
  store a separated field as 'S' / 'L' locked / 'D' dirty (DocxBodyBlockScanner, index format 25), and WordFieldStack.Restore
  decides through the same Finish (counters off; a restored unlocked SEQ hides its result as at its separator), so a recomputed result that crosses blocks stays hidden in later blocks.
- Check: DocumentTextTest.CheckFieldStaleResult (--search): the four files, every kept / computed case, DATE / TIME / PRINTDATE
  computed, GetText = rendered text, search counts (no stale "OLDA" found). CheckFieldEmptyResult case Q now BOOKTEXT.
- Known limit: a lookup answered differently at the separator and at a later block start (first-open index) can show a
  result half saved / half computed until the provisional blocks are drawn again.
- Not covered: .docx / .rtf without document properties keep a SAVEDATE's saved text (Word prints its own save time).
- A note inside a recomputed result (2026-11-30): Word 16's note-in-field-v1.rtf.pdf prints case B (DATE, saved result
  "res{note B}ult") as the date, and lists notes i - iii = A, C, E: the note goes with the replaced result - no mark, not
  numbered, not listed. RTF: RtfFieldTracker.IsInReplacedResult; the index builder neither counts nor records such a note and
  the renderer drops it (RubyAndBulletFontFidelityTest.NoteInField). LibreOffice resolves {ootnote} in any destination
  (rtfdispatchdestination.cxx:265-317) and keeps it; Word is the reference here.
  .docx / .doc the same (Word 16 PDFs, GitHub run 46432339933: note-in-date-v1.docx / .doc print B as the date, notes
  i - iii = A, C, E): DocxBodyBlockScanner skips the reference (WordFieldStack.ReplacesSavedResult at the separator),
  DocBinaryNoteReferences.DropInReplacedResults renumbers at open (DocBinaryFields.IsInReplacedResult); the renderers
  already dropped the mark. Word itself drops such a note when it reads the .rtf (its .docx / .doc of note-in-field-v1
  have three notes), so the fixtures are Word's .docx with the note put back (scripts/make-note-in-date-fixture.py) and
  Word's .doc of a locked copy, unlocked before saving. RTF search / GetText no longer break the text at such a note.
  The folder search's no-index read (DocxQuickNoteScan) does not follow fields: a block holding both note references and
  field markup takes the index scanner's references (the second read, with field states), so its notes and marks equal
  today's path (RubyAndBulletFontFidelityTest: quick search on note-in-date-v1.docx lists i - iii = A, C, E).

## Document properties (2026-11-26)

`IWordWindowedDocument.ReadProperties()` returns a format-neutral `WordDocumentProperties` (title ... template, created /
modified / last printed, pages / words / characters / with spaces / lines / paragraphs, editing minutes) - read when the
host asks (the app's details dialog), from the small property part only; first paint is untouched.

- .docx / Flat OPC: docProps/core.xml + app.xml (`DocxDocumentProperties`), mapping as LibreOffice
  oox/source/docprop/docprophandler.cxx:224-243 (Characters = non-whitespace, CharactersWithSpaces = all) and 437-530.
- .doc: SummaryInformation PIDSI 0x02-0x10, 0x12 ([MS-OLEPS] 2.25.1) and DocumentSummaryInformation PIDDSI 0x02, 0x05,
  0x06, 0x0E, 0x0F, 0x11, 0x1B ([MS-OSHARED] PIDDSI table), both checked on learn.microsoft.com 2026-11-26; LibreOffice
  sfx2/source/doc/docinf.cxx:60-135, 182-186 reads the texts / dates / edit time only (not the counts).
- .rtf: the {\info} scan of RtfFieldProperties plus \nofpages / \nofcharsws. The RTF 1.5 spec (and LibreOffice
  rtfdispatchvalue.cxx:1465-1496) call \nofchars "with spaces" and \nofcharsws "without"; every Word-saved RTF in
  test-data has \nofcharsws > \nofchars and fields-v1.rtf matches fields-v1.docx's CharactersWithSpaces - Word wins:
  \nofchars = without spaces, \nofcharsws = with.
- .odt / .fodt: OdtDocumentMeta (already read at open) - ODF 1.3 part 3 4.3.2.6-4.3.2.18, row-count = lines (19.334);
  LibreOffice SfxDocumentMetaData.cxx:363-440.
- Dates: UTC when the file names a zone / FILETIME, wall-clock otherwise (RTF, zone-less ODF).
- Check: `--properties [files]` (DocumentPropertiesTest): fields-v1 .docx / .doc / .rtf agree; both samples read in
  0.7 ms (.doc) / 3.0 ms (.docx); 50 fixed-seed test-data files, 0 crashes, slowest 59 ms. Unverified: .odt / Flat OPC
  values against Word's dialog; the .doc revision ("1") differs from the .docx save ("2") as Word stored it.

### Web archive ::before / ::after drawn as real text (2026-11-26)

- Gap: the search (and GetText) found ::before / ::after strings, but the page drew them as CSS generated content, which is
  not DOM text: the app's highlighter (fastDocViewSearchHighlight.ts, marks the block HTML's text) could not mark them and a
  step to such a match showed nothing marked.
- Now the renderer (MarkupBlockRenderer.Redraw) draws each box as a span: `<span data-wa-gb="rule ids">string</span>` as the
  element's first content, `<span data-wa-ga="...">` as its last (only where the element starts / ends in the block, never on
  void elements). The page sheet styles the spans with the pseudo-element rules' declarations minus content
  (`.word-document [data-wa-gb~="N"] { ... }`, same cascade order); ::first-letter / ::first-line stay pseudo-elements on
  data-wa-pe. Quote keywords (open-quote...) stay CSS: an empty `<span data-wa-q="open-quote">` whose ::before draws the
  quote, so quotes are still not searched text. The content winner is the cascade's (specificity, order, !important);
  content:none / normal draws no box; content:"" draws an empty box (clearfix still clears).
- The shown text (search, GetText) puts the same strings at the same places: ::after text before the element's end tag,
  none for a hidden element's own ::after (was shown) and none on void elements; a hidden element still open at the block
  end no longer hides its ancestors' ::after text. Drawn text = shown text outside hidden elements (harness check).
- Copy: the spans are `user-select: none`; Chromium copies a page with real pseudo-elements without the generated text and
  the page copies the same (checked live against Chromium on the same markup). ::first-letter takes the span's first
  letter, as with a real ::before.
- The document's own data-wa-* attributes are dropped (the reader's markup only).
- Table parts (2026-11-29): Edge's print (headless, same markup) draws ::before / ::after of table / thead / tbody / tfoot / tr
  as anonymous table boxes (tr: a cell; row group: a row with a cell; table: its own row in body order, thead still on top,
  tfoot still last), and draws none for colgroup or a drop-down select, its optgroups and options. The HTML parser moves a span
  out of a table part, so the renderer draws the box span inside real row group / row / cell elements marked data-wa-cell
  (page sheet: no border, padding, background; baseline) - same places as the shown text, so they are searched and marked.
  colgroup / select / optgroup / option: no box and no shown text (MarkupBlockRenderer Node.HasBoxes). A listbox select
  (size > 1) does draw some in Edge; the reader drops select / option tags anyway (their text drawn as plain text).
- "<div/>" (2026-11-29): the HTML parser ignores the slash on a non-void HTML element, so Edge opens the div and the content
  after it is its child. MarkupBlockScanner.ParseTag (index, renderer and search alike) honours "/>" only on void, foreign
  (svg, math...) and namespaced (o:p, v:shape) names; unknown names and the names SVG shares (a, font, script, style, title:
  svg / math are not tracked, and there "/>" closes them) keep closing (in HTML context Edge would open them).
  Index format 21. Note: an unquoted value keeps the slash ("<div class=sc/>" is class "sc/" in Edge and here).
- Checks: --fidelity GeneratedBoxes (quotes, cascade none, clearfix, encoding, void, hidden ::after, drawn = shown) and the
  css-selectors expectations; app vitest fastDocViewSearchHighlight.test.ts; live vue-demo/playwright/generatedContentCheck.mjs
  (marks + Enter steps on ::before text, styles, copy vs Chromium, ::first-letter / ::first-line, clearfix);
  provisionalSearchCheck.mjs now checks the .current mark on the web archive too.
- Hidden text (2026-11-29): a drawn element that is display:none (sheet, inline, or a later-sibling rule decided in Redraw) gets
  `data-wa-hidden` on its start tag (its text stays in the DOM, as in Edge, unshown); the app's highlighter
  (fastDocViewSearchHighlight.ts) sets such elements aside while it finds the matches, so a hidden match is never marked and
  never shifts the numbering of the shown ones. A ::before / ::after rule's own display:none (cascaded over the pseudo-element's
  rules, !important first) draws no box and shows no text (Edge draws none); visibility:hidden / collapse keeps the span (its
  room) marked data-wa-hidden, and its text is not in the shown text (Chromium's Find skips invisible text). Checks: --fidelity
  GeneratedBoxes (display:none box, a later display wins it back, visibility box, drawn outside data-wa-hidden = shown), app
  vitest, live generatedContentCheck (count = marks, every mark shown, Enter on the shown match).
- Element visibility (2026-11-29): an element's own visibility:hidden / collapse (sheet cascaded, !important first; inline style
  wins otherwise) is drawn with its style (Edge keeps its room) and `data-wa-visibility="hidden"`; a child that sets visible is
  marked `data-wa-visibility="visible"`. Visibility is inherited (children, reopened elements of the next block, ::before /
  ::after boxes without their own), so the shown text and the app's highlighter both take a text's visibility from the nearest
  element that sets one. Evidence, headless Edge (Playwright channel msedge, window.find, 2026-11-29): "vishidden" and
  "viscollapse" not found, a visible child inside a hidden parent found. The same probe: window.find finds NO ::before text at
  all (visible or not) - searching generated text (drawn as spans) stays a product choice, not Edge's Find; a
  visibility:hidden box is never found in either.
- Content functions (2026-11-29, same probe, getComputedStyle(p,'::before').content): `counter(x) "HIGHSTR"` and `counters()`
  win over a lower rule's string; `attr(data-x) "HIGHA"` resolves to the attribute ("ATTRVALHIGHA"); an unknown function
  (`frob(1)`) is dropped at parse time and the lower string wins. Now: attr(name) is kept and read from the element when drawn
  (missing: ""); attr() with a type or fallback, counter(), counters(), url() and image functions keep the declaration winning but
  draw nothing (WebArchiveGeneratedContent.UnshownPart); a "/ alt" part is not drawn; anything else drops the declaration.
  counter-reset / counter-increment are not allowed properties, so counters stay unsupported (UNSUPPORTED-FEATURES).
  Checks: --mhtml WebArchiveSelectorsFidelityTest OwnVisibility / ContentFunctions, app vitest fastDocViewSearchHighlight.
- Per-file tab state (2026-11-29, app): TabState.fastDocViewFile (was fastDocViewPositionFile) keys every per-file field - the
  block position and the TOC's search / expanded headings / scroll; zoom and the TOC / notes pane layout stay per tab; the
  search query is never saved. The key is spelling-proof (fastDocViewFileKey.ts: slashes, case, . / .., the \\?\ prefix; 8.3
  short names are not expanded - the service has no canonical-path call). Another file drops the stale per-file fields at mount.
- Search start (2026-11-29, app): the first Enter re-anchors to the first match at or after the view's top block. The page
  restored the tab's saved block even when the tab had opened ANOTHER file (the demo opens its .doc sample first), so a web
  archive opened scrolled to block 1 and the first Enter landed on match 1. The saved position now carries its file
  (TabState.fastDocViewPositionFile, since renamed fastDocViewFile - above) and another file starts at the top. generatedContentCheck / searchCheck check that the file
  opens at its top and the exact match index after every Enter.

## Word in GitHub Actions, unactivated (2026-11-29)

Word automation runs on a GitHub Windows runner with Office installed by the Office Deployment Tool and
never activated (first probe: run 46310183700). OSPP showed
"No installed product keys detected", and every COM step passed: Word.Application start (1.9 s), Documents.Add,
SaveAs2 .docx, ExportAsFixedFormat PDF, Documents.Open of a test-data .docx, SaveAs2 PDF and .doc, Close, Quit
(each 0.1-0.8 s). The install (ProPlus2024Volume, Word only, PerpetualVL2024 channel) took 94 s.

- A question to Word: `scripts/ask-word.sh <script.ps1> [-Name value ...] [--file f ...]`. A run that stays open (`word-open.yml`, `scripts/word-open.ps1`)
  takes it over the branch `wip/word-queue` and answers with log, exit code and small files: the script's own time and some seconds, where a run of its own
  installed Word each time (111-127 s of 174-247 s). No run open: the script says so and how to start one (about 3 min); it closes after 40 min without an ask.
- Asks run one after the other, each in a clean work folder with Word as installed, up to 5 minutes (`--limit`). `--at <branch>` for the files of a pushed
  branch, `--harness '<mode>'` for the files a harness mode writes. Asks and answers are public. Files over 2 MB (8 MB together) are named, not sent.
- A script that can open a dialog holds the shared Word until its limit, for every session (`DisplayAlerts = 0` does not stop them all). Seen 2026-12-28: `Selection.TypeBackspace` over
  selected table cells never came back (the dialog itself was not seen; three asks stopped at their limit). Leave such a call out, and give a new script a short `--limit`.
- Each runner is a fresh install, so every run is inside Office's first-use grace period; this was not
  tested past that (not needed on CI).
- Only COM automation was tested; running Word's own UI unactivated was not.

## LibreOffice in GitHub Actions (2026-11-29)

Headless LibreOffice runs on both GitHub runners. Probe: `.github/workflows/libreoffice-probe.yml` (run 46314796106),
private profile, SAL_DISABLE_PRINTERLIST / SAL_DISABLE_DEFAULTPRINTER set, 52288.docx converted to pdf, odt and doc:

| Runner | Install | Version | pdf | odt | doc |
|---|---|---|---|---|---|
| windows-latest (choco libreoffice-fresh) | 101 s | 26.8.3.1 | 3.6 s (first start) | 1.0 s | 0.9 s |
| ubuntu-latest (apt libreoffice-writer) | 20 s | 26.2.7.3 | 0.6 s | 0.9 s | <1 s |

- Long LibreOffice runs (reference PDFs, conversions of many fixtures) go here; Linux installs fastest. Note the two
  runners give different LibreOffice versions; pin one (or install a fixed version) when outputs are compared.

## Quick search: bookmark text and list labels with field states (2026-11-30)

The no-index read (`WordDocumentQuickSearch`) fell back to today's path for a field reading a bookmark's text (REF) or a
block's list label / list context (REF \n / \r / \w, LISTNUM context). The second read (index scanner alongside, the
whole part prescanned) now answers both as the finished index does: the prescan keeps deflate checkpoints
(`DocxRandomAccessIndexBuilder.DefaultCheckpointSpanBytes`) and REF's text is read from the bookmark's block over them
(`DocxWindowedDocument.BookmarkTextIn`, shared with the opened document); the list label / context is the scanner's
own `BlockListLabelIds` / `ListLabels` (the index's labels). STYLEREF (the scanner's per-block style ids, the found
block's plain text read back) and NOTEREF (the first note of the bookmark's block, numbered by the scanner's section
rules) followed the same day: no field lookup sends a file the full way any more.
Local check: `--quick-search` over word-fields, word-lists, word-notes, libreoffice (1,710 files): 0 differences.

## Paged view: research and design (2026-11-30, not implemented)

[docs/paged-view/PAGED-VIEW-DESIGN.md](docs/paged-view/PAGED-VIEW-DESIGN.md): reject Paged.js and
take specific ideas (and ideas from `pagedjs/fragmentainers`); our own Chromium multicol measurer
(1.0-1.6 ms/page measured); pages shown by clipping, not DOM splitting; forced page starts as exact
segments, saved page breaks as approximate anchors; footnote fixpoint per page; nested multicol for
continuous column sections; no HarfBuzz. Research behind it is in the same folder (LibreOffice
source citations, Paged.js source/issues, Chromium experiments). Open: approval of a
whole-document background pass (it departs from "windowed, always"), Q1-Q18.

## Paged view data for .docx: sections, saved page breaks, pagination attributes (2026-11-30)

The .docx side of [docs/paged-view/PAGINATION-CONTRACT.md](docs/paged-view/PAGINATION-CONTRACT.md); the flow view does not
use any of it. Harness: `--paged-docx [files]` (DocxPagedViewDataTest, also in the default run).

- **Sections** (DocxBodyBlockScanner, index pass): every w:sectPr now gives a whole `WordDocumentSection` (w:sectPr
  describes the section that ENDS there; the body-level one the last), kept in the index as a table of distinct layouts
  plus one id per section, and listed through `FromSectionEnds(lastBlocks, layouts)`. Read as LibreOffice's writerfilter
  does: w:pgSz w / h as stored (a landscape page stores its turned size; w:orient is only a flag: DomainMapper.cxx:822-838,
  2864-2882), Letter when absent; w:pgMar header / footer (852-857); w:cols (SectionColumnHandler.cxx:45-73,
  DomainMapper.cxx:2912-2950: equalWidth → num columns `space` apart; otherwise one column per w:col, of which we keep the
  count and the average w:col spacing; num 1 = no columns); w:type (ST_SectionMark) with LibreOffice's Word rules
  (PropertyMap.cxx:1663-1696): none → nextPage, nextColumn → nextPage in compatibility mode 15+ / the first section /
  without columns / with another column count than the section before, continuous → nextPage when the orientation
  changes; w:bidi (DomainMapper.cxx:2208-2213), w:titlePg (2558-2563), w:pgNumType w:start (1447-1449). Columns are not
  balanced with settings w:compat w:noColumnBalance (SettingsTable.cxx:418-419) or in the last section (PropertyMap.cxx:903,
  `GetNoColumnBalance() || GetIsLastSectionGroup()`). The section-child tags are classified only inside a w:sectPr (w:bidi
  is also a frequent pPr child), so the hot path compares nothing more than before. Sections that start a new page no
  longer merge: the 87 MB sample lists 412 sections (was 205 merged by width); the widths per block are the same.
- **Saved page breaks**: every w:lastRenderedPageBreak of the body (ECMA-376 17.3.3.13) inside paragraphs, tables and
  content controls, not inside w:txbxContent, is a `WordDocumentPageAnchor`: its block, whether none of the block's text
  (w:t) came before it (in a table: none of the table's text), and PageIndex = its position + 1 (the page it starts; the
  first page has no anchor). Stored as Elias-Fano blocks + one bit each; DocxWindowedDocument implements
  IWordDocumentWithPageAnchors (while an on-demand index builds: the anchors found so far). LibreOffice ignores the element
  (no dmapper handler, docs/paged-view/research-libreoffice-pagination.md §6); the HTML still skips it.
- **Attributes** (DocxStyleCascade.ResolvePagination, cached per table style / conditions / paragraph style): w:keepNext,
  w:keepLines, w:pageBreakBefore, w:widowControl through docDefaults → table style → style chain → numbering level → direct
  pPr, as LibreOffice reads them (DomainMapper.cxx:1817-1825, 2075-2081). Widow control is on unless a layer turns it off
  (LibreOffice gives the Word import's defaults widows / orphans 2: StyleSheetTable.cxx:2138-2141). Not written on text-box
  paragraphs. Rows: w:cantSplit → data-cant-split (TablePropertiesHandler.cxx:149-155); data-header-row on the leading
  w:tblHeader rows only (DomainMapperTableManager.cxx:234-269: a header row after a non-header row does not repeat, an
  explicit tblHeader="0" on the first row beats the table style), or on the first row when the table style's first-row part
  has tblHeader and the first-row look is on (DomainMapperTableHandler.cxx:461-467). LibreOffice's 10-row cut-off for
  repeated headers (HEADER_ROW_LIMIT_FOR_MSO_WORKAROUND) is its own workaround, not Word's, and is not copied.
- **w:br w:type="column"** is now `<span class="column-break"></span>` (was `<br>`); the flow view's sheet makes it a block
  that ends the line and draws nothing (`.column-break { display: block; }`).
- Sidecar format version 27. Index of the 87 MB sample: 73.6 KB, of which sections 6.9 KB and 2,779 page anchors 3.0 KB
  (`--compact-report`); 2,138 of the anchors are at a block start.
- Speed (87 MB body sample, `--profile-index`, base 4b69e95 vs this change, interleaved): full index build 1679 / 1789 /
  1758 ms before, 1592 / 1499 / 1626 ms after; body scanner alone 239 / 295 / 209 ms before, 210 / 219 / 332 ms after - no
  measurable change. Cold open + whole index through the sidecar path (`--paged-docx`): 3430 / 2173 / 1985 ms (the first
  run includes JIT and a cold page cache).
- From memory, not verified: that Word itself treats an absent w:widowControl as on (ECMA-376 says an absent property is
  not applied; we follow LibreOffice's import default), and whether Word honours pageBreakBefore inside a table cell (the
  attribute is written there; the paginator decides).
## Paged view data for RTF: sections, pagination attributes, column breaks (2026-11-30; RTF index format 29)

What the paginator gets from an .rtf (docs/paged-view/PAGINATION-CONTRACT.md). Facts from the RTF 1.5 spec ("Section Formatting
Properties", "Paragraph Formatting Properties", "Table Definitions", "Special Characters") and LibreOffice
`sw/source/writerfilter/rtftok` / `dmapper` (master, read 2026-11-30); none from memory.

- **Sections.** Each closed section stores, beside its width and margins, eight values (`RtfRandomAccessIndex.SectionLayouts`,
  stride 8, +1 encoding, 0 = not known): page width / height, column count / spacing, flags (break type, line between columns,
  `\rtlsect`, `\titlepg`, `\nocolbal`), header / footer distance, restarted page number. `RtfRandomAccessIndex.Sections()` builds the list
  through `WordDocumentPageSetup.FromSectionEnds(lastBlocks, layouts)`, so a section starting a new page is never merged.
  A partial (first-open) index closes the open section with the values in effect so far, as for widths.
  - Page height: `\paperh` (document, default 15840) is the default of `\pghsxn`; `\sectd` resets to it (spec; LibreOffice
    rtfdispatchvalue.cxx:1285-1294 PAPERH sets the default and the current section, PGHSXN the current one).
  - Orientation: `\landscape` / `\lndscpsxn` only set pgSz orient (rtfdispatchflag.cxx:1213-1228); the sizes stay as
    `\paperw` / `\paperh` / `\pgwsxn` / `\pghsxn` give them (DomainMapper.cxx:2863-2883 inserts Width, IsLandscape and
    Height unchanged). Word writes the turned size, so nothing is swapped and the flag is not stored.
  - Columns: `\colsN` (default 1), `\colsxN` (default 720), `\linebetcol` (rtfdispatchvalue.cxx:1261-1270,
    rtfdispatchflag.cxx:1304-1307); the document's `\nocolbal` ("Don't balance columns", spec) turns balancing off in every
    section (`IsColumnBalanceOff`; rtfdispatchflag.cxx:1291-1292 -> settings noColumnBalance, applied to each columned
    section in PropertyMap.cxx:903-904). Per-column widths (`\colno` / `\colw` / `\colsr`) are not stored (the section type has
    no field for them).
  - Break type: `\sbknone` / `\sbkcol` / `\sbkpage` / `\sbkeven` / `\sbkodd` -> Continuous / NextColumn / NextPage /
    EvenPage / OddPage (rtfdispatchflag.cxx:338-352 -> ST_SectionMark); `\sbkpage` is the spec's default and what `\sectd`
    restores, so an RTF section is never `Unknown`. LibreOffice's own adjustments are layout rules left to the paginator:
    a `\sbknone` before the first `\sect` is ignored (rtfdispatchsymbol.cxx:561-567, tdf#158983), a column break with no or
    other columns becomes a page break and a continuous section changing orientation a new page (PropertyMap.cxx:1662-1696).
  - Direction: `\rtlsect` / `\ltrsect` (rtfdispatchflag.cxx:652-658, which also ends the run type, as `\rtlpar` does: the
    parser now does the same).
  - Title page: `\titlepg` (rtfdispatchflag.cxx:881-884). Header / footer distance: `\headeryN` / `\footeryN`, section
    properties with the spec default 720 (LibreOffice puts them in the current section's pgMar only,
    rtfdispatchvalue.cxx:1357-1366, so `\sectd` resets them).
  - Page numbers: `\pgnrestart` restarts at `\pgnstartsN` (spec, default 1), `\pgncont` continues (the default).
    LibreOffice reads `\pgnrestart` as a restart at 1 and never reads `\pgnstarts` (rtfdispatchflag.cxx:1309-1312; PGNSTARTS
    only in rtftokenizer.cxx:1185) - Word, which writes both, is the reference. The document-level `\pgnstart` is not read.
- **Paragraph attributes** on top-level paragraphs (blocks): `\keepn` -> `data-keep-next`, `\keep` -> `data-keep-lines`,
  `\pagebb` -> `data-page-break-before`, widow control off -> `data-widow-control="0"` (rtfdispatchflag.cxx:513-531,
  636-641). Widow control is the paragraph's `\widctlpar` / `\nowidctlpar`, else the document's `\widowctrl`
  (rtfdispatchflag.cxx:1301-1302 -> settings widowControl -> SettingsTable.cxx:775-780 sets the default paragraph style's
  widows / orphans to 2), else **off**: the spec's `\widctlpar` "override[s] the absence of the document-level
  \widowctrl". The flags live in the group state (`RtfParagraphKeep`), carried over `\par` and reset by `\pard` like every
  paragraph property. They are not read from the style sheet: "if a paragraph style is specified, style properties must
  be specified with the paragraph" (spec, `\sN`), and Word writes them so; the reader resolves no other paragraph property
  from styles either. Paragraphs inside a cell carry none (LibreOffice drops `\keep` inside a table,
  rtfdispatchflag.cxx:513-515; the row is kept by `\trkeep`).
- `\pagebb` used to draw a `span.page-break` (dashed rule) before the paragraph; it is now the attribute only (a span as
  well would break twice in the paged view). The flow view no longer draws a rule there, as it never did for .docx
  `w:pageBreakBefore` or .doc sprmPFPageBreakBefore; `\page` still draws `span.page-break`.
- **Rows:** `\trkeep` -> `data-cant-split`, `\trhdr` -> `data-header-row` on the row's `tr` (rtfdispatchflag.cxx:850-860;
  spec: "assumed to be off unless the control word is present"), reset by `\trowd`, kept in the parser snapshot with
  the row definition. A nested row definition's flags are not read.
- **Breaks:** `\column` -> `<span class="column-break"></span>` (it drew nothing before). LibreOffice sends a column break
  only when the section has columns, else a page break (rtfdispatchsymbol.cxx:520-540); the contract leaves that to the
  paginator.
- **No saved page breaks:** RTF has no `w:lastRenderedPageBreak` equivalent LibreOffice reads, so RTF does not implement
  `IWordDocumentWithPageAnchors`.

Index format 29 (sidecars of 28 are rebuilt): section layouts, `\widowctrl` in the header tables, the paragraph keep byte in
the group state and the row flags in the parser snapshot. Harness: `--paged-rtf` (`RtfPagedViewDataTest`: every section
field, continuous / page / even / odd / column starts, merging, attributes direct and as Word writes styled paragraphs,
widow control default off / on, column-break span, in memory, cold sidecar, cached sidecar and partial index).

Measured (Linux container on a shared CPU; 6 alternating runs of `--rtf-profile` against the build before this change, on the
synthetic 300,000-block RTF of 23 MB): sidecar cold open 548-863 ms (median 632) against 595-804 ms (median 698) before; the
parser alone 159-279 ms against 174-237 ms - no regression beyond the noise. RTF HTML grows by `data-widow-control="0"` on
the body paragraphs of files without `\widowctrl`. `--corpus` over the 761 .rtf of test-data: 0 crashes; 25 control words
fewer in the ignored-by-design set (431 -> 406, now read); the 3 unhandled form-field words (`\fftypetxt`, `\ffhps`,
`\ffhaslistbox`) were unhandled before too.

## Paged view data for RTF: headers, footers, page number format (2026-11-30; RTF index format 30)

What the paged view gets for RTF headers and footers (docs/paged-view/PAGINATION-CONTRACT.md §4-§5). Facts from the RTF 1.5 spec
("Headers and Footers", "Document Formatting Properties", "Section Formatting Properties" > Page Numbers, "Special Characters")
and LibreOffice `sw/source/writerfilter/rtftok` / `dmapper` (master, read 2026-11-30); none from memory.

- **Stories.** The index pass still skips each `{\header}` `{\headerl}` `{\headerr}` `{\headerf}` `{\footer}` `{\footerl}`
  `{\footerr}` `{\footerf}` group of the main text (they are LibreOffice DESTINATION words, rtftokenizer.cxx:608-611 / 682-685),
  but now keeps its byte range (after the destination word, up to its closing brace) and the parser snapshot there, interned
  (`RtfHeaderFooterTable`, as note blocks keep theirs). LibreOffice does the same: it records the group's position and parses it
  later as a substream (rtfdispatchdestination.cxx:201-262, rtfdocumentimpl.cxx:381-412, 780-786). A story id is its place in
  the file + 1; groups in a footnote, text box or any other destination are not stories.
- **Per section.** A section's groups are the ones read between its start and its `\sect` (Word writes them after `\sectd`);
  LibreOffice resolves them at the section end and clears its per-section flags there (rtfdocumentimpl.cxx:780-821). Ids:
  default (odd pages) = `\headerr`, else `\header` ("Header on all pages"); even = `\headerl`, else `\header`; first =
  `\headerf`; footers alike. A slot the section leaves empty is the previous section's ("If no headers or footers are defined
  for a given section, the headers and footers from the previous section (if any) are used", spec), slot by slot as
  LibreOffice links each one (dmapper PropertyMap.cxx:1036-1147 copies right / left / first of the previous page style
  separately; :2170-2180 unlinks only the slot the section defines). The first group of a kind in a section counts (LibreOffice:
  the first `\header` / `\footer` / `\headerf` / `\footerf`, rtfdispatchdestination.cxx:215-252). A section without blocks
  passes its stories on. Stored as 6 ids per section; different ids keep sections apart (`HasSameLayout`).
- **`\facingp`** -> `HasEvenAndOddHeaders` (rtfdocumentimpl.cxx:2356-2358 -> settings evenAndOddHeaders). `\titlepg` was already
  `HasTitlePage`.
- **Page number format:** `\pgndec` / `\pgnucrm` / `\pgnlcrm` / `\pgnucltr` / `\pgnlcltr` -> null / upperRoman / lowerRoman /
  upperLetter / lowerLetter (spec; rtfdispatchflag.cxx:1314-1352 -> pgNumType fmt), a section property reset by `\sectd`
  (`SectionLayouts` stride 8 -> 9). The other `\pgn*` formats of RTF 1.7+ are tokenized but not applied by LibreOffice
  (rtfdispatchflag.cxx:868-870 for `\pgnbidia` / `b`) and their spec (1.9.1) is not readable here: decimal. RTF has no
  Hebrew page-number word (none in the spec or rtftokenizer.cxx:1154-1196).
- **Render:** `RtfWindowedDocument.RenderHeaderFooter(id)` restores the story's snapshot and parses only its bytes with the block
  renderer (`RtfBlockHtmlRenderer.RenderStory`): paragraphs and rows in order, fields from an idle tracker, so PAGE / NUMPAGES /
  SECTION are `WordFieldEvaluator.PlaceholderHtml` (`data-field`, `data-format` from `\*`). `\chpgn` ("Current page number (as in
  headers)") is a PAGE placeholder (LibreOffice inserts a PAGE field, rtfdispatchsymbol.cxx:606-613), in the body too, where it
  drew nothing before. Pictures get ids `hf{id}:{n}` (`ReadPicture` parses the story again for that one). 32 stories cached;
  while an on-demand index builds, the last story found is not cached. Measured: a story of a 1.3 MB file reads 27 bytes.

Index format 30 (sidecars of 29 are rebuilt). Harness: `--headers-rtf` (`RtfHeadersFootersTest`: `\header` alone, `\headerl` /
`\headerr` with `\facingp`, `\titlepg` + `\headerf` / `\footerf`, two sections with only `\footer` overridden, a table row in a
header, PAGE (`\* roman`) / NUMPAGES / `\chpgn` placeholders, the five formats and `\sectd`, in memory / cold sidecar / cached sidecar
/ partial index, bytes read per story, and every test-data RTF with a header group: 77 files, 69 with stories, 218 stories
rendered, 0 failures; the 8 others have no blocks or their groups sit inside broken groups of fuzzed files).

Measured (shared CPU; 5 alternating runs of `--skip-synthetic --rtf 300000` against the build before this change): in-memory cold
open median 630 ms (600-791) against 617 ms (566-736); sidecar cold open median 708 ms (592-904) against 824 ms (640-858);
reopen 51-112 ms against 50-101 ms - noise. `--corpus` over the 761 .rtf of test-data: 0 crashes (31 unknown-signature files
fail with InvalidDataException as before).

## Paged view data: .odt / .fodt (2026-11-30)

The library side of [docs/paged-view/PAGINATION-CONTRACT.md](docs/paged-view/PAGINATION-CONTRACT.md) for OpenDocument
text. Index-time and per-block only; the flow view is unchanged except one CSS rule (below). ODF facts from OASIS ODF 1.3
part 3, LibreOffice behaviour from its source (xmloff, sw/source/filter/xml, sw/source/core).

**Sections** (`OdtPageSetup`, `OdtBodyBlockScanner.NoteBlockStart`, ODT index format 28):
- A master page's page layout gives the whole section: fo:page-width / fo:page-height (20.215-20.216) as written - a
  landscape page stores its turned size, style:print-orientation (20.333) is a flag apart (LO PageMasterStyleMap.cxx:48-53,
  Writer keeps IsLandscape in SID_ATTR_PAGE, unomap1.cxx:554); margins as before; style:writing-mode rl-tb / rl = right to
  left (PageMasterStyleMap.cxx:102); style:columns (17.12) fo:column-count (0 = 1) and fo:column-gap, else the first
  style:column's fo:end-indent + the second's fo:start-indent; style:column-sep (17.14) present and not style:style="none" =
  a separator (XMLTextColumnsContext.cxx:45-47, 211-221, 265-268, 328). Page columns are never balanced: balance is a
  section attribute only (RES_COLUMNBALANCE, sectfrm.cxx:1538 / 2349 / 2486; section map txtprmap.cxx:1014), so
  `IsColumnBalanceOff` = true for a page with columns.
- Header / footer: in ODF the header sits inside the page's top margin and pushes the body down. With a style:header child
  on the master page (16.10; style:display is not read by LO, XMLTextHeaderFooterContext.cxx:49) the page's fo:margin-top is
  the paper's top to the header = Word's header distance (`HeaderDistanceTwips`), and the body starts below the header frame,
  whose height is fo:min-height or svg:height of style:header-style's style:header-footer-properties (20.212.2) = LO's
  HeaderHeight directly (PageMasterStyleMap.cxx:167-168), the spacing fo:margin-bottom included (hffrm.cxx:114-123 subtract
  it from the frame's height). So `TopMarginTwips` = fo:margin-top + that height: Word's model (body top), the inverse of
  LO's Word import (writerfilter PropertyMap.cxx:1153-1159: page top margin = w:header, header height = w:top - w:header).
  The same at the bottom with style:footer. The header's real height (content taller than the minimum) is not known here.
  `HasTitlePage`: style:header-first / style:footer-first or the loext: ones (XMLTextMasterPageContext.cxx:224-231).
- A block whose paragraph / table style names a master page starts a section with `Start = NextPage`; style:page-number
  (20.328: only with a master page; "auto" = continue; a number, 0 included, restarts: xmlbahdl.cxx:927-942,
  atrfrm.cxx:831-840) gives `PageNumberStart`.
- text:section (5.4) stays transparent for blocks; its "section" style's style:section-properties (txtprmap.cxx:998-1018:
  style:columns, text:dont-balance-text-columns, style:writing-mode with "page" = the page's, fo:margin-left / -right) lay
  out its blocks: a `Continuous` section from its first block, and the layout around it comes back, `Continuous`, at the
  block after it. Nested sections compose outermost first: indents add up (narrower text, column start moved), the innermost
  section with more than one column gives the columns (a one-column section flows in the columns around it), the innermost
  writing mode wins. A section without its own layout (no style) changes nothing. Only changes are recorded.
- The ODT index stores every field (one varint column each); the old five section arrays are gone.

**Saved page starts** (`IWordDocumentWithPageAnchors` on `OdtWindowedDocument`): text:soft-page-break (5.6) between
blocks (office:text, a list item, a section, an index body) anchors the next block at its start; inside a paragraph, or in a
table (before a row, or in a split row's cell) it anchors that block, not at its start. Still never in the HTML (renderer
and search skip it). `PageIndex` is the page's zero-based number: LO writes no soft break on the first page nor on a page a
hard break started (sw/source/core/layout/softpagebreak.cxx:41-42, :93 `!IsPageBreak(true)`), so the scan also counts the
hard page starts as Writer's SwFlowFrame::IsPageBreak does (flowfrm.cxx:1304-1351): fo:break-before page, the previous
block's fo:break-after page, or a page description (a master page). A block with both a hard start and a soft break is one
page. Not counted (hints only): blank pages for even / odd starts, LO's TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK compat
setting (a column break outside columns, flowfrm.cxx:1330-1336), hidden paragraphs. Index format 28 stores them (blocks and
page numbers delta-coded, the at-start flags).

**Pagination attributes** (`OdtStyleCascade.PaginationOf`, through the parents and the default style; top-level blocks only,
not in text boxes or table cells):
- fo:keep-with-next always (20.201; paragraphs always / auto, txtprhdl.cxx:1430-1433; tables always / true too,
  xmlimpit.cxx:692-708) -> `data-keep-next` on a paragraph or table.
- A paragraph's fo:keep-together always (20.200; ParaSplit false, prhdlfac.cxx:377-381) -> `data-keep-lines`; a table's
  style:may-break-between-rows false (20.319; RES_LAYOUT_SPLIT, xmlitemm.cxx:99, xmlimpit.cxx:857-873) -> `data-keep-lines`
  on the table (kept whole).
- fo:widows (20.228) and fo:orphans (20.214) both at most 1 -> `data-widow-control="0"`. Where no style sets them Writer's
  pool default is 0 (sw/source/core/bastyp/init.cxx:368-369), so a file without them (no default style values) is off, as in
  Writer. Orphans count only above 1 (widorp.cxx:342-344). Only one of the two off: the attribute is not written (the
  contract has one switch; the CSS default 2 / 2 stays) - decided, documented in UNSUPPORTED-FEATURES.md.
- Breaks: fo:break-before and fo:break-after are one item in LO (txtprmap.cxx:388-389 both map to BreakType; tables
  xmlitemm.cxx:58-60 RES_BREAK), so a style that sets one replaces an inherited other; values auto / column / page, even-page
  and odd-page as page (breakhdl.cxx:31-72, 118-141; xmlithlp.cxx:297-305). break-before page -> `data-page-break-before`
  (replaces the old `span.page-break` before the paragraph; never on a block that names a master page - its section starts
  the page, one break not two); break-before column -> `<span class="column-break"></span>` before the element;
  break-after page / column -> a `span.page-break` / `span.column-break` after the element's closing tag, inside the block's
  HTML (the next block is not known when a block renders; the paginator breaks before the span, so the next block starts the
  page or column).
- Table rows: style:table-row-properties fo:keep-together (or style:keep-together) always / false (RES_ROW_SPLIT false,
  xmlitemm.cxx:184-185, xmlimpit.cxx:857-873) -> `data-cant-split`; rows inside table:table-header-rows (9.1.7: repeated on
  every page) -> `data-header-row`.
- The flow view kept its dashed rule for a page break before: `.word-document [data-page-break-before]:not(table)::before`
  draws it at the paragraph's top (WordDocumentHtmlStylesheet.cs); the paged view's measurer stylesheet should hide it. A
  table with a page break before draws no rule (a ::before inside a table makes an anonymous cell).
- The index's style sections keep these properties and style:master-page-name (the renderer on a reopen needs them).

**Measured** (cold sidecar index pass, `--compact-report`, before / after built side by side, runs interleaved on a shared
4-core Linux container, so noisy): synthetic 200,013-block .odt (35 MB content.xml), 8 runs each: before 1695-2700 ms,
median 1977; after 1837-2906 ms, median 2009 (+1.6 %, inside the noise). testODT-TIKA-6000.odt (3.9 MB, the biggest .odt
in test-data, 749 blocks), 3 runs each: before 94 / 173 / 102 ms, after 135 / 118 / 118 ms. Sidecar +107 bytes (synthetic),
+183 bytes (TIKA). The per-block cost added is one cached dictionary lookup (PaginationOf) next to the MasterPageNameOf one
that was already there.

Facts from memory (not verified): none of the above; the ODF section numbers are from the OASIS ODF 1.3 part 3 HTML.
## Paged view data: .doc (2026-11-30, branch paged-view)

What the .doc reader gives the paginator (docs/paged-view/PAGINATION-CONTRACT.md). The flow view ignores it.

- **Sections** (`DocBinarySectionTable.LayoutOf`, read by the index pass from each Sepx, kept in the index - format 14,
  `DocBinaryBlockIndex.SectionLayouts`; a reopen reads no Sepx): paper height sprmSYaPage 0xB020 (default 15840, [MS-DOC]
  2.6.4); columns sprmSCcolumns 0x500B (count - 1, at most 43: LibreOffice ww8par6.cxx:994-999 clamps to 44 columns),
  sprmSDxaColumns 0x900C (spacing; -1 when absent - Word 97-2002 write it only when not the default, [MS-DOC] note 157),
  sprmSLBetween 0x3019 (separator); sprmSBkc 0x3009 (SBkcOperand 0 continuous, 1 new column, 2 new page - the default -,
  3 even, 4 odd); sprmSFBiDi 0x3228, sprmSFTitlePage 0x300A; sprmSDyaHdrTop / Bottom 0xB017 / 0xB018 (default 720,
  LibreOffice ww8par6.cxx:1198-1199); sprmSFPgnRestart 0x3011 with sprmSPgnStart97 0x501C or the 32-bit sprmSPgnStart
  0x7044 (start ignored without the restart, default 0 - [MS-DOC]; ww8par6.cxx:1123-1125, ww8par.cxx:4391-4392).
- **Orientation:** sprmSBOrientation is not needed. A landscape section stores its turned size in xaPage / yaPage;
  LibreOffice reads them as they are (ww8par6.cxx:1097-1100, 519-522) and the orientation only flags the page
  (ww8par6.cxx:1094, 517). Checked on apache-poi/53379.doc (landscape sections 15840 x 12240).
- **Break type:** [MS-DOC] words sprmSBkc as the break that "terminates the section", but the value is how the section
  starts after the previous one: LibreOffice ww8par6.cxx:963-976 reads each section's bkc as the break before it and
  ignores the first section's (followed: the first section starts a new page). As LibreOffice (ww8par6.cxx:1127-1133), a
  first section with an even-page break and no restart numbers its first page 2 (tdf119232_startEvenPage.doc).
- Sections now merge only when the later one is continuous with the same layout (`WordDocumentSection.HasSameLayout`):
  samples/dor-hamelaktim-shabbat.doc has 426 sections (319 before, when same-width sections merged).
- **Pagination attributes** (`DocBinaryParagraphPagination`): sprmPFKeepFollow 0x2406 → data-keep-next, sprmPFKeep 0x2405
  → data-keep-lines, sprmPFWidowControl 0x2431 = 0 → data-widow-control="0", sprmPFPageBreakBefore 0x2407 →
  data-page-break-before. Bit 0 of the Bool8, as LibreOffice (ww8par6.cxx:5415-5433, 5482-5505). Resolved in
  ResolveParagraph's order: STSH base chain (cached per style), the list level's grpprlPapx, the PAPX, a fast-saved
  Prm. Widow control is on by default ([MS-DOC] 2.6.2; LibreOffice gives a base style without the sprm widows / orphans 2,
  ww8par2.cxx:3760-3764 via PostStyle :3868-3872). Read only when a block is rendered (the index pass does not pay for it);
  not on paragraphs in table rows or text boxes ([MS-DOC] note 148: Word ignores keep in a table).
- **Rows:** sprmTFCantSplit 0x3466 → data-cant-split on the row's `<tr>`; sprmTFCantSplit90 0x3403 is ignored by Word
  2002+ ([MS-DOC] 2.6.3 notes 150-153) and by LibreOffice (ww8par2.cxx:1620-1636 maps only 0x3466), except in a Word 6/95
  file, where it is the translated Word 6 sprmTFCantSplit (185) and the only one (LibreOffice ignores that one too).
  sprmTTableHeader 0x3404 → data-header-row; [MS-DOC] counts it only in a table's leading run of header rows, which the
  paginator applies (it sees consecutive rows).
- **Breaks:** a 0x0C is a section mark when a PlcfSed CP follows it (each section's start or the last one's end:
  `DocBinarySectionTable.ReadBoundaryCps`), as LibreOffice tells them apart (ww8par.cxx:4094-4108); any other 0x0C in the
  body renders `<span class="page-break"></span>` at its place. A 0x0C always ends its block (DocBinaryBlockScanner), so
  the marker is the block's last child and the text after the break starts the next block. 0x0E renders
  `<span class="column-break"></span>` (a column break in a one-column section is a page break - ww8par.cxx:3522-3525 -
  which the paginator decides). Neither in table rows (Word ignores both there: ww8par.cxx:3442-3444 #i1909, :3526) nor in
  text boxes or notes. For the paginator: the block ending at a 0x0C is the first part of a paragraph split at the break,
  so its bottom margin should not be laid out at the new page's top.
- **Saved page breaks:** .doc keeps none Word reads. FibRgFcLcb97 fcPgdMotherOldOld / fcBkdMotherOldOld (and the
  footnote / endnote ones) are deprecated page layout / text-flow break caches: written only by Word 97, ignored by Word
  2000 and later ([MS-DOC] 2.5.6 notes 29-38); fcPlcfPgdFtn is undefined. LibreOffice does not read them. No anchors.
- Not read: columns of their own widths (sprmSFEvenlySpaced 0, sprmSDxaColWidth / sprmSDxaColSpacing: laid out evenly),
  a column-balance setting (`IsColumnBalanceOff` stays false).
- Check: `FastDocView.Tests -- --paged-doc [folder]` (the folder: a dump of each .doc's sections and attribute counts, how
  the fixtures were found in test-data). Cold index of samples/dor-hamelaktim-shabbat.doc (40 MB, 106,442 blocks), runs
  1 / 2 / 3 of a process, base vs this change alternated on a shared machine: base 1725-2127 / 753-972 / 649-705 ms, now
  1385-2033 / 895-1193 / 616-935 ms - no change beyond the noise (the Sepx reads moved from the first `Sections` call into
  the index pass). `--corpus` over the 597 .doc files of test-data: 0 raw exceptions.

## Paged view: .doc headers, footers and page number format (2026-11-30, branch paged-view; index format 15)

`DocBinaryWindowedDocument` implements `IWordDocumentWithHeadersFooters` (docs/paged-view/PAGINATION-CONTRACT.md §4).

- **Stories** (`DocBinaryHeaderStories`): the header document follows the footnotes, ccpHdd characters; Plcfhdd
  (FibRgFcLcb97 pair 11, LibreOffice ww8scan.cxx:6032 read order) holds only CPs, one per story start ([MS-DOC] 2.8.22;
  the second-to-last CP ends the last story, the last is ignored). A non-empty story ends with a guard paragraph mark that
  is not part of it ([MS-DOC] 2.3.3); LibreOffice reads a story only when its length is at least 2 and its start lies below
  ccpHdd, and reads length - 1 characters (ww8par.cxx:2440-2444, 2496-2500, 2435). Unsorted CPs end the PLC (TruncToSortedRange).
- **Word 97+ order** ([MS-DOC] 2.3.3): six separator stories (footnote / endnote separator, continuation separator,
  continuation notice), then six per section: even header, odd header, even footer, odd footer, first header, first footer.
  LibreOffice reads story nI + (section + 1) * 6 (ww8par.cxx:2499, ww8par6.cxx:1259). Story id = Plcfhdd story number -
  separators + 1: one id per story, stable, read back without a table. HeaderDefault = odd, HeaderEven = even, HeaderFirst =
  first (likewise footers).
- **Which count, and inheritance:** Word 97+: odd and first always, even only with Dop fFacingPages (ww8par6.cxx:1237-1250).
  An empty story uses the previous section's of that type, none in the first section ([MS-DOC] 2.3.3; ww8par6.cxx:1252-1270,
  ww8par.cxx:2566-2567 CopyPageDescHdFt). A story LibreOffice cannot read (length 1, a start outside the header document) is
  treated the same. Resolved per story type at index time, so every id is final: forcepoint50-rows-1.doc inherits its first
  header / footer from section 1 and section 3's footers from section 2. A first-page story is kept without
  sprmSFTitlePage: Word stores it in a section that does not show it, for a later title-page section to inherit
  (ww8par.cxx:2508-2511; fdo56513.doc, fdo77844.doc); the paginator uses it only with a title page.
- **Word 6/95 and 1/2** store only the stories present: the Dop's grpfIhdt (bits 8-15 of its first word,
  ww8scan.cxx:7648) has a bit per separator story stored, a section's sprmSGprfIhdt (Word 6 sprm 153, Word 2 sprm 128;
  ww8par6.cxx:1236-1237) a bit per header / footer story it has, in the same order (bit 0x01 even header ... 0x20 first
  footer, ww8scan.hxx:1592-1597); the stories follow one another (WW8PLCF_HdFt GetTextPos / UpdateIndex,
  ww8scan.cxx:7495-7581). A story the section does not name is none; one shorter than 2 is the previous section's
  (ww8par.cxx:2492-2496, 2566-2567). Sprm 153 now translates to the Word 97 sprmSGprfIhdt 0x3014 (sprmids.hxx:65, 201),
  which a Word 97 file's Sepx is never read for (LibreOffice reads it for eVer <= eWW7 only). Checked on
  apache-poi/Word6_sections2.doc and apache-poi/word2.doc.
- **HasEvenAndOddHeaders** = Dop fFacingPages, bit 0 of the Dop's first word ([MS-DOC] 2.7.2 DopBase: "whether even and odd
  pages have different headers and footers"; LibreOffice ww8scan.cxx:7643, ww8par.cxx:4318-4319 shares left / right
  headers without it). The same word in Word 6/95 and 1/2 Dops (LibreOffice reads every version with one WW8Dop).
- **Page number format:** sprmSNfcPgn 0x300E, an 8-bit MSONFC ([MS-DOC] 2.6.4; [MS-OSHARED] 2.2.1.3) → the ST_NumberFormat
  name Word saves for the code (`DocBinaryListDefinitions.NumberFormatName`, 45 hebrew1, 47 hebrew2 ...); decimal and the
  non-counting bullet / none are null ([MS-DOC] note 158 allows falling back). LibreOffice keeps only 0-4 and turns any
  other code into decimal (ww8par6.cxx:982-985, the table at :857-861); Word prints its other formats, so the whole MSONFC
  is kept. In test-data only apache-poi/parentinvguid.doc sets it (lowerRoman, section 2).
- **Index:** each section layout carries the six ids (varints) and the format name (a string list after the layouts);
  FormatVersion 15. Sections now also differ by their stories: samples/dor-hamelaktim-shabbat.doc has 983 sections (426
  before - its chapters have their own headers), 760 distinct stories.
- **RenderHeaderFooter(id)** reads only the story's CP range (`DocBinaryParagraphHtmlRenderer.RenderStory`, the text-box
  story path at depth 0): paragraphs as the body draws them, table rows through RenderRow, the story's own fields (header
  PlcFld pair 17; PAGE / NUMPAGES as placeholders), inline pictures, floating pictures and shapes from PlcSpaHdr
  (`HeaderDrawings`, anchors counted from the header story: `FloatingAnchorBase`), text boxes from the header text-box
  story. Laid out at the text width of the first section that uses the story. The last 32 stories are cached. Not done:
  list labels in headers (the index counts body lists only - a numbered header paragraph shows no label), STYLEREF in a
  header looks from the section's first block, not the page's.
- **Check:** `FastDocView.Tests -- --headers-doc [folder | file]` (a folder: a dump of every .doc's ids and story texts,
  how the fixtures were found; a file: every story's HTML). 15 fixture checks (DiffFirstPageHeadFoot, first-header-footer,
  testWORD_2006ml, forcepoint50-rows-1, fdo56513, fdo77844, PageSpecificHeadFoot, Bug44431, header_image, test-fields,
  parentinvguid, Word6_sections2, word2), cold index = sidecar (sections and story HTML) on 4 files. samples: the 760
  stories render in 133-183 ms all together (about 0.2 ms a story). Cold index of samples/dor-hamelaktim-shabbat.doc,
  runs 1 / 2 / 3 of a process, base and this change alternated 6 times on a shared, loaded machine (load average 10-14 on 4 cores): base 1298-2546 /
  572-1908 / 603-1374 ms, now 1447-3082 / 652-1153 / 624-953 ms - no difference beyond the noise (two small reads at open:
  Plcfhdd and the Dop's first word). The header scan rendered every story a section uses, in the 597 .doc files of test-data, without an
  exception; `--corpus` over them: 0 raw exceptions.

## Paged view: the windowed paginator (2026-11-30, branch paged-view)

`paged-view/` (framework-free TypeScript, README there) implements docs/paged-view/PAGED-VIEW-DESIGN.md over the data of
docs/paged-view/PAGINATION-CONTRACT.md (.docx / .doc / .rtf / .odt sections above).

- **Windowed:** only pages near the viewport are measured (6 pages per pass) and only those are mounted (2-3 in the DOM).
  Blocks come through a bounded LRU (4,000 blocks) in windows of at most 200. Unmeasured parts of the document are gaps of
  estimated pages, from the index weights. A far jump measures from a restart point near the target (a section that starts
  a page, a saved page break at a block start, else the target block). Runs join where a page start (block + text offset)
  is the same in both, and the run measured from earlier wins. No whole-document pass; the only background work is the
  on-demand index scan (positions only), as the flow view does.
- **Measurer:** Chromium multicol, one column = one page body. Orphans, widows, avoid and row splits are Chromium's
  (research-chromium-multicol.md). A block cut by a page gets its text offset by binary search with one Range: per table
  row, and per cell when the row itself is split. Its y0 comes from the same character in a probe laid out whole.
- **Display = replay:** a page is a page-body-sized multicol box holding its blocks from its start, the first one pulled
  up by y0. It is clipped vertically, so it shows exactly what was measured (`verifyMountedPages`). Wide content runs into
  the margin. Zoom is a transform.
- **Footnotes:** a pass ends at the first page with a footnote reference. That page is laid out again at body height minus
  (separator + its notes), at most 6 times; of the layouts whose notes fit, the tallest body wins. The body keeps 5 %
  (.docx) or 20 % (other formats) of the page (LibreOffice ftnfrm.cxx:2721-2724). When the notes cannot fit, the last
  reference's line moves to the next page unless it is the page's first line (txtftn.cxx:867-919). The note bodies are the
  ones the block window already carries. Not yet: a note split across pages, endnotes, EachPage restarts.
  (Since: split notes and endnotes are built; EachPage restarts too, 2026-12-01 - the page relabels its footnote
  references and note marks from the section's rule, IWordDocumentWithNoteNumbering, .docx / .doc only;
  `paged-view/playwright/footnoteNumbersCheck.mjs`. Limits: the rule is read at the first block of a paged section, which
  merges consecutive sections of the same page layout; the page is measured with the library's labels and drawn with the
  page's own, so a much wider label can rewrap a line. Seen on each-page-overflow-v1.docx: LibreOffice keeps all four
  references on page 1 and continues their notes; we move the last two reference lines to page 2 - a footnote-layout
  difference to look at next.)
- **Measured** (Linux container, Chromium 158 headless, `node paged-view/playwright/pagedViewCheck.mjs samples/…`):
  - first page incl. open: .docx 0.5-0.65 s, .doc 0.3-0.45 s;
  - 30 screens scrolled: 30 pages measured in 70-125 ms (2-4 ms/page);
  - a jump to the middle of the 123,007-block .docx: pages shown in 0.3-0.6 s;
  - zoom 1.6: 3-15 ms;
  - JS heap 10-15 MB.
- **Since (same day):**
  - **Headers / footers:** every format's stories (PAGINATION-CONTRACT.md §4), the story per page (first / even / default),
    a taller header pushing the body down.
  - **Page numbers:** section restarts and number formats (decimal, roman, letters, hebrew1 / hebrew2). PAGE / NUMPAGES /
    SECTIONPAGES / SECTION / PAGEREF and TOC / index / TOA page numbers are filled from the page index.
  - **Blank pages** before an odd / even section start that lands on the wrong side.
  - **Repeated table header rows** (.docx / .odt one-block tables).
  - **Footnotes:** continued across pages.
  - **Endnotes** after the text (`withEndnotes`).
  - **Host layout hook** `decorate` (the app's tabs / equations / shapes).
  - **Window:** everything goes through the host element's document / window.
  - **App:** the Pages view button in FastDocViewPage (KleiKodeshProject `FastDocViewPagedView.vue`); live check
    `vue-demo/playwright/pagesViewCheck.mjs`.
- **Estimated:** page numbers stay estimates (≈) where pages before them are not measured (windowed: no whole-document pass).
- **Still not done:** unequal column widths, page-relative floats and frames,
  repeated header rows of .doc / .rtf tables (rows are separate blocks there), a page-field number's width changing a break.

## Headers and footers for .docx: story ids, page number format, stories rendered on their own (2026-11-30, branch paged-view)

The .docx side of docs/paged-view/PAGINATION-CONTRACT.md §4-§5. Harness: `--headers-docx [files]` (DocxHeadersFootersTest);
the corpus audit now renders every story a document's sections name and reads back their pictures.

- **References** (DocxBodyBlockScanner, index pass): w:headerReference / w:footerReference inside a w:sectPr (classified only
  there, like the other section children). w:type default / first / even picks the slot (ECMA-376 17.10.5 / 17.10.2,
  ST_HdrFtr); a reference without w:type, or with an unknown one, is ignored as LibreOffice's tokenizer does (writerfilter
  ooxml/Handler.cxx:175-230 keeps type 0, which OOXMLDocumentImpl.cxx:440-484 resolveHeader / resolveFooter skip; the schema
  makes the attribute required). The r:id is resolved through document.xml.rels alone, read on the first reference
  (`DocxDocumentParts.HeaderFooterPartOf`; the other relationship maps stay deferred), by id as LibreOffice does (getSubStream).
  Each distinct part is one story, numbered 1, 2, … in order of first reference (two ids naming one part: one story). An id
  naming no part is a blank story (0) that still breaks the link (LibreOffice clears link-to-previous once a reference is read:
  DomainMapper_Impl.cxx:4535-4548).
- **Linked to previous**: a type the section leaves out is the previous section's of the same type; in the first section it
  is none. [MS-OI29500] 2.1.298 b (headerReference) and 2.1.295 b (footerReference): Word inherits the odd (default) one from
  the previous section's odd one, where the standard says even; 2.1.299 b (titlePg): for every section after the first a
  title page without its own first header uses the previous section's first header, where the standard says blank; 2.1.294 b
  (evenAndOddHeaders): a missing header beyond the first section is the previous section's. So every type is inherited as a
  reference whether or not this section shows it (a first header carries on through sections without w:titlePg).
  LibreOffice copies the same per type (PropertyMap.cxx:1033-1147 copyHeaderFooter / CopyLastHeaderFooter), but only into
  page styles that show it (its page-style model); the per-page choice (contract §4: First with w:titlePg, Even with even-and-odd)
  does that part here. Sections whose stories differ no longer merge (HasSameLayout compares Headers): the 87 MB sample lists
  1,236 sections (was 412), each with its own header parts (1,021 stories).
- **w:pgNumType w:fmt** → `PageNumberFormat`, the ST_NumberFormat name as written; absent or decimal → null (Word's default
  for an absent fmt is decimal: [MS-OI29500] 2.1.219 c). LibreOffice DomainMapper.cxx:1451-1457 (CT_PageNumber_fmt).
- **settings.xml w:evenAndOddHeaders** (CT_OnOff) → `DocxCompatibilitySettings.HasEvenAndOddHeaders` →
  `IWordDocumentWithHeadersFooters.HasEvenAndOddHeaders`; LibreOffice SettingsTable.cxx:282-283. [MS-OI29500] 2.1.294 a / 2.1.299 a
  (Word decides odd / even from the section's page number start) is the paginator's business.
- **Index**: format version 28. Each section layout carries its page number format (an index into a small string table) and
  its six story ids; the story → part table is stored after the section rules. The sample's sidecar: 109.9 KB (was 73.6 KB),
  of which sections 43.2 KB (was 6.9 KB: 1,021 distinct layouts now, because the header ids differ).
- **Rendering** (`DocxWindowedDocument.RenderHeaderFooter(id)`): reads only that part (ReadPartBytes, a few KB), collapses
  drawings to their layout as body blocks and notes are (DocxDrawingStripper), parses it (malformed: what precedes the first
  error), and renders each top-level child with the body's renderer: a renderer per story whose hyperlinks, pictures, charts /
  diagrams and picture sizes resolve through the story's own .rels (a picture id is `x:<part>#<r:id>`, which `ReadPicture`
  already accepts for any part document.xml.rels names); list labels from a fresh labeller (counted within the story); border
  groups and deleted paragraph marks across the story's paragraphs; floats hoisted as in the body; text boxes and shapes as in
  the body. The field context is the body's (document properties, bookmarks), with no current block: PAGE / NUMPAGES / SECTION /
  SECTIONPAGES / PAGEREF come out as field-page-placeholder spans (data-field, data-format), STYLEREF and other page-dependent
  fields keep their saved result. The text column is the first section showing the story. Cached per id (bounded at 1 M
  characters; not cached when a field used the incomplete index; dropped when the index completes).
- **Measured** (sample, 87 MB body, 1,021 stories; loaded machine, 4 cores, load 9-13): story 1 rendered in 4.4-4.9 ms
  (557 characters), a cached one in 0.01 ms; the synthetic header with a picture, a link and a text box in 35 ms cold (JIT).
  Full index build (`--profile-index`, base 77d71ab vs this change, interleaved): 1980 / 1870 / 2219 ms before,
  1968 / 2311 / 1977 ms after; cold open + whole index (`--paged-docx`): 4704 / 2563 / 2141 and 4257 / 2748 / 1956 ms before,
  4406 / 2088 / 2065 and 4465 / 2566 / 2189 ms after - within the noise of the shared machine.
- Not done (UNSUPPORTED-FEATURES.md): a list in a header counts within its story only; a field spanning two of a header's
  paragraphs is not carried across; Word 2003 XML keeps its headers inside w:sectPr (w:hdr / w:ftr) and gets none.
- From memory, not verified: that Word numbers a list in a header on its own (not continuing the body's list).
- **Not yet (planned):** headers / footers, PAGE / NUMPAGES / PAGEREF values (page numbers are estimated, marked ≈, until
  the run reaches the document's start), blank pages for odd / even starts and double breaks, repeated table header rows,
  unequal column widths, page-relative floats. The app's Vue wrapper (vue-frontend, KitveiHakodesh) is not in this repo.

## Headers, footers and page fields: .odt / .fodt (2026-11-30, branch paged-view; ODT index format 29)

The ODF side of [docs/paged-view/PAGINATION-CONTRACT.md](docs/paged-view/PAGINATION-CONTRACT.md) §4-§5:
`OdtWindowedDocument` implements `IWordDocumentWithHeadersFooters`. Check: `--headers-odt` (OdtHeadersFootersTest, fixtures
v1 in code: .odt and .fodt, each opened in memory, from a stream, on demand, as a cold sidecar and from the cached sidecar -
all identical); `--headers-odt <list|folder>` renders every section's stories of a corpus.

**Stories** (`OdtPageSetup.Collector`, `OdtHeaderFooterStories`): every style:header / style:header-left /
style:header-first / style:footer / style:footer-left / style:footer-first child of a style:master-page (ODF 1.3 part 3
16.10-16.13), loext:header-first / loext:footer-first too (LibreOffice before ODF 1.3: XMLTextMasterPageContext.cxx:224-231,
written by XMLTextMasterPageExport.cxx:167-178), is a story, numbered 1, 2, ... in document order over all master pages.
The index pass numbers them while it reads the page layouts (no extra pass); `RenderHeaderFooter` numbers them the same way
when the paged view first asks for one. Which ones a master page uses follows LibreOffice's import:
- the first style:header only (m_bHeaderInserted, XMLTextMasterPageContext.cxx:202-215); a -left / -first one only after its
  style:header / style:footer (:216-233);
- a header with no child element is switched off (XMLTextHeaderFooterContext.cxx:182-187), and a -left / -first one then
  inserts nothing (:53-89, bOn false). style:display on style:header is not read (:49, "beware of fdo#72850"): kept so, as the
  page setup already did. The header distance / body top (2026-11-30, "Paged view data: .odt / .fodt") now follow the same
  rule: an empty `<style:header/>` gives no header distance;
- `HeaderEven` = style:header-left (it un-shares the content, :58-68), `HeaderFirst` = style:header-first (FirstIsShared off,
  :70-82); without one they are the header itself. `HasTitlePage` = a first-page story differs from the default one. A -left /
  -first one with style:display="false" is the content LibreOffice keeps while the header is shared: its export writes
  display="false" exactly then (XMLTextMasterPageExport.cxx:157-178), so it counts as shared (LibreOffice's import ignores
  the attribute and would un-share; following the writer's meaning shows what Writer showed before the save);
- ODF has no link to the previous section: a master page defines its stories, so a section's set is final as read.
  `Sections` (text:section ones included) carry their master page's set; sections with different sets do not merge.
- `HasEvenAndOddHeaders` = some section's even story differs from its default one.

**Page number format** (`OdtPageNumberFormat.SectionFormat`): the page layout's style:num-format + style:num-letter-sync
(style:page-layout-properties; PageMasterStyleMap.cxx:50-51 NumberingType) read as LibreOffice reads them (xmluconv.cxx:652-711:
"1 a A i I", letter sync = the repeating aa, bb; any other value a numbering provider identifier, unknown = Arabic; "" = no
number, PageMasterPropHdl.cxx:121 with bNumberNone) and named as LibreOffice's Word export names the same type
(docxattributeoutput.cxx:7855-7951 lcl_ConvertNumberingType, w:pgNumType w:fmt :7975): `lowerRoman`, `upperRoman`,
`lowerLetter` / `upperLetter` (letter sync or not - Word has no a..z, aa..az form), `hebrew1` (NUMBER_HEBREW), `hebrew2`
(CHARS_HEBREW), `arabicAbjad`, `arabicAlpha`, `none`, the CJK / Korean / Thai / Russian names, `decimalZero`, ...; null for
decimal, for no attribute (Writer's page default is Arabic) and for a type the export names nothing (decimal there too).
LibreOffice's export swaps iroha / irohaFullWidth (:7896-7897); here the names match the types.

**Page fields** (`OdtBlockHtmlRenderer`, body and stories alike):
- text:page-number -> `<span class="field-page-placeholder" title="PAGE" data-field="PAGE">saved text</span>`, the field's own
  style:num-format as `data-format` (Arabic, roman, ROMAN, alphabetic, ALPHABETIC, Hebrew1, Hebrew2, Ordinal, CardText,
  OrdText - the `\*` names WordFieldFormat formats); without one LibreOffice uses the page style's format and writes no
  attribute (txtflde.cxx:2644-2648 PAGE_DESCRIPTOR), so there is none. text:select-page previous / next and a
  text:page-adjust offset (txtfldi.cxx:807-823: the number of another page) have no placeholder form in the contract: their
  saved text stays, as before.
- text:page-count -> NUMPAGES the same way.
- text:bookmark-ref / text:reference-ref with text:reference-format "page" -> PAGEREF `data-bookmark` = text:ref-name,
  `data-format="Arabic"` (LibreOffice prints the plain number: reffld.cxx:675-700, RefFieldFormat::Page); "as-page-style" ->
  PAGEREF without a format (the target page's own, same lines). Still inside the link to the target. `FindBookmark` finds
  bookmarks and reference marks alike.
- text:sequence-ref / text:note-ref by page (a sequence reference's default format) -> PAGEREF with `data-block` = the
  target's block (the index's U+0001-prefixed targets are not bookmark names); a target not known yet keeps the saved text,
  and while an on-demand index is still scanning the block is provisional (re-rendered), as for the other references.
- The placeholder's text is the saved text ("#" when there is none), not "#" as in .docx: the flow view keeps showing what
  LibreOffice printed last (in the dotted placeholder frame), and search, which reads the saved bytes, still finds exactly
  what is shown. The paged view replaces the text.
- Table of contents (and other index) page numbers are literal text in ODF's text:index-body: left as saved.

**Rendering a story** (`RenderHeaderFooter`): read on first use, never at open: a package's styles.xml through the same
filter stream the index pass uses (list styles and style:style elements cut from the bytes, dropped), only
office:master-styles built as a tree; a .fodt's automatic / master style sections cut by the byte search of
`OdtFlatPageSetupReader` (now also `TryReadStyleSections`), else the head up to office:body through the filter. The stories
of a document are kept (master pages are few and small); the rendered HTML is cached for the last 16. The story's
paragraphs, tables, lists and sections go through the body's block renderer and cascade: that cascade already holds
styles.xml's office:styles and its automatic styles (cut by the filter stream into the indexing cascade, kept in the index's
style sections) and content.xml's automatic styles. LibreOffice names styles.xml's automatic styles with an "M" prefix
(xmloff impastpl.cxx:350-353, MP1 / MT1 ...) when it writes styles.xml apart from content.xml, so they never clash; a flat
file has one automatic-styles section. Width: the text width of the first section showing the story. Fields other than page
fields show their saved text in a story (no body position to compute a chapter or sequence from).

**Measured**: cold one-go sidecar index of a synthetic 300,013-block .odt (1.3 MB zipped), 11 runs per process, two processes
each, before / after built side by side on the shared 4-core container: before medians 2095 / 1959 ms, after 2050 / 1849 ms
(noise); the 54 MB .fodt: before median 499 ms, after 504 ms. The index pass does no more work than numbering the stories
while it already visits the master pages. First story request on the 54 MB .fodt (no stories: the head searched) 14 ms,
on the .odt 2 ms. Corpus (test-data, 1,848 .odt / .fodt / .ott): 1,837 open, 11 clear errors, 0 crashes; 202 files with
stories (398), 21 with even-page ones, 175 page placeholders in the stories and first windows.

Not done (UNSUPPORTED-FEATURES.md, "Paged view data, ODF gaps"): pictures stored inline (office:binary-data) in a .fodt's
header (their ids name body blocks); a master page's style:next-style-name (LibreOffice's "First Page" followed by "Default
Page Style": the section keeps the first master page's stories and layout for every page); style:page-usage (left / right
pages only); style:is-first-page-header-enabled / -footer-enabled false; numbered list labels in a story (a nested list's
bullet only); a master page without style:page-layout-name (its stories are not attached: the default page's are).

Sources: LibreOffice lines from the lo-core checkout (xmloff/source/text, xmloff/source/style, xmloff/source/core,
sw/source/core/fields, sw/source/filter/ww8), read for this change. Not checked against the spec text here: the ODF section
numbers 16.10-16.13 (as the page setup code already cited them) and 19.500 for style:num-format (from the task brief); the
values style:num-format takes are LibreOffice's (xmluconv.cxx), which is what decides here.
## Index: mc:Fallback after mc:Choice not followed (2026-11-30)

Word saves a text box twice: the mc:Choice drawing (wps) and an mc:Fallback VML copy with the same paragraphs. The
renderer and the search show the Choice (DocxBlockHtmlRenderer.ChosenAlternative; DocxSearchTextScanner skips the
Fallback), but DocxBodyBlockScanner followed both, so SEQ counters, note numbers and bookmarks counted the copy too:
LibreOffice's tdf146984_anchorInShape.docx (captions saved as 1 1 2 2 3 3) rendered "Figure 5" in a window started at
the third box while the search and GetText read "Figure 3". The scanner now skips fields, note references and bookmarks
in an mc:Fallback that follows an mc:Choice (a Fallback without a Choice is still read). Index format 27. The quick
search's note scan defers to the index scanner for a block with notes and a Fallback. Check:
WordFieldsFidelityTest.DocxCountersSkipFallback (fails before: windows 2 1 5). LibreOffice does the same: once a Choice is
taken the Fallback is ignored (sw/source/writerfilter/ooxml/OOXMLFastContextHandler.cxx:119-155, prepareMceContext).


## Paged view: merged cells crossing a page (2026-12-01; PAGED_LAYOUT_VERSION 3)

- A page that starts inside a table also searches the cells of earlier rows whose row span reaches the page's first row
  and goes on in that column (LibreOffice tabfrm.cxx:1517-1539, GetLayoutRowSpan 6669-6681: the merged cell continues on
  the follow page). Such a row is never "whole", so the repeated-header path (repeatHeaderRows, which drops the rows before
  the page's row) cannot drop the merged cell. Spans count inside their own row group (HTML rowspan rules); only the
  block's own table is searched (nested tables are text of their cell).
- Checked live (playwright/breaksCheck.mjs, PAGED_FULL_TEXT=1) on test-data/paged-tables/rowspan-*-v1.docx
  (make-rowspan-fixtures.py) against LibreOffice's PDF: every line of the merged cell appears once, none lost or doubled.
- The checker now clips by the page body: lines of a cut block above the body top (hidden) were counted as shown.
- Differences left (LibreOffice): a "can't split" row group joined by a merged cell moves as one to the next page in
  Chromium; LibreOffice breaks between its rows and splits the merged cell (rowspan-cant-split-header-v1: LO page 1 ends
  at M14). Moving break-inside: avoid from the row to its non-spanning cells makes Chromium paint the merged cell's
  continuation on both columns, so it is not used. Header rows are not repeated on a page that starts inside a cut row
  or a continuing merged cell (LibreOffice repeats them, tabfrm.cxx:1470).

## Paged view: PAGEREF to a paragraph cut by a page; page fields refreshed (2026-12-01)

- numberAtBlock gives the page where the block starts: a page starting inside it (offset > 0, or a table page that repeats
  its header rows) is its continuation. Before, a PAGEREF to a paragraph running from page 2 onto page 3 showed 3.
  test-data/paged-fields/pageref-split-paragraph-v1.docx (make-pageref-fixtures.py): 2, as LibreOffice's PDF.
- Fields that read other pages (NUMPAGES, SECTIONPAGES, PAGEREF) are filled again on shown pages whenever the layout
  changes (passes, total pages, completeness), not only when the page's own number changes.
- A bookmark inside a paragraph still counts as the paragraph's start page (the offset is not resolved yet).

## Format 27: .txt anchors at block starts (2026-12-02)

A piece end is rarely a span point when the scanner holds the line it is in (Torat Emet rule tags are worked out per line:
`IsAtSpanPoint` needs `_lineBytes` empty), so a Torat Emet book with rule tags kept anchor 0 only: 429 of 494 books of
256 KB+ (380 of 426 MB) in the Torat Emet library, and every block read rescanned the book from its start (HavAll.txt,
2.6 MB: 170-310 ms per first read in a region). Now the builder asks the scanner for a span point at the first block start
past each span (`WantSpanPoint` / `TakeSpanPoint`: taken between two units, the same state a piece cut there leaves) and
the rescan reads no further than the next anchor. HavAll.txt: 1 -> 40 anchors, first read in a region 1-31 ms; no book left
with too few anchors; the index stays ~0.1-0.3% of the file. Checks: full harness, --torat-unit, --torat-interleave, the
--torat-emet sample (failures identical block for block to the base), every block of the 120 largest books read forward vs
backward (resumed from anchors): 0 of 799,308 differ.

Interleave sources for a search host (`IndexesOnDemand = false`): a complete alignment (loaded from its sidecar) left each
source's on-demand index unfinished - never saved, so every open rebuilt it and reads deep into a source scanned from its
start. Open now finishes each source's index once (saved; later opens load it). The reader (on demand) is unchanged.

## Format 28: Torat Emet .txt anchors every 16 KB (2026-12-02)

With anchors fixed (27) a Torat Emet first read in a region still cost 12-36 ms: its rescan runs the display rules on every
line (~2 MB/s). Past the first span (which stays a full 64 KB: the page header rule in CarryRuleTags holds there only), a
Torat Emet book now takes an anchor at the first block start past every 16 KB (`ToratEmetAnchorSpanBytes`); the scanner
takes several span points per fed piece (`WantSpanPoints(from, step)` / `TakeSpanPoints`). HavAll.txt: 40 -> 153 anchors,
reads 2-10 ms, index 2.7 -> 3.1 KB. Folder search (1,549 Torat Emet files): first text 0.48-0.50 -> 0.32-0.40 s.
Tried and dropped: 4x denser .doc spans (32K chars: index +18%, reads not faster - a .doc block costs 3-15 ms to render
even next to the last) and 512 KB .docx checkpoints (index 2.2x, index pass 5 -> 23 s, reads not faster).
Measured warm: a reopen with a kept sidecar costs ~1 ms; the 50-60 ms first open / first read were the process's JIT.

## Paged view: go to an empty page; first-page header on a leading break (2026-12-02)

- goToPage on an empty page (from page breaks or an odd / even start) scrolls to that page's own place in the strip: it
  shares its start with the page after it, so the anchor landed on that next page. blank-header-v1.docx (pages: text,
  empty, text), PAGED_GO_TO in breaksCheck.mjs: page 2 now shows 2 (before: 3).
- first-page-blank-v1.docx (make-first-page-blank-fixture.py): a document opening with a page break and "different first
  page" shows the first-page header on page 1 and the running header after, as LibreOffice's PDF. Two breaks in one
  paragraph at the start make one empty page in LibreOffice and here too.
- Not reproduced: empty pages lost after a footnote page before a paper change. A LibreOffice-made test file gave the same
  pages with or without the footnote; LibreOffice drops an empty paragraph that holds only a section break on .docx import
  (DomainMapper.cxx:4861-4869), so its page count there is not Word's. Needs a Word-made file.

## Paged view: header rows repeated over a cut row (2026-12-02; PAGED_LAYOUT_VERSION 4)

- A page that starts inside a table row cut by the page before (or inside a merged cell running on), after the table's
  header rows, repeats them on top, as LibreOffice over a follow flow row (SwTabFrame::Split, tabfrm.cxx:1470). The start
  is repeatsHeader with y0 > 0; buildFlow (repeatHeaderOverCut) puts a copy of the table with only its header rows
  (.paged-repeated-header, ids / names removed, its columns held at the table's: `alignColumns`) above div.paged-cut-rest (flow-root, overflow-y clip) holding the block
  shifted up by y0, so the part shown on the page before is clipped under the header.
- The copy is not the block's text: textNodes, the measurer's rows / leaves and footnote references, and the view's
  footnote numbering skip it; probeTop measures the plain block.
- Checked live against LibreOffice's PDF: long-row-header-v1 (one row over three pages) starts pages at L1 / L51 / L101 with
  the header on each, every line once; rowspan-break-header-v1 page 3 "HeadA HeadB M26", rowspan-whole-row-header-v1
  page 3 "HeadA HeadB M20" (LibreOffice M20 too). Break counts and footnote numbers unchanged.
- breaksCheck.mjs: lines under the repeated header (clipped by .paged-cut-rest, its piece on the same page) are not counted;
  PAGED_EVAL prints a DOM expression's value.

## Sections with their own footnote rule are not merged (2026-12-02)

- Adjacent sections of the same page layout merged (FromSectionEnds / FromSectionStarts), so a continuous section that
  restarts footnotes on each page lost its rule: the paged view asks FootnoteRuleAt(section.FirstBlockIndex) and got the
  first section's. Now they stay apart when their footnote rules differ (.docx SectionFootnoteRules, .doc PlcfSed rules).
- restart-in-merged-section-v1.docx (make-restart-in-merged-section-fixture.py): section 1 continuous, a continuous break
  on page 2 starts section 2 with numRestart eachPage. Paged view: page 1 "1,2", page 2 "3,1", page 3 "1,2" (before:
  page 3 "2,3"). ECMA-376 17.11.19 numRestart eachPage: numbering restarts on each page of the section. LibreOffice has one
  document-wide footnote numbering (its PDF restarts on every page, section 1 too), so it is no reference here; page 2's
  "3,1" (section 1's note continuous, section 2's first note 1) is not checked against Word yet.
- Harness: --note-numbering RunDocxRestartInContinuousSection.

## Paged view: mirrored margins (.docx w:mirrorMargins) (2026-12-02)

- settings.xml w:mirrorMargins (ECMA-376 17.15.1.57): LibreOffice reads it (SettingsTable.cxx:338-339) and makes the page
  style mirrored (writerfilter PropertyMap.cxx:1919-1921; even pages swap LeftMargin / RightMargin, 1558-1571).
  DocxCompatibilitySettings.HasMirrorMargins, IWordDocumentWithPageSides; page-sections carries hasMirrorMargins on every
  section. The paged view draws an even page's body, header / footer and notes at pageWidth - bodyLeft - bodyWidth; the
  width and the layout do not change. A page whose number changes parity is built again (pageKey).
- test-data/paged-sides/mirror-margins-v1.docx (left 1 in, right 2.5 in): text at 72 / 180 / 72 pt on pages 1-3, as
  LibreOffice's PDF. Harness --paged-docx MirrorMargins.
- .doc: Dop fMirrorMargins, bit 0x20 of the Dop's byte 6 in every version (LibreOffice ww8scan.cxx:7673; ww8par.cxx:4313-4316
  mirrors the page style; it also mirrors for doptypography f2on1, not read here). mirror-margins-v1.doc (LibreOffice's save
  of the .docx): 72 / 180 / 72 pt, as LibreOffice's PDF of the .doc. Harness --paged-docx checks both and a file without it.
- RTF: \margmirror → settings mirrorMargins (LibreOffice rtfdispatchflag.cxx:1294-1296), kept in the index (RTF index format
  31). mirror-margins-v1.rtf (LibreOffice's save): 72 / 180 / 72 pt, as LibreOffice's PDF of it; the harness also reopens it
  from the saved index.
- ODT (2026-12-02, .odt index format 31): style:page-usage="mirrored" on the default master page's style:page-layout (ODF 1.3
  part 3 19.505). LibreOffice writes it for w:mirrorMargins (mirror-margins-v1.odt, its save of the .docx). Document-wide, like
  Word's setting (a mirrored layout of another master page is not read); kept in the index, reopened from it in the harness.
  Page vertical alignment has no ODT form: LibreOffice's save of vertical-alignment-v2.docx keeps none.

## Paged view: long tables with repeated header rows; PAGEREF to a bookmark inside a paragraph (2026-12-02; PAGED_LAYOUT_VERSION 5)

- A page starting at a whole row under repeated header rows removed the rows shown before, so the next page's start was
  counted in the shortened table's text: many-rows-header-v1.docx (150 rows) restarted at R1 on page 3 and its page starts
  alternated forever. The rows are now hidden (tr.paged-row-shown-before, display none): offsets count the whole block, and
  footnote ordinals and the host's search-mark occurrences (nth mark of the block) stay the same on every page.
- PagedLayout.calibrate skips passes that end inside the block they start in: pages inside one long table weigh nothing,
  so weightPerPage fell to 0 and measurePass's block range (pages x weight per page) never grew - an endless loop on the
  table's last page.
- many-rows-header-v1: 4 pages, the header on each, every row once (pages start at R1 / R48 / R95 / R142; LibreOffice
  R1 / R49 / R97 / R145 - row heights differ by the fonts here).
- PAGEREF: numberAtBookmark finds the bookmark's span.bookmark marker in the block (every reader writes one), counts the
  text before it as the measurer counts page starts and takes the page holding that offset.
  pageref-bookmark-inside-v1.docx: 3, as LibreOffice (before: 2, the paragraph's first page).

## Paged view: vertical alignment of a section's text (.docx w:vAlign) (2026-12-02; .docx index format 30)

- w:vAlign (ECMA-376 17.6.23 ST_VerticalJc) → WordDocumentSection.VerticalAlignment (Top / Center / Bottom / Justified),
  kept in the .docx index layout flags (bits 4-5). LibreOffice reads it (DomainMapper.cxx:3340-3360) but its PDF of
  vertical-alignment-v2.docx puts every page's text at the top, so Word's PDF (word-pdf.yml) is the reference.
- The paged view moves a centred / bottom page's body down by the room under its text (half of it to centre): the text's
  height is its lines and boxes in the page's column plus the last paragraph's space after; an empty paragraph that only
  holds the section's settings (hr.section-break) does not count (Word ends "Bottom text" at the bottom margin with that
  paragraph after it). Measured once the page is in the strip (the next frame when it is filled first).
- vertical-alignment-v2.docx vs Word's PDF (glyph tops): centred 372.2 / Word 371.3 pt, bottom 696.2 / 695.3, a top page
  72.8 / 72.1 (the same 0.7-0.9 pt line-top vs glyph-top offset on every page). Justified (both) is drawn at the top.
  .doc (sprmSVjc), RTF (\vertal*), ODT not read yet.
- Word's PDF of restart-in-merged-section-v1.docx has 4 pages: Word starts a new page at the continuous section break
  there (page 2 "3", page 3 "1", page 4 "1,2"); the paged view keeps it continuous (3 pages, page 2 "3,1"). No source
  for Word's rule found yet; not changed.

## Paged view: objects placed on the page that the text runs through (.doc) (2026-12-02; PAGED_LAYOUT_VERSION 6)

- hon-yosef.doc's cover page is two shapes, 808 pt tall, FSPA bx 1 / by 1 (from the page edge: LibreOffice ww8graf.cxx
  2421-2436 PAGE_FRAME) and wr 3 ("wrap as if no object present", ww8graf.cxx:2733-2738 WrapTextMode_THROUGH). The flow
  stacked them as blocks: they filled pages 1 and 2, and an empty page 3 followed (everything after two pages late).
- DocBinaryFloatingPictures sets WordPictureLayout.PageLeftPt / PageTopPt (+ margin / page origins) for an object at an
  absolute place (posv 0, posh 0, left side) from the page or the margin; WordPictureHtml.AppendPlacement writes them as
  --page-left / --page-top (+ -origin) for a wrap-none object. The paged view (PAGED_FLOW_CSS) takes such objects out of
  the flow and placeOnPage draws each on the page holding its anchor at its place.
- Word (word-pdf.yml, page starts): page 1 = cp 0 (two empty paragraphs and a page break), page 2 = cp 5 "אגב:"; the paged
  view now gives page 1 the cover, page 2 "אגב: טעם הקנין". Harness --paged-doc PagePlacedShapes.
- Not yet: page-placed objects in .docx / RTF / ODT, centred / right / inside / outside placements, wraps other than
  through (square around a page-placed object), behind / in front order.
- --fidelity here: the same 262 checks fail with and without this change (Linux code pages etc.), none new.
- .docx: wp:anchor wrapNone (LibreOffice WrapTextMode_THROUGH, GraphicImport.cxx:1689-1691) with a posOffset from the page
  or margin (ST_RelFromH / V page = PAGE_FRAME, margin = PAGE_PRINT_AREA: GraphicHelpers.cxx:65-70, 100-105) gets the same
  --page-left / --page-top (DocxBlockHtmlRenderer.PagePlace). hon-yosef-libreoffice.docx (LibreOffice's save of the .doc,
  which mirrored the cover's positions): Word's PDF draws the wide panel on the left as the file says, and so does the
  paged view. Word: page 2 = cp 5 "אגב:" (word-pdf.yml page starts); the paged view now too.
- Chromium drops a forced break (span.page-break, display block, break-before column) that follows an empty inline element
  in its paragraph: tested in the paged view's columns, "<span></span><span class=page-break>" keeps the next block in the
  same column, the break alone or after text moves it to the next. buildFlow removes empty class-less spans / empty text
  right before a page or column break. hon-yosef-libreoffice.docx's cover paragraph had one.
- The same holds for a bookmark's empty span.bookmark before the break (tested: column 0 with it before, 1 after), so empty
  spans before a break now move after it in their order, keeping their ids (a span with data-field stays: a page field
  filled later shows where it is). bookmark-before-break-v1.docx: "Page two" on page 2, as LibreOffice (before: page 1).
- .doc: sprmSVjc 0x301A (Word 6: 159; LibreOffice sprmids.hxx:576, ww8par6.cxx:5259-5279: 1 centre, 2 justified, 3 bottom),
  kept in the .doc index layout flags bits 8-9 (format 16). vertical-alignment-v2.doc (LibreOffice's save of the .docx):
  372.2 / 696.2 / 72.8 pt, the same as the .docx. Harness --paged-doc VerticalAlignment (first open and reopen).

## Line height of auto spacing: the text's faces (2026-12-02)

- Word's single line is the face's hhea ascender - descender + line gap, and the face of the text counts, not the paragraph
  mark's: Word's PDF of test-data/line-height/line-height-fonts-v1.docx (word-pdf.yml) spaces single lines at Times New
  Roman and Arial 13.80 pt / 12 pt = 1.150 em (hhea 1.1499; their win metrics 1.1074 / 1.1172 are not used), Calibri
  13.43 / 11 = 1.221 (1.2207), David 12.79 / 13 = 0.984 (0.9839), and David text in a Calibri-mark paragraph 0.984. Font
  metrics from the runner's Windows 11 files (word-pdf.yml fontMetrics): David hhea 1505 / -510 / 0 of 2048.
- hon-yosef.doc: Word draws its 13 pt David body (line 276 auto) 14.7 pt apart = 13 x 1.15 x 0.9839; we drew 1.15 x 1.15 x 13
  = 17.2 pt (the fixed 1.15 em), so 211 pages for Word's 168.
- WordParagraphFormatting.SingleLineHeightEmOf(face): WordFontMetrics.LineHeightEm (the installed file; its own tables for
  Calibri / Cambria / Times New Roman / Arial), else a known value (David), else 1.15. The .doc and .docx renderers note the
  largest single line among the faces of a paragraph's text (WordRunFormatting.EffectiveFontName of runs with visible text)
  and set the paragraph's unitless line-height to multiple x that after its runs (SetAutoLineHeight); an empty paragraph
  takes its mark's face. Unitless, so each run's box is that many times its own size. RTF the same (its runs are noted as
  they flush into the paragraph's inline buffer; line-height-fonts-v1.rtf, LibreOffice's save: the same values). ODT the same (its script pieces note their face;
  LibreOffice draws a line its fonts' hhea high - vcl fontmetric.cxx:461-528 - and its PDF of line-height-fonts-v1.odt here
  spaces Liberation Serif / Sans 1.150 em, Carlito 1.22, DejaVu Sans 1.165 for the missing David). Not yet: a face chosen
  per script inside a run (East Asian switch).
- Per line, not per paragraph (.doc, 2026-12-02; WordParagraphLineBoxes): Word's PDF of hon-yosef.doc page 13 - block 98,
  10 pt David runs and one bare 13 pt Calibri dot in a 13 pt Calibri paragraph - has 11.3 pt lines (10 x 0.9839 x 1.15) and
  only the dot's line 6.9 pt taller; we drew every line 18.25 pt (1.404 x 13: the largest face over the paragraph's size, and
  CSS's strut of the paragraph's own font holds every line box at least that high). Now, when the runs' lines differ (face em x
  size), each run gets its own unitless line-height (multiple x its face's em; bare text is wrapped in a span), and the
  paragraph's line-height is the smallest run line over its own size: a strut no line is taller than for it. A paragraph whose
  runs all match its own line keeps one value. A white-space run at the paragraph's end adds no line (line-height 0): block 97
  ends in a 16 pt space and Word keeps its last line 14.8 pt. .docx: the same plan made from the paragraph's XML before its
  runs are written (DocxBlockHtmlRenderer.PlanRunLines: shown w:t runs of the paragraph and of those its deleted marks join
  to it, outside text boxes, deleted text, ruby guides and the mc:AlternateContent side not drawn; not yet: a field result
  replaced by computed text is still counted),
  each run's span opened with its line-height (white-space runs none: they set no line, as in the .doc path; but one that looks as
  the run beside it is one portion with it and has its line, 2026-12-28: "Blanks and their portion" below); checked on
  LibreOffice's .docx of hon-yosef (block 97). RTF: runs are noted where they sit in the paragraph's inline buffer and
  measured against the document run their spans are written against (the \listtext label's place is shifted by what was
  inserted before it). Writer does the same per line (SwLineLayout::CalcLine, porlay.cxx:256-420: the line is its tallest
  portion; blank / space portions count only on a line of nothing else).
- No strut (2026-12-02): word-page-compare page 3 of hon-yosef.doc showed our 13 pt David body lines 20.5-21 px apart (15.4-
  15.75 pt; Word 14.7) although every run had line-height 1.131 (14.7 pt). The browser stands the paragraph's strut (13 pt
  Calibri, the paragraph run's font) and the runs' boxes on one baseline, and fonts share a line out between ascent and
  descent differently: Calibri's win metrics 0.952 / 0.269 em, David's 0.735 / 0.249 (word-pdf.yml fontMetrics; Chromium
  on Windows reads them through DirectWrite), so at 14.7 pt each the Calibri box reaches 11.8 pt above the baseline and the
  David one 4.19 pt below: 15.98 pt. So a paragraph whose runs are not all in its own face and size gets line-height 0 (a
  zero strut is a point inside every text box) and every shown run its own value; a paragraph all in its own face and size
  keeps one value (its strut is the same box). Field output (.doc field HTML, RTF field markup) is noted as a run, and a
  .docx run with anything but white-space w:t (a field's output, a tab, a symbol, a break) gets its line-height too.
  The stylesheet gives text boxes, shapes, math and ruby text inside such a paragraph line-height 1.15, and a bare <br>
  (RTF \line) line-height normal, so none collapses; a .doc drop cap's runs are not noted. Not yet (alone on a line they
  would collapse; seen nowhere so far): .docx w:fldSimple output and RTF [image] / [object] placeholders.
  A .doc list label is noted like a run (its
  list-marker span gets its face's line-height; Bug51834.doc block 44). Not yet: ODT (its run spans are written apart from
  their script pieces); a .docx / RTF list label is not noted (it shares its line with text, so takes the text's line).
- Harness --line-height (also in --fidelity). --fidelity: the same 262 failures as before the change, none new.
- RTF (index format 32): Word writes a bottom-aligned section as \vertal and a centred one as \vertalc (word-pdf.yml saveAs
  rtf of vertical-alignment-v2.docx); Word's PDF of an RTF with \vertalb draws that section at the top, so \vertalb is not
  read. LibreOffice only names these words (rtftokenizer.cxx:1816-1820). vertical-alignment-v2.rtf is Word's own save:
  371.9 / 695.9 / 74.3 pt here, Word 371.3 / 695.3 / 72.1 (the top page's 2.2 pt is the RTF paragraph spacing, not the
  alignment). Harness --paged-docx VerticalAlignment covers the .rtf (first open and reopen).
- Superscript / subscript runs get line-height 0 (WordRunFormatting): their own line box, raised, made a line with a note
  reference 0.7-1.5 pt taller (the runner's paged view: hon-yosef.doc paragraphs at 105.7 px for 5 lines of 19.6 px), while
  Word's PDF keeps the 14.7 pt pitch on those lines. A text box / shape / equation inside such a run gets 1.15 back
  (stylesheet), so its own lines do not collapse. --fidelity: the same 262 failures as before.
- Continuous section breaks and footnotes (word-pdf.yml page starts): the same file with a continuous break is 3 pages in
  Word without footnote references and 4 with them, whatever the footnote settings (continuous-same-footnotes-v1,
  continuous-format-change-v1, restart-in-merged-section-v1: 4; continuous-no-notes-v1: 3) - Word starts a new page there
  when the page has footnotes. Narrowed: one note in the paragraph that ends section 1 (continuous-note-before-v1) is 4
  pages, one only after the break (continuous-note-after-v1) is 3 - a continuous section whose page holds footnote
  references from before it starts the next page. PagedLayout.continuousSectionAfterNotes cuts such a footnote page at the
  section's first block (re-laid out with the blocks before it) and the page is drawn up to there; WordDocumentPageSetup no
  longer merges a continuous section into the one before (the paged view needs the break; RtfPagedViewDataTest updated).
  The six fixtures now give Word's 4 / 3 / 3 / 4 / 4 / 4 pages and restart-in-merged-section-v1 Word's numbers (page 2
  "3", page 3 "1", page 4 "1,2").
- Justified (w:vAlign both / sprmSVjc 2 / \vertalj): Word's PDF of vertical-justified-v1.docx puts four paragraphs at 72.1 /
  279.8 / 487.6 / 695.3 pt - the room shared equally between paragraphs, the last ending at the bottom margin - and leaves a
  single two-line paragraph at the top (lines are not spread). The paged view moves each later paragraph down by its share
  (position relative: nothing is laid out again): 72.8 / 280.5 / 488.2 / 695.9. A page with text columns is not spread
  (no Word fact yet); blocks holding nothing shown (a section-mark paragraph, only page-placed objects) take no share.

## Paged view: page borders (.docx w:pgBorders) (2026-12-02; .docx index format 31)

- w:pgBorders (ECMA-376 17.6.10) per section: each side's w:val / w:sz (eighths of a point) / w:color / w:space (points) and
  w:offsetFrom → WordDocumentSection.PageBorders, kept in the .docx index layout table (17 more values; 22 ST_Border
  styles by number, others as single), page-sections pageBorders. LibreOffice: PropertyMap.cxx:649-776 (offset from the
  page edge or the text, editeng::BorderDistanceFromWord).
- Word's PDF of test-data/paged-borders/page-borders-v1.docx (word-pdf.yml): from the page edge the line's outer edge is
  w:space from the edge (single 1.5 pt red at 24 pt); from the text its inner edge is w:space outside the margins (double
  sz 3 pt: two 3 pt lines with a 3 pt gap, 77-86 pt for a 90 pt margin and space 4). The paged view draws a box behind the
  text with CSS borders (double at three times the width; dotted / dashed; other styles solid): page 1 at 24 pt, page 2
  outer edges 77 / 59 pt and 9 pt double, as Word.
- w:display (all / first page / not first) is kept and honoured. Not yet: w:zOrder,
  art borders; the margins used are the section's (a header-moved body is not used).
- .doc (2026-12-02, .doc index format 17): sprmSBrcTop80..Right80 (0x702B-0x702E, Brc80: dptLineWidth, brcType, ico,
  dptSpace) then sprmSBrcTop..Right (0xD234-0xD237, Brc: cv, dptLineWidth, brcType, dptSpace) which override them, and
  sprmSPgbProp (0x522F: pgbApplyTo bits 0-2, 1 first page / 2 not first; pgbOffsetFrom bits 5-7, 1 = page edge). Word 97+
  only. LibreOffice: sprmids.hxx:590-602, ww8par6.cxx:1210-1216 / 1348-1380, ww8par.cxx:4303-4306, ww8struc.hxx:260-345;
  brcType to ST_Border names as editeng borderline.cxx ConvertBorderStyleFromWord (hairline single, thin-thick-thin as
  thick-thin), outset / inset (26 / 27) kept as Word's (LibreOffice falls back, ww8par6.cxx:1469-1473). Word's own .doc of
  page-borders-v1.docx (test-data/paged-borders/page-borders-v1.doc) reads the same borders as the .docx.
- RTF (2026-12-02, RTF index format 33): \pgbrdrt / l / b / r then the paragraph border modifiers (\brdrw twips → eighths
  × 2 / 5, \brsp twips → points, \brdrcf, \brdr* style words), \pgbrdropt bits 5-7 = 1 from the page edge (RTF 1.5 spec:
  8 text, 32 / 40 edge). LibreOffice rtfdispatchflag.cxx:262-325 / 732-761, rtfdispatchvalue.cxx:1032-1054 / 1802-1813.
  The parser sends a page side's modifiers to RtfSink.PageBorder (never to a paragraph border); the section layout stores
  17 more values. Word's own .rtf of page-borders-v1.docx (\pgbrdropt32 \pgbrdrt\brdrs\brdrw30\brsp480\brdrcf6) reads
  the same borders as the .docx. Which pages show it: not in \pgbrdropt's documented bits, so all pages.
- ODT (2026-12-02, .odt index format 30): Writer's page has margin, then the border line, then its padding, then the text
  (SwBorderAttrs::CalcTop_ frmtool.cxx:2366 / 2503; SvxBoxItem::CalcLineSpace frmitems.cxx:3717-3756 adds the padding with
  no line too). So fo:border* is a border from the page edge at fo:margin-*, and the text margins grow by the line and
  fo:padding-* (a page with padding and no border also moves its text in now). fo:border as xmloff bordrhdl.cxx:178-269
  reads it (width, style, colour in any order; thin / middle / thick = 1 / 35 / 88 hundredths of a mm); a double line's
  Word width is style:border-line-width's inner line, else a third of the whole. LibreOffice's .odt of
  page-borders-v1.docx (test-data/paged-borders/page-borders-v1.odt) gives the .docx's borders and text margins.

## Paged view: two paragraphs the larger of their spacings apart (2026-12-02; PAGED_LAYOUT_VERSION 10, RTF index 34)

- Word's facts (word-pdf.yml paragraphInfo, Range.Information wdVerticalPositionRelativeToPage): hon-yosef.doc puts a
  heading with 16.8 pt before 16.8 pt below a paragraph with 10 pt after (231.75 = 200.25 + 14.7 + 16.8; again at para 12).
  test-data/paged-spacing/paragraph-spacing-v1.docx (A 10 pt after, B 20 pt before, Times New Roman 12 single): B 20 pt below
  A's line; paragraph-spacing-html-off-v1.docx (w:doNotUseHTMLParagraphAutoSpacing): 30 pt. Word's own saves carry it as the
  .doc Dop's fDontUseHTMLAutoSpacing (set with the option) and RTF \htmautsp (written without it). LibreOffice: PARA_SPACE_MAX
  = fDontUseHTMLAutoSpacing (ww8par.cxx:1946), sum when set, max otherwise (flowfrm.cxx:1652-1670); a Dop too short for
  compatibility options 2 (byte 512, bit 0x04; ww8scan.cxx:7798-7806, 7969) counts as set (ww8scan.cxx:7623).
- IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing (.doc, .docx, RTF; ODT not read: the sum, as before);
  page-sections usesLargerParagraphSpacing. Each paged block is its own formatting context (.paged-block flow-root), so CSS
  adds margins; buildFlow takes the previous paragraph's space after off the next one's space before (never below 0) where
  Word takes the larger. Paged view on the fixtures: 26.7 px (20 pt) / 40 px (30 pt), as Word. Harness --paged-docx checks
  the flag for all six fixtures, on first open and reopen.
- The page's first block is spaced after the block before it in the measurer and on the page alike (buildFlow previousHtml;
  the layout and the page both load that block).
- Paragraph borders: Word puts the heading's bottom line 4 pt below the text and nothing above (paragraphInfo:
  DistanceFromBottom 4, DistanceFromTop 0, the first line right after the spacing). .doc borders now carry their Brc dptSpace
  (BorderXSpaceTwips; Word 6/95 borders arrive as Brc80); a side without a line pads 0 (it padded 1 pt / 4 pt by default);
  .docx pBdr w:space (points, ECMA-376 17.3.4) now pads its side too (DocxStyleCascade; hon-yosef-libreoffice.docx's
  heading: 0pt 0pt 4pt, as Word's .doc).

## Paged view: the footnote separator story's own height; empty paragraphs one line high (2026-12-02; PAGED_LAYOUT_VERSION 11)

- Word's PDF of hon-yosef.doc: the notes sit on the bottom margin (770 pt) and the separator's glyph is 2.55 / 2.65 pt below
  a 28.25 pt paragraph above them on pages 2 and 3 (96 / 62 pt of notes): the separator story's paragraph, a 13 pt Calibri
  line at 1.15 (18.25) and 10 pt after. We used a fixed 18 px (13.5 pt), so pages held two more body lines than Word's.
- .doc: header story 0 is the footnote separator ([MS-DOC] 2.3.3; DocBinaryHeaderStories.FootnoteSeparatorRange, Word 97+
  only), rendered by IWordDocumentWithNoteSeparator.RenderFootnoteSeparator (DevServer /footnote-separator; the app passes it
  as header-footer story -1). The paged view measures it as a note is (PagedLayout.separatorHeight; the drawn separator gets
  that height): hon-yosef's 28.24 pt. Without a story of its own (and for .docx / RTF / ODT for now) the 18 px default stays.
- An empty paragraph was 1em high (min-height); Word gives it a line (hon-yosef para 2, empty: 24.75 pt below para 1 = a
  14.7 pt line + 10 pt after). The stylesheet's min-height is now 1lh (the paragraph's own line-height; 1em kept as the
  fallback for an engine without lh).
- Empty paragraphs and the separator story (same day): Word's empty para 2 of hon-yosef.doc (right to left, a Calibri mark
  with David as its complex-script font) is 14.7 pt - David's line; with min-height 1lh our empty paragraph took the
  paragraph's Calibri 18.25 pt (the total went to 175 pages). An empty .doc paragraph's line is now its mark's face and size
  (ParagraphMarkFormatting, read only when the paragraph has no text), in the complex-script set in a right-to-left
  paragraph. The separator story is not empty: its 0x03 separator character (0x04 the continuation one) is a run in the
  Latin font, Calibri in Word's PDF, so it is written as a zero-width character in its run's formatting.
- Exact line spacing (same day): Word's notes of hon-yosef.doc (exact 10 pt; 9 pt David text in a 10 pt Calibri paragraph)
  are 10 pt apart, 34 pt for a 3-line note with 4 pt after; ours were 11.5 pt (38.5) - the two fonts' 10 pt boxes on one
  baseline. A paragraph with exact spacing whose runs are not all in its face and size now gets line-height 0 and each run
  the exact value (WordParagraphLineBoxes.IsExactWithoutStrut, .docx PlanRunLines ExactLineCss, RTF). Notes measured: 34 / 14
  pt, as Word.
- .docx footnote separator: the footnotes part's w:type="separator" note is kept in the notes index (its id and range; .docx
  index format 32) and rendered as IWordDocumentWithNoteSeparator; w:separator / w:continuationSeparator are a zero-width
  character in the run's formatting, as the .doc 0x03.
- RTF footnote separator: {\*\ftnsep} is kept as a story of the header / footer table (RtfHeaderFooterKind.FootnoteSeparator,
  RTF index format 35; the first group counts) and rendered as IWordDocumentWithNoteSeparator; \chftnsep / \chftnsepc are a
  zero-width character in the run's formatting. ODT has no separator story: the 18 px default stays.
- ODT paragraph spacing: settings.xml AddParaTableSpacing is Writer's PARA_SPACE_MAX (SwXDocumentSettings.cxx:1362-1364):
  false = the larger of space after / before, true = their sum; LibreOffice writes false / true for Word's two settings
  (test-data/paged-spacing/*.odt, its saves of the .docx). Absent: the sum, as before (Writer's default depends on the user's
  options, DocumentSettingManager.cxx:131).
- .docx list labels: in a paragraph without a strut the label's list-marker span gets its own line-height (the multiple x
  its face's em, or the exact value), as the .doc path; RTF labels (written from stored HTML) not yet.

## .doc: a page break is a character of its paragraph; a paragraph ending with a break keeps its mark's line (2026-12-03; .doc index 18, PAGED_LAYOUT_VERSION 13)

- 0x0C ends a paragraph only as a section mark (the last CP of a section, SectionBoundaryCps). As a page break it stays in its
  paragraph: Word's hon-yosef.doc holds a heading's page break and its text in one paragraph (paragraphInfo para 3: its line on
  the next page). We split such a paragraph in two blocks, and the second took contextual spacing as a paragraph of its own.
  Now one block, as the .docx path already had it. tdf99120.doc: "\fPage 2" is one paragraph (break at its start).
- Word draws the mark of a paragraph that ends with a page break as a line on the next page (break-at-paragraph-end-v1.docx:
  the mark at the top of page 5, the next paragraph 17.25 pt below). buildFlow adds that line (a zero-width character in the
  paragraph's last run style) after a paragraph whose text ends with a break; break-only paragraphs keep their handling.
  Ours: 20.7 pt (the run's single line) vs Word's 17.25 - not explained yet.
- Test fixtures: test-data/paged-spacing/break-in-paragraph-v1.docx (Word: text after the break at 72 / with 16.8 pt before
  88.5 / bordered 73.5 - ours 72 / 88.8 / 73.8), break-at-paragraph-end-v1.docx and Word's .doc of it.
- RTF list labels: in a paragraph without a strut the label's list-marker span gets its own line-height (the exact value, or
  the multiple x the em of the last face its HTML names, the document run's otherwise) - RtfBlockHtmlRenderer.GiveLabelItsLine.
  Not exact: a counted label whose level face differs from its text's takes the level's face.

## Paged view: the page's last footnote's space after may pass the bottom margin (2026-12-03; PAGED_LAYOUT_VERSION 14)

- Word's PDF of test-data/paged-real/hon-yosef.doc page 4 (pymupdf): notes 8-12 (exact 10 pt lines, 4 pt space after each)
  are 14 pt apart between notes; note 12's last line ends at ~767 pt, the bottom margin is at 770 pt, so its 4 pt space after
  ends past it. The notes area therefore counts every note's space after but the last one's
  (PagedMeasurer.noteTrailingSpace: the note's height with its last margin less without; pagedLayout needOf and the
  placement loop).

## Paged view: a footnote that does not fit below its reference's line (2026-12-03; PAGED_LAYOUT_VERSION 15)

- Word's PDFs of test-data/paged-notes/*-v1.docx (make-note-room-fixture.py; body exact 20 pt lines, notes exact 12 pt one-line
  paragraphs, refs on body line 20): Word keeps the reference line on page 1 and cuts its note (two-refs-one-line: note 1 whole,
  note 2 lines 1-15, 16-20 on page 2; one-ref: note lines 1-19, 20 on page 2); the body ends at that line (lines 21-32 on
  page 2) though moving the line would have let all notes fit.
- hon-yosef.doc page 4 (Word's PDF): refs 12 and 13 on one heading line; note 12 whole on page 4, none of note 13 (room for one
  of its 10 pt lines), and one more body line below the reference line.
- (Replaced 2026-12-28 by LibreOffice's rule, "Pages left nearly empty by footnotes"; what these files show is unchanged.) Rule taken from both (inferred, two cases): the last reference line stays when its first note gets a place; its notes fill the
  notes area in order; a note whose first two lines fit is cut (the body ends at the line); one whose first two lines do not is
  moved whole with every note after it, and the body takes the room the placed notes leave. Only a line whose first note gets no
  place moves to the next page (as before). The "two lines" is an assumption matching the paragraph widow rule; one-line-paragraph
  notes in the fixtures cut anywhere, hon-yosef's 2-line note 13 did not take 1 line. pagedLayout.footnoteFixpoint;
  PagedMeasurer.noteFirstLinesHeight, MeasuredNoteReference.lineBottom (the next line's text top).
- Fix (same day, PAGED_LAYOUT_VERSION 16): a page starting inside a cut block measured that block's references on the page
  before too (lines above the page's top): hon-yosef.doc page 5 counted note 12 (shown on page 4) and note 13 (carried) again
  and cut note 16; references whose line ends at or above the page's top are now left out. Page starts 1-7 match Word's PDF.

## Correction: the page's last footnote's space after counts (2026-12-03; PAGED_LAYOUT_VERSION 17)

- Undoes version 14. Word's PDF of hon-yosef.doc, measured with the separator line's position (word-page-compare on Windows):
  page 2's notes area is 124.4 pt = separator 28.24 + 8 note lines of 10 pt + 4 x 4 pt space after (the last note's too); page
  4's 198.28 = 28.24 + 15 lines + 4 x 4 pt. Note 12's last line box ends at 766 pt and its space after at exactly 770 pt (the
  bottom margin): it fits, it does not pass the margin as 14 assumed. With 14 our page 2 took one body line more than Word.

## Exact line spacing: the paragraph keeps the strut, every run line-height 0 (2026-12-03)

- Word's exact lines are exactly their value. Exact spacing written on each run (paragraph strut 0) stood each run's font box
  on one baseline: with Windows' David and Calibri each hon-yosef.doc note was 0.3 pt taller than Word's (10 pt lines: 34.31 /
  14.32 pt for 3 / 1 lines; word-page-compare evalExpression). Now the paragraph's tag keeps line-height Npt and every run,
  white space included, gets line-height 0 (WordParagraphLineBoxes.IsExactWithRunsZero, .docx RunLinePlan.ExactLineCss,
  RTF GiveLabelItsLine): a zero-height inline box sits inside the strut. The stylesheet's `> br { line-height: normal }` guard
  for strut-less blocks no longer applies under a run span. LibreOffice: sw/source/core/text/itrform2.cxx:2317
  SwTextFormatter::CalcRealHeight, case SvxLineSpaceRule::Fix at :2366 (the line made the fixed height).
- A list label too, also where the text is all in the paragraph's own face and size (2026-12-28; .docx and RTF, .doc did): a 7 pt bullet made each 12 pt line 0.8 pt higher (tdf81345.docx, five bullets
  in a cell that fills its page: 8 pages, not 6; `WordParagraphFormatting.HasExactLines`).

## Auto line heights to 4 decimals; the "gap after the line" fit tried and not taken (2026-12-04)

- Word's PDF of hon-yosef.doc: 414 lines of 13 pt David at 1.15 lines (pages 2-60, runs of 8+ lines) average
  14.7116 pt apart; single steps are 14.64 or 14.76 pt (122 / 123 units of 1/600 inch: Word places lines on that grid).
- Ours: 1.15 x 2015/2048 em (David's 0.9839 single line) = 1.13147 em, written "1.131" = 14.703 pt, and Chromium floors
  line boxes to 1/64 px: 19.59375 px = 14.695 pt, 0.016 pt a line short, about 0.6 pt over a page. Every auto line
  height in em is now written with WordParagraphFormatting.LineHeightEmFormat ("0.####": 1.1315 = 14.7095 pt, 19.609 px
  after the floor = 14.707 pt). hon-yosef.doc's page starts on Windows are unchanged (168 pages, word-page-compare).
- Tried first (dropped): LibreOffice puts a multiple-spaced line's gap after the line (sw/source/core/text/itrform2.cxx
  ~2490, "Like Microsoft Word, apply the line spacing gap after the line"); bringing the next page's first line up when its
  CSS line box fit within the gap moved hon-yosef.doc's page 2 off Word's, as that test let a line in whose text ends below
  the notes' top.

## A footnote page's last line needs only its text above the notes (2026-12-04, PAGED_LAYOUT_VERSION 19)

- Word's PDF of hon-yosef.doc: page 5's last line (glyph top 602.3 pt) has its text end at 615.3 pt, the notes' top at
  615.76 pt (2.54 pt above the separator's Calibri glyph); its 1.9 pt line gap lies below that. Page 2's next line (top
  634.2 pt) would end at 647.2 pt, below the notes' top 645.76 pt: Word leaves it for page 3. Our line tops on page 2
  match Word's within 1 px (word-page-compare pageLines 2).
- PagedLayout.withLastLineGap: after the fixpoint, the page is laid out again with the next page's first line's gap added
  (PagedMeasurer.nextPageFirstLineGap: the line pitch less its character box); the line is kept when its text - the last
  character's box, the font's ascent + descent (PagedMeasurer.firstColumnLastTextBottom) - ends at or above the notes' top
  and the notes of any reference on it still fit. The body height (the notes' top) stays.
- Windows run (word-page-compare): hon-yosef.doc page starts match Word's on pages 2-17 (were 2-5), 168 pages.
- Only one more line comes up: of the same block, or its last line (the next page then starts at the following block).
- Limits: pages without footnotes are measured several at once at one column height and keep the CSS rule; the gap is read
  from the first characters of the next page's first two lines, so a line starting with a run of another size gets the
  gap of that run.

## Notes that run past the last of the text (2026-12-27)

What the last page of the text, or of a section before a page break, had no room for of its notes was on no page. LibreOffice goes on with a note on the next page, and puts one in where none follows
(ftnfrm.cxx `SwFrame::GetNextFootnoteLeaf`: `InsertPage`). The same here (pagedLayout `nextAfterNotes`): the section's first page takes them, or a page after the text, whose start is a place past the last block's
text and height (`PagedMeasurer.startAfter`); as many of those as the notes need. Work: the last block laid out once more, only where notes are left over there. `keptPagesCheck.mjs --only "notes past"`.
The rest of a note stood pulled up over the separator, with a line the page before had shown drawn through by it: its part keeps its margin inside now (`.paged-note-part`).
A note is cut after the last whole line that fits (`PagedMeasurer.noteLines`), it was cut at the room there is: a line was drawn in two halves, on two pages (97.2 px, lines of 16.9). LibreOffice: a note's paragraphs
are text frames like the text's own (widorp.cxx `SwTextFrameBreak::IsInside`); a paragraph's first line does not stand alone before the cut (`WidowsAndOrphans::WidowsAndOrphans`). The room left stands above the separator.
Only a line higher than the notes area of a page the note goes on to is cut through. And a reference's line whose note finds no room goes on alone, the lines above it stay (txtftn.cxx `SwTextFormatter::NewFootnotePortion`,
`SetStop`): the whole paragraph went. `keptPagesCheck.mjs --only "notes"`. Difference left: in a paragraph of 6 lines with the mark in the last, LibreOffice 24.2 leaves 5 lines on the page and we leave 4 (widows: 2).

## Pages left nearly empty by footnotes (2026-12-28)

A part of samples/dor-hamelaktim-shabbat.docx (paged-notes/many-notes-slice.docx, one embedded font) had 77 pages, Word 61, LibreOffice 60; 13 pages had a body under 300 px. `footnoteFixpoint` looked at the last
reference of the page only and took off the notes of all it found: 1,019 px, then 137, then 983, a height tried before, and stayed at 137. The same search left 40 px blank over the notes of a page of
hon-yosef-libreoffice.docx whose last mark's line had gone on. It is gone; the page's end is planned as LibreOffice fills a page, from one layout at the full height (`footnoteFixpoint`: `place`):

| LibreOffice (read whole; txtftn.cxx, ftnfrm.cxx) | Here |
|---|---|
| line by line, a note gets the room under its line that the notes before left (`SetFootnoteDeadLine`, `ConnectFootnote`) | the same, down the lines of the first layout |
| the first note that does not fit is cut between two lines, those after it go on (`GrowFrame`, `RearrangeFootnotes`) | the same (`noteLines`) |
| a line none of whose note is here stays when a note is on the page and one more line fits (`NewFootnotePortion`: nTmpBot), in a table always, and as the page's first; else it goes on | the same |
| in a row that may not split, the row's bottom counts (`lcl_GetFootnoteLower`) | the same (`MeasuredNoteReference.lineBottom`) |
| the bottoms of objects of the paragraphs before count too (`lcl_GetFootnoteLower`) | they do not: difference |
| each column ends by itself | one height for all of a section's columns: a line beside a column that reaches lower stays, its note goes on |

The line's box is read halfway between its letters and the next line's (`PagedMeasurer.lineBox`), not at the next line's letters: 4 pt too low in exact 20 pt lines. Now 61 pages (62 in Chromium 131), none under 300 px; its
pages with notes are laid out twice at most (51 layouts, were 185, up to 7 a page). Word's PDFs of paged-notes: the lines of each note on each page are Word's. The seven `lines-*-v1.docx` are LibreOffice's answers
(make-note-line-fixtures.py). hon-yosef.doc 172 pages without the document's fonts (was 174). `notePagesCheck.mjs`. Not checked: real Word on `lines-3` (a mark's line that stays without its note).

## Every page takes something (2026-12-28)

A page whose notes left the text no line, or whose separator filled the page, took nothing: the same page began again without end (31 of 100 random documents, `noteLinesCheck.mjs`; tdf143793_noBodyWrapping.odt
ended by luck). There is no counter: `footnoteFixpoint` (`firstLine`) gives the page the first line of its text whatever the notes from the page before take, and else a line of its first note.

- A page's first note that comes from the page before has no orphans or keep (LibreOffice widorp.cxx `WidowsAndOrphans`, bResetFlags); a line of it higher than its room is cut through (ours; LibreOffice leaves it out).
- The separator takes at most half the page (ours).
- The text above a line that goes on with its note went too (widow control, a row that may not split), and the page was empty: then that line stays.
- In columns of one height, a line with a note in a later column went on when the columns before it did not fit above the whole note (forcepoint-swfootnoteframe-1.rtf: two pages of 168 and 148 px without a note):
  the columns keep their height and the note is cut (`columnsBottom`). 5 pages, LibreOffice 5.
- The line kept with a note's line ("keeps its next line", below) was read half a pixel short and went on.
- A page may still be more than two thirds empty where a line and its note go on: no line of the note fits, a note already waits, or widow control moves the line. LibreOffice does the same (five .fodt, page for page).
- A line higher than the body the notes leave. LibreOffice keeps a fifth of the page for the text (a twentieth in files from Word, ftnfrm.cxx `SwFootnoteBossFrame::GetVarSpace`) and draws a higher line over the notes
  (measured: a picture of 120 and of 200 pt in a page of 400, its word in the row of a note's third line); here the note is cut sooner and the line stands whole (named difference). In columns that holds for the first line of each
  column of the page too (`highLineOfLaterColumns`): it goes to no further page, and was cut.
- Chromium 131 cuts a line higher than its column in pieces over the next columns (147 leaves it whole), so its letters stood in a later column than it begins in, and the next page began a column's height too low for each
  (`splitStart`, `isLineInPieces`). A note that fits by half a pixel takes nothing of the text's line: 131 cut a line of 16 px in a page of 15.5.
- A page that begins with a picture alone in its line, the text after it in a later column or page, began at that text, in both browsers and without any note: the picture was on no page.
- Still so: a line higher than the whole page is cut at its foot.

Real Word, asked where page 2 begins (`scripts/word-note-pages-probe.ps1`, compatibility mode 12): lines-1, -2, -4 and c as LibreOffice and we. Different, and we follow LibreOffice: lines-3 P004 (P006), lines-5 P004 (P005),
lines-6 P003 (P007), lines-7 P004 (P005), e P003 (P004), m1 P013 (P012). Which page holds which part of a note Word's API does not say (`Information` gives a whole note its mark's page).

## Tabs in the Pages view (2026-12-28)

Since the page library places the tabs (`placeTabs`), text was lost or drawn twice in two cases (FDO77715.docx 573 letters on no page, forcepoint50-rows-1.doc, ofz21385-1.doc, random documents of `breakWordsCheck`):

- A tab was placed before the page number after it was known (`#`, then 25): the line went in two and the page was longer than measured. Page fields are filled before the host's decoration now, and where a reference's number comes or
  changes later its paragraph is decorated again, or with several in one part of the page that part in one layout (pagedView.ts `decorateFilled`; `keptPagesCheck` counts each paragraph's decorations: none for nothing). LibreOffice: a field that changes has its line formatted again (txtfrm.cxx `SwTextFrame::SwClientNotify`, RES_TXTATR_FIELD).
  The measurer goes by `#`: a number that does not fit its line though the tab gives way would take a line more than measured (not seen).
- In a paragraph over two columns the line's end was read from the box around both parts. A tab goes by the part its line stands in (tabs.ts `partOf`; LibreOffice: each part is a frame with its own width, txttab.cxx
  `SwTabPortion::PreFormat`).
  An indent out into the gap between the columns makes the parts touch or lie over each other: a tab at the head of column 2 was taken for one past the end of column 1's line, went to a line of its own, and the next page began a
  line too low (seed 3088 of `breakWordsCheck`, a word on no page). The place alone cannot tell, since one line's end may be the other's start (seed 4048: a right-aligned line that ends with its tab). There the text up to the tab is
  followed through the parts in its order: into the next one where a piece stands above the one before it, or beside it after a break or at that part's start. A hanging first line begins before its part, in the gap,
  nearer to the other column's edge: a part counts from there (`Part.hang`). Only where a tab may stand in more than one part, or in none; the walk is as long as
  the paragraph's text before the tab. Not told apart: a paragraph of two lines, one in each column, centred or right-aligned, without a break.

Three more faults of `placeTabs`, in the continuous view as well; the first two gave a paragraph other heights by where a layout pass began, so other page starts from run to run (bug65649.docx in one of about 60, under load):

- The scale (pixels in a point) was read from the first tab of a pass. In a justified line Chromium stretches the tab: 1.45 to 1.52 for 1.333, and every tab of the pass went by it. It is read from an empty box out of the line now, the
  same whatever the first paragraph is, and again at every call, so it follows the zoom. It costs what the old one did: one layout a call (one more where the first paragraph is hidden).
- A tab right after another could go to the stop the text stood on already and have no width ("a", three tabs: the third had none), by a hundredth of a point. The place is taken in whole twips, as LibreOffice counts (txttab.cxx
  `SwTextFormatter::NewTabPortion`, `SwLineInfo::GetTabStop`: the first stop past it).
- A tab in hidden text took a width and ended the text of the tab before it. It is no tab there (itrform2.cxx `lcl_BuildHiddenPortion`: one hidden portion), read in the scale's layout.

Checks: `tabsCheck` has each, and the first tab of a pass in seven kinds of paragraph, a hidden one among them; `layoutGolden` over `layout-justified-tabs.txt` (26 documents with a tab in justified text) with passes of 1, 2, 3 and 6 pages gives the same starts (break-words.yml).
A page drawn hidden (`drawThumbnail`) is laid out in a box without a size at the window's corner, not at -100000 px, where places are coarser.

A page that begins with the empty line after a paragraph's last break: its place counted the room left at the foot of the page before (Chromium stretches a cut paragraph's piece to the column's foot), 2.5 px in forcepoint-4.rtf, and a line
stood on two pages. It is the whole paragraph's height less that line (`splitStart`).

## A page after one that begins at a whole row under repeated header rows (2026-12-28)

The probe that finds how far down its table a page begins copied the rows the pass had hidden, so the page after stood too high by them and showed them again (forcepoint-xstor-1.odt: 792 letters twice). It lays the table out
with all its rows (`PagedMeasurer.probeBlock`).

## An .odt text box as wide as its text (2026-12-28)

`fo:min-width` was the box's width: tdf135035.odt, 0.041 cm, a letter a line, and 26 of 75 letters below the page. LibreOffice (fly.cxx `SwFlyFrame::Format`, `lcl_CalcAutoWidth`) takes the widest paragraph, at least the
minimum, at most the width it stands in: `width:fit-content` with both limits. Difference: with more than one paragraph LibreOffice takes the whole width in documents from Word (FRAME_AUTOWIDTH_WITH_MORE_PARA); we do not.
A box higher than its page that may not split is cut at the page's foot, its text below on no page: LibreOffice does so too (flylay.cxx `CheckClip`; 40 lines in a 360 pt page: 29 shown).

## A cut note's reference line that orphan control would move keeps its next line (2026-12-05, PAGED_LAYOUT_VERSION 20)

- Word's PDFs of test-data/paged-notes/fill-on-{a,b,c}-v1.docx (one-line paragraphs, word-pdf.yml): with a note cut or
  moved on, the body ends at the reference's line (b: line 20, note 2 whole, note 3 on page 2; c: line 24, note 2 cut at
  8 of 10 lines, note 3 on page 2); a: all notes fit, 21 lines.
- Word's PDF of hon-yosef.doc page 17: references 39 and 40 on a 4-line paragraph's first line; the body goes down to its
  second line, note 39 is cut to 8 of its 10 lines, note 40 goes wholly to page 18. Ending at the first line would leave it
  alone (orphan control; LibreOffice sw/source/core/text/widorp.cxx - file only, line not checked); Chromium moved the
  line to the next page instead.
- footnoteFixpoint: when the planned height loses its reference line, it is tried once with one more line (the line's
  height added below it); the notes take what is left, the cut note shorter.
- Windows run (word-page-compare): hon-yosef.doc page starts match Word's on 24 pages up to page 25 (were 17: pages
  2-17), 168 pages. Page 18 still differs.

## Index with text: one read for the index and a host's full-text index (2026-12-09)

`WordDocumentIndexing.IndexWithText(path, policy, onText, token)` opens a document with its index complete (sidecar kept by
the same rules as `WordWindowedDocumentOpener.Open`) and hands every non-empty block / note text in bounded batches
(`WordDocumentIndexTextBatch`: kind Block / Note, index, one line - `WordDocumentText.ToIndexLine`). Block numbering and note
indexes are the viewer's. Snippets: `WordDocumentText.ReadBlockText` (one block), `ReadNoteText` / `ReadNoteTexts` (a note read
directly as text - no HTML render; its label fed where the renderer draws it).

The open is on demand and the text scan pulls the index scan, batch by batch (500 blocks); every format reads its text from
the bytes the index pass has just read:
- .docx family (.docm/.dotx/.dotm, Flat OPC and Word 2003 .xml): the incremental builder keeps the body bytes it inflated last
  (`WordIndexByteRing`, 256 KB growing to 1 MB, dropped when the body is scanned); `ReadBlockBytes` takes a batch from there.
  The batch that reads the last blocks completes the index after it (completed first, the finished table inflated them
  again). Notes: the notes parts are scanned at completion; `DocxIncrementalNotesPart.NoteScanned` hands each note as the scan
  passes its end, bytes still held (64 KB ring growing to 512 KB), read by `DocxSearchTextScanner` with `NoteMark` = the label.
- .doc: the search cursor follows the index builder (`DocBinarySearchCursor.Following`): the builder's character chunks and
  its block boundaries (no second scanner, no partial index re-made per batch). Notes (their own subdocument, not read by the
  index pass) are read once after it (`FeedSearchText` with the label at the 0x02 mark).
- .rtf: the index pass pauses right after a block ends, so a batch that starts where it paused is searched by the pass itself
  (`RtfRandomAccessIndexBuilder.SearchAhead`); the footnote groups the same parse meets are read as text (`RtfNoteText`: the
  search sink's rules, label at \chftn). With a kept index the span rescans of the block reads hand the notes the same way
  (`RtfCompactBlockTable.NoteTextSink`). The index pass stays context-free (the index and its sidecar never depend on who opened
  the file): in a followed batch, each block that holds a field is read again alone with the field context, from the pass's own values (its snapshot, open fields and byte range - only its bytes), and a note that touches a
  field - in a field result or holding one - is read after the pass from its rendered note, as are the later notes of its block (a
  rescan with the field context may keep or drop notes in replaced results differently, so their places are not trusted). Test:
  `field-notes-v1.rtf` (always run by `--index-text`). While IndexWithText reads, the pass's own per-block values (byte range, group-state snapshot, open fields: `BlockValues`) serve every
  RTF block lookup (`RtfCompactBlockTable.PassValues`): a field's target, a note read after the pass (`ReadBlockNotes`: the block
  alone through `RtfSearchTextSink` with its notes read as text), a block read again, and the open's first window are read from their
  own bytes, never a span from its anchor (field-notes-v1.rtf: 194,149 counted re-read bytes before, 5,250 now; the file is 30,938).
  A kept index has no pass: its lookups still rescan the span from the anchor (the compact sidecar keeps no per-block table).
- .odt / .ott / .fodt: like .docx (`OdtIncrementalIndexBuilder` keeps its last content bytes, 1 MB; as for .docx the index completes
  in the batch that reads the last block - a batch that only reaches the end of the scan leaves it to the next call, which
  IndexWithText always makes and ScanAhead also does); note bodies are read by the
  block scanner from the block's own bytes (`OdtSearchTextScanner.NoteTextSink`, label at the first paragraph). Computed fields
  parse their block from the batch's bytes (was: one random-access read per block - 6x content.xml with a kept index), and a
  raw piece no longer rescans a span for its end offset.
- .txt / .mht: `MarkupIncrementalIndexBuilder.RetainFrom` - the pass keeps the batch's block values and text bytes, so neither a
  span rescan (`MarkupCompactBlockTable.ScanThrough`, which read the file again) nor a partial index is needed. Only for
  IndexWithText (`IWordDocumentFollowsIndexPass`, cleared after it: a viewer's search never makes the pass hold bytes); the hold is
  capped at 16 MB (past that nobody follows: it is dropped). The open's first bytes (up to 256 KB) stay held until a reader
  follows or the pass moves past them, so the first batch reads the open's first window from memory. A web-archive span
  rescan reads only up to where the next span's starts, then in 256-byte steps (it read a whole piece past it, read again).
- Only blocks / notes whose fields read the partial index (provisional) are read again, by random access, after the pass.
- A kept sidecar: the index is complete; the text is one sequential read (notes captured by the same block reads).

Remaining exceptions to "one read", each counted by the library where it reads (`WordDocumentRereads`, thread-static, only during
an IndexWithText run) and reported in `LastRun`: re-reads - provisional blocks, notes read after the pass that were read already
(.docx notes parts this open scanned, inline .rtf / .odt notes), .rtf blocks with fields read again alone with the field context and
the other blocks a field reads (REF, STYLEREF, list labels), text read back from an index the open completed at once (a short
.docx / .odt / .rtf / .doc; a short .txt / .mht keeps its finished pass for the first reading instead and reads nothing again);
and structure - what is not the text (a .doc's FIB, tables, styles, fonts and formatting pages, .odt styles and settings). The
harness expects exactly the text once + these: there is no flat allowance, any other read fails. A web archive's head and body
are read through one line reader (`WebArchiveContainer.LocateHtmlPart(file, out lines)`): the head's buffer is not read again
(the 14 KB testMHTMLFirefox.mhtml read 22 KB, now 13,759 bytes = the file).

Text: identical to the two-pass path (ScanAhead + ReadBlocks + ReadNotes) entry by entry, except a note's tab: the rendered note
kept a tab character, the direct read gives a space like every body block.

Harness `--index-text [--no-synthetic] [files]` (synthetic big files of every format + the given ones): entries equal the
two-pass path (an order-free digest, the first difference shown as code points on a failure); bytes counted per run - index
scan cursors (`DocxEntryInflationCursor.ProcessBytesInflated`), random access (`DeflateRandomAccessStream.ProcessBytesInflated`),
file reads (`WordDocumentFileStream.ProcessBytesRead`): .docx scan = document.xml + notes parts exactly, .odt scan = content.xml
exactly, random access only for provisional blocks; file formats: the file once (+ the open's first window); .doc: the kept-index
text read + provisional blocks; with a kept index the text once. Peak live heap = GetTotalMemory(true) sampled every 100 ms,
entries not kept. `--index-text-corpus <list|folder>`: per file IndexWithText (new sidecar, then kept) vs the two-pass path -
same entries or the same clear error, no crash; CI: `gh workflow run harness.yml -f modes="--index-text-corpus ../test-data"`.

Measured 2026-12-09, Release net10, `--index-text` (the box was shared with other sessions' builds: ms are +-50 %; bytes exact):

| file | two passes: read | IndexWithText, new sidecar: read | kept sidecar: read | peak live heap two passes / new |
|---|---|---|---|---|
| samples .docx (91.6 MB XML) | inflated 87.7 + 87.7 MB | 87.7 + 0.6 MB (1 provisional block) | 87.7 MB | +44.5 / +46.6 MB |
| samples .doc (40 MB) | file 60.6 MB | 32.5 MB (241 provisional blocks) | 30.9 MB | +17.8 / +17.9 MB |
| synthetic .docx, 9000 notes | 59.5 + 59.5 MB | 59.5 + 0 MB | 59.5 MB | +14.3 / +17.7 MB |
| synthetic .rtf, 12003 notes (11.9 MB) | file 23.9 MB | 11.4 MB | 11.3 MB | +12.2 / +11.9 MB |
| synthetic .odt, 15003 notes | 25.6 + 51.3 MB | 25.6 + 0 MB | 25.6 MB | +13.5 / +13.6 MB |
| synthetic .fodt (26.9 MB) | file 77.0 MB | 25.8 MB | 25.6 MB | +11.9 / +13.2 MB |
| synthetic .txt (11.8 MB) | file 22.5 MB | 11.2 MB | 11.2 MB | +6.3 / +0.7 MB |
| synthetic .mht (5.7 MB) | file 10.9 MB | 5.6 MB | 5.4 MB | +5.8 / +1.4 MB |

Peak heap: GetTotalMemory(true) sampled every 100 ms, the entries hashed, not kept. Where it stays above the old path (.docx,
.fodt: 1-3 MB) it is structural, found with a heap dump at the peak (the end of the body scan): the on-demand open keeps the
document's own tables (note-number map, renderer, held bytes) alive while the scanner's per-block lists peak; the two-pass
path builds them only after those lists are freed. What IndexWithText itself added there (a list per note id, a hash set of
handed notes, the notes part's range map) was removed; a smaller byte hold (512 KB) saved nothing and caused re-reads.

Not covered: the Torat Emet interleave document (several .txt books aligned into one view): it reads its books through their
rendered blocks; IndexWithText works on it (one text path) but not as one read.

### Index with text: corpus findings (2026-12-10)

- .rtf: the followed pass reads fields through a second field tracker with the field context (`SearchFieldContext`) beside the
  index's context-free one - the per-block re-read from the pass's values read from the block's recorded start, which a
  root-level group without content (a field without a result) moves past text a search reads (tdf158409: the block's text was
  lost). The pass's per-block values are not the compact table's for such blocks, so they no longer serve lookups or notes
  (span rescans again, counted re-reads).
- `WordDocumentSearchBatch.ProvisionalBlocks` is kept for the batch that completes the index (its blocks were read while it was
  building; dropping it lost the re-read of a REF to a later bookmark at the end of the pass).
- .docx: a search batch behind the pass holds its bytes from its first block on (`DocxIncrementalIndexBuilder.HoldFrom`), however
  big its blocks (hon-yosef-libreoffice.docx: 6 misses, 14 MB inflated again before); the last 1 MB otherwise.
- .docx search text reads `w:sym` in runs as the renderer draws it (`DocxBlockHtmlRenderer.SymbolCharacter`, both the byte
  scanner and the XmlReader reference): a note of 215 symbols read as two dots.
- .doc: every read of a search batch is counted (the pass's chunks as the pass, nested; anything else of a built index as a
  re-read), the right-to-left sample too.
- The two-pass reference reads notes with the same direct reader (`ReadNoteTexts`); how the direct note text compares with the
  rendered note (the host's text before) is reported per file as "note parity" (informational): the direct reader follows the
  search rules - no list labels in note paragraphs, a tab a space, a note's mark drawn at its first mark only in .rtf, zero-width
  characters kept - while the rendered note shows what the pane draws.
- `RenderBlocksForDisplay(document, first, count, withNoteBodies: false)` (and `RenderBlocks(..., withNoteBodies)`): each block's
  notes as keys only (kind, number, label, empty body) - .docx, .doc, .odt, .rtf render no note body (.rtf parses it with the
  block and drops it).
- `--streaming-incremental`: the first window's provisional blocks (a TOC over the partial index) are compared once the index is
  complete, the rest at once.

## Paged view: blocks laid out only once their section is final (2026-12-10; PAGED_LAYOUT_VERSION 22)

- Page starts depended on index timing: the same file gave different pages from run to run (forcepoint-layout-1.doc: 125 or 132
  pages; the .doc sample's page 3625 moved). A pass laid out blocks past the sections the source had read, with the last listed
  section's paper; which blocks got which paper depended on how far the index had got.
- Two causes. (1) The demo source refreshed `sections` only once the index was complete, and took the known block count from
  block replies, so the count ran ahead of the sections; the app refreshed sections at most every 2 s with the same gap. Both now
  read count, completion and sections together (demo: in `scan`; app: in `refresh`, which `scan` calls). (2) .docx reads a
  section's w:sectPr at its END: blocks after the last one read belong to a section not known yet. `IWordDocumentWithSectionReach.
  SettledBlockCount` (Docx: the block after the last w:sectPr read; complete index: the block count) goes to the host as
  `settledBlockCount`; while the index builds, `measurePass` lays out no block at or past it (it scans further first).
- Check: forcepoint-layout-1.doc gives 132 pages on 4 of 4 runs; the 52-file local set matches its golden page starts;
  `--incremental-open` checks the settled count (within the known blocks, no listed section past it, all blocks when complete).
- Cost: in a one-section .docx (the section's w:sectPr is the body's last element) nothing is settled until the index is
  complete, so a first open (no sidecar) shows page 1 only after the full index: 4.3 s for the synthetic 1,000,001-block file
  (`--incremental-open 1000000`, Linux). Before, page 1 came at once but with Word's default paper, never corrected.

## Paged view: page starts that do not depend on where a pass starts (2026-12-13; PAGED_LAYOUT_VERSION 23)

- Cause: an empty paragraph's height is its min-height, which Chromium splits across columns anywhere (no line keeps it
  whole). A page starting inside one took y0 from the paragraph's pieces in the columns before, each placed by its left edge;
  the pass places pieces by their middle (`columnOf`). A piece starting left of its column counted as shown, y0 was the whole
  paragraph, and the next pass laid the page out higher (about 12 px) than the pass that went through it. Pass boundaries
  follow block weights and timing, so Bug50936_3.doc gave 50 or 51 pages run to run (base and head alike). Fix: the same
  middle rule (`inColumn`) in `splitStart`'s last fallback.
- Check: `layoutGolden.mjs --pages-per-pass <n>` (demo `?pagesPerPass=`, `PagedViewOptions.pagesPerPass`, unset in the app)
  lays the corpus out with passes of another size; the golden workflow's check side uses 3 against page starts recorded
  with 6. Bug50936_3.doc: identical page starts with 2, 3, 6 and 11 and over 5 fresh runs; without the fix 51 / 50 / 51.
- Golden workflow: the base layout gets this fix applied on top (`BASE_FIXES`), so its page starts repeat too.
- Also found by the corpus runs, not fixed here (both layouts alike):
  - A browser's first layout of a text can break pages differently from later layouts of the same text in the same
    browser (Windows runner: the .docx sample 4356-4373 pages first, 4374 every time after; Linux: the .doc sample 4009 vs
    4010). The workflow lays each file out once first, uncounted (`--warmup each`).
  - deep-table-cell.docx (5,000 nested tables in one block): the DevServer renders the block in 3.4 s and Chromium on the
    Windows runner never returns from laying it out.
  - forcepoint93-1.rtf: one pass finds 23,139 pages in 15 blocks; the frame after it takes about 19 s and the next pass
    about 47 s, the page answering nothing meanwhile. The harness now bounds every call into the page and starts a new
    browser after a page that does not answer.

  - deep-table-cell.docx again (2026-12-27): the block's HTML with the document's stylesheet, set in an empty page, crashes the tab ("Target crashed") in Chromium 131 (after 19 s) and 147, so no view
    of it can open, the flow view neither. Cut to its first tables: 500 nested ones take 67 ms in both; 1,000 take 250 ms in 131 and crash 147 at once. LibreOffice converts the file in 6.8 s.
    Design, not built: the table renderers stop at a depth (100, far under both) and write the content of deeper tables as paragraphs of that cell: every letter there and at the same offset, the deeper
    borders not. Not looked at: whether LibreOffice or Word has a limit of its own and what they draw past it; that comes first.

## Paged view: a break before the page's start inside its block (2026-12-13; PAGED_LAYOUT_VERSION 24)

- Cause: a page can start inside a paragraph after a page / column break of that paragraph (y0 pulls the part above up).
  The page's flow still held the break, which broke the column again: the text went on to the next page, whose start was
  the same - the page repeated until the layout gave up (ofz21385-1.doc: 27,000+ identical pages at the 40 min limit).
- Fix: `buildFlow` marks the start block's breaks at or before the start offset `.paged-break-done` (break-before: auto),
  counting text as `textNodes` does. ofz21385-1.doc: 492 pages in 12 s.
- Left: that fuzzing file still has 5 places where one page start comes twice in a row (a keep-lines paragraph with breaks,
  a column left empty by a break); the old layout has them too. Two breaks with no text between them in one paragraph:
  a page starting after the first marks both done (one offset cannot name two pages).
- Golden check criterion (user, 2026-12-13): pages must break in good places; minor differences are fine. Passes of 3 pages
  vs 6 differ on 7 of 849 files: 5 by a line or a few px on one page or a short stretch (same page count),
  parentinvguid.doc by an 8 px split of an empty paragraph, ofz21385-1.doc as above.

## Paged view: a one-section .docx shows page 1 before the index is complete (2026-12-13)

- Was (PAGED_LAYOUT_VERSION 22): a one-section .docx settles no block until the index reads its only w:sectPr, the body's last
  child: page 1 waited for the full index (synthetic 1,000,001 blocks, Linux: settled 0 of 738 known; the full scan 3.8 s).
- Now `DocxSingleSectionPrescan`: the first time the paged view asks for the settled count while the index builds
  (`DocxIncrementalIndexBuilder.PrescanSections`, from `SettledBlockCount` only, so the text view's first window does not pay),
  the body is inflated once as a stream (DeflateStream; nothing kept but the bytes from the first w:sectPr on, at most 64 KB)
  and byte-searched. Exactly one "<w:sectPr" and one "<w:body", and the w:sectPr the body's last child: the document has one
  section, and that element is read by a `DocxBodyBlockScanner` seeded at body level (same code, settings and rels as the
  index). Until the index's own scan reads it, the builder lists it as the section of every known block (layout, note rules,
  header / footer parts). Anything else (several sections, a w:sectPrChange, a cell's w:sectPr, several bodies): null, the
  old rule. Page starts cannot change: the section is the same values the index reads at the end.
- Measured (Linux, synthetic 1,000,001 blocks, 341 MB XML): settled 738 of 738 known after 311 ms (the prescan); first window
  9.4 ms (unchanged). A full read of document.xml at open for the paged view: one streaming inflate, constant memory.
- Check: `--section-prescan test-data samples`: 2,067 .docx, 1,833 predicted one section, 0 different from the full index;
  `--incremental-open`: every known block settled before completion, sections listed while building == the final ones.
- Not caused here: `--incremental-open`'s "heap at 50 % bounded" fails before and after (57 MB vs a 43 MB limit); see "List labels during a scan".
- Cost to know: the prescan runs under the document's read lock, so a very large one-section body holds other reads for
  its inflate once (341 MB XML: about 0.3 s). A damaged deflate stream gives no prediction (the old rule).

## Editing: formatting (2026-12-11)

- `DocxParagraphFormatter` (XML splicing): `FormatRange` splits runs at the range's ends (`DocxRunSplit`) and sets each covered
  run's properties (`DocxRunSetProperties`); neighbours with equal formatting are not merged (a merge would change bytes the
  edit does not own). `SetStyle` replaces / inserts `w:pStyle` as pPr's first child.
- Sources: rPr child order = EG_RPrBase then rPrChange (LibreOffice sw/source/writerfilter/ooxml/model.xml:13784; w14:* come
  after oMath, so new elements go before any extension element). Word sizes runs with `w:rtl` / `w:cs` by szCs, others by sz
  ([MS-OI29500] §17.3.2.38): Hebrew needs the Cs twins, so b/bCs, i/iCs, sz/szCs are written together (LibreOffice maps
  bCs / iCs / szCs to the complex font: DomainMapper.cxx:2268-2274, 2414-2430). Word's ST_HpsMeasure is 2..3277
  ([MS-OI29500] §17.18.42; the standard says unsignedLong). Direct `w:val="0"` turns a style's bold off: LibreOffice sets the
  normal weight for 0 (DomainMapper.cxx:2333-2340); [MS-OI29500] §17.7.3's even/odd rule covers style levels only, "not
  explicitly set in direct formatting" (the ECMA-376 §17.7.3 text itself was not re-read: from memory). Highlight names: ST_HighlightColor (model.xml:10978; LibreOffice also
  takes "auto", never written here).
- `DocxWindowedDocument`: one splice over the edited blocks (one undo step), journal paragraph types 6 (format) and 7 (style,
  with an optional definition).
- Styles are found by w:name, never by id (`DocxStyleCascade.ParagraphStyleIdByName`): LibreOffice picks Word's built-in
  styles by name (StyleSheetTable.cxx:1620-1650, ConvertStyleName); that a localized Word writes other ids (Hebrew "1" for
  heading 1) is from memory, not found in a source. The default paragraph style (and "Normal" when no style has the name)
  removes `w:pStyle`. A missing w:type counts as paragraph (ECMA-376 §17.7.4.17, from memory).
- No-op edits make no undo step and no journal record; format / style splices never join typing (`DocxLiveBody` Joinable).
  Runs inside content controls / tracked insertions are left and counted (`DocxEditOutcome.UnformattedRuns`; links: "Text inside links"); refusals carry
  `DocxEditRefusal`: the place's (Field, TrackedChange, Style, ..., Other), the document's (ChangedOutside with `KeptAt`, Indexing, WaitingEdits, TooBig), or a fault of ours (Inconsistent: not a refusal to the user).
  A place inside a surrogate pair is refused in every edit, by one check where a place meets a run's text
  (`DocxRunEditor.ThrowIfInsidePair`), as a place past the paragraph is: the page read it from another text. LibreOffice's commands never make one (node.cxx SwContentNode::GoNext /
  GoPrevious go by the break iterator; ndtxt.cxx SwTextNode::EraseText does not check); VS Code widens the range to the pair (textModel.ts validateRange). How long the letter a
  Backspace or Delete takes is, the document says (`CharacterLengthBeside`).
- Styles changed (`DocxWindowedDocument.Styles.cs`): each undo step holds the changed styles' whole XML before and after
  (`DocxLiveBody.StyleChange`); the cascade always has them as they stand (`StyleSetter`), the save writes the ones the history
  changed and the file does not have so yet over the part's, by id, every other byte kept. The index is built again (a heading's level, a list, may come from
  a style), not for a name alone. An undo past a save is journalled as a body change with its styles (record kind 10).
- Update to match: the paragraph's style chain above what the updated style is based on, then the direct formatting, make its
  properties; a base the paragraph's chain lacks is replaced by the default style (its properties would show through). The
  style keeps its own list and outline level; a linked character style gets the same run properties. A deleted style's
  paragraphs lose `w:pStyle`; note text and tables the editor does not model keep the name (drawn as the default style's).
- Missing styles (a notebook made before its template had headings): `DocxParagraphSetStyle.StyleDefinition` carries a whole
  `w:style`; `DocxStyleCascade.AddStyle` makes it known at once (resolved-style caches cleared); the save puts the styles the
  file's styles part still lacks before its end tag (other bytes kept), read from the file at save time so an overwrite keeps
  Word's newer styles; the overwrite reference check counts them as defined. The added style is on the edit's undo step and goes with it.

## Editing: paragraph marks and properties (2026-12-22)

What a command does is LibreOffice's (its source); what the file then means is Word's, checked by making each edit in real Word and comparing files:
`docs/EDIT-FIDELITY.md`. Code: `DocxParagraphMark.cs` (the mark's
look), `DocxParagraphEditor.Split` / `JoinContents`, `DocxWindowedDocument.NextStyle.cs`. A mark's revisions (w:ins, w:del, w:rPrChange) are not its
look: kept by a format, not copied to the new mark at Enter; the second half keeps w:ins / w:del, in the next style too, as its look does.
A tracked change of the paragraph's properties (w:pPrChange) ends at Enter, in both halves.

| | LibreOffice, and ours | Word (measured) |
|---|---|---|
| Enter | the second half has the first's properties but page break before, keep with next, no split (`ndtxt.cxx` SwTextNode::MakeNewTextNode) | the second half keeps them |
| Enter at a heading's end, in the body, a header or a note alike (SplitContentNode does not ask where it is) | the next style; direct properties and the look stay, an outline paragraph's own list goes (MakeNewTextNode, ChgFormatColl) (`DocxWindowedDocument.NextStyle.cs`) | the next style, all direct ones gone |
| Plain lines pasted | each is put in and split after (`parasc.cxx` SwASCIIParser::ReadChars), so where nothing follows the caret each line has the next style of the one before it (`SplitContentNode`, nSplitPos == nTextLen). Plain text alone: a copy from a document brings its styles (`DocumentContentOperationsManager.cxx` CopyImplImpl), as our rich paste does; RTF and HTML there: not read | every line keeps the heading's style (`paste-at-title-end`) |
| A style over direct formatting | paragraph by paragraph: numbering, a page break before and the direction stay (`docfmt.cxx` lcl_RstAttr), the numbering goes when the style names another list (`docst.cxx` ApplyStyles, bResetListAttrs); of the text's look only what spans exactly the whole paragraph goes, a character style stays (`txtedt.cxx` RstTextAttr) (`DocxStylePut.cs`) | paragraph properties go; of the text's, what most of the first paragraph has |
| Grow Font | from the shown size of the text's script, 2 pt more, one size for every script (`txtattr.cxx` FN_GROW_FONT_SIZE) (`DocxWindowedDocument.FontSizes.cs`) | each script's size from its own, on the size list |
| Range from a paragraph's start into another | the last one's properties (`docedt.cxx` sw_GetJoinFlags), the first's page break before (sw_JoinText); the first's when the range ends at the last one's end | the last one's always |
| Whole paragraphs, the range ending at the start of the last | that one is taken too (`docfmt.cxx` SwDoc::SetTextFormatColl, ForEach to end + 1) | it is left |

Not as LibreOffice, and why:
- Grow Font over several sizes: there each stretch of one attribute grows, its script read at the stretch's start, and a paragraph without an attribute set of its own is passed over
  (SwEditShell::GetItemOfScript over the ring). How text is cut into attribute sets is the state of its own model, which a .docx does not tell; ours takes each run by its own script.
- Not done: Ctrl + click on a style (all character formatting reset too), and a paragraph style put on a part of a paragraph as an inline heading (`docst.cxx` MakeInlineHeading); ours puts it on the paragraph.
- A recorded Enter, join, style or size step writes other bytes than before: `DocxEditJournal.FormatVersion` has to rise with this.

Paragraphs of one look are edited once, whatever their w14:paraId (`DocxParagraphShapeMemo`: the start tag is no part of the shape). 50,000 paragraphs with paraIds,
all selected, ms before (bf84d47a) and after, median of 5 in one run (51214289772, `scripts/style-speed-compare.ps1`): style 351 / 249, bold 333 / 191, clear 185 / 61;
with direct formatting 281 / 171, 266 / 176, 296 / 126.

## Editing tables (2026-12-15)

- A table block's text (`DocxTableText`) = its drawn cell paragraphs in document order, '\r' between two paragraphs of one cell and
  U+0007 between two cells (nested tables included), no mark at the end: places stay {block, offset}, as in a paragraph. The parser
  walks the XML once with its own stack and skips what `DocxBlockHtmlRenderer.RenderTable` skips (deleted rows and cells, cells
  merged into the one above), so the page reads the same text from its drawing (checked by the harness: `DrawnText`).
- Edits splice only the paragraphs they change; the block index is updated at the block (no scan: `LiveIndexMatchesFreshScan`).
  Over several cells the covered text is emptied, the cells stay, new text goes into the first. A range from the body covering a
  table whole removes it; covering it partly empties its covered cells. Text and table are never joined.
- A new table: `w:tblPr` (tblStyle, bidiVisual, tblW, tblLook), `w:tblGrid`, rows; child orders from wml.xsd (python-docx's copy of
  the ECMA-376 schema): CT_TblPrBase, CT_TcPrBase, CT_Tbl, CT_Row, CT_TrPrBase. `w:bidiVisual` runs the columns from the right
  (LibreOffice core f269e6c1, DomainMapperTableManager.cxx:418-423: WritingMode RL_TB); cell widths / spans / merges as LibreOffice
  writes them (docxattributeoutput.cxx:5188-5220). Right after another table an empty paragraph is kept between (two `w:tbl` side by
  side are one table to Word).
- Tab: LibreOffice GoNextCell, a row appended from the last cell (edtwin.cxx:2798-2806, trvltbl.cxx:39-98), not over a selection of
  several cells; Shift+Tab GoPrevCell (trvltbl.cxx:101).
- Rows and columns (`DocxTableEditor.Structure.cs`; LibreOffice core f269e6c1, sw/source/core/table/swnewtable.cxx): new columns keep
  the table's width, every column giving in proportion (NewInsertCol, 655); a cell over the place of a new column grows, a new cell is
  like the one beside it, its merge down too; a new row under a merged cell goes under that cell's last row (lcl_LineIndex, 1391); a
  selection of several cells reaches a merged end's last row, one merged cell alone is its first row (CreateSelection, 1708); when the
  row a merge starts in is deleted, the next row's cell starts it, with its own content (PrepareDelBoxes, 1588). As many rows / columns
  as are selected are put in. Deleting columns keeps the table's width too: their
  neighbours share the room, half each, at the table's edge all to the one (PrepareDeleteCol; Word makes the table narrower). Only the new or changed
  rows, cell properties, the grid and `w:tblW` are written. A width of `auto`, `nil`, or a table's share of the page (`pct`) stays; a
  cell's `pct` width becomes twips.
- A new cell (row, column, split) takes a look alone (`EmptyParagraphOf`, 2026-12-25): the properties of the cell's first paragraph and its mark's look, not its
  runs' (LibreOffice swtable.cxx InsTableBox -> ndtbl.cxx SwNodes::InsBoxen, RES_PARATR_LIST_AUTOFMT). Never what the document has once: note references,
  bookmarks, comment marks, pictures, ids, tracked changes, a section's end. Otherwise than LibreOffice: no page break before; a list stays in the cells a
  merge goes on over in a new row. Word's own new cell is not checked.
- Rows deleted beside rows that are deleted as a tracked change (not drawn): the caret goes to the next drawn row, else the one before, else under the table
  (`PlaceBesideRows`; LibreOffice fetab.cxx SwFEShell::DeleteRow). After every deletion of rows: the next row's first cell, or the last cell of the row before.
- Merge (`DocxTableEditor.Merging.cs`; same source file): the first cell keeps its properties with the right and bottom lines of the last,
  the texts follow in order, an empty cell gives nothing (PrepareMerge, 829-1003); a row left with only cells continued from above goes
  (FindSuperfluousRows_, 1007); an exact height of the row above it grows by its height (at least that, when its own is not exact: our
  choice, not checked in Word). Bookmarks and comment ranges of emptied cells are kept; an end that comes before its start
  takes the start with it. Text hidden in a cell continued from above (w:vMerge; never drawn) goes with its cell, and shows when a split
  frees the cell. The range grows to whole cells (our choice;
  LibreOffice's CollectBoxSelection, 330, rounds it or refuses), and over all cells of one `w:hMerge`, which become a `w:gridSpan`; skipped columns in it or tracked deleted rows / cells: refused.
- Split: rows a merged cell covers are used first (lcl_UnMerge, 1127), more go under its last row, whose other cells are merged down
  over them and whose set height is divided (InsertSpannedRow, 1191); the text stays in the first cell. Columns are equal; a table edge
  within 20 twips is used (so equal columns merged split back to themselves; unequal ones do not), others are added to the grid. Several selected cells are
  merged first, in the same edit (our choice; what Word does with their texts then is not checked).
- Checked against Word 16's own Insert > Table (docx-package-save.yml prints it; run 49533021863): the Table Grid style's definition,
  `w:tblLook` 04A0, `w:tblW` 0 auto, 108-twip cell margins ("Normal Table"), `w:bidiVisual` and cells taking the direction of a
  right-to-left paragraph; 63 columns made, 64 refused. From memory, not checked: cells taking the paragraph's style and alignment too.
- Measured (`--table-edit`, 50,000 paragraphs, this PC, one run): in memory insert 8 x 10 9 ms, a key 14-30 ms, a new row 20 ms, delete
  13 ms, undo 14 ms; big (sidecar) document 21, 16-76, 85, 15, 8 ms. A later run with the row and column commands: a row above 6 ms, a
  column after 8 ms, columns deleted 6 ms, rows deleted 5 ms in memory; 12, 11, 10, 11 ms sidecar.
- Typing in a cell, its undo and its redo read the rows they change, not the table (2026-12-25, `DocxTableRowIndex`, `ReplaceTextInTableLocked`, `UndoOrRedoInTableLocked`).
  Held for one table, the caret's: per row its bytes, its text length, two flags and how many paragraphs it has, summed in groups of 64 - 9.2 bytes a row, no text; and what its rows with list items do to their
  lists ("What a table does to its lists" below; nothing for a table without items). Made by the read of the table's text when
  the caret comes in (`ParagraphText`), or by the first key when none is held; kept through edits of other blocks (only its block's number moves, 2026-12-28);
  dropped by any other change of the table, an index made anew, a read of another table's text, and on close.
  | Step | VS Code | Ours |
  |---|---|---|
  | find the place | pieceTreeBase.ts `nodeAt`: down the tree by the sums | the groups' sums, then the rows of one group (the groups are 1/64 of the rows) |
  | write | `insert` / `appendToNode`: the typed text | `DocxLiveBody.ReplaceInside`: the changed bytes |
  | sums | `deleteNodeTail` and its like call `updateTreeMetadata`: the nodes above | the row's entry, its group's sum; the block's record grows in place (`DocxBlockRecordTree.ChangeBlock`) |
  | undo | the change's own range | the step's range: the rows it touches |
  What still grows: the read when the caret comes in, with the table (`--table-edit` prints it for 10, 2,000 and 20,000 rows); a key, with its row, so a row holding a big nested table
  costs that table; the first key after an edit elsewhere copies the block's notes, bookmarks and saved page breaks; typing joined over two far places of the table is undone as one
  range from the first to the last.
- The other edits in cells read and write their rows too (2026-12-25, `RowsOfRangeLocked`, `RowsForCommandLocked`, `PutRowsLocked`): the rows are read as a table of their own,
  with the table's head before them, edited by the same code as a whole table, and the bytes that differ are put in. Of two versions only the rows are compared; the block is not.
  | Edit | Rows read |
  |---|---|
  | Enter, a paste, a delete, a replace, formatting, a style, a table put in a cell, a table in a cell deleted | those of the range (a replace: from its first change to its last) |
  | rows put in or deleted, cells merged or split | those of the range, one above and one below, further while a merged cell goes on (LibreOffice looks at a merged cell's lines the same way, swnewtable.cxx) |
  | columns put in or deleted; a split that adds a column; a merge in a table whose w:tblGrid does not name all columns; a table style with row or cell marks to renew | all: each row has the column, or may have the mark |
  | undo and redo of any of them | the rows the step changed |
  The first table put in a document without the "Table Grid" style adds it: undoing that makes the index anew, and the next edit in the table reads it once.
  A range over more than the table reads the tables it touches whole: its cost is the range's. Rows that came or went move the numbers of the rows after them (9 bytes a row,
  nothing read of them). A note reference, a field, a bookmark or a saved page break that came or went: only the changed bytes are written, but the index reads the block again and the
  next key its rows. Differences from an edit made from the whole table: rows in a content control, and field codes, refuse a command only when they are among the rows read.
  Checks (`--table-edit`): random edits of every kind made from their rows and from the whole table give the same bytes and caret; the rows read are as many in 10, 2,000 and 20,000 rows.
- Measured (`--table-edit`, in memory, one LOCAL run, 2026-12-25; not a GitHub run, not beside Monaco), 10 / 2,000 / 20,000 rows: the read when the caret comes in 0.0 / 5.5 / 116.2 ms,
  a key's, undo's or redo's median 0.11 / 0.34 / 0.11 ms (longest 0.4 / 0.8 / 0.3), one row read each time, 10.6 / 9.3 / 9.3 bytes held a row.
  OPEN: the page draws the whole table again after a key.
- A step names only the bytes it changed, so a big document's edited paragraph is mostly in the file. For the text saved when another program changed that file
  (`DocxWindowedDocument.SaveEditedTextAsCopy`), what the file has of an edited block is held from its first edit on, once (`DocxLiveBody.EditedText.cs`): the paragraph; of a table
  the rows an edit was about. Before (from 2adfa64c on) the copy had the typed letters without their paragraph, so none.
  VS Code has no such case: it holds the whole file's text.

## Paged view: page backgrounds and watermarks in headers / footers (2026-12-15; PAGED_LAYOUT_VERSION 27)

- KleiKodeshProject#428: a full-page picture in the header, "behind text" (wp:anchor behindDoc, wrapNone), is a common way to
  give every page a background. The story measured it in the flow, so the header was a page tall, the body got its 48 px
  minimum, and Word's 4 pages became 66.
- WordPictureHtml.AppendStoryPlace writes --text-through (behind / front) on every wrap-none object, and --story-left /
  --story-top (area, then alignment or points) where the place is known: .docx DrawingML and VML, .doc FSPA / posh / posv
  (behind = fBelowText). .rtf / .odt do not read behind / front yet: taken as behind, so the story's text is never hidden. In a story (.paged-story) such an object is out of the flow; pagedHeaders placeStoryObjects puts it on the page.
- The story is drawn before the page body in the DOM, so under its text. "margin" is the body as a tall header moved it.
- --page-left / --page-top keep negative offsets now (they were clamped to 0).
- The file of #428: 4 pages, the picture 821 x 1052 px under the text on each page checked (1-3).
- Not yet: pctPosHOffset / pctPosVOffset, layoutInCell, exact places in .rtf / .odt stories (out of the flow, at their
  anchor). No .doc / .rtf / .odt file with a header background was viewed; .docx only.

## Replace All and undo / redo next to VS Code, end to end (2026-12-20)

Read from github.com/microsoft/vscode main (src/vs/editor/...). Each VS Code function stands next to ours, with every
difference and its reason. "Not read" means the file was not read this time.

| Step | VS Code (file: function) | Ours | Difference and reason |
|---|---|---|---|
| Choosing the route | contrib/find/browser/findModel.ts `replaceAll`: when there is no find scope and `matchesCount >= MATCHES_LIMIT` (19999), it calls `_largeReplaceAll`, otherwise `_regularReplaceAll` | One route, `DocxWindowedDocument.ReplacePlainLocked` (plain text); `replaceEach` for patterns | `_largeReplaceAll` takes the whole model with `getValue`, runs one `String.replace`, and makes one edit over the full range. That holds the whole document in memory, which the brief's rule 4 forbids. For 52,879 matches Monaco takes this route: its Replace All, undo and redo are each one 350-800 ms frame (run 50563962838). |
| Finding the matches | `_regularReplaceAll` -> `model.findMatches(..., MAX_SAFE_SMALL_INTEGER)`; `buildReplaceString` for each match | `FindPlain` reads block batches (`ReadFindBatch`) and matches in parallel (`Parallel.For`); each paragraph with a match is also rewritten in the same pass (premade `ReplacedBlock`) | VS Code searches the text in memory. We read the docx XML in windows and decode it, so we have a read stage (250-420 ms on the runner) that VS Code does not. Making the new text in the same pass is what `_largeReplaceAll` does (one pass over the text). |
| One edit, one undo step | `ReplaceAllCommand` -> `pushEditOperations` (textModel.ts `_pushEditOperations` -> editStack.ts `EditStack.pushEditOperation`): `applyEdits(ops, computeUndoEdits=true)`, then the inverse `TextChange`s sorted by old position and appended to one `SingleModelEditStackElement` | `ReplaceEachLocked` -> `DocxPieceRunBuilder` -> `SpliceRunLocked`: one `Splice` (one piece run over first..last changed block) pushed on `DocxLiveBody._undo`, plus `MarkLastTexts` (which blocks changed and their text deltas) | Same shape: one undo element per Replace All. VS Code keeps the old and new text of each change (`TextChange.oldText/newText`, serialized on `close()`). We keep piece references to the append-only buffers (`DocxPieceRun`), never a copy of the bytes. |
| Many operations become one | pieceTreeTextBuffer.ts `_reduceOperations`: 1000 operations or more become one operation (`_toSingleEditOperation`: unchanged text between edits read with `getValueInRange`, then joined) | The build adds kept stretches of 1 KB or more by reference (`AddExisting`), shorter ones as one copied read (`KeptByReferenceBytes`) | Same idea: one edit over the whole span. VS Code copies the unchanged text into one string; we reference it. |
| Buffer change | pieceTreeTextBuffer.ts `_doApplyEdits` (operations applied bottom to top) -> pieceTreeBase.ts `delete` + `insert` (`createNewPieces` cuts text into 65,535-char buffers; `computeBufferMetadata` after each) | `DocxPieceTree.Replace` with the built run | Same piece-tree splice. Block counts take the place of line-feed counts (difference 3a in the brief). |
| Content-change events | textModel.ts `_doApplyEdits`: `_decorationsTree.acceptReplace` for each change, then for each change one `ModelRawLineChanged` per edited line, plus `LinesDeleted` / `LinesInserted`, all sent as one `ModelRawContentChangedEvent` | Edit outcome `ChangedBlocks`: the blocks really changed, as [first, last] pairs (at most 4096 pairs); the page tells it as one `kind: 'blocks'` change | After `_reduceOperations`, VS Code's single change spans first match to last match, so it sends LineChanged for every line in that span, changed or not. We list only the changed blocks: fewer events than VS Code. |
| Undo / redo | textModel.ts `undo` -> undoRedoService `undo` -> editStack.ts `SingleModelEditStackElement.undo` -> textModel.ts `_applyUndo` -> `_applyUndoRedoEdits` -> `_doApplyEdits` | `DocxLiveBody.Undo` (`DoOrDropHistory(splice.Inverted)`) -> `UndoOrRedoBlocksLocked`; text-only path: `IndexAfterTextsLocked` | VS Code's undo replays the stored TextChanges through the same `_doApplyEdits`, so it sends the same events as the edit. Ours did not: the outcome had no blocks, so the page took the "reload all" path (`useNotebookDocument.ts`, edit-trail "reload all"). The Pages view then laid out everything after the shown pages again (the pass over blocks 66-430 that lays out 11 pages, 56-91 ms, in every undo and redo). Fixed (FastDocView 73e50f68): `LastUndoRedoChangedBlocks` comes from the step's `Texts.Blocks`; Core passes it as `ChangedBlocks` for a one-step undo / redo; the page sends a `'blocks'` change, as for Replace All. |
| View model | viewModel/viewModelImpl.ts `onDidChangeContentOrInjectedText`: line breaks computed for each LineChanged (`createLineBreaksComputer`), then `viewModelLines.ts` `onModelLineChanged` (projection replaced, prefix sums for view line counts) -> `ViewLinesChangedEvent`; `viewLayout.onHeightMaybeChanged`; `_handleVisibleLinesChanged` | Continuous view: `useFastDocViewDocument` `cache.splice` + `blocksChanged`; Pages view: `blocksChangedInPlace` | VS Code's view model touches every changed line, though cheaply (fixed line height, prefix sums). Ours marks the changed blocks dirty and keeps every other block's pages. |
| Heights | viewLayout/linesLayout.ts: heights change only with `onLinesInserted` / `onLinesDeleted` / custom line heights; a LineChanged with fixed line height moves no line | `PagedLayout`: changed blocks are laid out again, shown pages first, the rest in idle steps (`PagedView.idleLayoutStep`) | A code editor's line height is fixed. A changed paragraph's height can change in ours, so the pages are laid out again (LibreOffice: `SwLayAction::InternalAction` / `IsShortCut`, then `SwLayIdle`). |
| Render | browser/view/viewLayer.ts `RenderedLinesCollection.onLinesChanged`: only changed lines inside the rendered range get `onContentChanged`; browser/viewParts/viewLines/viewLines.ts `renderText` -> `_visibleLines.renderLines(viewportData)` | Rows of the shown window only (windowed rows / mounted pages) | Same: only the visible range is drawn again. |
| Drawing the shown lines after the edit (2026-12-20) | browser/view.ts `View.handleEvents` -> `_scheduleRender` -> `EditorRenderingCoordinator.scheduleCoordinatedRendering` -> `_scheduleRender(window)` (`dom.runAtThisOrScheduleAtNextAnimationFrame`): the next frame draws the changed lines from the view model, which lives in the same process - nothing is asked for | The text lives in the service. The page used to fetch the shown blocks again after the edit (`fastDocViewBlocks`, blocks 5-60 in the Pages view): one more round trip, 60-80 ms, before the replaced text was seen (run 50656130020: edit drawn at 505 ms, text seen at 578-647). Now the edit call names the shown blocks in its range (`FastDocViewEditArgs.DrawFirst` / `DrawCount`, at most 100); the service draws them after the edit under the same lock (`FastDocViewEditResult.DrawnBlocks`, only when the block count is unchanged); the page stores them in its block cache (`useFastDocViewDocument` `followContentChange`, only while the view's numbering is the file's) before the view is told | Tried and reverted (live run 50658645636). The sent-back blocks were used: the page's next fetch started at block 100, so blocks 5-99 were not asked for again. But the replaced text was still seen 100-145 ms after the edit was drawn (538 -> 682 ms in round 2; before the change 506 -> 578-647). The page call grew from 40-46 ms over the service's total to 67-92 ms (43 KB more to send and decode), and Replace All shown got worse (726/682/640 against 578/618/647). So the fetch was not on the critical path. Still to find: the 100-145 ms between 'edit made and drawn' and the first frame showing the text, while long `Response.arrayBuffer.then` frames (50-56 ms) run from block fetches the idle layout began before the edit (blocks 3393+). |
| Counting the matches again | findModel.ts `replaceAll` -> `research(false)`: a synchronous `findMatches` capped at `MATCHES_LIMIT` | "count again": async `fastDocViewFindPlain` batches (about 1 s after Replace All) | Ours is not capped and is not synchronous (a document-sized search). It does not hold up the shown text, only the count. |
| the find after Replace All | findModel.ts `_largeReplaceAll` -> `research(false)`: the whole text again | the worker that replaces a paragraph searches what it made (a table, a control, a paragraph with marks too); the answer says when no match is left (`DocxEditOutcome.HasNoMatchLeft`), and the page searches again only when one may be, or when what is asked changed meanwhile | a second read of the whole document is not needed for what the replace just wrote |
| Writing to disk | Not read (VS Code backs up dirty models through the workbench's working-copy backup, outside the text model) | The page queues `flush` (journal fsync and the first `KeepOriginal` copy) in the same edit queue as edits (`useNotebookDocument.ts` `scheduleJournalToDisk` -> `enqueue`), and the service runs it under `_readLock` | Run 50563962838: the first flush after Replace All took 5518 ms. The undo pressed meanwhile waited behind it in the queue (undo round 1 shown after 4236 ms; the service's own undo took 18 ms). Its two parts are being timed. |

Replace All build, 2026-12-21: VS Code's `_regularReplaceAll` finds the matches and applies the edit in one synchronous call on
the same buffer, and never reads the matched text again to check it. Our build now does the same for paragraphs replaced during
the find. It no longer reads their bytes back from the tree, hashes them or compares them (runs 50602118885 and earlier: re-read 136-229 ms, hash
about 50 ms). This is safe because the find and the build run under one edit lock, and the find reads the live body through the
block table. The build checks only that the block's length in the tree is the length the find read. The find records two
things the build would otherwise re-read for: whether the paragraph changed, and whether it may be blank (`MayBeBlank`, for the heading check). In test builds
(`VerifiesTreeBounds`) the old hash check still runs and throws on a mismatch.

Replace All, the unchanged stretches (2026-12-20), next to VS Code (findModel.ts `_largeReplaceAll`, read on main):

| Step | VS Code | Ours before | Ours now | Why it differs |
|---|---|---|---|---|
| Read the text | `model.getValue()` once: the whole text from the piece tree | find reads the body in batches (inflated, 235-279 ms on 123k paragraphs, run 50613806226) | same | no whole document in memory (dogma); the find is the one read |
| Matches and new text | one `String.replace` over that value | the find replaces each matched paragraph in the same pass | same | per paragraph, the edit stays local |
| Unchanged text between matches | part of the same new string (copied once, from the value already read) | short stretches (< 1024 bytes) read again from the tree and copied: `kept` 146-221 ms in run 50613806226 (in a big document each read inflates again) | short stretches kept from the find's batch, one right-sized array each, copied into the edit's buffer and dropped from the find's list, which shrinks as that buffer grows (peak: about one copy of the short stretches, the bytes the edit holds anyway; peak memory not measured); none before the first match; longer ones by reference as before | as VS Code: built from the bytes searched, not read a second time; the long stretches stay pieces (no whole copy) |
| Check | none | - | tree version from find to build (throws if other) and each stretch's length; under `VerifiesTreeBounds` bytes and block starts compared | one edit lock; checked, never assumed |

## The background layout gives way to input, next to LibreOffice's SwLayIdle (2026-12-20)

Read: sw/source/core/layout/layact.cxx on master (SwLayIdle::SwLayIdle, SwLayAction::CheckIdleEnd, SwLayAction::InternalAction).

| Step | LibreOffice | Ours before | Ours now | Why it differs |
|---|---|---|---|---|
| What is interrupted | `SwLayIdle::SwLayIdle` runs an `SwLayAction` with `SetInputType(VCL_INPUT_ANY & ~VclInputFlags::TIMER)`, `SetIdle(true)`, `SetWaitAllowed(false)` | Only the idle steps over dirty ranges (`idleLayoutStep`) watched input; the background layout of the whole book (`pump` -> `PagedLayout.planExtend`) ran one pass per animation frame regardless of input | The background layout watches input too (`watchInput`, `inputs` counter, `PagedLayout.inputCount`) | Same rule: every layout nobody asked for yields to input. |
| How it is noticed | `SwLayAction::CheckIdleEnd`: `m_bInterrupt = Application::AnyInput(GetInputType())`, called between frames in `InternalAction` and `FormatContent`; the loops stop at `IsInterrupt()` | - | `measurePass(..., isInterrupted)`: checked once the pass's blocks have come back; when input came since the pass began, nothing is measured, the next pass's prefetch is not started, and the pass is asked for again later (`INTERRUPTED`) | LibreOffice's layout reads its text in process, so it checks between frames. Ours reads blocks from the service, and that read can wait behind an edit for its whole length (run 50658645636: a pass's fetch of blocks 3393+ began just before Replace All, waited 618 ms on the edit lock, then measured in 50-56 ms frames right when the replaced text was to be drawn). The check sits where our pass can be late: after the read. |
| When it resumes | `SwLayIdle` is started again by the idle timer; the action resumes from the invalid pages | - | The pump waits until input has been quiet `IDLE_QUIET_MS` (as the idle steps do), looking again every `PUMP_INPUT_CHECK_MS`; a jump waiting for pages is never held back | A burst of keys (Replace All, then undo, redo) gets the page each time; a jump asked for pages it needs. |

The live test logs each pass given up (`[paged] background pass ... given up for input`, rig flag `__pagedViewTimings`).

Differences from LibreOffice, by choice:
- LibreOffice's `Application::AnyInput` asks about input queued right now. Ours asks whether input came since the pass began (a
  counter): our pass can wait behind an edit in the service for its whole length, and input during that wait is what matters.
- The 1.5 s quiet time before the background layout goes on is our own (the idle steps' `IDLE_QUIET_MS`); SwLayIdle simply
  resumes at the next idle timer. A burst of keys (Replace All, undo, redo) is answered with no background pass between them.
- Only background work gives way (`PagedView.isBackgroundLayout`): while a jump waits for pages, or a gap (pages not laid out yet)
  is in view - the wheel scrolled past the laid-out end - the layout goes on and does not drop its pass. LibreOffice formats the
  visible area in the non-idle action (`SwLayAction::InternalAction` / `IsShortCut`), which input does not interrupt.
  `playwright/pagedViewCheck.mjs` (run by paged-layout-golden.yml) checks that pages wheeled to show within 1 s.
- A pass whose blocks changed while they were read (the host's `staleFetch`) is made again at once, and is no error: before, it stopped the background layout until the
  next edit was laid out and stayed as the view's `lastError` (`PagedView.pump`; check: `playwright/overtakenPassCheck.mjs`).

## Replace All in the service: less work a paragraph, whole batches to the workers (2026-12-22)

Read: findModel.ts `replaceAll`, `_largeReplaceAll`, `_regularReplaceAll`, replaceAllCommand.ts `getEditOperations` (vscode main).

| Step | VS Code | Ours before | Ours now | Why it differs |
|---|---|---|---|---|
| Reading the text | `model.getValue(LF)`: the text in memory, as one string | every batch of about 0.75 MB opened the file, compared it with the one on disk and closed it (run 50937788814: 80-100 ms of the read in neither inflating nor finding blocks) | the file is held open for the one find, compared with the disk before it and after it | our text is in the docx on disk (no whole document in memory) |
| Finding and replacing | one `String.replace` over that string | the reading thread also found the blocks of each batch; the workers shared out one batch at a time | the reading thread only inflates; each batch (blocks found, searched, replaced) is one worker's; at most 6 batches held, gathered in block order | the text is inside XML, inflated in order: the rest of the work must not wait for that |
| One paragraph | - | its tags gone through twice (the text, then the new bytes), property tags one by one | `TryReadChars` notes where each piece of text stands (`Pieces`) and `TryReplaceEach` uses it; `w:pPr` and `w:rPr` are passed over in one search (`Reader.PassedOver`), read tag by tag as before when they hold their like, a comment, CDATA or an instruction | XML has no answer in VS Code; same bytes as the full editor (`--find-replace`, every paragraph of the test data) |
| Paragraphs the fast path leaves to the editor (a match over several runs), and the edit's first one | the same string | read again from the body, each inflating from a checkpoint (18-26 ms for about a dozen) | the bytes the find read are handed on (`ReplacedBlock.Left`) | find and build run under one lock |

## Replace All: what came before the first paint that VS Code does not have (2026-12-22)

Runs 51046316739 and 51046321790: shown after 383-563 ms, Monaco 310-371. Read on vscode main, the whole path: findModel.ts `replaceAll` ->
`_largeReplaceAll` -> `_executeEditorCommand` -> cursor.ts `CommandExecutor._innerExecuteCommands` -> textModel.ts `_pushEditOperations` ->
editStack.ts `pushEditOperation` -> pieceTreeTextBuffer.ts `applyEdits` -> viewModelImpl.ts `onDidChangeContentOrInjectedText` -> view.ts
`_scheduleRender`; findModel.ts `research` in the same task.

| Step | VS Code | Ours before | Ours now | Why it differs |
|---|---|---|---|---|
| Reading the text | in memory | inflated by one thread (98-123 ms), the workers waiting for it | the spans between deflate checkpoints inflated beside each other, at most four held (`DocxInflatedView`); every checkpoint is a place to resume at (zlib examples/zran.c) | our text is in the docx on disk |
| Making the edit | one string, then one edit (`replaceAll` over `model.getValue()`, `ReplaceCommand`) | found first, then built: the building began when the last match was found, though the reading thread had waited for the workers half of that time | each batch gathered goes into the new pieces at once (`ReplaceRun`), in that waiting; the new bytes are held a batch at a time, not for the whole document | our text is searched by several workers, put together by one |
| Counting the matches again | `research(false)` in the same task, before the paint | a step of 50 ms held the document while the shown blocks were asked for | the step ends when another request waits (`DocxWindowedDocument.IsWaitedFor`), its search going on for the next step | the count and the drawing are two requests to one service |

### The edit journal's disk flush does not hold the document (2026-12-22)

An undo right after Replace All took 1578 ms against Monaco's 768 (run 51119043475): the idle flush of the journal took 2609 ms while the
document was locked. Letting go of the lock is not enough on Windows: operations on a file handle that is not overlapped run one after the
other, so the next append still waited for the whole flush (5.5 s against 0.02 ms on an overlapped handle, run 51126849668).

| | VS Code | Before | Now |
|---|---|---|---|
| Where the write runs | a queue per backup file (`workingCopyBackupService.ts` `backup` -> `ioOperationQueues.queueFor`), scheduled after the change (`workingCopyBackupTracker.ts` `scheduleBackup`), never in the edit | under the document's lock | beside it: one flush at a time (`DocxEditJournal.FlushToDisk`), edits, undo and reads go on |
| What is written | the whole text again, to a temporary file moved over the backup | the edits' records, appended | the same records, the same format |
| Reaching the disk | `fdatasync` before the close (`diskFileSystemProvider.ts` `close`); when it fails, logged and turned off for the session | `FlushFileBuffers`; a failure goes to the caller | the same call; a failure goes to the caller, and the next flush tries again |
| What counts as written | the version whose write ended (`model.add(versionId)`); a queued backup of a version already there returns | not kept | the changes counted before the flush began; later ones stay to be flushed (`HasRecordsToFlush`); a flush with nothing new returns |
| Discard, save, close meanwhile | the delete waits in the same queue (`doDiscardBackup`) | waited for the lock | waits for the flush (`CloseFile`), so the handle is valid until it ends |

- The guarantee to the original's copy. Before: when it began, every edit of the document was on the disk, as none could come between.
  Now: every edit made before the flush call is; one made during the flush is the next flush's. The copy needs no more: it reads only the file,
  is kept only while that is unchanged, and is of use only with the journal's records (`RescueEdits` reads both).
- The overlapped handle, from .NET's source (dotnet/runtime release/10.0): `FileStream` keeps its own position, and every synchronous read and
  write passes it in and waits for its end (`OSFileStreamStrategy.Read` / `Write` -> `RandomAccess.ReadSyncUsingAsyncHandle` /
  `WriteSyncUsingAsyncHandle`); a seek sets that number only (`OSFileStreamStrategy.Seek`), `SetLength` writes the buffer first and cuts by
  handle (`BufferedFileStreamStrategy.SetLength`, `RandomAccess.SetFileLength`). `FileStream.Flush(true)` and `RandomAccess.FlushToDisk` end in the
  same `FileStreamHelpers.FlushToDisk`; the second does not touch the stream's buffer, which is the appending thread's.
- .NET Framework (net48) keeps the old way: the flush holds the document's lock and an edit waits for it (`FlushesBesideAppends` false; it has no
  `RandomAccess`). The net48 build is for the Word add-in (VSTO); KleiKodeshProject has no net48 project that references FastDocView now, its
  service is net10.
- A host must call `FlushJournalToDisk` and `KeepOriginal` outside `WordWindowedDocumentSet.Use`, whose lock it would hold otherwise.
- Finding a font's file (`WindowsFontFamilies.cs`, `WordFontFile.cs`, 2026-12-24). It was a table of known files, then a scan of the name table of
  every installed font file, inside the first draw and so inside the document's lock: a document naming a font that is not installed paid it (run
  51506762990, a GitHub Windows machine: 274 files, 1789 ms cold, 44 ms when another process had just read them). Now DirectWrite is asked, whose
  font collection the Windows font cache service keeps; no font file is opened (same run: a family not installed 0.2 ms once DirectWrite had started).
  A new notebook's own font, "Frank Ruehl Libre", is not one Windows ships, so on a machine without it the first draw of the first notebook paid the scan.
  DirectWrite's own start is made beside the making of the host's document set (`WindowsFontFamilies.Begin`), not in the first draw. Which step a slow
  draw stood still in: `WordDrawTimes` (index, reading, fonts), which the app's service writes into its timing line.
  Office's cloud fonts are not in that collection and LibreOffice does not look for them (salfont.cxx `GetDevFontList`: the system's fonts and its own),
  but Word draws with them: a family is looked for in the folder of its name. A Japanese document (and the Office theme) names Yu Mincho "游明朝":
  the names are compared as LibreOffice searches them (`FontSearchName.cs`: unotools fontdefs.cxx `GetEnglishSearchFontName` and its table), so the
  same file has the same line heights whenever it is opened. A name in another language that is not in the table is not found, always.
  The GDI names are asked first (`CreateFontFromLOGFONT`), which is Windows' rule and not LibreOffice's: Word names a weight as a family of its own
  ("Yu Gothic Light"), and GDI finds that and a full name of up to 31 letters. LibreOffice looks among the families it listed, then by the name's parts
  (PhysicalFontCollection.cxx `FindFontFamily`, which also tries a font of the same measures and the name without its script; it lists one name a family, salfont.cxx `ImplGetDWriteName`). Data as Word: Word cuts a name at 31
  letters, a LOGFONT's length, when it opens the file, and draws what GDI finds by the cut name (`scripts/word-font-name-probe.ps1`, run 51537807645):
  "Segoe UI Variable Display Semibold" and "Bahnschrift SemiBold SemiCondensed" with those fonts, a short full name ("Arial Bold Italic") with that
  face. So GDI is asked here with the cut name too. Found by the scan and no longer: a long full name GDI does not know by its cut form, and a variable
  font's full name; they get the line height of an unknown name (`SingleLineHeightEmOf`). Known difference: Word draws "Times New Roman Grassetto
  Corsivo" and "... Pogrubiona kursywa" with Times New Roman regular, an unknown name with Cambria; why the first is not checked. Word draws "Segoe UI
  Variable" and "Segoe UI Variable Regular" with Segoe UI, ours takes the former's own file. Found otherwise than by the scan: a family of many weights gives its weight 400, not the first
  file by name; and fonts registered outside the font folders are found. So saved page layouts are laid out again (`PAGED_LAYOUT_VERSION` 41). No
  index and no journal holds a line height: only the renderers ask for it (looked through: .docx, .rtf, .odt, .doc and markup index, edit journal).
  LibreOffice lists its fonts from the same collection (vcl/win/gdi/salfont.cxx `ImplEnumDWriteSystemFonts`); a browser finds a family in it (Skia
  SkFontMgr_win_dw.cpp `onMatchFamily`). A cloud family's folder holds several weights: a typographic
  family name (ID 16) counts only when no face has the name for its own (ID 1 / 4), else Light, listed first, was taken for Regular. DirectWrite failing to
  start leaves the process without installed fonts, as LibreOffice's
  `ImplEnumDWriteSystemFonts` lists none then; any error on one font counts as not installed until the next start. Neither is told, and neither was seen in a run. A variable
  font's named weight ("Bahnschrift SemiBold Condensed") is measured by its file's default instance: its widths are not that weight's. Harness: `--font-lookup`, and `--font-lookup-first` for the first look-up of a process alone.
- Keeping the original (`DocxWindowedDocument.OriginalCopy.cs`, 2026-12-24). In live run 51449197223 it took 50.5 s, and the first
  draw of the same document as long (50 466 ms). Most likely that draw held the document's lock while it read every font file ("Finding a font's
  file"; the log does not name the step) and the copy waited for the lock: its look for an original kept before (`File.Exists`, a folder listing,
  deletes, the file's stamp) and its move at the end were inside the lock and inside the host's `Use`. Now
  the lock is held for the document's own values only, asked again before the move and after it. VS Code (`workingCopyBackupService.ts`
  `backup`): one queue per backup, the state asked again when its turn comes, a temporary file moved over the backup and deleted on a failure.
  Its delete (`doDiscardBackup`) waits in the queue; ours does not wait, and the copy that ends too late deletes itself. While the copy is at any step:
  - an edit, a block fetch, a second flush: the original is kept; the second flush leaves it to the first (`OriginalsUnderWay`) and is answered at once;
  - an undo of all edits, then new ones, flushed: the original, kept by the first call, which goes round again if it had dropped its copy;
  - a save, a discard, an undo of all edits: nothing is kept; a save deletes what it finds, what comes later deletes itself (`Generation`);
  - a discard and a new edit, flushed: the original, kept by the second flush, which waits for the first (`OriginalGateOf`);
  - a close with unsaved edits: the original, as the journal stays too; when the next opening saves or gives them up meanwhile, the journal is gone and nothing is kept;
  - the file changed outside: nothing, unless the copy was whole already.
  - an undo of all edits and then a delete of the notebook: the copy stops at the next megabyte (`CopyWhileWanted`) and the document's file is let go before
    the disk has the copy, so a delete that wants the file for itself waits for one megabyte's reading at most;
  - the file away for a moment (a program that saves by deleting and renaming): no error; the call looks again for a second (nothing more may be typed, so no
    next flush would ask), then the next flush does. Its folder or drive missing is no error either;
  - a call that comes only after another copy of the file saved it: nothing, and the newer original stays (the file's stamp is compared before anything is deleted).
- The host answers a flush once the journal is on the disk and lets `KeepOriginal` run by itself: a save, a close and the page's next edits wait for no
  copy (VS Code `workingCopyBackupTracker.ts` `scheduleBackup`: a timer of its own, its error logged).
- What still waits for the disk under the lock: the file work of a save, a discard and a close themselves; a first read of a part of the package
  (styles, headers) and the stamp of a big document's file. A disk that does not answer for the document's own file holds those up as before.
- Checks (`--editing`, `--keep-original`, `DocxEditJournalTest.KeptWhileTheDiskWaits`, `KeptAgainAfterAnUndo`, `KeptTooLate`, `StoppedWhenNotWanted`, `KeptOnceTheFileIsBack`): each step held up, against each case above, held and over the file.
- Checks (`--editing`, `DocxEditJournalTest.RunHeldFlushChecks`): a flush held open against edits, undo, close and reopen, save, discard, a cut-back
  append, a second flush; a flush that fails; the journal's bytes read record by record.

- Page starts no longer depend on how far the index was: withEndnotes (pagedEndnotes.ts) did not pass on `settledBlockCount`, so a block
  whose section's end was not read yet took the columns of the section before it (dor-hamelaktim-shabbat.docx: 7 different layouts in
  12 openings, on 558ef091 too; one in 14 after). pagedViewCheck.mjs caught it as a page showing the next one's first line (50972118697).

## Spaces before and after a paragraph past Word's limits (2026-12-22)

forcepoint93-1.rtf (`\sa` past 2^31) had 107,374,182 pt after a paragraph: the pages view made 20,084 empty pages of it in 40 minutes.
Measured in Word (word-pdf run 51148139134, `test-data/paged-spacing/space-limits.docx` and `.rtf`, 17 values each before and after):

| Twips in the file | Word, .docx | Word, .rtf | LibreOffice, .docx after (DomainMapper.cxx, `convertTwipToMm100_Limited`) |
|---|---|---|---|
| 31680, 31681 | as stated | as stated | as stated |
| 32000, 32767 | as stated | none | as stated |
| 32768, 40000 | as stated | none | none |
| 65535 | none | none | none |
| 65536, 65736 | 0, 10 pt (the low 16 bits) | none | none |
| 2147483647 | none (low 16 bits 65535) | none | none |
| -200, -31680 | 3266.8, 1692.8 pt (the low 16 bits, unsigned) | the same | none (a negative value is left out) |
| -32768, -40000 | 1638.4, 1276.8 pt | none | none |

Ours is Word's (`WordParagraphFormatting.WordSpace`, `WordRtfSpace`). The .rtf limits, measured one by one (`space-bounds.rtf`, run 51175039723): 31681
and -31681 count, 31682 and -31682 up to 31999 do not, and `\sa200\sa40000` is 0, not 10 pt. A .doc saved by Word from the .docx keeps the 16 bits and
Word reads 65535 as none there too (`space-limits.doc`, runs 51179024748 and 51180688910). LibreOffice reads the .docx space before without a
limit (`LN_CT_Spacing_before`). An .odt has no such limits (its lengths are not 16 bits): the space is as stated, and only what a page shows of it is
capped like the others' (`SpaceCss`, below).

In a table cell, a header and a note (run 51175039723, `space-cells.docx`, `.rtf`, `space-stories.docx`) the numbers are the same: `w:after="-200"` is
3266.8 pt in a cell too. What Word does with it: the page ends there, no empty pages follow; a header's
text starts at 36 pt and the body at 432 pt, half the page. A browser's table row goes on through as many pages as the space is high (four
empty ones here), so in the pages view a space past 31681 twips is at most a page's height, half the paper's in a header or footer
(`WordParagraphFormatting.SpaceCss`, `--paged-body-height`); the scrolling view has the full space.

| `space-cells`, `space-stories` | Word | ours |
|---|---|---|
| cell, after -200 or 40000 | the paragraph moves to a page of its own; the cell's next paragraph is below the paper's edge, not seen; the next row on a new page | the paragraph stays, the cell's next paragraph starts the next page |
| cell, before -200 or 40000 | a page of its own, the paragraph and the next one below the paper's edge, not seen | the paragraph starts the next page |
| pages of `space-cells.docx` | 13 | 7 (every line seen; Word's lost lines are not copied) |
| header, after -200 | body from 432 pt | body from 432 pt |
| note, last paragraph after -200 | the note's space runs into the next page: 2 pages | the space takes no room in a note (`NOTE_SPACE_LIMIT`): 1 page, every note shown (as high as the page it left the note no page it fits on, and notes 2 and 3 were not shown at all) |

Contextual spacing, a box and a note (`space-contextual.docx`, Word run 51273857139; spaces of 2000 pt):

| | Word | ours |
|---|---|---|
| three paragraphs of one style, contextual spacing | together, the paragraph after them on a new page | the same: none of the three has a space beside another ("Contextual spacing" at the end) |
| two bordered paragraphs, the space between them | the second on a new page | the same: past the limits it is a margin, not the box's padding, inside which a browser ends no page |
| contextual spacing in a cell | the second paragraph on a new page, the third below the paper's edge, not seen | the first two together, the third on the next page |
| a note with it between its two paragraphs | the paragraph after the reference on a new page | the note whole, the paragraph on the same page |

A saved reading position in an .odt with a title over a table of contents (its title is a block now) opens one block early, once for each title
before it. Saved page starts are not used across the change (`PAGED_LAYOUT_VERSION` 40), and `IndexFormatVersion()` lets the app put the index's
version into the name of what it saves by block number.

Recorded again, with the letters (`test-data/paged-golden/letters.txt`, new), from golden run 51692350357: 931 documents, 881 laid out whole. No document
loses or doubles more letters than before, 42 fewer; one page a pass and three give the same pages in all but dor-hamelaktim-shabbat.doc. 18 of the changed
starts were the base's already (objects in headers and footers take no room, 92af0de7: this file was older). Known faults, not right yet:

| Kind | Documents |
|---|---|
| Letters on no page or on two | the 76 in letters.txt, most of all tdf148897.odt (twice 1,234), forcepoint-layout-1.doc (lost 1,110), forcepoint-xstor-1.odt (twice 617), forcepoint-3.rtf (322 / 137), hon-yosef.doc (lost 414), tdf122452.doc (twice 402), 60316.docx (lost 386): counted by the check, not looked at one by one |
| Pages, ours / LibreOffice's | 60316.docx 16 / 1, corpus line 650 2 / 1, 176 51 / 52, 482 8 / 7, 486 8 / 10 |
| Not the same each time | dor-hamelaktim-shabbat.doc 3,775 or 3,772: its tables of contents are built from the headings indexed so far, and the pages are not measured again when the index is whole |

Page starts recorded again (`test-data/paged-golden/page-starts.txt`, golden run 51180819966; head, verify and tiny agree). An index's title is one
block more, so every later start's block number grows by one for each title before it; beyond that:

| File | Pages before, now | Why |
|---|---|---|
| forcepoint-dtor-1.odt, page-remove-fly-table.odt, tox-update-wrong-pages.odt, ooo96040-2.odt | the same | the title takes a line of its page, so a page or two in the index end a line earlier or later |
| tdf152307.odt | 14, 15 | the title has a page break before it (style P91, its own page style): LibreOffice has 15 too, "Inhalt" on top of page 3 |
| tdf113284.odt | 82, 83 | the title of the index at the end has a page break before it (style P49): it starts a page, as in LibreOffice (its page 76); before, the entries went on under the bibliography. LibreOffice's 81 pages are not comparable: it sets this index in columns (6 pages), here it is one column (22), not new |
| tdf92714_TOC_pageBreak.odt | 0, 1 | the title is its only text |
| abi11870-2.odt | without end | not new: block 130 repeats; the recorded pages are those within the time limit |
| forcepoint93-1.rtf | without end, 8 | the space past Word's limits |

A number past 32 bits (`\sl-4294967295`) was int.MinValue and `Math.Abs` threw: the paragraph was "[this part of the document could not be read]".
The parser's least number is now -2147483647.

## List labels during a scan (2026-12-22)

`--incremental-open` failed "heap at 50 % bounded" (run 51086698071): the build of the 1,000,000-block document held 51 MB at 50 %, the limit
is 1/8 of the text parts, 45.9 MB. Table by table (`.github/bench/OpenMemoryBench`, `open-memory.yml`, run 51171237104): the finished labels
28 MB (the lookup with the labels' strings 20.6, the list 7.3; 100,444 different ones), the six per-block lists together 12 MB, the rest 11 MB.

Read: VS Code main, tokens/contiguousTokensStore.ts, encodedTokenAttributes.ts, model/pieceTreeTextBuffer/pieceTreeBase.ts and
pieceTreeTextBufferBuilder.ts; LibreOffice master, sw/source/core/SwNumberTree/SwNumberTree.cxx, sw/source/core/doc/number.cxx,
sw/source/core/txtnode/ndtxt.cxx.

| | VS Code | LibreOffice | Before | Now |
|---|---|---|---|---|
| What is kept per line / paragraph | numbers: line starts in typed arrays (`createLineStarts`), a line's tokens as (end, 32-bit metadata) (`ContiguousTokensStore.setTokens`, `MetadataConsts`) | a number in the list's tree (`SwNumberTreeNode::mnNumber`) | the finished label: text, context, CSS, w:pPr, once in a list and once in its lookup | numId, level and the list's counters as varints (`DocxListLabelTable.Add`) |
| When the shown form is made | when a line is asked for (`ContiguousTokensStore.getTokens` makes the `LineTokens`) | when the paragraph is drawn or read: `SwTextNode::GetNumString` -> `SwNumberTreeNode::GetNumberVector` -> `SwNumRule::MakeNumString` | while scanning, for every list paragraph | when a block's label is asked for (`DocxListLabelTable` indexer -> `DocxListLabeller.LabelOf`) |

- Where ours differs from LibreOffice: its number is worked out from the tree when it is not valid (`SwNumberTreeNode::Validate`); a windowed
  reader has no tree of every paragraph, so the counters are kept as they stood at the paragraph.
- Reading the scanned blocks through the compact table, as after the build, was not needed: the per-block lists are 12 MB, and it would inflate
  and scan a block's span again for every window behind the scan.
- The index file is unchanged (it never held labels). Every scan has the new form: the build, a span of the compact table, quick search.
- Against master in one run (51175886527, Windows; medians of 7 processes each, alternated), the 1,000,000-block document: held at 50 %
  51.1 -> 24.1 MB; open + first window 12.1 -> 12.2 ms; to the 50 % window 466 -> 377 ms; a window back 2.8 -> 2.8 ms; on to the end
  2677 -> 2565 ms; GC pauses 81 -> 9 ms. dor-hamelaktim-shabbat.docx: held 29.0 -> 14.8 MB; first window 32.1 -> 32.0 ms; a window back
  24.9 -> 21.0 ms. The answers of the partial index at 0 / 10 / 50 / 90 % (windows' HTML, every known block's offsets, kind, style, label, open
  fields and length, headings, sections, notes), a search while building, and the finished index: the same digests as master.
- A damaged numbering.xml. The label is made after the scan, so a definition must not go away in between: `DocxNumberingDefinitions` used
  to drop every list at the first malformed element and read the part again up to the error (the w:num elements come last, so no list was
  left; which labels were shown depended on what had been asked for before). Now a malformed w:abstractNum / w:num keeps what precedes its
  own error and the others are read (`DocxNumberingPartSlices.Parse`), also when it lacks an end tag or has one too many: a definition is cut
  at its own end tag, or where the next one starts. Still parsed whole, up to the first error only: a part cut short, with a quote left open,
  or with an open element outside the definitions. LibreOffice shows nothing to follow here: the parser's error leaves
  `OOXMLDocument::resolveFastSubStream(NUMBERING)` and `resolve` before the body is read, and `WriterFilter::filter` reports a wrong format.
  New lists in such a file (Bullets, Numbering, a paste) are put between the part's bytes, which stay as they are
  (`DocxNumberingPartSlices.With`); the save used to throw the parser's XmlException. Where the part cannot be cut, the edit itself is refused
  (`DocxEditRefusal.Lists`), never the save.
  Check: `--malformed-xml`.

## A paragraph style that raises or lowers its text (2026-12-27; .docx, .doc, .odt)

Superscript, subscript or a position in a paragraph's style went on the paragraph's own element. A block has no baseline to be raised from, and the raised run's `line-height:0` left
its lines no height: a paragraph of three lines was 0 px high, its lines drawn over each other, in the flow view and on the pages. At a page's top such a line stood above the text area:
apache-poi/parentinvguid.doc lost 42 letters and their footnote. .rtf was right, its paragraph element carries no run formatting.

| | LibreOffice (file:function) | Ours | Difference and reason |
|---|---|---|---|
| Height of a superscript's line | swfont.cxx `SwSubFont::CalcEscHeight`, `CalcEscAscent`: an automatic escapement has the unshrunk font's; its PDF: 13.8 pt between lines, as unraised text of 12 pt | the element keeps its real size and line (`WordRunFormatting.WithoutBaselineShift`), the runs are raised (`ToCssInParagraph`) | None. Beside runs of another face or size the paragraph keeps its strut (`PlanRunLines`, `WordParagraphLineBoxes.ApplyRuns`): a line of raised runs alone has nothing else to be high by |
| ... of text raised by points | the same functions: an escapement of its own makes the line higher (a run's w:position, a .doc) | higher by the points | 0.9 pt for +6 pt on 12 pt text, and a .docx style: below |
| Exact line spacing | itrform2.cxx `SwTextFormatter::CalcRealHeight`, `SvxLineSpaceRule::Fix`: the line's height is set, whatever is raised | the element's exact line, the runs `line-height:0` | None |
| The list number | txtfld.cxx `SwTextFormatter::NewNumberPortion`: its font is built from the paragraph's, the level's own character format over it (`SetDiffFnt`) | raised too, unless the level sets the baseline (`DocxListLabel.IsOnBaseline`) | None |
| An empty paragraph | as high as its mark's font | the same | None |
| A run set back to the baseline | `LN_EG_RPrBase_vertAlign`: escapement 0, size 100 % | no span; its size is the paragraph's (it was the shrunk one). In .odt each piece of text is raised by itself, never the text:span around it (`OpenRaised`) | None |
| `w:position` in w:docDefaults | DomainMapper.cxx `LN_EG_RPrBase_position`: left out, "MS Word seems to ignore this in docDefaults" | left out | None |
| `w:position` above 0 in a .docx style | the same case of the importer: it gives the position up for an automatic superscript, 58 % of the size ("DON'T FIXME ... tricky"), so its lines stay 13.8 pt apart; below 0 by its points (`processDeferredCharacterProperties`), as a run's and a .doc's | by its points, not shrunk, as a run's own w:position, .rtf and .doc | An approximation of the importer, not a rule of its layout. +6 pt on 12 pt text, from line to line: ours 19.8 pt, for a run too; LibreOffice 20.7 for a run (`CalcEscHeight` takes the 50 % of the font's line, 13.8, not of its size); Word 17.25 for a style (word-layout-probe.ps1, "raised") |

Checks: `--raised-styles` (three formats, spans in spans; a letter typed there writes no property). Over the 5,442 files of test-data the HTML of 75,489 blocks and notes: 127 changed, all of paragraphs like these.

## Text inside links (2026-12-22)

A link's text is the paragraph's text: it counts in the edit offsets, takes formatting and is typed in, for `w:hyperlink` and for a
`w:fldSimple` whose code is HYPERLINK (`DocxLinks`). A complex HYPERLINK field's result runs were counted by formats already; typing in a paragraph holding a
complex field's code is still refused. LibreOffice read at 519be9d0 (master), VS Code at 1789a0bd (main).

| | LibreOffice | VS Code | Ours |
|---|---|---|---|
| What a link is | a character attribute over the text, for `w:hyperlink` and both kinds of HYPERLINK field: the import sets HyperLinkURL on the range and makes no field (`Handler.cxx` OOXMLHyperlinkHandler::writetext, `DomainMapper_Impl.cxx` PopFieldContext) | a decoration over the text (`links.ts` LinkDetector) | the element; its runs are the paragraph's (`DocxRunEditor.RunIndexes`) |
| Formatting part of it | formatting is split against formatting only, the link stays one attribute (`thints.cxx` SwpHints::BuildPortions) | decorations lie over each other | runs split inside the one element |
| Its character style (Hyperlink) | kept under direct formatting (`BuildPortions`: CHARFMT and AUTOFMT are two attributes) | - | `w:rStyle` kept |
| Clear formatting | the link and character styles are not in the reset set (`textsh1.cxx` FN_FORMAT_RESET, aResetableSetRange) | - | the same. With a caret alone LibreOffice resets the whole link (`docfmt.cxx` SwDoc::ResetAttrs); ours formats a selection only |
| Text typed at its edge | outside: DontExpand, LockExpandFlag, DontExpandStartAttr (`txtatr2.cxx` SwTextAttrNesting; `ndtxt.cxx` Update, InsertText) | outside: NeverGrowsWhenTypingAtEdges (`links.ts`; `intervalTree.ts` nodeAcceptEdit) | outside, in a run with the link's run's look less its character style (`DocxLinks.OutsideAt`) |
| Text typed over a selection | a link that ends with the selection, or that the selection starts in, goes on over it (`wrtsh1.cxx` SwWrtShell::Insert -> `editsh.cxx` Insert2 FORCEHINTEXPAND; `ndtxt.cxx` EraseText keeps an attribute ending with the range); one that lies inside goes; before one whose first part was selected: outside | a decoration the edit covers collapses (collapseOnReplaceEdit) | LibreOffice's. Not yet: over several paragraphs, a link whose whole text ends the selection goes; in LibreOffice the text is in it |
| All its text deleted | the attribute goes (`ndtxt.cxx` EraseText, GCAttr) | - | the element goes, marks in it (bookmarks, comment ends) stay; one holding a picture stays |
| Enter inside it | both paragraphs hold the link (`ndtxt.cxx` CutImpl) | - | the element is made twice, with the same attributes |
| Find / replace | written over the old characters, whose attributes stay (`ndtxt.cxx` ReplaceText) | - | the run of the first character (Word) |

- Real Word (docx-package-save.yml 51168096443, through COM): bold on part of a link splits the runs in the one `w:hyperlink` and keeps
  `w:rStyle` Hyperlink, and so do both of its clear formatting commands; typing over a whole link stays in it; Enter inside one leaves both
  paragraphs' text a link. Ours is the same there. It differs from LibreOffice, whose rule ours follows, at the edges: text typed after a
  link is outside it but keeps the Hyperlink style (blue, underlined, no link); text typed right before it goes into the link without the style.
- A link holding a field's code or a tracked deletion in a run of its own (a table of contents' entry with PAGEREF) is no text of the paragraph, as before links were: left
  whole, byte for byte, its runs told as unformatted; the text beside it is found, replaced and typed in, in table cells too. (LibreOffice makes the
  PAGEREF a field inside the link's text, one character of the paragraph; ours has no such field in the body yet.)
  - Deleted with the text it stands in (`DocxLinks.LeftWhole`): strictly inside the range, or in a paragraph the range runs through. LibreOffice deletes the ends' text and the
    paragraphs between whole (`DocumentContentOperationsManager.cxx` DeleteRangeImplImpl). It has no length here, so one exactly at the range's edge stays (note
    references go by the same rule), unless the edge is the document's own
    (`DocxParagraphReplaceRange.DocumentEdge`: select all, Ctrl+Shift+Home / End): a contents link that is the whole first paragraph goes with select all; a find's match over it leaves it. One holding a single end of a field is refused: the other end would stay.
  - The page maps drawn places to the file's when the selection is made and keeps the paragraph's drawn text with it, so a row scrolled away since is still
    mapped (app `notebookDomText.ts` alignDrawn). VS Code converts at the same moment (`oneCursor.ts` _setState, convertViewPositionToModelPosition). An offset does not
    tell the two sides of such a link: a copy sends them beside it (`SelectionText` startsPastNested, endsPastNested).
  - A cut writes the clipboard, then deletes, as VS Code (`clipboard.ts` registerExecCommandImpl). VS Code's delete is refused only where the whole editor is read-only; ours may be
    for the range, so it is asked first with nothing edited (`DocxWindowedDocument.CheckDelete`: the edit's own code up to the splice), and what that made is the delete's
    when it comes next (`_checkedDelete`, the same body and range; any edit, undo, redo or save lets go of it): a cut makes it once. LibreOffice asks a flag alone (`basesh.cxx` SID_CUT:
    `IsSelObjProtected`), copies, then deletes once (`swdtflvr.cxx` SwTransferable::Cut: `DeleteSelection`).
  - Not yet: in the page, typing in a paragraph that shows such a link, and a deletion that starts or ends in one, are refused; format and copy work. The service accepts
    them, but text typed at the link's place always goes before it, whichever side the caret is on.
- Runs in a tracked insertion, a content control or a smart tag, in a link too, are still not counted (`NestedRunCount`); so is another simple field's result.
  In the page (app `useFastDocViewEditor.nested.test.ts`), typing, Backspace, Delete, Enter, paste, cut, character formats, notes and new tables are refused in a paragraph that shows such
  text; its style and paragraph formats work, and take the block alone. A new style takes the look at the caret's place, found by comparing the drawn text with the file's
  (`notebookDomText.ts` placeInOther). Where the inserted text repeats the letter beside it and two looks meet there (a bold `a`, an inserted `a`, an italic `a`, the caret after
  the inserted one) it takes the italic, not the bold; inside the inserted text it takes the look before it, LibreOffice the inserted text's own. Both go when such runs are counted
  (docs/NESTED-RUNS-DESIGN.md). The keys: checked in jsdom, where the test plays the browser; not checked in a real browser until the live
  check (app `e2e-hosted/nested-checks.mjs`) has run.
- The find's byte reader (`DocxParagraphText`) goes into `w:hyperlink` itself and past every simple field but a HYPERLINK one; that, and a link in a link that holds a code or a third link, are left to the full reader.
- Offsets are counted differently from now on in a paragraph with a link, so `DocxEditJournal.FormatVersion` rose (3 now): another version's journal is told as edits that
  cannot be made again (`DocxEditJournalState.ChangedOutside`: the app says the unsaved edits were dropped), never replayed at wrong places nor deleted unsaid. VS Code
  with a backup it cannot read logs it, opens the file as it is and leaves the backup (`workingCopyBackupService.ts` resolve).
- Typed over the character right after a link (`[LINK].` with a comma over the point): the comma is in the link, as in LibreOffice. SwWrtShell::Insert deletes the selection, then
  inserts with FORCEHINTEXPAND (DelRight answers true for a selection over several paragraphs too), and `ndtxt.cxx` Update lengthens every attribute that ends at the place.
  Find / replace puts it outside, as there: SwTextNode::ReplaceText writes over the characters found and lengthens only what covers them.
- The look of text typed over a selection, in real LibreOffice (24.2, `.uno:InsertText`, which is SwWrtShell::Insert as for a key; 27 selections, one paragraph and more):
  the look of the letter before the selection, and with it every attribute whose whole text was selected and that ends where the selection does (plain, then a
  bold word selected to its end: bold; half of it selected: plain). Links go by the same rule. From a paragraph's start with a part of the last run: that run's.
  Ours takes the letter before, always. Not yet: the second half of the rule.
- Enter in a link where only emptied runs are left on one side makes no link there (`DocxLinks.WithoutEmptied` on both halves).
- Emptied is what holds nothing for a paragraph too (`DocxParagraphEditor.HoldsNothing`, one rule): Word's note of where a page broke (w:lastRenderedPageBreak) is no content.
- Why the edges are LibreOffice's and not Word's: the user decided on 2026-12-22 that open questions of the editor follow LibreOffice's source; Word
  decides how a saved file must look. Word's own behaviour there, measured, is just above.
- Checks: `--link-edit` (in `--editing`); docx-package-save.yml: the schema, real Word against its own bold on the same words, LibreOffice.

## Fields in an edited note (2026-12-23)

A note's paragraphs that hold fields are edited; before, the whole paragraph was refused. `DocxNoteFields` takes each field out of the paragraph's XML before the edit, puts a stand
in its place, and puts the field back after it, byte for byte (its code, `w:fldLock`, `w:dirty`, `w:fldData`); the body's own paragraph editors make the edit. Which stand a field
gets is decided from its XML alone, so a journal replayed later makes the same edit. LibreOffice read at 519be9d0. (VS Code has no fields.)

| | LibreOffice | Ours |
|---|---|---|
| PAGE, REF, DATE, SEQ, IF, ... | a text field, one character of the paragraph (CH_TXTATR_BREAKWORD): `DomainMapper_Impl.cxx` lcl_GetFieldConversion, PopFieldContext | one character, U+FFFC (`FieldCharacter`), in an element of its own on the page (`field-object`) |
| Typed beside it, deleted | text goes in at the character's side; the character is deleted as any other | the same; the run is split, the field between |
| HYPERLINK | an attribute over the text, no field (PopFieldContext) | "Text inside links": outside at its edges, a link in each paragraph after Enter |
| A field it does not know (ADDIN, ...) and FORMTEXT | a field mark over the text, ODF_UNHANDLED with the code as a parameter (`DomainMapper_Impl.cxx` CloseFieldCommand, createFieldmark) | a range of text: typed in, formatted; its code stays |
| Its edges | the field mark's start and end are characters, so the caret has a place on both sides of each | one place at each edge: typed there (Enter and a paste too), the text is outside the field, as at a link; where the field runs over several paragraphs too, though such an end is only a mark between runs (`DocxNoteFields.PlaceBesideEnds`) |
| Enter in such a field | the paragraph is split, the field mark stays one over both | the same: its begin in the first paragraph, its end in the last. A `w:fldSimple` cannot be in two paragraphs: it is written as `w:fldChar` then, as LibreOffice writes every field mark (`docxattributeoutput.cxx` StartField_Impl, CmdField_Impl, CmdEndField_Impl) |
| Enter in such a field inside a link | the link is an attribute on each paragraph's text (`ndtxt.cxx` CutImpl), the field mark stays one | a link made of a field stays one field over both paragraphs too, as the field in it. Closed and begun again it would cross the inner field, and Word pairs an end with the last field begun. A `w:hyperlink` is an element of its paragraph: made in each |
| All its text deleted | the field mark stays, empty: a deletion goes around its characters (CalcBreaks) unless it runs past both ends; the caret is still in it | the same (`KeepEmptied`), with what else was in it (an index entry, a tracked deletion). Empty it has no length: the page draws a deleted letter itself and counts on in its own text, so a character it does not know of would shift every place after it. So the next key goes beside it, not in it. A field in it that is one character counts as its text. A link goes with its text |
| A field deleted that holds a bookmark's, comment's or permission's start or end | - (not compared) | the mark stays, as when a link goes, so that its other end is not left alone; a bookmark both ends of which are in the field goes with it |
| A deletion over one end of it | goes around the end, which stays (`DocumentContentOperationsManager.cxx` sw::CalcBreaks, lcl_DoWithBreaks) | the same; over both ends the field goes |
| A format over it | on every run of the field (`docxattributeoutput.cxx` DoWriteFieldRunProperties) | on the code's and the ends' runs too |
| XE, TC, SET, ... (nothing shown) | XE and TC are an index mark, one character when no text is marked (`unoidx.cxx` SwXDocumentIndexMark, `atrtox.cxx`): Backspace beside it takes it alone | not yet as there: no length; deleted with a range it is strictly inside of. SET not compared |

- `lcl_GetFieldConversion` has ADDRESSBLOCK, ADVANCE, FILESIZE, INFO, MERGESEQ, SECTION, SECTIONPAGES, SKIPIF and USERADDRESS commented out, and NOTEREF not at all: field marks there, whose text is typed in.
  Ours differs for SECTION, SECTIONPAGES and NOTEREF (their number is computed and drawn in place of the saved text) and ADVANCE (drawn from its code): one character. The others are ranges of text, as there.
- Real Word (docx-package-save.yml 51270680646, through COM: InsertParagraphAfter) writes a paragraph's end put into a field in a link the same way: one HYPERLINK and one ADDIN or FORMTEXT over the paragraphs, the inner end first.
- A field in which no text is saved is one character, unless it shows nothing (XE) or is a field mark (ADDIN, FORMTEXT: no length); one holding only such a character is a range around it.
- Refused still, and the paragraph locked in the page: a paragraph where a field ends that began in a paragraph before and is one character in LibreOffice (an IF over two paragraphs), or
  whose code itself runs over a paragraph's end. The note's other paragraphs are edited. LibreOffice has such a field as one character in one paragraph; ours keeps the file's paragraphs.
- Text typed over a selection that holds one end of a field goes where the selection starts.
- The page (app `notebookDomText.ts` lockedText, `useFastDocViewNoteField.ts` isAtEdge): a key right beside a field, or at a link's edge, is made by the service and the note drawn from the file; any other
  key in the paragraph is drawn by the browser, as before.
- Offsets are counted differently from now on: a simple field that is not a link (`w:fldSimple` PAGE) had no length in an edited note, now it is one character. So
  `DocxEditJournal.FormatVersion` has to rise with this. What was edited before is written as before: every place of plain, `w:hyperlink` and simple HYPERLINK paragraphs, replaced and
  formatted, gives the same XML as the paragraph editors alone (`DocxNoteFieldsTest.RunAsBefore`).
- The body's paragraphs are edited by the same rules since 2026-12-24 ("Fields in an edited paragraph").
- Not yet: typing beside a link that holds a field (its side is not told).
- Checks: `--note-edit` (DocxNoteFieldsTest). Its random check (`RunRandom`) makes about 36,000 edits of 6,000 notes with fields in fields, and compares after each the text the edits count and the fields each letter is
  in, every end paired with its own begin. docx-package-save.yml: Word opens a note with a field split by Enter, alone and inside a link, finds each field with its text in both paragraphs, and keeps it in its own save.

## Fields in an edited paragraph (2026-12-24)

A body or cell paragraph that holds a field (a caption Word typed) is edited by the rules of "Fields in an edited note", from the same class: the paragraph editors take the fields out
(`DocxNoteFields.TakenFrom`), make the edit over the stands and put them back. A paragraph without `fldChar` / `fldSimple` costs one IndexOf. What the body has besides:

| | LibreOffice | Ours |
|---|---|---|
| Backspace right after a field mark's end, Delete right before its start, nothing selected | the mark goes, its text stays: `delete.cxx` SwWrtShell::DelLeft, DelRight ask getFieldmarkAt and call the fieldmark deletion (`docbm.cxx` deleteFieldmarkAt). Hidden or shown codes are not asked about | the same (`WithoutFieldBeside`, edit `DocxParagraphRemoveField`): the outermost of several that end together. Not for HYPERLINK, an attribute there |
| The caret at a mark's edge | two places, inside and outside its end character | one, taken as outside: the last letter INSIDE the field is taken by Delete, by a selection, or after the field's own removal |
| The look of text typed right after a field | the character's before the caret: an attribute that ends at the place grows over the text, unless it is marked not to (`ndtxt.cxx` SwTextNode::InsertText, Update: `*pEnd >= nChangePos`, DontExpand) | the field's own look, the field being that character |
| A copy | the text shown: `ndtxt.cxx` SwTextNode::GetExpandText, ExpandMode::ExpandFields | the text the page shows (`WithShown`), a page's number (which the page alone knows) by its saved result |
| Text replaced from before a mark over its start or end | the parts after each mark's character are deleted, the text replaces the first part (`DocumentContentOperationsManager.cxx` ReplaceRange) | the text goes to the first character replaced; a field stays, empty, unless the replaced text runs past both its ends (`KeepEmptiedBy`) |
| Left / Right, Shift, over a text field | one character: the raw text goes to the break iterator (`swcrsr.cxx` LeftRight) | one step (page: `drawnCharacterStepHere`) |
| Double click on it, Ctrl+arrows | `swcrsr.cxx` SelectWordWT, GoNextWordWT: the raw text goes to the break iterator, the field a character of its own | a word of its own (`fastDocViewWordOperations.ts`) |
| Find | the field's character is a separator, its text not found (`findtxt.cxx` lcl_CleanStr) | text beside a field is found and replaced; what is shown of a field is not, while editing (`DocxParagraphFind.FieldMark`: no match takes a field) |
| Enter in a field mark | split, the mark over both paragraphs | REFUSED in the body (a note does it): the block would hold one end of a field |
| A field over several paragraphs (a table of contents) | a contents field is an index section (`DomainMapper_Impl.cxx` handleToc, StartIndexSectionChecked); an index is protected (`tox.cxx` m_bProtected, kept by `unoidx.cxx` attach and `doctxm.cxx` SwTOXBaseSection; the import sets nothing else), so a key anywhere in the list gives `edtwin.cxx` InfoReadOnlyDialog | the paragraphs with only the field's begin or end are refused and the user told (`DocxEditRefusal.Field`); those between are edited (different; the user's choice) |

- An offset counts such a field as one character; a `w:fldSimple` had none before. So `DocxEditJournal.FormatVersion` is 8. A journal of another version is kept beside, as every one,
  and never made again with these places.
- Cost: a paragraph's fields go out in one go over its tags and come back in one (`TakeOut`, `RangesRestored`, `OthersRestored`), so an edit, a read (`ForDrawing`) and a Replace All (`ReplaceEach`) cost what the
  paragraph's length does. Until 2026-12-25 each field that is a range read the paragraph again: 400 took 0.6 s a letter.
- Checks: `--field-typing` (DocxFieldTypingTest; RunCost: 100 and 1,000 fields).

## Undo across a save, for big documents (2026-12-23)

Before: a document read from its file (the sidecar mode, over 8 MB of document.xml) dropped its undo history at each save, because its
steps are pieces of the file the save replaces (`SaveLiveLocked`), and a held one that grew past the limit was refused it
(`AdoptEditHistory`). An autosave before Ctrl+Z made Ctrl+Z do nothing.

| | VS Code | LibreOffice | Ours |
| --- | --- | --- | --- |
| Whose history | the model's: undoRedoService.ts holds the elements by resource; the model stays over a save | the document's: `sw::UndoManager` (docundo.cxx) | the open copy's; a save opens a new copy, which takes it over (`TakeEditHistory`, `AdoptEditHistory`) |
| What a save does | textFileEditorModel.ts `doSave`: `pushStackElement`; `handleSaveSuccess`: `setDirty(false)` | docsh.cxx `SwDocShell::SaveCompleted`: `ResetModified`; docundo.cxx `SetUndoNoModifiedPosition` marks the saved step, `impl_DoUndoRedo` clears the modified flag there again | steps carried over (`DocxLiveBody.Carry`), `MarkSaved` marks the saved step |
| Text a step took out | in memory: `SingleModelEditStackData.changes` (editStack.ts) | in memory: `SwUndoSaveContent::MoveToUndoNds` (undobj.cxx) moves the nodes to the undo nodes array | in the saved file when it has it; else at most 1 MB in memory, more in one file beside the edit journal |
| Another file under it | modelService.ts `_createModelData`: a closed model's elements come back only for the same SHA-1; over 20 MB of them dropped at close | not looked at | taken over only by the file with the saved length and write time; no undo once the file changed outside |

Ours differs because the document is not held in memory: a step names bytes, and each save gives them a new place.
- The history's file: `<journal>.undo-<guid>`, one per open document, deleted on close (`FileOptions.DeleteOnClose`: a crash too on Windows);
  what a power cut leaves is deleted when a journal is next attached in that folder, but not one in use (it is opened unshared). The
  journal never reads it. Limit 1 GB; past it, or on a full disk, the save goes on and `TakeEditHistory` gives null: the host tells the user.
- A held document that grew over the limit writes what its steps need of its old text out the same way when the saved copy takes the history
  over. That can be much more than the document ever was: every text its steps took out.
- A step waiting on the stack knows only the buffers it reads and a mark for the saved body (`DocxSavedBodyMark`), never the body it came from: with a reference to that,
  each autosave kept one more closed document in memory.
- A save with nothing edited since the last one hands the waiting history on as it is.
- Cost: no step's bytes are read but text newly gone. `DocxUndoAcrossSaveTest` prints it: 20 edits and a save, 200 times, on 50,000 paragraphs.
- The journal logs an undo past the save as a body change, as before (`UndoRedoRecord`). A note whose reference it brings back may be in the history alone (deleted before the
  save, so not in the file): its text goes before the change (`DocxEditJournalNotesHeld`), and a new note's record holds its id. Without them a replay after a crash
  gave a new note the old one's id, and the old one its text.
- Typing that goes on in the same place after a save is a step of its own (`DocxLiveBody.Pushed`): VS Code's `doSave` closes the element (editStack.ts
  `canAppend` is then false). LibreOffice's `SwUndoInsert::CanGrouping` (unins.cxx) does not ask about a save. Joined, a replay after a crash undid less than the
  live document had: its journal knows only the typing after the save. Note and style steps never join.
  A save that fails splits nothing here (`MarkSaved` runs after the file is written); VS Code closes the element before it writes, so there it does.
- Typing in a paragraph that is no heading leaves the host's outline as it is: `IsHeadingBlock`, asked before and after the edit, says so in O(log n).
Check: `--undo-across-save` (also in `--editing`); the note, style and format history tests run over a big and a held body.

### Save As, and a file another program changed (2026-12-25)

| | VS Code | LibreOffice | Ours |
| --- | --- | --- | --- |
| Save As | textFileService.ts `doSaveAsTextFile`: the target is a model of its own and gets the text; undo is not taken along | objstor.cxx `SfxObjectShell::DoSaveCompleted`: `pMedium = pNewMed`, another file under the same document, so undo goes on | as LibreOffice (a document command): `CopyEditHistory` makes the new file's history, back past earlier saves too. The document it was made from keeps its own edits and steps, as another view may go on in it |
| The file changed outside, nothing unsaved | textFileEditorModelManager.ts `onDidFilesChange`: `isDirty` is skipped, any other model is queued to be resolved again | not looked at | `ThrowIfChangedOutsideUnedited`, asked before an edit, undo or redo: the host opens the file again. Nothing watches the file, so it is not drawn again before the user does something |

- Save As costs O(pieces of the body and the steps) and one read and write of the old text the new file lacks: no text is shared between the two documents, so either
  may close first. The new file is saved at the step it was written at (`CompleteCopied`), whatever the old one's saved step is.
- Undo does not reach over a file changed outside. VS Code's does (the new text comes in as one edit); a step here changes document.xml alone, while the
  changed file may have other styles, notes, lists and pictures, so a body from before it would name parts the file does not have.
- A file written again as it was (a sync, a backup: another time, the same length) is no change while nothing is unsaved: nothing is opened again and undo stays. VS Code:
  modelService.ts `updateModel` returns early when `equalsTextBuffer`. Compared is a hash of the zip's central directory (`DocxPackageDirectory`: each part's CRC-32 and lengths, the
  tail of the file), taken when the journal is attached; its cost follows the number of parts, not the text. With edits unsaved the user is asked as for any change.
- The page puts an edit made at a caret in the file opened again only where its paragraph reads as it did (the app's useNotebookDocument.ts `checkPlace`), and says when the undo went.
- An edit and its undo leave records in the journal with nothing unsaved: they go with the reopen, else the next open would tell of lost edits.
- A history is refused to a copy opened before the file was written over too (`AdoptHistory`: the stamp the copy was opened with, not only the file's now).

## Pages view: which page a piece of text counts to, and what starts a page after a break (2026-12-23; PAGED_LAYOUT_VERSION 42)

- The measurer lays the pages of a pass out as columns and reads a piece's page from its place across. The columns stood 48 px apart, so a line
  that hung some 20 px or more to the left of its text counted to the page before; after a break, that page was named by the break before
  the line, broke again, and the text was on no page. They stand 44 inches apart now, half for each side: 22 inches is Word's widest paper and
  largest indent. Every reading goes through `PagedMeasurer.columnAt`. The drawn page (`pagedView.ts` buildPage) keeps its gap of two papers: only an
  indent of nearly two papers (some 1,500 px on A4) would show on the page before (not changed).
- A page after a break is named by the offset after the last letter before it, so blanks, tabs and points stand between that offset and the break
  (`markBreaksDone` goes on to the next letter). A page that begins with a picture, a line break or nothing gets a mark's line at its
  start (`markBreaksWithoutText`), else it was named by a later line, or by the break itself.
- A note's reference is a page's only when it stands on it: its line's bottom is read from the next line's text, which stands lower beside a picture.
- An empty page has no entry of its own in a pass, so the notes are kept by the page's place in the list, not by its column: a note on the page after
  an empty one was on no page. A justified paragraph's last line break ends the box `justified-lines` (`DocxBlockHtmlRenderer`), as a `<br>` in it.
- A break stands beside its run's span on the page, never inside it (`liftBreak`): Chromium 131 breaks before the line the outermost inline
  element begins on, or nowhere, when the break is inside one, which is where every .docx run puts it; 159 breaks at the break either way. In
  131 `breakEndCheck.mjs` was wrong on 13 of 16 .docx files (run locally, as the counts below); the runners use 131 (Playwright 1.49.1), readers whatever WebView2 has updated to
  (the app sets no version). The lift moves no letter in 159 (run locally: `breakLiftCheck.mjs`: 56 paragraphs with borders, links, justified, distributed,
  first-line indents), but for a space that begins the text after a break in a right-to-left paragraph: it stands at the line's start now.
  A `<ruby>` is left whole: a break inside one is still at the wrong place in 131.
- A break, then a run of blanks alone, ends its paragraph too (`endsWithBreak`).
- A break, then a line break or blanks and nothing else, is no paragraph of a break alone (`isBreakOnly`): those lines stand on the next page. Taken for one, that page was
  named by the block after it, drawn without them, and its last lines came again on the page after.
- How many pages breaks make follows LibreOffice (a Word file is shown by its rules; what is saved follows Word). Its .docx import sets a flag for a break and
  the next text takes it, so ours does the same (`joinWaitingBreaks`; `DocxBlockHtmlRenderer` writes `data-break-waits` on a .docx break): breaks with nothing
  between them are one; a paragraph that begins with a break is moved whole, with nothing more after a paragraph that ended with one or with a page break before of its
  own. Only a section's first paragraph is split there and leaves its page empty (`.paged-leading-break`: a mark of no height keeps Chromium from dropping
  the break). A page that is exactly full before such a paragraph is followed by no empty page, there as here. .doc and .rtf come in through other code, where every
  break counts, as in Word. Pages of test-data/paged-breaks (LibreOffice 24.2; Word: word-pdf.yml 51216408329, 51424429896, 51444723570):

  | .docx | LibreOffice, ours | Word |
  |---|---|---|
  | break-end-two (two breaks at a paragraph's end; two break paragraphs in a row still leave an empty page) | 5 | 7 |
  | break-end-two-start (two at the document's start) | 2 | 3 |
  | break-end-two-middle (two between two words) | 2 | 3 |
  | break-end-mixed (a page and a column break beside each other) | 4 | 7 |
  | break-end-leading (paragraphs that begin with a break) | 4 | 6 |
  | break-end-section-start (two at the start of a new-page section) | 3 | 4 |

  A command that puts in a page break must therefore write each in a paragraph of its own (`wrtsh1.cxx` SwWrtShell::InsertPageBreak splits the paragraph), else a
  second press shows nothing.
- break-end-cell-v1.rtf: L07 is on page 2 here, in Word, and in LibreOffice's .doc and .docx; its .rtf reader loses that break. The first paragraph after a table still
  counts as the table's until its end (`rtfdispatchsymbol.cxx`: RTFKeyword::PAGE ignores a break while the table buffer is on, which only RTFKeyword::PAR lets go); one
  paragraph further down it breaks. Ours keeps the break.
- The first letter after a line cut inside a word has two boxes in Chromium, the hyphen at the line's end first: its own is the last (`characterRect`).
  ob_is.doc lost that letter, and with the wide gap a line's place was read from the hyphen. A box that reaches into the next column is the first one's.
- `layoutGolden.mjs --letters` counts each document's letters on no page and on two (first 60 pages); `test-data/paged-golden/letters.txt` holds what is
  known, and more than that fails. Still open, as on the commit before: forcepoint-3.rtf (858), forcepoint75-1.rtf (38), forcepoint-swfootnoteframe-1.rtf (11).

| | LibreOffice | Ours | Difference |
|---|---|---|---|
| What breaks | an attribute of the paragraph, before or after it (`flowfrm.cxx` `SwFlowFrame::IsPageBreak`) | the mark in the text, `break-before: column` | the same pages; the paragraph stays one here, as in the file |
| Import | the break is kept for the next text (`DomainMapper.cxx` case 0x0c -> `DomainMapper_Impl::deferBreak`), one flag for page and one for column; the page's wins | .docx: the same (`joinWaitingBreaks`); .doc, .rtf: each mark breaks | none (LibreOffice's .doc and .rtf import counts each too) |
| In a table | the import drops both kinds, but not from .rtf (`deferBreak`: `nTableDepth && !IsRTFImport()`); there the layout ignores the page break (`IsPageBreak`: `IsInTab`), while `IsColBreak` has no such test | both ignored, in every format (`PAGED_FLOW_CSS`: td, th) | a column break in an .rtf cell of a section with columns; what LibreOffice shows there: not checked |
| In a note, a header, a footer | nothing (`DomainMapper.cxx` lcl_text: `IsInFootOrEndnote`; lcl_utext: `GetFootnoteContext`, `IsInHeaderFooter`) | nothing (`PAGED_FLOW_CSS`: .paged-note, .paged-story); it drew the flow view's dashed rule before | none |
| Column break, one column | a page break where the document asks for it (`TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK`), else nothing (`IsColBreak`: no column frame) | a page break; nothing in .odt | none |
| Page break, several columns | the next page, its first column | the same (below, version 44) | none; a page break beside a column break in an .rtf: one in LibreOffice, two here and in Word |

- What a page adds to a block's drawing is the page's, never the document's: a host keeps the drawing of a block typed into and lays every page out
  from it. So whatever `buildFlow` adds inside a block is taken off by `removePageDrawing` (`pagedFlow.ts`), and a space it changes is noted on the
  paragraph (`setSpace`) and put back; only the cut a break makes in its run or link (`liftBreak`) stays, made again it is the same. A joined break kept its
  mark in a typed drawing before: with the break before it deleted, it stayed hidden. `playwright/pagedDrawingCheck.mjs`: over every break sample, the flow
  of the typed drawing is the flow of the file's. Outside `buildFlow`, still in such a drawing: a page field's number (`fillFields`; filled again on every page,
  only its width as measured differs until the block is read from the file). An object placed on the page (`placeOnPage`) leaves itself in its block in an
  undrawn template (`objectKept`), so the typed drawing has it: without that a picture went from a typed paragraph until the file was read.
- The space after of a paragraph that holds only a break stays on its page, as LibreOffice's: `flowfrm.cxx` `SwFlowFrame::CalcUpperSpace` counts the space of
  the frame before on the same page only. It stood after the break here and moved the next page's text down, but only where a pass ran on through
  the break: a page came out otherwise from its own pass (golden file 2, page 3353; test-data/paged-breaks/space-after-break-v1.docx).
- The space over a page's first paragraph after a break (`CalcUpperSpace`, `frmtool.cxx` lcl_PartiallyCollapseUpper, writerfilter `DomainMapper.cxx`
  lcl_startParagraphGroup). `break-space-14/15-v1.docx` hold the .docx rows (`breakEndCheck.mjs`), hon-yosef.doc the .doc one:

  | Before it stands | LibreOffice | Ours |
  |---|---|---|
  | .docx: a paragraph that ended with a page break | none, in every compatibility mode (PROP_PARA_TOP_MARGIN 0 under the deferred break) | none (`takesWaitingBreak`) |
  | .docx: nothing, the paragraph itself begins with the break | none from Word 2013's mode on, else its own | the same (`DocxBlockHtmlRenderer`) |
  | .doc: a paragraph of a break alone | its own less the space after before it, never under 0 | the same: 16.8 less 10 in hon-yosef.doc, 6.75 pt in Word |
  | .docx, Word 2013's mode: a page break before of its own | none (`calcmove.cxx` SwFrame::IsCollapseUpper) | its own less the space after before it: open |
  | .rtf: a paragraph of a break alone | the mark's paragraph stands on the new page as a line, with its space after, then the paragraph's own in full | no such line: open |
  | .docx: text, then the break, in one paragraph | nothing of that paragraph on the new page (24.2, its PDF) | the mark's line and its space after, as in Word: open |

- fdo78420.docx, page 23: 15.63 px (11.7 pt) are left under block 210 and its space after; block 211, an empty line of 12 pt, goes to page 24.
  LibreOffice 24.2 moves the same line at 11.5 pt and keeps it at 12.5. `layoutGolden.mjs` prints that room (FOOT) for each page that begins with an empty line.
- A page that starts inside a table at a cell without text (a leaf's offset) is told that it cuts the table (`cutsTable`) as one that starts at text is: the
  pass ran on through a table taller than the page draws it, and rows stood on two pages (golden file 687, pages 15 and 21).
- A page's start where no text begins (a row cut below its text, a cell without any) is named by the place between two characters it stands at
  (`pagedFlow.ts` placeOffset, isTextOffset: a part of a whole offset; codec version 2), so all starts of a block are in one order. Named above every text
  offset (1e9 and on), a later page of the same table sorted before such a start, `joinFollowing` took the page between for one behind it, and the rows on it
  stood on no page (found on Windows, whose font heights cut rows there; `keptPagesCheck.mjs`, tables with rows higher than their text). The rest of such
  a row goes through `withTableCut` as every cut row does: its page's end no more moves by a line with the place in the pass.
- A page that begins in a cut row is placed by the cell that goes on the highest and named by the smallest text offset any of its cells goes on from. Named by the
  highest cell, two pages of a row with other line heights in its cells stood out of order (offsets 1457, 1516, 395). A page that begins with the table's first
  text under header rows without text has a place's name too: `repeatHeaderRows` finds its row by the text before it. Without that the header rows and all the rows
  above came again, page after page without end (`keptPagesCheck.mjs`, "table page starts"). Still so: all cells of a cut row are drawn from one place, so with other line
  heights a line at the cut can be on both pages or on none.
  Widow control was one way there with equal lines: a cell of four lines ended after two beside one of five after three, and a line of the second stood on both pages. LibreOffice has none in a row
  that may split (widorp.cxx `WidowsAndOrphans::WidowsAndOrphans`: "For compatibility reasons, we disable Keep/Widows/Orphans inside splittable row frames"; its exception, a table in a frame of a
  Word file, we do not have: no floating tables), nor keep-together: `orphans` / `widows` 1 in cells, `data-keep-lines` without effect there (2026-12-27; real Word not asked). Keep-with-next in a
  cell is as it was: LibreOffice ignores it between paragraphs (flowfrm.cxx `IsKeep`) but keeps whole rows by it (tabfrm.cxx `ShouldRowKeepWithNext`); how Chromium takes it there was not measured.
- A line Chromium 131 leaves at the foot of its cell though it does not fit (`hangsOverFoot`) begins the next page; the page before now sends it on in its drawing too (`sendHangingLinesOn`). Some
  drawings kept its upper half. Only in browsers that cut rows anywhere, for the last row's cells of a page that ends in a table.
- The browser decides it too, not Windows (2026-12-26): Chromium 131, which the runners use (Playwright 1.49.1), breaks no column between two rows of a table, not even at `break-before`,
  or `break-inside: avoid`, and cuts a row's first line in two there: 11 of 17 px of it stood on the next page, the rest on none. So in Chromium 109, 121, 131 and 137 (run
  locally from npm's @sparticuz/chromium: nine kinds of row, each 150 times at 75 distances from the page's foot: 50-98 lines cut); none in 143, 147 and 159. The app sets no WebView2 version.
  LibreOffice does: a row is cut between lines, and where that fails it is moved whole (tabfrm.cxx SwTabFrame::Split, `bSplitRowAllowed`, lcl_InsertNewFollowFlowLine; lcl_RecalcSplitLine returns
  false: "This will start a new try to split the table, this time we do not try to split the table rows").
  Now, in such a browser only (`pagedFlow.ts` cutsRowsAnywhere, asked once), every cell has a place to break before its first line (`td::before`): the line goes on whole. Named
  difference there: the row's empty top, without its bottom border, stays at the page's foot, since nothing makes that browser move a row; in the newer ones the row moves.
- A cut row that goes on higher or lower in the pass than the page draws it (a row higher than its text whose first line moved on) cuts the table too (`withTableCut`): the page gets a
  layout of its own, also where the table runs on past it. Else the next page began some px elsewhere after an edit than in a fresh layout (131: seeds 12 and 19 of `keptPagesCheck.mjs`,
  "random edits", before this change too).
- Such a browser still leaves a line that does not fit at the foot of its cell now and then, its paragraph in two pieces (131: once a row above was cut less than its padding from the
  page's end; 8 of 6,900 lines, 114 without the place before the first line), and moves it when the page is drawn alone: the line was on neither page (`breakWordsCheck.mjs`, "a table 1,700 px into
  the left", W150). It begins the next page, which gets a layout of its own (pagedMeasurer.ts `isCutLine`).
- "table page starts" counts what is seen of a line: within every parent that clips it, in its own column. By its middle in the page's body a line behind the repeated header rows
  counted as shown. A line of which a part is cut away fails now as well.
- Known, older than the page break work, not fixed: `tdf160049_anchorMargin14.docx` and `15.docx` (pictures anchored in the margin, a page break in the middle of
  each paragraph, a small page) take 20 and 16 pages here, LibreOffice 24.2 lays out 7 and 7. Before that work 17 and 12, with most of their letters on no page.
- Checks: `playwright/breakWordsCheck.mjs` (random paragraphs and known cases, both pass sizes, zooms and screen scales) and `breakEndCheck.mjs` (each file's
  pages beside LibreOffice's), `breakLiftCheck.mjs` (nothing lost or moved by the lift);
  `break-words.yml` runs them, and lays out 50,000 paragraphs beside the baseline: the same page starts (2273 pages), the whole
  layout 6.6-6.8 s on both sides, the measuring part 2-5 % longer (some 0.2 ms a pass), the page's memory the same (run 51297720928).

## Undo and redo tell which blocks they changed (2026-12-23)

Before: only an undo of a Replace All told its blocks; after any other the host read the whole document again, and the Pages view laid out
every page from the first one: at the end of 50,000 paragraphs an undo took 11 to 13 s (the app's docs/COMMAND-SPEED.md).

| Step | VS Code (read 2026-12-23, src/vs/editor) | Ours | Difference and reason |
| --- | --- | --- | --- |
| The step undone | textModel.ts `_applyUndo` / `_applyRedo`: the stored `TextChange`s turned round -> `_applyUndoRedoEdits` -> `_doApplyEdits`, the function an edit goes through | `DocxLiveBody.Undo` / `Redo` -> `DocxPieceTree.ReplaceWithRun` | Same: one splice |
| What changed | `_doApplyEdits`: from the change's own range and line breaks - `ModelRawLineChanged` a line edited, `ModelRawLinesDeleted` / `ModelRawLinesInserted` for the rest | `UndoOrRedoToldLocked`: from the step's own bytes - the tree counts the blocks before them (`BlocksBefore`, O(log n)) and the blocks added -> `DocxBlocksChange` First, OldLast, NewLast | One range instead of a list of lines: a step is one splice. The number of blocks is read from the tree, so it holds whatever way the index follows, and for a step from before a save |
| Several steps | each its own event (`beginDeferredEmit` / `endDeferredEmit` around one step) | `DocxUndoneChange.Then` (`DocxBlocksChange.Add`): touching ranges and steps in place together, others apart, in order | The host asks for all the steps in one call |
| The view | viewModelImpl.ts `onDidChangeContentOrInjectedText`: `_lines.onModelLineChanged` / `onModelLinesInserted` / `onModelLinesDeleted`; viewLayer.ts `RenderedLinesCollection`: lines above only shift, only changed ones in the window are drawn | the host's 'blocks' change, the one its own edits tell | Same |

LibreOffice (read 2026-12-23, core e0111ec, sw/source/core) has no list of changed paragraphs either: docundo.cxx `UndoManager::impl_DoUndoRedo`
puts one action round the step (`UnoActionContext`), and the step edits the nodes as an edit does - unins.cxx `SwUndoInsert::UndoImpl`
`EraseText`, unspnd.cxx `SwUndoSplitNode::UndoImpl` `JoinNext`, unattr.cxx `SwUndoAttr::UndoImpl` the old attributes put back
(`TmpRollback`). Each node tells its own frames (txtfrm.cxx `SwTextFrame::SwClientNotify`: `InvalidateRange` for text, `Prepare` for a
style), so only those are laid out again. A page style's undo is wider there too (SwUndoPageDesc.cxx `UndoImpl` -> `ChgPageDesc`). Ours has no
frame a paragraph listening for its node, so the range is told instead.

What VS Code has no answer for (a line's text is its own; a block's drawing may follow from others), told with the range:
- A note's text: no body block changed; the range is the block that refers to it.
- `Renumbered` (which lists, which levels, from where to where), `NotesFrom` (a counted footnote or endnote more or less), `Counted` (SEQ, AUTONUM,
  LISTNUM: from where to where) and `RenumbersFrom` (a field open over the range's end, `OpenFieldStackAt`): "What an edit tells of the blocks it did not change" (2026-12-25). Typing or bold in a list item changes none of
  these. A step over 64 KB that takes blocks out or puts them back is told from the index's records and its two end blocks, not scanned (`ReachOfMany`), when it
  holds no list items; one of more than 1 MB is not scanned: any list and note is told as counting otherwise.
- `IsWhole`: a style others are in changed or was deleted; a w:sectPr came, went or changed. A section's properties hold for all the blocks
  before it (ECMA-376 17.6.17) - page size, columns, header references, how notes count - so no range from the step on is enough. The
  header and footer parts themselves are not edited yet; such an edit will be `IsWhole` too.
  Only a w:sectPr whose bytes differ: typing in a section's last paragraph, which holds an unchanged one, tells that paragraph alone.
- A style the step itself made, or a rename: no other block; the step's own range. A redo knows the style while the blocks are scanned (`ReachWithStylesOf`): its list
  and its frame count, as they do for the undo.
- The blocks beside the range (`BesideReach`), only when the first / last block's style, spacing, indents, borders, list, frame or deleted mark
  differ, or blocks were put in or taken out: borders join, contextual and automatic spacing, a drop cap's or deleted mark's text drawn in the next paragraph.
  LibreOffice does: tells the previous and next paragraph's frame for spacing, indents, border, shadow and a style change, not for text, characters,
  alignment or tabs (wsfrm.cxx `SwContentFrame::UpdateAttr_`: InvalidateNextPrt | InvalidatePrevPrt; `UpdateAttrForFormatChange`).
Known gaps, the same after an ordinary edit:
- REF, NOTEREF and STYLEREF without a stored result are worked out when drawn; one outside the told range that names a changed paragraph keeps its old text until
  drawn again. LibreOffice does: works all reference fields out again when idle (DocumentTimerManager.cxx `DoIdleJobs`, IdleJob::Fields -> `UpdateRefFields`).
Still short of Monaco, to be closed (Pages view, end of 50,000 paragraphs, app run 51418912312; every figure in the app's docs/COMMAND-SPEED.md):
- Undo and redo take 31 to 58 ms from the key to the paint, Monaco 10 to 17 in the same run. What is left is the host's second round trip (it asks for
  the told blocks again) and its page layout; VS Code's event finds the lines in the same process.
- In the middle of the document an Enter, its undo and its redo still cost the pages after them: 345 to 2,926 ms (run 51406632619).
- Not measured: undo of a footnote or endnote in the Pages view; the start of the Pages view and the continuous view since this change.
Check: `--undo-range` (also in `--editing`): random edits of every kind undone and redone, one to five steps at once, over saves (held and over
the file); every block outside what was told is drawn before and after and must be the same.

## A list paragraph that ends a section is an item only with something in it (2026-12-24; docx, doc, rtf)

- The paragraph that holds a w:sectPr and nothing else gets no number and the list does not count it. Word: scripts/word-section-mark-probe.ps1, run
  51504212731, 46 cases (docx in compatibility modes 11 to 15 alike). LibreOffice 24.2.7 gives the same numbers on those files: writerfilter DomainMapper.cxx
  `lcl_utext` removes such a paragraph with its numbering (bRemove, bNoNumbering).
- Counted in Word (runs 51504212731, 51682902882, 51683550771): text (hidden or deleted too), a tab, a break, a picture, a symbol, a note's or a comment's mark, an index
  entry, an equation with something in it; and, whatever is in them, even nothing: a link (w:hyperlink), a field (w:fldSimple) and a content control (w:sdt).
- Nothing in Word (same runs): a run without content, an empty w:t, a bookmark, a comment's range alone, an empty m:oMath, a tracked mark, spacing or a size of its own;
  and w:smartTag, w:customXml, w:ins and w:moveTo that hold only such.
- White space (space, tab, line feed, return) at the ends of a w:t or w:delText without xml:space="preserve" on that element is dropped, so alone it is nothing; no-break, em
  and ideographic spaces are text (runs 51682135614, 51682902882). `DocxTextContent`, for the scanner and the edits alike.
- DIFFERS between the two, ours as Word and as before: only a line break, or only a page break, in it. Word counts it, LibreOffice does not: it puts the
  break aside (`deferBreak`), finds the paragraph empty and removes it. Decided (2026-12-25): as Word, an import guess is no command (docs/notebook-designs/RULINGS.md of the app, rule 1).
- docx: at </w:pPr> the scanner knows the paragraph ends a section, not whether content follows: the count waits for it (DocxBodyBlockScanner `LookForContent`,
  `CountOpenParagraph`), so whole scans, span rescans, splices and the search agree. doc: DocBinaryBlockScanner `OnParagraphEnd`; rtf: RtfRandomAccessIndexBuilder
  `ParagraphEnd`, and the renderer drops the {\listtext} copy Word saves with it all the same.
- rtf: LibreOffice counts such a paragraph when it is the document's first; ours goes by Word's .docx. What Word shows on opening its own .rtf: not checked.
- The first arm of LibreOffice's bRemove (`GetRemoveThisPara`) is no rule about sections: `StartIndexSectionChecked` sets it for the rest of a paragraph split where an index field
  begins after other text, and it goes when nothing more comes. Such a paragraph holds a field, which Word and ours count.
- LibreOffice, read (sw/source/writerfilter/dmapper/DomainMapper.cxx `lcl_utext`: bRemove, bNoNumbering; DomainMapper_Impl.cxx `finishParagraph`, `appendTextPortion`,
  `HasTopAnchoredObjects`, `PushFieldContext`, `appendStarMath`, `appendTextContent`, `PopAnnotation`, `PopSdt`, `EndParaMarkerChange`; DomainMapper.cxx `HandleRedline`;
  ooxml/OOXMLFastContextHandler.cxx `text`, `IsPreserveSpace`; ooxml/model.xml CT_Hyperlink, CT_SimpleField, CT_SdtRun, CT_SmartTagRun, CT_CustomXmlRun).
  Its conditions beside Word's numbers and ours. The LibreOffice side is read, not run, but for the first two rows:

| `lcl_utext` keeps the number when | Word | Ours |
|---|---|---|
| a picture, inline or anchored, or a field is in it | counted (run 51504212731) | counted |
| a column break is in it | counted (same run) | counted |
| a link or a simple field, even with nothing in it (model.xml: fieldstart at its start; `PushFieldContext` sets bParaHadField) | counted (run 51682902882) | counted |
| a w:t of white space without preserve: trimmed to nothing, yet `appendTextPortion` sets bParaChanged | not counted (run 51682135614) | not counted: as Word |
| the paragraph before is in a frame (w:framePr) | not counted (run 51682135614) | not counted: as Word |
| all before it in its section are empty paragraphs whose mark has a tracked change (bSingleParagraphAfterRedline; `HandleRedline`, `EndParaMarkerChange`) | not counted (run 51682135614; an inserted mark, run 51683550771) | not counted: as Word |
| it is in the last section group | - | never so for a paragraph with a w:sectPr of its own: `markLastSectionGroup` comes at the body's end |

  The only paragraph of its section (bSingleParagraph) stays there, without its number: the same numbers as Word and ours.
  And it removes the paragraph, where Word and ours count it, when it holds only an equation (`appendStarMath`), a comment's mark (`PopAnnotation`; both go through
  `appendTextContent`, which does not set bParaChanged) or a content control with nothing in it (`PopSdt` and its cases in `lcl_attribute` do not either). A smart tag and
  custom XML have no action of their own: nothing, as in Word. xml:space: it takes the nearest one above the text (`IsPreserveSpace`), Word only the element's own.
- OPEN: the dropped white space is still drawn, counted in lengths, found and edited as text; only the numbers follow Word.
- OPEN, track changes (step 19): a list item whose mark is deleted (w:rPr/w:del) takes no number of its own in Word, whatever it holds: empty, with text, or its text deleted
  too (runs 51682135614, 51683317755). Ours counts it, so the items after it are one too high. An inserted mark is counted in both.
- Edits: the first letter typed in it, or its last one deleted, moves the items after it by one. These take the splice path (`DocxWindowedDocument.ChangesSectionEndItem`:
  the block scanned alone before and after), as the fast one for texts alone leaves what the index's spans do to their lists as it was. Only an edit that begins or ends with
  no text in a block with a w:sectPr is scanned for it (`DocxTextOnlyChanges.MayChangeSectionEndItem`; the scan decides, so a link, a field or a content control that stays keeps the number; a link left without text goes, `DocxLinks.WithoutEmptied`, and its number with it); an ordinary letter is not. A section end outside every list stays on the fast path.
- The host is told by `DocxEditOutcome.Told`, as undo and redo say it: "What an edit tells of the blocks it did not change" (2026-12-25).
  A replace, a join or a deletion over the section's break is refused, as before.
- Cost: the blocks changed, for an edit, its undo and its redo; the body is not scanned. A replace at many places names the blocks that count otherwise
  (`DocxTextOnlyChanges.Recounted`) and only their spans are read again, when something after them is asked for. A splice over several section breaks carries all their records (`CarriedSection`)
  when the new blocks hold the same ones in the same order.
- Whole scans that REMAIN, one for the edit and one for each undo and redo of it. All need a step whose old and new bytes, first changed block to last, are at least half the
  body's together (`IsWorthLocal`; a smaller one is a local splice), and in which some block changed in more than its text:
  - a replace (Replace All, at places, or of a query's matches) in which a heading loses all its text or a paragraph of a heading style gets its first (one that ends a section or
    not): the heading leaves or joins the contents list, or in which a block's fields, notes, bookmarks or saved page breaks change (`TextOnlyChangesFound.Add`, `AddTextOnly`);
  - a format, a paragraph style, "Clear All Formatting", a sort or a range replace over that much.
  An undo does not avoid it: it puts back a stretch of that size, so scanning only the stretch, as it was and as it is, reads no less than half of what the scan of the body
  does. Taking the texts' way needs `DocxBlockRecordTree.ChangeTexts` to add and drop heading records, but it changes records in place: every piece after one in its buffer names
  its headings by their ordinal, so an added one moves them all. Not built.
  A replace of a query's matches (`DocxParagraphReplaceFound`, `DocxParagraphReplaceSpans`) goes the texts' way like Replace All: it, its undo and its redo scan nothing.
- A run edit (`ApplyEdit(DocxRunEdit)`) that changes the count goes into the edited body, not over the file's: an index kept beside the file carries what its spans do to their lists over a save
  and would be wrong. A save from the edited body keeps no index; it is built on the next open, as after every paragraph edit.
- Index versions raised (docx 34, doc 19, rtf 36): a stored index holds the old count, so it is built anew.
Check: `--section-mark-number` (also first in `--editing`): numbers, stored indexes of the version before, the search without an index, edits (told, undone, random), Enter, joins and
paste, run edits, and the first letter's cost at 1,000 and 50,000 paragraphs; Word's own files in
test-data/word-section-mark (`--quick-search ../test-data/word-section-mark`).

## An edit keeps the page rows after it (2026-12-24)

The scroller lists one row per page and is told which rows came and went. A row was known by its page's first block number, so after an Enter
or a join every page after it counted as taken out and put in: the scroller took in up to 300 rows, and the view drew all of their pages.

| | VS Code | Here |
|---|---|---|
| Lines after an inserted one | `viewLayer.ts RenderedLinesCollection.onLinesInserted`: the line objects stay, their numbers shift | `PagedRows.renumber`: the rows told before move with the numbering, so an unmoved page is its row still |
| Lines deleted | `onLinesDeleted`: taken out, the lines after them moved | `PagedRows.renumber`: a row that started in a deleted block matches nothing, whatever block has its number now; `publish` takes such rows out first (`keptBefore`) |
| A line inserted in view | `onLinesInserted`: as many new lines as came in | `PagedRows.publish`: only as many rows come or go as there are pages more or fewer; a page that starts elsewhere keeps its row and is drawn again |

LibreOffice does: a page frame is made only where one is missing (`pagechg.cxx SwFrame::InsertPage`) and taken out only when empty at the end
(`SwRootFrame::RemoveSuperfluous`); every other `SwPageFrame` stays the same object, whatever text it holds.
Counts (`playwright/keptPagesCheck.mjs`, 4,000 paragraphs, an Enter in the middle): rows 3 before, 163 after and 162 pages drawn; now 3 and 2.
At the first page: 2 before, 301 after and 301 pages drawn; now 2 and 2.

The loading bar and the last row ask only whether the last page is the document's last (`PagedLayout.isLaidOutToEnd`): after an edit the pages it
left stand, and nothing is loading. A jump to a block asks for its page (`isLaidOutTo`); one to a page number waits until the numbers up to it
are right (next section).

**A jump goes to a place in the text**, not to a row (`PagedView.showAnchor`): its block moves with the numbering while its rows are brought in,
and when the place is another row by then, that one is shown. A jump beside an edit ended pages away from its block, and stayed there. VS Code:
`viewLines.ts onRevealRangeRequest` works the position out at once, its lines being at hand; what waits for a render keeps the model range
(`_horizontalRevealRequest`), dropped by a scroll. LibreOffice: the view goes to the cursor (`crsrsh.cxx SwCursorShell::MakeSelVisible`).

**A caret's page is brought in, not jumped to** (`PagedView.revealBlock`): a page the host's scroller has (`PagedViewport.isRowShown`) does not move the
view, and a scroll made since the edit stands. The host then shows the caret's own line. It was `jumpToBlock`: an Enter part of the way down a page
put that page's top at the view's.

| | VS Code | LibreOffice | Here |
|---|---|---|---|
| The caret is in view | `viewLines.ts _computeMinimumScrolling` returns the viewport's start as it is | `viewsh.cxx SwViewShell::MakeVisible` returns when `VisArea()` contains the rectangle | `revealBlock`: nothing |
| It is not | the smallest scroll that shows it | `ScrollMDI` to the rectangle | its page drawn: the host's smallest scroll to the line. Not drawn: the page at the top first, as its lines are not known before |

**The reader's text stays** through an edit made in another view of the document (`PagedViewport.holdsText`). In the view edited nothing
of it is held or measured: the edit is at the caret, and an undo or a Replace All brings the caret into view, as in VS Code (cursor.ts
`onModelContentChanged`: `revealAll`). There the rows alone stay in their place (`PagedRows.keptBefore`).
Blocks changed in place are laid out by idle steps: in another view each one keeps the reader's text too, and a place jumped to is held until they are done.

| | VS Code | Here |
|---|---|---|
| When | `viewModelImpl.ts onDidChangeContentOrInjectedText`: `!_hasFocus && getAttachedEditorCount() >= 2` | the same: the focus is not in these pages, and another view holds the document |
| What is held | the first visible line and the distance into it (`_viewportStart`, a tracked range) | `PagedView.readerText`: the first block that starts in view and its distance from the top |
| Put back | the same function: at once, every line's height being known | `showReaderText`: once the reader's page is drawn by the new layout, in that turn; after each later pass that starts above the reader too (pages after the edit are laid out by passes) |
| The view is scrolled | `onDidScroll` invalidates the held start, whoever scrolled | `isWhereLeft`: the view is not where it was left (the rows come and gone counted): the text is not put back, and a jump's hold ends |

LibreOffice holds the view's place in the document, not the text: `viewport.cxx SwView::DocSzChgd` changes `m_aVisArea` only where it is past the
document's end, so text pasted above moves what is read. VS Code's rule is taken.
Pages in a row scrolled sideways, and a paragraph longer than the window: the page holding the text the first page in view started with is held.
A jump asked for while an edit waits goes once the edit is in the layout (`whenEdited`): until then the pages carry the old numbers.

## A delete over many paragraphs, its undo and redo (2026-12-24)

A range delete edits its first and last paragraph; what lies between goes whole. Read: DocumentContentOperationsManager.cxx `DeleteRangeImplImpl`, undel.cxx, undobj.cxx, nodes.cxx, docbm.cxx; pieceTreeBase.ts.

| | LibreOffice | VS Code | Ours |
|---|---|---|---|
| The two ends | `SwUndoDelete` constructor: `SaveContent`, their text and attributes | `delete`: `deleteNodeTail`, `deleteNodeHead` | `DocxParagraphEditor.ReplaceRange`, as before |
| Between them | one `MoveNodes` into the undo nodes; no text read | `deleteNodes`; no text read | the bytes gone through once for marks, 256 KB at a time (`TakeOutBlocksLocked`, `DocxTakenOutParagraphs.Pass`). Ours has no list of marks: they stand in the text. A paragraph of anything but runs, notes and marks is read and edited on its own |
| Marks | `MarkManager::deleteMarks` goes over its list: both ends inside, deleted; one end, moved to the range's edge | none | the same (`DocxRangeContent.Paired`); by the numbers in the bytes, no text read |
| Emptied runs, their looks, spelling marks | gone with their nodes | none | gone. Before, the joined paragraph kept every run of the range, emptied (550 KB in one paragraph for 50,000 plain ones) |
| What the change does to blocks after it | `SwNodes::Delete`: the outline list told of outline nodes, the numbering rule only of nodes whose number shows (`HasNumberingWhichNeedsLayoutUpdate`) | line counts in the tree | told by names in the bytes (`HoldsListItemsOnly`: a field, a section break, numbering, a numbered style); a scan only when a field or section break is among them |
| Undo | `MoveFromUndoNds`: the nodes moved back | the text inserted again, its line starts read again | the bytes' pieces, and the index's records as the pieces that held them (`DocxBlockRecordTree.TakenOut`, `PutBack`); nothing scanned |

The records taken out are references into buffers that only grow, kept from 64 blocks on by the tree they belong to for as long as the undo step is there: an index made anew (a save, a style change) lets go of them with its old tree, and the undo scans as before. Measured: 120 bytes a piece, 8.9 MB for a delete of 100,000 blocks after 50,000 scattered edits.
The spans wholly inside blocks put back come back with what they do to their lists; the one the blocks start in and the one they end in are read again, when something after them is asked for.
What an undo tells the host (`ReachOfMany`) comes from the records and the two end blocks. With list items on either side a step of as many blocks as before (a format), or of up to 1 MB, is scanned, so it tells the numbers as the edit did;
a larger one that changes the count of blocks says that the numbers after the range follow, without comparing them (all after it is drawn again anyway).

Not as LibreOffice: a whole field's code or a section break inside refuses the delete, a tracked insertion and a comment's marks inside stay. LibreOffice deletes them.
A first paragraph without any run takes typed text in its own mark's look, no longer in that of a run from the middle.

A cut asks first (`CheckDelete`) and its delete takes what that made (`_checkedDelete`): the range's bytes are gone through once, not twice. The pass of `DocxTakenOutParagraphs` is what makes it, so neither stands in for the other.
A step whose blocks hold a section's end keeps no records: its undo scans, and tells the whole document (`SameSections`).

`DocxParagraphShapeMemo` is not for this any more (none of a delete's paragraphs was found in it). Formatting and putting a style keep it: 50,000 formatted paragraphs, 65 edited.
Paste and typing over a selection go the same way as the delete; Replace All, tables and notes through `DocxParagraphEditor.ReplaceRange`, the same middle.

Fixed on the way: an empty paragraph written as one tag (`<w:p/>`) with white space or a comment after it, as the first of a join, got the joined text outside its tags; the edit was mostly refused.
Check: `--range-delete` (also in `--editing`). Speed: `.github/bench/EditSpeed`, "cut 50,000".

## List numbers from what each span does to its lists (2026-12-25; docx, index version 35)

Before, every anchor kept the counters before it, so an item put in at the top made every anchor after it wrong: they were read again in idle steps, and what
was drawn meanwhile showed a guess. Now an anchor keeps what its span's paragraphs DO to the counters, whatever they were. An edit changes that of the span it
is in; the numbers after it follow and are right at once. No guess, no idle work, nothing to draw a second time for it.

- The function, its definition and its law are written in one place, `DocxListFunction`: per list, a step (each level gets a number, or a number added), and
  for every start override its first use in the run, since it counts only if nothing before used it. Two runs put together are again one.
- `DocxListSpans`: the spans in order; per list, a tree of the spans that use it, each node with its subtree's steps as one, as a piece tree node holds sums
  (pieceTreeBase.ts `size_left`); per override, the spans that use it in order, the first of which applies it.
- The index keeps the function per span (its bytes in the sidecar); an index of version 34 is not read but built anew.
- After an edit two spans at most are unread, whatever its size: the one it starts in, and the last that came in. They are read when something after them is
  asked for (`DocxCompactBlockTable.ReadListRunsBefore`).

| | LibreOffice | VS Code | Ours |
|---|---|---|---|
| An item put in | SwNumberTree.cxx `NotifyInvalidChildren`: the later siblings are not valid any more; `ValidateHierarchical` counts them on from the last valid one when a number is asked for | viewLayer.ts `RenderedLinesCollection.onLinesInserted`: the lines after are kept, their number moves by the count | the span's function changes, its paths in the trees are put together again: O(log spans). The numbers after are asked for when drawn |
| Work goes with | the later items | the change and the screen | the change and the screen |

Not as LibreOffice: it holds a node per item in memory; ours holds a function per 256 KB of the body.

- Cost of an edit: at most two spans (some 256 KB each) read again; compositions O(log spans) for each list the changed spans use, nine numbers each; and the
  start overrides those spans use, with the ones of a span that becomes the first to use one of them. What the document defines or uses elsewhere is not
  looked at. The most a span can use is what its bytes hold: some 1,250 overrides when every item is a num of its own with an override (Word after many
  copies), the same with 5,000 nums and with 50,000; the check prints the counts.
- The three checks of `--list-fold` that were red were about a read that forces the folding. Since 702bbb7d a block's place is known from the records, so
  reading its XML folds nothing any more and they waited for something that did not happen; no wrong number was shown. What they stood for (the number right
  after such a read, and after typing far from the edit) is in the new check.

Check: `--list-function [items]`: the law against `DocxListCounter` (random lists, runs, cuts and groupings, from any state), the spans under random changes, 5,000 and
50,000 start overrides, REF \w, \r and STYLEREF of an item far after an edit, typing in the last block of a span, and the numbers far after every kind of edit with the bytes and spans read, at 10,000
and 50,000 items. `--list-edits`, `--range-delete` and `--piece-tree` compare with a fresh scan.

## What an edit tells of the blocks it did not change (2026-12-25; docx, Pages view)

Before, an edit that changed the block count had every drawn block after it thrown away and read again, and one that moved a list number told "from here on". Now a
drawn block carries what in it stands on other blocks, an edit tells what it moved, and only the blocks where the two meet are read again; the others are kept and moved.

- One telling for an edit, its undo and its redo (`DocxBlocksChange`; `BeforeChangeLocked` and `AfterChangeLocked`, called by every splice of the body). An edit's is
  `DocxEditOutcome.Told`; `DocxEditOutcome.RenumbersFrom` is gone.
- One rule, `DocxBlocksChange.Reaches(block, drawn)`, and its copy in the page, `isReached` (pagedBlockCache.ts).

| What moved | Told | A drawn block carries (`WordDocumentBlockHtml`) |
|---|---|---|
| A list's numbers | `Renumbered`: the list, the levels (a bit each), from the block after the range to where the list counts as before again | `ListId`, `ListLevels`: the levels its label shows |
| The numbers of notes | `NotesFrom` | its notes |
| Counted fields (SEQ, AUTONUM, LISTNUM) | `Counted`: from the first that shows another number to the last | `ShowsCounter` |
| A field open over the range's end | `RenumbersFrom`: every block from there | - (nothing says what each shows) |
| What a field reads elsewhere: a number (REF \w), a heading (TOC), a style (STYLEREF), the block a contents or index line gives the page of | the count changed, one of the above, or `IsReadElsewhere` | `ReadsOtherBlocks`, wherever it stands, before the edit too |
| The blocks beside the range | in the range | - |
| Text another paragraph draws: a drop cap's, a paragraph's with a deleted mark (`DrawnToLocked`: a chain of them to its end) | in the range, or in `ChangedBlocks` | - |

- That last row holds for letters typed, a Replace All (each changed block, found from the bytes in hand; only one that may be such a paragraph is parsed), their undo and
  redo. LibreOffice does: such a chain is one frame that listens to all its paragraphs (redlnitr.cxx `CheckParaRedlineMerge`: StartListening for each node), a letter in any
  is told to it (txtfrm.cxx `SwTextFrame::SwClientNotify`, sw::InsertText: `UpdateMergedParaForInsert`, `InvalidateRange_`); a drop cap is letters of the paragraph itself
  from the import on (DomainMapper_Impl.cxx `finishParagraph`).

- A PAGEREF holds its bookmark's name, not a block: the page asks for the block once and forgets it at an edit that may have moved it (`PagedView.bookmarksMoved`; before, it
  was asked once per open document, and the reference gave the page of the block that had that number then).
- Where a list counts as before (`DocxCompactBlockTable.EndOfListDifference`): an item restarts the levels under it (w:lvlRestart), so a second level that differs is alike
  after the next item of the first. Found from what the spans do to the list, O(log spans), and two spans read at most. First level: to the document's end. Start
  overrides that only one version uses, or a list nothing before used: to the end, all levels.
- More than 1 MB changed is not scanned: any list, the notes and the blocks beside. More than 16 lists: any list.

| | LibreOffice | VS Code | Ours |
|---|---|---|---|
| Who is told of another number | SwNumberTree.cxx `NotifyInvalidChildren`: every later item's node | - (line numbers are drawn from the line's place) | the list, its levels and the stretch: the kept blocks are asked, not the document |
| The lines after an added one | - | viewLayer.ts `RenderedLinesCollection.onLinesInserted`: kept, moved | `PagedBlockCache.splice`: kept, moved |

- Work of an Enter: the blocks of the range scanned before and after, two spans for the list, and one walk over the bounded cache. Read again: the cached items after it that
  show the level.
- Known limits: letters typed in a heading or bookmark, or in a paragraph whose style a STYLEREF names, do not have the contents list, REF or STYLEREF elsewhere drawn again
  until something else does (a Replace All in a heading does). LibreOffice does: a letter does not work them out either; reffld.cxx `UpdateGetReferences` runs with an update
  of all fields (DocumentFieldsManager.cxx `UpdateFields`, `UpdateExpFields`) and when idle if the fields are marked dirty and set to update by themselves
  (DocumentTimerManager.cxx `GetNextIdleJob`, `DoIdleJobs`); a letter marks nothing in ndtxt.cxx, thints.cxx or DocumentContentOperationsManager.cxx (no `SetFieldsDirty`
  there; other callers not looked for). STYLEREF alone also with the page fields (`UpdatePageFields` -> `UpdateStyleReferences`).
- A page that is not shown is not laid out again because a number in it got wider, only read again when drawn.
- List items in cells and content controls: "Lists in table cells and content controls" below.

Notes, headers and footers as drawn, and the note list, stay through an edit too (every key threw them away, and a key in a paragraph with a note told the host its list anew):

- `DrawnStory`: a note or a story stands until its own XML, its number, its text column, the styles or, when a field in it reads the body, the body changes (`Stands`).
  LibreOffice does: a frame is told of a change of its own text node alone (txtfrm.cxx, master, `SwTextFrame::SwClientNotify` lines 2204-2901: `rNode` is the node that
  changed; text put in is `InvalidateRange_( SwCharRange( nPos, nLen ), pInsertText->nLen )` under `IsIdxInside( nPos, nLen )`); the number reaches it as RES_TXTATR_FTN
  ("the hint may be sent from the anchor node, or from a node in the footnote": `if (IsInFootnote() || ...) Prepare( PrepareHint::FootnoteInvalidation, ... )`), and a changed
  field as RES_TXTATR_FIELD, for the one character it stands on. Its other branches are of the same node: attributes set on its text (`pUpdateAttrHint`: `InvalidateRange_`)
  or on the paragraph, a changed style's too (`pAttrSetChangeHint`: `Prepare(); InvalidatePrt_()`), and text put in or taken out marks the document's fields as out of date
  (`SetFieldsDirty`), nothing else.
- Not the same: LibreOffice leaves a field as it is until fields are updated (above); ours is worked out again after any edit of the body, as before.
- The note list (`NoteListToken`, `NoteVersion`) stays when the changed blocks refer to the same notes in the same places (`HoldSameNotes`: the notes of those blocks). A
  reference with a mark of its own counts as moved: the mark is text of the paragraph. A section that came, went, ends on another block or has other note settings
  now renews the version too, by an edit, its undo or redo: the labels are counted by section.
- A note is drawn in the text column of the section its reference stands in, whatever was drawn before it (`DrawAtBlockLocked`).

Check: `--headers-docx` (how many are drawn again after each edit, and as a fresh open draws them), `--note-edit` (the list's version).

Check: `--told-edits [items]` (a cache kept over random edits, undos and redos against a fresh read; text drawn in the next paragraph; each thing the refresh of everything used to hide, red without its part of the
telling; where a list counts as before; one Enter in 1,000 and 50,000 items), `--undo-range`, `--section-mark-number`; `node playwright/rowsAfterEditCheck.mjs` ("kept blocks after an edit").

## Start values in .odt lists (2026-12-25; ODT index format 33; display only, .odt is not edited)

text:start-value="2000000000" with repeated letters made a label of 77 million letters. LibreOffice does: a letter repeats without a limit
(defaultnumberingprovider.cxx `lcl_formatChars1`: `n / tableSize + 1` times), but the start value has 16 bits:

| text:start-value of | LibreOffice, and ours now | Read in |
|---|---|---|
| a list level, an outline level | below 0 is 1, over 32,767 is 32,767 | xmlnumi.cxx, the list level style's attributes |
| a list item | outside 0..32,767 not taken: it counts on | XMLTextListItemContext.cxx |
| a heading | cut to its low 16 bits (70,000 is 4,464); below 0 then: no start | txtparai.cxx (`static_int_cast< sal_Int16 >`), unoobj.cxx `lcl_SetNodeNumStart` |
| the notes' configuration | brought into 0..32,767 | XMLFootnoteConfigurationImportContext.cxx, converter.cxx `lcl_convertNumber64` |

Check: `--odt-start-values`.

## Pages view: the pages after an edit stay, moved, until the layout reaches them (2026-12-25)

What was wrong: an edit that changed the block count left a gap (blocks on no page) between the pages it laid out and the kept ones (`planBlocksChanged`), and only rows
before the first gap are shown (`publishRows`): one block's gap took every page row after it (live log: "page rows replaced at 7, removed 903, inserted 0") until the background
layout, which waits for input to end, had passed it. An edit in place over many blocks (list numbers, a Layout command) dropped every page inside them, with the same result.

Read: LibreOffice master sw/source/core/layout/layact.cxx (3522c0c1d1b0); VS Code main src/vs/editor/common/viewLayout/linesLayout.ts and lineHeights.ts (318fc67206a8).

| Step | LibreOffice | VS Code | Ours now | Why it differs |
|---|---|---|---|---|
| What stands after the edit | the pages stay in the layout, invalid, until formatted (`SwLayAction::InternalAction` goes from invalid page to invalid page; none is taken out first) | `LinesLayout.onLinesInserted` adds to the line count and moves each whitespace's `afterLineNumber`; the heights are moved by `lineHeights.ts` `_doLinesInserted` | the runs after the edit stay, their blocks renumbered; no gap is made before a page laid out, only after the last one (`planBlocksChanged`, `refreshBlockCount`) | - |
| The rows the scroller holds | the same page frames | the section before this one (`viewLayer.ts`) | the published rows after the edit take the new block numbers, those that started in a deleted block match nothing (`PagedRows.renumber`), and of the rows laid out again only the surplus comes or goes (`PagedRows.publish`) | our rows are known by the block they start at |
| Where the layout starts | the first visible page, or the earlier page where its first paragraph or its first footnote begins (`InternalAction`, `CheckFirstVisPage`); below the visible area the action ends, once the first content of that page is formatted, as it may move to the page before (`IsShortCut`). An action stopped by input still formats the visible pages once (`InternalAction`, its last part: `mbFormatContentOnInterrupt`) | the shown lines | the edit's passes go past the pages shown; then the first run goes on, or, when the place where two runs have not met is in view, the run before it (`nextTask`, `shownSeam`), and that does not wait for input (`isGapShown`), as LibreOffice's visible pages do not | the first content below the view is not laid out for its own sake: the pass goes past the last page shown already |
| The rest | `SwLayIdle`, stopped by input | - | the background layout: old pages passed are dropped, and the runs join where a page starts at the same place (`joinFollowing`) | - |
| Many blocks changed in place, as one edit | their frames invalid, the visible ones formatted first | - | `blocksChanged` with the count kept goes `blocksChangedInPlace`'s way: the pages shown now, the rest dirty and laid out when idle | - |
| Pages shown far apart (the reader is far from the caret, whose page a host keeps in the DOM) | a page whose top is at or below the visible area's bottom ends the action (`IsShortCut`, `bTakeShortcut` in `InternalAction`) | - | each run of pages that follow each other on its own, the reader's first (`PagedView.cleanShown`, `shownRuns`, `shownBlocks`); idle steps from the reader's place on (`topBlock`). Before: all the blocks from the first page in the DOM to the last, at once | the caret's page is laid out too: it is in the DOM and may be scrolled to at any moment |
| A jump right after | any page | any line | to a block: any page in the layout (`PagedLayout.isLaidOutTo`), at once; to a page number after a place not laid out yet: once the layout has reached it (`goToPage`, `PagedStrip.exactEnd`) | the number is an estimate until then |
| What is on no page yet | nothing: every frame is on a page | - | counted as estimated pages in the total and in every number after it (`PagedStrip.seams`; NUMPAGES, SECTIONPAGES, PAGEREF), less than half a page as none; it has no row | we keep page starts, not frames |
| An edit where its paragraph began before the first page kept | the frame is formatted where it is | - | laid out from the paragraph's start (`editRestart`), not from the last page before the place not laid out: that can be thousands of paragraphs back after a long paste, and the edit would cost them all | the layout before it reaches the place later and joins it or takes its pages |
| A page on which a footnote of the edited blocks goes on | a footnote removed goes with every follow of it, on whatever page (ftnfrm.cxx, master as of 2026-12-25, `SwFootnoteBossFrame::RemoveFootnote`) | - | not kept (`PagedPageList.pagesAfter`), and pages join only where the same footnotes go on from the same line (`isSamePage`) | - |

Differences, by choice:
- LibreOffice keeps every frame, so all text is on some page at all times. Ours holds page starts only: between the pages laid out and the kept ones the blocks up to the first kept
  start (about a page, or what was pasted) are on no page until the runs meet. In view, they are laid out at once.
- Page numbers after that place, and the page total, are estimates until the runs have met (`PagedStrip.isExact`, `isComplete`).
- Several edits overtaken by a later one are laid out as one range from the first to the last of them (`composedEdit`), as before: the pages between them are dropped, and those after stay.

What an Enter costs: measured, the pages from the one before it to the last one shown (more only until the starts meet, a bounded number of passes). Moving the starts after it, building the
strip and comparing the rows go by pieces of pages: "Pages view: a held Enter" (2026-12-25).
The block cache keeps the blocks after such an edit too: "What an edit tells of the blocks it did not change" (2026-12-25).
The saved page breaks (`PagedDocumentSource.anchors`) went with it: nothing read them any more.
Deleted: starting the layout anywhere but at the first block (`planIsland`'s restart points, `planBefore`), which nothing used and which made such gaps.
Check: `node playwright/rowsAfterEditCheck.mjs`; pages shown far apart: `node playwright/farPagesCheck.mjs` (6,000 blocks, the first page and the end in the DOM: no block between
them laid out at once, the end's first, no old text in view in any frame, the same page starts once the idle steps are done).

## Pages view: a held Enter (2026-12-25)

Measured in the live run 51709537321 (50,000 paragraphs, the caret on the first page, an Enter every 33 ms): the first eight Enters took 45-90 ms each from the key to the page's
layout; then the keys waited in line, and each of those 51 went through the file (sent, read back, laid out, a frame waited for), 80-120 ms, one after another: 6.6 s after the key was up.

Read: VS Code main src/vs/editor/browser/view/viewLayer.ts, src/vs/editor/common/cursor/cursor.ts; LibreOffice master sw/source/core/layout/layact.cxx.

| Step | VS Code / LibreOffice | Before | Now |
|---|---|---|---|
| The blocks after the new one | `RenderedLinesCollection.onLinesInserted`: the line objects stay, the array around them is put together again | `PagedBlockCache.splice` made every block held after the edit again, for its number: 6-9 ms with 50,000 held, and as much again for the garbage | the blocks held in order of their numbers, in pieces of about 256 (`NumberedPieces`), found by a binary search: the piece the edit is in gets its numbers written, each piece after it one shift (349 writes with 50,000 held), no block is made again; one walk more only when the edit names blocks elsewhere, or one held reads others. Every walk goes over the blocks held (at most 16 million characters of them), not the document's numbers |
| What is laid out before the page is drawn | `SwLayAction::IsShortCut`: a page below the visible area ends the action | seven pages in a pass, whatever is shown | the pages shown and one past them (`PagedLayout.pagesToShown`), bounded by the pages from before the edit |
| The caret | `CursorsController._executeEdit`: the edit, the cursor and its reveal in one call | looked for at once, when the pages still had the old numbers, then in the next frame: a key pressed meanwhile waited | put in as the pages' layout ends (`renumbered` in the app's useFastDocViewPagedEditing.ts), in the key's own turn when the blocks are held |
| An Enter that waited all the same | `CursorsController.type`: every key by the same way | through the file | drawn by the page as the others (`enterReplayedInPage`), when the drawn caret is the model's |

The weights of the blocks (`PagedWeights`), read VS Code main src/vs/editor/common/model/prefixSumComputer.ts, viewLayout/linesLayout.ts, viewLayout/lineHeights.ts, viewModel/viewModelLines.ts:

| | VS Code | Before | Now |
|---|---|---|---|
| The sums up to a line | line heights: the default height times the line count, and an ordered list of the lines with a height of their own, each with its sum (`LineHeightsManager`); wrapped lines per model line: `ConstantTimePrefixSumComputer`, one array and the index up to which it holds | one array of sums over every block | pieces of about 256 blocks, each with its sum and the sums up to it, and the index up to which those hold |
| A line put in | the values after it move in the array, the sums from it on are added up again when asked (`_ensureValid`) | the app copied the weights, the layout added all of them up | only the edit's piece is written, the pieces after it are added up again (200 at 50,000 blocks). About 9,000 weights are read in an Enter's layout, at 1,000 blocks as at 50,000 |

A block an edit changed is weighed from its own HTML as the pass that lays it out reads it (`PagedLayout.blocksEdited`, `weighRead`): a paste, a paragraph typed long, a Replace All. Until then a new
block weighs as the one edited. Nothing is asked for it, and the index's weights are not read again. The endnotes have no weight in the list (`PagedDocumentSource.weighedBlockCount`); they come and go
after it, by their estimate (`weightPast`).

The page list, the strip and the rows (2026-12-25), read VS Code main src/vs/editor/common/viewLayout/linesLayout.ts, lineHeights.ts, viewLayout.ts; LibreOffice master sw/source/core/layout/pagechg.cxx,
trvlfrm.cxx, layact.cxx:

| | VS Code | LibreOffice | Before | Now |
|---|---|---|---|---|
| What is after what was put in | `LinesLayout.onLinesInserted`: the line count, and the line number of each view zone after it; `LineHeightsManager.onLinesInserted`: the lines with a height of their own | `SwPageFrame::Paste` / `Cut`: each page after gets its physical number moved | the block of every page after it, in new columns (`pagesAfter`) | pieces of up to 16 pages (`PagedPageList`), each with one number to add to its blocks; the piece the edit is in is written again |
| Where each is | sums from the first changed zone on (`getWhitespacesAccumulatedHeight`, `_prefixSumValidIndex`), the default height for the rest | `SwRootFrame::CheckViewLayout`: over all pages, row by row | over all pages (`rebuildStrip`, `placeEntries`) | a piece knows its own entries, their places and numbers (`StripPart`, kept with the piece); the strip adds up the pieces (`PagedStripBuilder.build`, `PagedStrip.arrange`), and an entry is found by a binary search |
| Page numbers | - | worked out when asked, from the last page before that has a number of its own (`SwFrame::GetVirtPageNum`) | each page's written | counted from the number before the piece, up to a section that numbers its pages anew |
| An odd or even section start | - | `SwFrame::CheckPageDescs` puts an empty page in or takes it out as the pages move | looked at for every page | the piece it is in is made again when the number before the piece changes between odd and even |
| Several pages a row | - | `CheckViewLayout`: the row's height is its tallest page's; in book mode the first page is alone | the same, over all pages | the same, worked out by piece: how many of its pages end the row before it, then whole rows |
| Which rows changed | the lines told (`onLinesInserted`) | - | every row compared with the one published | the pieces that are the same at both ends are passed over, the rows between them compared (`PagedRows.publish`) |
| The scroll bar | one number, the content's height (`ViewLayout._updateHeight`) | the document's size | the sizes of all rows, added up by the scroller | the sizes that changed (`PagedRowsChange.sizes`), put in the scroller's sums, in pieces of 32 rows (vue-windowed-scroller, `WindowedScrollerRowSizes.replaced`) |

Differences, by choice:
- A page can have any size, so there is no default height to multiply: pieces hold the sums. What still follows the document is one step for each piece (a sixteenth of the pages, a thirty-second of the
  rows), an addition or a comparison, no page read; VS Code's is one for each view zone or line with its own height after the edit, LibreOffice's one for each page.
- A row's size is its own extent at the zoom, rounded, wherever it is. Before, its start and end were rounded, so at most zooms rows far after an edit changed by a pixel. A place is a row and the px into it, so
  the sizes need not add up to the strip's length.
- Two pages side by side and an odd number of pages more: every page after them changes sides, and every row there starts at another page. The rows that came are put in near the edit, and the rows after it keep
  their elements, drawn again when shown. Sizes change only where papers of different heights meet, or in a piece that has several.

An Enter near the start, at 1,000 paragraphs and at 50,000, the same: 10-17 pages written, 16-32 read for the strip, 68-124 rows read, no size told unless a page came in or its size changed.
Checks: `node playwright/stripCheck.mjs` (no browser: random edits, seams, sections, blank pages, papers of three sizes, in six arrangements, against a plain walk over all pages; a page more in 120 and in
6,000 pages; a zoom that is no whole pixel, two side by side, odd and even starts), and the counts in `node playwright/keptPagesCheck.mjs`.

A Backspace that waited still goes through the file: beside a picture or a note's mark the caret's place alone
does not say what it takes. Checks: `node playwright/keptPagesCheck.mjs` ("an Enter costs the pages shown"), the app's useFastDocViewEditor.heldEnter.test.ts and pagedBlockCache.test.ts.

### The answers to this view's own Enters (2026-12-25)

Live run 51716542628, 60 Enters at 33 ms, median 328 ms from key to paint. A layout itself took about 17-20 ms. What stood still 130-200 ms at a time: each Enter's answer from the file told the pages to
lay out its blocks again; that pass read a block after the first drawn edit, which waits until the file has all the Enters drawn since (`drawsInFile`), and the next Enter's layout stood in line behind it.
Read: VS Code cursor.ts `CursorsController._executeEdit`, viewLayer.ts; LibreOffice layact.cxx `SwLayAction::FormatContent`, `CheckIdleEnd`, `SwLayIdle::SwLayIdle`.

| Step | VS Code | LibreOffice | Before | Now |
|---|---|---|---|---|
| What the key's own edit shows | the lines from the model, which has the edit already | the document has the edit already | the page draws the two halves and lays the shown pages out from them | the same |
| What comes back later | nothing | nothing: the text is in the process | each answer laid its blocks and every shown page after them out again | the answers are kept as ranges, moved with later edits, and read once together when the input has rested 200 ms (`dueAtRest`, `useWhenInputRests` in the app) |
| What the caret's paragraph waits for | - | `FormatContent` goes through the page's frames in their order and formats those that are not valid; the caret's has no turn of its own | the pass in line before it | the pass of its own Enter, from blocks held here: no read |
| Input during the rest of the work | - | `FormatContent` calls `CheckIdleEnd` after each frame formatted and stops at input; `SwLayIdle` starts again later | the pass went on | the answers' pass does not begin while keys come |

Work for each Enter: the shown pages and one more (about 240 blocks laid out at 50,000 paragraphs), no read; for the answers together: one pass over the shown pages.
Differences, by choice:
- LibreOffice stops a pass between two frames. A pass here is one Chromium layout and cannot stop inside; it is short instead.
- An Enter in a paragraph with a note, or one that makes a list item with no label yet, is read at once as before: the page cannot draw those itself.
- A letter typed after an Enter pushes the 200 ms read on as well: the rest is counted from the last edit or key.
- What the second half has otherwise than the first is drawn at once, by what the paragraph's HTML says of it (`DocxBlockHtmlRenderer.AfterEnterAttributes`, the app's `splitDrawnParagraph`): the page break before,
  keep with next and keep lines the paragraph says itself stay with the first half (LibreOffice ndtxt.cxx `SwTextNode::MakeNewTextNode`; ours `DocxParagraphEditor.Split`), what its style says does not;
  contextual spacing takes the space between the two: the first half's after and the second's before (`data-enter-space="none"`); an empty half has the line of the run it was cut in. The second half was a plain copy before: a new page at every Enter after a direct page break before,
  lines of no height in text larger than its paragraph, both until the rest.
- Where only the file can tell (a box over both halves, automatic spacing, an initial, a break in the paragraph, an empty line after a heading: the style's next one) the Enter is read as soon as it is in the file.
While an IME composes, the answers wait as they do while the file is behind (app: useFastDocViewPagedEditing `readAtRest`): the word is in the drawing, and its page drawn again would end the composition.
A block composed in that is drawn anew in a page that stands, or gone over to another page, whatever asked for it, ends the composition there and then (`pageFilled` -> `rootReplaced`), as a page replaced whole does.
VS Code: the edit context is no part of the lines, so drawing them again touches no composition (named in the app beside `isComposedIn`).

Check: `node playwright/keptPagesCheck.mjs` ("a held Enter": 45 at 33 ms, every read 150 ms away; no read asked, no pass thrown away, every one drawn).

### Two pages that depended on where a pass began (2026-12-25; PAGED_LAYOUT_VERSION 43)

Found by random documents laid out after edits and afresh (`node playwright/keptPagesCheck.mjs`, "kept heights"); both were there before.
- A paragraph of a page break alone with a space before (6.4 pt): when a pass ran on through it, Chromium carried the space over the break and the next page's text stood 8.5 px lower than when a pass began
  at that page. The space is the paragraph's own page's (LibreOffice flowfrm.cxx `SwFlowFrame::CalcUpperSpace`: the space of a frame belongs to that frame), so it is taken out, as its space after was.
- A page that starts in the paragraph right after an edit was kept as it was. That paragraph's space before goes by the one before it (the larger of the two, contextual spacing), which the edit changed: the
  page ended at another line in a fresh layout. Such a page is laid out again (`PagedPageList.pagesAfter`, `PagedLayout.isKeptStart`); the pages after it join as before.

What Word shows there (run 51748275700, paragraphInfo of break-space-before-14/15-v1.docx, compatibility modes 14 and 15; the margin is at 72 pt):

| The break's paragraph(s): before / after | The next paragraph's space before | Its top in Word, 14 / 15 | LibreOffice's PDF, ours |
|---|---|---|---|
| 22 / 0 | 0 | 72 / 72 | 72 |
| 22 / 10 | 0 | 72 / 72 | 72 |
| 22 / 10 | 5 | 72 / 72 | 72 |
| 22 / 10 | 36 | 72 / 72 | 72 |
| 22 / 10 twice | 0 | 72 / 72 | 72 |

One place there is not at the margin: the second of the two break paragraphs of the last row (paragraph 15, alone on page 6, nothing on it to see) is told at 60 in mode 14 and at 72 in mode 15. 60 is 72 + 10 - 22, above the
page's text. It is what Word tells of that place, and proves no rule: for the other paragraphs of a break alone it tells a top without their own space before too (paragraphs 5, 8, 11 and 14: 105.75, right under the
line above at 89.25, with 22 before). LibreOffice has no such place in its PDF (an empty page), and the text after it stands at 72 everywhere: the layout is left as it is.

The rows of "The space over a page's first paragraph after a break" stand:
none of them counts that space. LibreOffice does: the page's first paragraph takes its own space before less the space after of the paragraph before it, whose space before is not read
(flowfrm.cxx `SwFlowFrame::CalcUpperSpace`: `GetPrevFrameForUpperSpaceCalc_` finds none on the page, so `lcl_PartiallyCollapseUpper`: `rUpper - nPrevLowerSpace`); in a .docx nothing
at all (DomainMapper.cxx `lcl_startParagraphGroup`). LibreOffice 24.2's PDF of the two files: every paragraph after the breaks at the top margin; ours the same (`breakEndCheck.mjs`).

### A page break in a section of columns (2026-12-25; PAGED_LAYOUT_VERSION 44)

In a section of several columns a page's end depended on where the pass began (2 random documents of 36). The cause: a page break moved on to the next column, not to the next page. A page of
"break, break, text" then had its text in the second column when a pass ran on into it, and in the first when a pass began there, since a page is named by its first text.

| | LibreOffice | Before | Now |
|---|---|---|---|
| A page break in columns | flowfrm.cxx `SwFlowFrame::CheckMoveFwd`: `IsPageBreak` -> `while ( MoveFwd( rbMakePage, true ) )`, until the paragraph stands on another page: its first column | the next column | the paragraph after it opens a new box of columns on a new page (`buildFlow`, `isPageDue`) |
| ... at a paragraph's start, page break before | the same | the next column | the same: this paragraph opens the box |
| ... inside a paragraph | the text after it at the top of the next page's first column (24.2's PDF) | the next column | the paragraph stays one element here; the columns passed over are put before the break once it is known in which column it stands (`endPagesInColumns`: one layout more for each such break) |
| A column break | `CheckMoveFwd`: `do MoveFwd while ( IsColBreak )`: the next column, and on while the paragraph before it still stands in the same column; nothing where that one is in another column already | the same | the same; a paragraph of a column break alone at a page's top starts that page now |
| Several breaks with nothing between | by the import, as in one column (24.2's PDFs of one and of two columns have the same pages) | counted in another way in columns | one rule (`joinWaitingBreaks`) |
| The columns above the break | filled one after the other, not balanced (24.2's PDF) | the same | the same (`paged-columns-unbalanced`) |

Differences: after a page break inside a paragraph the rest of the section's columns are not balanced at its end (one box holds both); LibreOffice balances them.
Checks: `node playwright/keptPagesCheck.mjs` ("kept heights": random documents, half of them with columns, tables, and page and column breaks alone, before, after and inside text; every page's start against a fresh layout),
`node playwright/breakEndCheck.mjs columns` (LibreOffice's pages).

### Kept heights (2026-12-25)

An Enter laid out all the blocks of the shown pages again (about 240 at 50,000 paragraphs, 9-15 ms on a GitHub runner), though one paragraph changed. Read: LibreOffice master sw/source/core/layout/calcmove.cxx,
flowfrm.cxx, frmtool.cxx, layact.cxx, sw/source/core/text/txtfrm.cxx, widorp.cxx; VS Code main src/vs/editor/common/viewLayout/linesLayout.ts, lineHeights.ts.

| Step | LibreOffice | VS Code | Before | Now |
|---|---|---|---|---|
| A paragraph's height | kept in the frame; `SwContentFrame::MakeAll` formats only under `if (!isFrameAreaSizeValid())` | kept for each line with a height of its own (`LineHeightsManager`), a default for the rest | measured again in every pass | kept with the block in the block cache (`BlockHeight`), in the browser's own layout units, so sums are exact at any zoom |
| Where a paragraph stands | `SwFrame::MakePos`: the frame before's top and height | `getVerticalOffsetForLineNumber`: sums | the browser stacks all of them | the browser stacks the blocks laid out and one box for each run of blocks between (`shortenFlow`, `.paged-kept`) |
| Which paragraphs decide a page's end | `MakeAll` at the page's foot: `Prepare(WidowsOrphans)`, `WouldFit_` (with the paragraphs it must stay with), else `MoveFwd` | - | all were laid out | those from two before the foretold end to three after it, and a whole chain that stays together |
| When the end is not where it was foretold | each frame is tried in turn | - | - | the blocks beside a page's start show it (`MeasuredPass.undecidedAt`): the pages before it stand, the next pass goes on from there. For the pass's first page the end is laid out where it now shows, 3 tries, then every block |
| A paragraph that moved | `SwTextFrame::Prepare(FramePositionChanged)`: formatted again only with an object it runs around, a line grid, or a footnote | the same line | laid out again | the same height; one with a footnote is always laid out |

How far an edit reaches, case by case (what is exact stays so only with the same block on each side; `neighbourChanged` in pagedBlockCache.ts):
- the space between two paragraphs, contextual spacing among it: `CalcUpperSpace` reads the frame before (`GetPrevFrameForUpperSpaceCalc_`). Over an empty paragraph too: an empty one counts as the one before. LibreOffice passes
  over hidden paragraphs; here `buildFlow` takes the block before, whatever it holds;
- a border group: `SwBorderAttrs::JoinedWithPrev`, `CalcJoinedWithNext` compare one frame each way. A paragraph whose border changes by it has another HTML and is read again;
- a list: a number that changes is another HTML (`PagedEditReach.renumbered`), read again wherever it is; its width can move a line, so its height goes;
- an initial (drop cap): inside its own block, its lines are the block's;
- an object that hangs past its paragraph: a block here holds its floats (`display: flow-root`), so nothing reaches the next one; one placed on the page takes no room.

Never a kept height: a block cut by a page or last on it (Chromium cuts the space after there), one with a page or column break or a footnote, one that runs on in its paragraph, a block of a section with several
columns, a section's first block, a picture still loading. With no height known every block is laid out: the first layout of a document is the same way as before, not another one.

A pass whose blocks were read before a later edit has the old numbers: it is laid out whole and keeps nothing (`PagedLayout.layOut`, `isHeldAs`); by its numbers it would give its heights to other blocks.

Work for each action: an Enter lays out the changed blocks and 6-9 around the end of each shown page, 30-43 blocks at 1,000 paragraphs as at 50,000 (132-198 before); with a table on the page 31-43, with a footnote
32-51, with a section of two columns (28 blocks) 100-109. Of what is behind it, the pages up to the one that starts where it did: in a book of equal lines none does, and the background layout goes over the whole book when idle, as
`SwLayIdle` does. 50,000 one-line paragraphs on 1,516 pages: 254 passes, 0.54 s of layout instead of 1.43 s, 11,880 blocks laid out instead of 58,319, spread over 4.2 s (a pass a frame) both ways.

Difference, by choice: heights are kept only for blocks in the block cache; a block read again after it was evicted is measured again. LibreOffice keeps a frame for every paragraph of the document.

Checks: `node playwright/keptPagesCheck.mjs`, "kept heights" (random edits; every shortened flow beside the whole one: page starts, y0, note lines; zoom 1, 0.937, 1.25; `--scale 1.25` for a screen at 125 %) and
"an Enter costs the pages shown" (counts); `node playwright/layoutGolden.mjs <corpus> --kept` (real documents, every page shifted). In 20 random documents: 1,800 flows compared, none different; the first
page's end not foretold in 7 of 3,030 passes, every block laid out in none. "kept heights, late" (a face, pictures without a size and zooms coming between edits) found one: a face is used from the moment it is
loaded and `loadingdone` is told a task later; heights now go by the faces loaded too (`PagedMeasurer.facesLoaded`). A picture without a size takes no room in the pass that first asks for it, whole or shortened.

### What else a press of a held Enter costs (2026-12-25)

From the profile of the live run 51730960776 (60 presses, before the kept heights), per press. Read: VS Code main src/vs/editor/common/viewModel/viewModelImpl.ts (`_captureStableViewport`), viewLayer.ts;
LibreOffice layact.cxx `CheckIdleEnd`, `SwLayIdle`.

| What | Cost | Who asks, why | VS Code | Now |
|---|---|---|---|---|
| Passes over the rest of the document between the first two Enters | 41 ms, 730 blocks, once | `PagedView.pump`: it looks for input only while it runs, and the key that made the first edit came before that | not looked up; LibreOffice: `SwLayIdle` stops at any input (`CheckIdleEnd`) | an edit counts as input: the pump waits 1.5 s after it, as the idle steps do (`quietMs`) |
| `scroll viewport` (windowedScrollerAxis.ts) | 3.8 ms | the scroller's `onBeforeUpdate(rememberAnchor)`: the first to read a place after the pages were drawn, so the browser lays the new pages out then. Without it the caret or the frame would pay | the scroll position is a number of its own, never read from the page | the same: it goes with the pages drawn anew (the next step) |
| `caretPositionFromPoint` | 2.8 ms | `rememberAnchor` -> `findTextAnchor`: the words at the top, to hold them when the row wraps anew | a line's number and the distance to it (`_captureStableViewport`) | not asked for a row whose size the list told and that keeps it (vue-windowed-scroller) |
| `readDirection` | 0.3 ms | the scroller's `onUpdated`: the first to read a style after the rows changed | not looked up | the same: the next read would pay for it |
| `splice` of the app's block cache | 0.8 ms | the numbers of the blocks held after the edit; 800 at most, whatever the document | the lines after move in an array | the same |
| `splice` of the pages' block cache | 0.35 ms | the numbers of the blocks held; bounded by their text (16 million characters), so 50,000 short paragraphs are all held | the same, over the lines in view | in pieces: one addition for each piece after the edit's |

Pages mounted ahead of a scroll (vue-windowed-scroller f1e4942; simulated, a page 1,150 px, each read 120 ms, 150 moves; blank = moves that end with part of the view not mounted; 92ab885 is the state before 798b4de):

| Scroll | Most pages mounted: 92ab885 / 798b4de / now | Blank: 92ab885 / 798b4de / now |
|---|---|---|
| up, 400 px each 16 ms | 17 / 145 / 16 | 20 / 18 / 26 |
| up, 1,200 px each 60 ms | 16 / 14 / 15 | 13 / 24 / 14 |
| down, 400 px each 16 ms | 17 / 15 / 16 | 20 / 20 / 20 |
| down, 1,200 px each 60 ms | 44 / 14 / 47 | 7 / 16 / 8 |

Worse than before in one row: up at 400 px each 16 ms, 26 blank against 20 (why: not looked into). The scroll check of the live run decides on real pages.

### The drawn pages after an edit (2026-12-25)

Read: VS Code main src/vs/editor/browser/view/viewLayer.ts. The body of a page is a column of paragraphs, as the lines of VS Code are; what stands around them (notes, headers, borders) has no counterpart there.

| Step | VS Code | Before | Now |
|---|---|---|---|
| The lines after an added one | `RenderedLinesCollection.onLinesInserted`: the line objects and their elements stay, each gets its new number | every page of a row that changed was built again, all its blocks | `PagedView.renumberDrawn`: the blocks drawn on the pages get their new number |
| A page (viewport) whose first and last line moved | `ViewLayerRenderer.render`: `_removeLinesBefore` / `_removeLinesAfter`, `_insertLinesBefore` / `_insertLinesAfter` at the ends, `_renderUntouchedLines` for the rest | a new page element | the standing page with most blocks in common gets the new page's content (`pagesDrawnAgain`): blocks go and come where they do, the others are not touched, not moved in the document (`buildFlow` with `drawn`) |
| Which lines are drawn anew | `_finishRenderingInvalidLines`: those whose text or decorations changed, all in one `innerHTML` | all | a block with another HTML, or drawn between others (the space and border it shares with its neighbours, what the section says, where the page starts in it, and what its decoration goes by - the text's width, the zoom, the fonts, as tab stops are widths in pixels: `DrawnBlock.under`, `nextTakes`), and one the browser typed into (`typedInto`), whose element no longer is what its HTML says |
| Around the lines | - | built with the page | header, footer, page border and notes stay when what they are made of is the same (`PagePart`); a page number is written in the field that is there |

What is not kept: blocks in columns, in a justified section, with an object placed on the page or a note's number counted on it (the page writes in those itself). They are drawn as before.
A page that still loads its fonts or pictures is not drawn over: a new one takes its place when it is ready.

LibreOffice: a paragraph that moves to another page is the same frame, cut from one body and pasted in the next (flowfrm.cxx `SwFlowFrame::MoveFwd` -> `MoveSubTree`: `CutTree`, `PasteTree`). Ours is drawn
anew on its new page, by choice: it is one paragraph a page, and its space above may differ there.

An Enter puts 2 blocks on the pages (4 when a page more is reached, 30 in two columns), at 1,000 paragraphs and at 50,000. Checks: `node playwright/keptPagesCheck.mjs`: "drawn pages" (random edits in documents with
sections, columns, notes, breaks, headers of three kinds: the HTML of every page against a fresh drawing of it), and the blocks put on the pages in "an Enter costs the pages shown".

### The caret's line on a page that is not drawn, or stands high in its line (2026-12-25)

Tab from the last row of a page to the first of the next selected the copy the first page holds hidden (live runs 51756602843 and before: 20 frames waited, then the hidden copy).
The page was drawn; its first line was taken for hidden, because letters taller than their line begin above the page's text area. A line is on the page that shows its middle now
(app: useFastDocViewPagedDrag.ts `isShownOnPage`).

| Step | LibreOffice | Before | Now |
|---|---|---|---|
| Tab in a table | edtwin.cxx SwKeyState::NextCell -> trvltbl.cxx `SwCursorShell::GoNextCell`, then `UpdateCursor`: the next cell, on whatever page it is | the same cell; its page looked for by scrolling half a window a frame, 20 frames | the same cell; its page brought in by where the pages start (`revealBlock`) |
| The caret's line in view | crsrsh.cxx `SwCursorShell::UpdateCursor` -> `MakeSelVisible` | a caret in a hidden copy: that copy's box scrolled to | its page brought in, the caret moved there, its own line scrolled to |

`revealBlock` counts letters, as page starts do; the editor's offsets count the marks between cells and breaks too, so for a table it asked for a page further on. The app turns
one into the other (useFastDocViewPagedEditing.ts `pageOffset`, over the paginator's own `textNodes`). Check: app `e2e-hosted/page-edge/cells-over-pages.mjs`.

One line more above the notes (pagedLayout.ts `withLastLineGap`) goes by letters: since a place without text is named by its height, an empty paragraph that went whole passed for a line, and
page 2 of tdf158349_SDTstreamStateStack.docx began 18.75 px too far down, the paragraph on neither page (page-starts.txt line 655: y0 429.4375 again, as before the new names).

Which page of a cut row shows a cell: the page starts name the smallest offset any cell goes on from, so they do not say it for the others. `revealBlock` goes on by halves over the pages
that hold the block, each asked by the app whether the place is on it, before it or after it (`sideOf`): 7 pages looked at for a row over 100. LibreOffice needs no search:
crsrsh.cxx `SwCursorShell::UpdateCursor` asks the layout frame of the cursor's own paragraph for the rectangle (`getLayoutFrame`, `GetCharRect`), and scrolls to that.
A cell that goes on with a picture and has text after it named two or more pages alike (one was not drawn): its next text is a place before that offset until the page it is on.
A page with only a picture of the row, no cell's text on it, is named the same way, before that next text, not after the text of the whole row (a row over three pages or more went
backward: 0:259.5 then 0:230; keptPagesCheck "a cell with pictures alone on their pages").
The search asks the pages the scroller has before it draws any, and stops when an edit numbered the pages anew.
A caret beside the text area is on the page up to the text area's width away: a table may be wider than the text.

Known: a line clipped behind the header rows repeated over a cut row (`.paged-cut-rest`) counts as shown (`isShownOnPage` asks the page's text area alone).

Known, older: a find's landing (app: `drawBlockOf`, `revealInCenterIfOutsideViewport`) jumps by the block, without the offset, and can land on the copy a page holds hidden.

### What a deletion takes beside the text

Which content goes is what the command does: LibreOffice decides. How what stays is written is Word's. LibreOffice: undobj.cxx `DelContentIndex` (bookmarks from line 1140), `IsDestroyFrameAnchoredAtChar` (1693); docbm.cxx
`deleteMarks` (1094); ndtxt.cxx `EraseText`; DocumentContentOperationsManager.cxx `CalcBreaks` (549); formatcontentcontrol.hxx. Word: 16.0.17932, scripts/word-delete-content-probe.ps1, run 51555235206. Ours: `DocxRangeContent`.

| In or at the range | LibreOffice | Word | Ours before | Ours |
|---|---|---|---|---|
| Picture in the line, symbol, no-break or soft hyphen, aligned tab, formula | a character: goes | goes | stayed | goes |
| Object anchored inside | goes | goes | stayed | goes |
| Object anchored at the range's edge | stays; goes when its paragraph is taken whole up to there and the range is over paragraphs | stays | stayed | LibreOffice's |
| Whole content control, smart tag, direction run | goes | goes | stayed | goes |
| Locked content control | goes (the lock is "mostly just remembered") | refuses the whole delete | stayed | LibreOffice's |
| Control of whole paragraphs between the ends | goes | goes | refused | goes |
| A range that ends inside a control | the rest of the control stays (`CalcBreaks` leaves out its end's character) | the same | refused | refused: a control is one thing in the text |
| Bookmark with an end inside, the other inside or at the edge | goes | goes | stayed | goes |
| Bookmark over exactly the range | goes when the range is whole paragraphs, else stays as a point | goes | stayed | LibreOffice's |
| Bookmark with one end inside | stays, that end where the range was | the same | the same | the same |
| Bookmark at a point | at the start goes, at the end stays | stays at both; inside it goes | stayed | LibreOffice's |
| Reference mark of a heading or numbered item (`__RefHeading__`, `__RefNumPara__`) | stays when the range is in one paragraph | no such marks; `_Ref`, `_Toc` as any other | stayed | LibreOffice's |
| Permission | read as a bookmark | as a bookmark | stayed | as a bookmark |
| Note reference | goes with its note | goes with its note (`delete-over-note`) | went | goes |
| Whole field | goes | goes; its text alone taken: the field stays, empty; half of it: all of it goes | refused | refused: its own piece |
| Comment's marks | the comment goes when its end is in the range | goes when its reference mark is in the range, else it stays, its ends where the text was | stay | stay: the comments' piece |
| Bookmark with its ends in two cells of a table that stays | not read | stays with either end in the range, and when both cells are emptied | stays | stays |

Fields, comments and the bookmark over two cells: Word in run 51740000575 (scripts/word-delete-marks-probe.ps1).

The locked control, in LibreOffice's source: the file's `w:lock` becomes the control's `m_aLock` (writerfilter SdtHelper.cxx `SetLock`; DomainMapper_Impl.cxx:1213 sets the property "Lock"; unocontentcontrol.cxx:476), a word
kept to be written again (docxattributeoutput.cxx:2766) - attrcontentcontrol.cxx:500: "call SetReadWrite separately to implement true (un)locking ... the lock state is mainly kept for round-tripping". What a deletion asks is
eddel.cxx `SwEditShell::Delete` (135): `HasReadonlySel`, then pam.cxx `SwPaM::HasReadonlySel` (669). Its rule for controls looks at one place, the selection's START: inside a check box, picture or drop-down list whose
`GetReadWrite()` is false (false for every control unless set) it refuses, whatever the lock; a selection that starts before the control is not asked about it, nor is any other kind. Then ndtxt.cxx `EraseText` drops
the control with its first character. (The callers of `GetLock(bool)` outside the files opened were not searched for.)
A cut that begins or ends in a table reads, edits and writes that table's covered rows; the rest of the table goes in by reference (`AddRowsLocked`). Still by the table's size: the index looks through the bytes of a table that
was cut into (`SpliceRunLocked`), and its rows are read whole once when they are not held.

LibreOffice and Word part in five rows, and ours is LibreOffice's in each: the object at the range's edge, the locked control, the bookmark over exactly the range, the point at its start, the
heading's reference mark. The file is one Word writes too: whole elements go, both ends of a mark or none.
The probe's first run (51543554663) stood still for an hour in its first case; why is not known: the same paragraphs opened, alone and all together, in the second.

An offset does not say on which side of a picture an edge is: `DocxParagraphEdit.PlacesBefore` / `EndPlacesBefore` do ("The caret beside what counts no text"; none given: what is at an edge stays).
A selected picture is a range of one place at one offset.
Find and replace leaves what its match runs over: the match does not show it.
Tables: one without a mark is passed by its bytes, its kind is not looked up in the index (that alone made 50,000 tables slower than before).
The byte pass is compiled whole at once (`CompiledWhole`): else the runtime runs its first, slow code for it through a session's first cuts ("all of it, a bookmark in each: asked" 16 -> 43 ms in
run 51555239243, while the next shape, a third of it, had the fast one). A bookmark whose two ends are in one paragraph is paired there and then, nothing of it held on.

## The caret beside what counts no text (2026-12-28, journal 18)

A picture in the line, a note's mark, a symbol, a hyphen, a ruby, a formula, a content control or a tracked insertion has no letter in the text the offsets count, so several places share one offset.
`DocxParagraphEdit.PlacesBefore` says which: how many of them there are before the caret, or before the start of the range replaced; `EndPlacesBefore` the same at the range's end. One count for typing, Enter, both
pastes, deletions, a note, a field and a table put in; `DocxCaret.PlacesBefore` gives it back with an undo or a redo. Not told (null: Find and Replace) = text before all of them, a deletion leaves what is at its edges.
Design, Word's answers and what is left (the service, the page): docs/CARET-PLACES-DESIGN.md. The app does not tell it yet.

**In the HTML each of them is marked** (2026-12-28), so that an edited page counts what the edits count: `data-place` last in the tag of the one element drawn, else an element `<fdv-place>` around what is drawn, an empty one for what draws
nothing. `DocxRangeContent.ForDrawing` marks them in the XML before it is parsed, from the same list `PlacesAt` reads (`Items`, `HasPlace`), so there is no second rule; body, cells, and notes and headers as they are edited. A block without
any is told from its bytes (`MayBeMarkedForDrawing`) and drawn as it was. What the marks may not do:
- change what is drawn: taken out by a pattern the HTML is the one drawn without them (2,109 sample files compared, 6,000 random paragraphs in `--caret-places`; the empty line after a last break looks through them, `WordLastLineHtml`);
- cut a word: the app's censoring reads from tag to tag, so a view that is not edited takes them out first, and so does a copy. **An app that does not must not take this version.**
- stand in a bare tag: a ruby's `<ruby>` is known by its literal (the app's search marks), so that gets the element around it.
Something whose drawing is not whole elements (a justified paragraph's last break inside an insertion) gets none, as a field's drawing: the page is not to type in that paragraph.
Sizes: +0.09% HTML over the sample files, up to +20% in a paragraph with one after every word; drawn in the same time (12.5-14.3 s both, 2,109 files).
**The Pages view does not know them yet** (`paged-view`): an empty run before a page break is an empty `<span>` to it (`pagedFlow.ts` isEmptyInline), a break is lifted out of `span, a, sup` only (`INLINE_ELEMENTS`). It gets its HTML
without marks till both know `<fdv-place>`. Tried with the marks (54 pages, 4,063 marks): one page began 10.7 px lower while empty runs were still written as elements; since they are not (`WordEmptyRunHtml`, which looks through the marks
too: `PlacesAtEnd`) no page start moves, and characters move by about 0.1 px at most where looked at (33 of 50 pages; read as rounding at an element's edge, not established).

- How: `DocxPlaceMarks.At` puts one character at the place (two where the paragraph is split, one on each side), the ordinary edit is made beside it, the character is taken out. The work is that paragraph's
  (in a table the row's); where nothing of the kind stands at the offset, no such step is made.
- No place of their own: floating objects, ends of bookmarks and permissions, comments' marks. A floating object between two places taken goes with them; at the range's edge only as before
  (undobj.cxx `IsDestroyFrameAnchoredAtChar`). So a floating object alone can no longer be told by a count (only tests did): it needs a field of its own when the app has that command.
- A tracked insertion has a place and is never taken by a deletion, as before.
- Text put in with a look of its own (a caret look, a rich paste, Enter with a look) gives it to nothing beside it (`DocxParagraphFormatter.FormatTyped`; lcl_InsAttr sets it from the first new character to the
  last). Before, a picture or a note's mark at the paragraph's start or end took the typed text's look, told of a place or not. The paragraph's mark takes a caret look only when nothing stands behind the text.

| | LibreOffice does | Ours |
|---|---|---|
| text at the place | each thing is a character, the index says the side: ndtxt.cxx `SwTextNode::InsertText` | the count says it |
| Backspace, Delete beside a thing | one press takes it: delete.cxx `SwWrtShell::DelLeft` (OpenMark, Left(1), Delete), `DelRight` | the same: `ThingBeside` answers, a range over that one place takes it. **Word differs**: at a picture, a note's mark, a ruby or a control its first Backspace selects |
| a control or an insertion beside | the control's own characters: not read yet | `DocxThingBeside.Kept`: the key takes nothing, no text lost by a guess |
| a field mark that ends at the caret | goes whole (`DelLeft`, getFieldmarkAt, GetMarkEnd == caret) | the same: `DocxParagraphRemoveField`, asked first |
| a variation selector before the caret | goes with its letter (`DelLeft`, isVariationSelector); `DelRight` has no such rule | the same since now: `CharacterLengthBeside` |
| a paragraph's start beside a table or a cell's edge | nothing (`DelLeft`, pSNdOld != pSNdNew) | the same: `CharacterLengthBeside` gives 0 at a cell's mark, `DocxParagraphJoinNext` refuses a table |

Check: `--caret-places`: every kind alone, in pairs and in threes, sharing a run, in a link, beside a field: 81,690 edits at every place against a plain walk; then random edits in a document (paragraphs, cells, a
note, a header), the index against a fresh scan, all undone, redone, replayed from the journal and saved.
Not covered: a place inside a control, a formula or an insertion (their letters have no offset); typed text with the count 0 at a bookmark's end in the middle of a paragraph goes on in the run before it, as plain typing.

## The notes an undo past a save brings back, after a crash (2026-12-24)

Paragraphs with notes deleted, saved (the notes leave their part), the deletion undone, the program ended: the journal replayed the references without
their notes, and after the next save the notes were empty: the text was lost. Now `UndoRedoRecord` writes the notes held for the change's references before the change
itself, one record each (`DocxEditJournalBodyChange.HeldNote`: the body-and-note record, empty, caret block -1); a replay holds them (`DocxLiveBody.Keep`), no undo
step. Work: the references are asked from the index (`NoteReferencesInBlocks` of the blocks changed, O(log n)), only when notes are held.
LibreOffice does: a deleted footnote goes into the undo step's own history (undobj.cxx `SwUndoSaveContent::DelContentIndex`, `AddTextAttr`), so both return together.
An application version from before this reads such a record as an undo step of its own. Check: `--note-edit`.

## A save cut short: what stands beside the document (2026-12-24)

`DocxSetAside` names and mends it; the naming rules are in its comment. Read: Microsoft's ReplaceFileW page. Without a backup name, error 1176 means the original "no
longer exists" and the new file keeps its own name; the save then deleted that one too, and both were lost. So `File.Replace` always gets a name for the original.
- Names from a checksum: the document's own name cut to 255 characters was still too long in bytes on ext4 (115 Hebrew letters: every save failed there).
- A document that stands under its name ends the claim of what lies beside it, so one the user deletes later does not come back (Word may have saved in between: the
  time and size of the new file no longer tell).
- Deleted or renamed before any opening: the disk tells. Until the swap is finished the new version lies beside (`.tmp`, or `.fdvnew` when nothing could move in), also
  after error 1177. Neither there: the document is gone by the user's hand, the original is kept under a name of its own. Both rules hold with a `.tmp` a cleaning program took: kept,
  not lost. A swap first deletes every `.tmp` nobody holds, so an older one never brings a deleted document back; one being written is open with no sharing at all.
- The original has three names, taken upwards, for while one is held (what error Windows gives for a held backup name: `--swap-crash` prints it): the highest is the
  newest, whatever its time. The last held: error 32, tried again. 1175 (both files keep their names) is error 32 too.
- An original put back has its edits in the journal, and the whole new version beside it as `.fdvdue`: deleted once the journal made every edit again, else kept for the
  user. Not made again: a journal whose end was cut off, and a new version that is not the one this journal's save wrote (its length and time are noted beside the journal, `.saving`,
  before the swap): another program's.
- The journal is forced to the disk before a swap begins, as the new version is. A disk that refuses does not stop the save (the document may be on another one): the new version is not
  noted then, so one cut short is kept for the user whatever the journal has, one file too many when the records did reach the disk.
- A journal whose write or flush failed is opened again before the next edit, flush or save, and read through once: all its records there, it goes on. Records gone, or the disk away: the
  next edit is refused (held edits are always the journal's) until a save, which begins it anew; with nothing unsaved the next edit or undo does.
- A journal begun anew while its disk was away: the old file is still there when the disk returns, and the next record writes over it. The program ending before that, the next opening
  makes the old records again as unsaved edits, or puts them beside it as a version of their own when the file was saved since: text too much, never too little.
- The new version of a save cut short, its document still open: put back at the next save, it goes when that one's file stands, not before.
- A copy being edited is closed for another copy of its file (`CloseOtherEditingCopiesOf`) only once its edits are on the journal's disk or beside the document as a kept version: the host sees to it. The
  journal's records that did reach the disk are made again by the other copy too, so the same text may be there twice, in the document and beside it.
- Deleted while it is swapped is said only by a listing of the folder that has the new version and neither the document nor its original: a share gone in the middle has no file
  either, and there the new version is kept.
- A save looks for its document before anything else, so one whose disk went away halfway is mended by the next, with no opening between.
- An original whose length or time is not that of the file the save checked was written by another program in between: kept, not deleted.
- A rename does not ask for the read-only attribute; the renames ask for it themselves.
- The gate is one a document: a notebook moved to another drive holds up only its own save.
- Microsoft's page names errors 1175-1177 only. That 50 and 87 mean "no ReplaceFileW here" is our reading; which volumes answer so was not checked.
- A kept version is a document: `name (kept 2026-12-24 11.05.09 <checksum>).docx`. Windows opens it; a search and the notebooks' backup see it, which is right, for it is
  the user's text; only a move of the folder treats it as its document's. The checksum, not the word "kept", makes it ours: a user's own file is not taken for one.
- The user is told of a kept version once, by the host. Read: VS Code brings backed-up editors back without a word (`workingCopyBackupTracker.ts restoreBackups`);
  LibreOffice lists what it could not recover and offers a folder for it (`docrecovery.cxx BrokenRecoveryDialog`).
- A document missing at an opening costs five file checks, one that is there four; the folder is listed only when one of them finds something.
- Who acts on a missing document takes the same lock as the swap (`DocxSetAside.InPlace`). Between processes it is a lock file, held with the gate and gone with its
  process; an opening asks for it only when something lies beside. Held for over three seconds: a save is told as in use, an opening leaves things as they are.
- Known, left so. A replaced original that could not be deleted is remembered in memory only: after a restart it is kept as a document and told, one file too many. Files of an
  application from before this (`~fdv` with 32 letters, `.tmp`) belong to no document's mark and are not swept: the cost is their room on the disk. The host asks for the kept versions at
  every "start" (an opening, a save): one listing of the document's folder, which grows with the files in it, not with the document; no other step lists it there, so there is none to join.
LibreOffice (`SfxMedium::TransactedTransferForFS_Impl`): a backup copy, the original written over in place, put back only within the same save. Checks: `--swap-crash`.

## The caret an undo and a redo leave (2026-12-25)

Before: an undo told the block only, and the page put the caret at the end of what differed in its text, so an undone Enter left it at the
paragraph's end. Now the step keeps both places (`DocxStepCarets`: `Splice.Carets`, told as `DocxUndoneChange.Caret`).

| Undo of | LibreOffice | VS Code | Ours |
|---|---|---|---|
| any step | the action holds node and content index: undobj.hxx `SwUndRng`, unspnd.cxx `SwUndoSplitNode` | the step holds the cursors before and after: editStack.ts `SingleModelEditStackElement` | the step holds two places read from the edit |
| typing | where the text began: unins.cxx `SwUndoInsert::UndoImpl` | the cursor before it | where the text began |
| Enter | where the paragraphs meet: `SwUndoSplitNode::UndoImpl`; redone: `RedoImpl` splits at the caret, which goes to the new paragraph | the cursor before / after | the same places |
| a delete | the restored text selected, the caret at its end: undel.cxx `SwUndoDelete::UndoImpl` -> undobj.cxx `SwUndRng::AddUndoRedoPaM` -> `SetPaM` | the selection before it (`beforeCursorState`); a bare caret for one key | a deleted or replaced selection is selected again (`DocxParagraphEdit.OfSelection`, told by the host; `DocxStepCarets.SelectedFrom`), the caret at its end; a Backspace or Delete key: a bare caret at the end of what came back |
| a format, a style, a list or an alignment on a selection | its range selected again, undone and redone: unattr.cxx `SwUndoAttr::UndoImpl` / `RedoImpl`, unfmco.cxx `SwUndoFormatColl`, unnum.cxx `SwUndoInsNum`, `SwUndoNumUpDown`, all `AddUndoRedoPaM` | the selection before it / after it | its range selected again both ways (`DocxStepCarets.SelectedFrom`, `RedoneFrom`), read from the edit; given at a caret: a bare caret |
| typing that joined a step | - | the first cursor kept: `SingleModelEditStackElement.append` | the first place, past what a held Delete took (`DocxStepCarets.Continued`) |

- Word: not checked. The journal's records hold the edits, so a replay reads the same places from them; a byte before an edit's type says that its range was a selection
  (`ParagraphOfSelection`; `DocxEditJournal.FormatVersion` 9; 10 with fields in a paragraph's text, so another version's journal is told, not replayed).
- In a table (`UndoOrRedoInTableLocked`) the same places, told by the one `TellCaretLocked`; a step without a place compares the rows the undo read, not the table's text.
- A step that names no place (Replace All, a sort, styles renamed or deleted, a note's own text) leaves the caret at the end of what
  changed in its block (`EndOfChange`). So does a step from before the last save that was undone or redone and then recovered: the
  journal has it as bytes alone (`DocxEditJournalBodyChange`), so its next redo or undo may give another place than before the crash.
- Named differences. A selection made backward comes back forward (LibreOffice's `SetPaM` too: start to end; VS Code keeps the direction). LibreOffice selects what a single
  key deleted too; VS Code and ours do not. LibreOffice selects a sort's paragraphs again (unsort.cxx `SwUndoSort::UndoImpl` / `RedoImpl`); ours names no place (above). A Tab over list items selects to the last of them, not on to the start of the paragraph after them.
- Enter with a look chosen at the caret (`DocxParagraphEnter`) leaves the places an Enter leaves, in a cell past the mark between the two paragraphs. A deletion that begins or ends in a table: the range's
  two ends, as any other. A place is an offset alone, so beside a picture, a symbol or a note's mark, which count no text, it is the place before them all; a picture or symbol deleted by itself comes back
  with a bare caret there (LibreOffice: selected, the caret after it, `SetPaM`).
- A field that is a range of text taken by a key (`DocxParagraphRemoveField`): the key's place, undone and redone. A counter (SEQ) counts one character: a key takes it, an Enter or a join beside it, as a letter;
  the numbers after it change in other blocks, the caret stays with the edit.
- A range replaced by the same bytes ("" over an empty range) still adds an undo step, one that does nothing.
- An edit that changes nothing (a paragraph centered already) adds none; right after a save it takes the history of before the save in,
  whose last step keeps its own name and places (`ApplyNamedEditLocked`; test `RunNothingChanged`).
- Cost: one paragraph's text read at an Enter and a join; for a step without a place its block's text, twice, at the undo (in a table: of the rows it changed).
- In the Pages view the caret goes to the page that shows the place (app: useFastDocViewPagedEditing `showCaret`, `isShownOnPage`), that page brought in where it is not drawn (`revealBlock` with `pageOffset` and
  `sideOf`). The scroller's landing on the page ends after the page is drawn, at the page's start, so the caret's line is brought into view once more when it ended (useFastDocViewEditor `bringIn`); a jump or a wheel
  since stands. VS Code moves the view once, to the line itself, whose place it knows undrawn (viewLines.ts `onRevealRangeRequest`, `_computeScrollTopToRevealRange`). Check: the app's
  e2e-hosted/page-edge/cells-over-pages.mjs ("an undo's ...").
- Test: `--undo-range`, `RunCarets` (held and over the file; at once, recovered from the journal, after a save).

## Text of two directions: what an edit costs

The rule: docs/EDIT-FIDELITY.md, "Letters of the other direction". Only the text put in is looked at (typing: with what was typed on right before it), with the nearest letter on each side; the run it stands in is cut where the direction changes.

| | Replace All | where directions are worked out | saving |
|---|---|---|---|
| Monaco | text only (`findModel.ts` _largeReplaceAll, `pieceTreeTextBuffer.ts` keeps one flag, _mightContainRTL) | per line drawn (`viewLineRenderer.ts` transformAndRemoveOverflowing), the browser the rest | text only |
| LibreOffice | text, attributes moved (`findtxt.cxx` SwFindParaText::DoFind, `DocumentContentOperationsManager.cxx` ReplaceRangeImpl, `ndtxt.cxx` SwTextNode::ReplaceText) | where a paragraph is laid out (`porlay.cxx` SwScriptInfo::InitScriptInfo) | `writerwordglue.cxx` GetPseudoCharRuns for every paragraph, every time |
| ours | the paragraph's bytes, the runs cut in the same pass by the worker that finds the match (`DocxParagraphText.TryReplaceEach`, `DocxDirectionCutter`) | there | copies the bytes |

- Why not left for later, as those two do: our text is the file's own bytes, which a save copies and every reader (drawing, an edit, a copy, a find) reads; and only the edit knows which text is new, so what stood there is never cut again
  (LibreOffice cuts the whole paragraph anew). Left for later, each would need the places of the new text, kept across saves, undo and the journal, and the save would do the work. The journal has the edit's places as before:
  a replay cuts the same bytes, an undo puts the old ones back.
- A run's bytes before its text, and those turned, are worked out once for each look and written again round each part; a paragraph's direction once for the same w:pPr one after another; the styles' directions before the workers start.
  Left to the full editor (`DocxTextDirection.Directed`), with the same result byte for byte (`--find-replace`): a run of more than one text.
- Each piece of the text knows its own run (where it starts, its w:rtl) from the reader that goes through the tags (`DocxParagraphText.Reader`): never the nearest `<w:r>` before it, which may be a text box's, nor a w:rtl of its
  w:rPrChange. The nearest letter on each side is looked for once along the paragraph, whatever the number of places (`DocxTextDirection.Nearest`). So a paragraph costs its bytes: a word in each of 2,000 / 8,000 / 32,000 runs
  put into Hebrew 4 / 16 / 66 ms (searched backward for each: 132 to 324 at 8,000, 2.2 to 4.9 s at 32,000); " " to "." in 1,000 / 5,000 / 20,000 / 80,000 of them 0.7 / 2 / 6.5 / 25 ms (before: 1.8 s at 20,000, 28 s at 80,000).
- Brackets in each other: what a pair holds is told by counts made once (`DocxTextDirection.Sides`), so 80,000 round one letter take 19 ms (each pair looked through anew: 745).
- In a cell the table's style is under the paragraph's (`CellDirections`). Its head is read for it; the rows with their head, and the cell's conditions, only when that style has a w:rtl or w:bidi.
- What works for one paragraph is used again for the next (`DocxTextDirection.Cutting`, the cutter's lists): made anew for each of 50,000 paragraphs they brought a collection of 23 to 60 ms into every second Replace All.
- Pasted lines: by the shape of their paragraph in the same way (`DocxDirectionCutter.CutLine`).

With expressions and preserve case each match has its own new text: the same way, `TryReplaceEach` takes them as they are. `--replace-direction-time`, medians of 9 in 3 rounds one after the other, local, 50,000 paragraphs of 80 letters,
Replace All before the directions (c6621091) / with them: plain Hebrew to Hebrew 52-57 / 55-59 ms, Hebrew to Latin 74-84 / 82-91, Latin to Hebrew 55-61 / 63-70; expression Hebrew to Hebrew 122-155 / 128-143, Hebrew to Latin 67-75 / 82-87,
Latin and the match 105-120 / 111-115; plain with the case kept, Latin to Hebrew 59-69 / 74-85. What is left over is the runs written: two more a paragraph for Hebrew to Latin.

Earlier, local times, medians of 9, 50,000 paragraphs, 2ef6e723 -> now (one machine with other work on it, not GitHub's): Replace All Hebrew to Hebrew 57 -> 58 ms, a number for a word 56 -> 69, Hebrew to Latin 59 -> 74. The last writes three runs where one
was: 2ef6e723 takes 67 for the same replacement where the file has the three runs already, and saves that file in 107 ms (one run: 66), ours in 108. LibreOffice 24.2 on the same file: 815 to 954 ms for the Replace All, 9.1 s and with the Latin
10.7 s for the save. Pastes: Hebrew lines into Hebrew 99 -> 107, Latin into Latin in a left-to-right paragraph 51 -> 61, in a right-to-left one 54 -> 114 (the stop at each line's end has a run of its own, as Word writes it), Latin into Hebrew
1,955 -> 114, Hebrew into Hebrew without w:rtl 1,488 -> 86, mixed 4,236 -> 234. 4,000 matches in one paragraph 0.8 -> 2.4 (one run becomes 8,000). A key in a mixed paragraph of 20 to 8,000 runs: no difference seen.

## Objects sized in percent of their page (2026-12-27; .docx, .doc, .rtf, .odt)

`Html/WordRelativeSize.cs`, one place for all formats: the percent counts, the length saved beside it is only what the size was at the last save.

| What | Word (16.0 build 17932, `scripts/word-relative-size-probe.ps1`: each document as .docx, saved as .rtf and .doc, and the .rtf with its box made 50 x 35 pt larger) | LibreOffice | Ours |
|---|---|---|---|
| the percent beside another saved size | the percent, in all three formats | the percent in .docx and .rtf (GraphicImport.cxx lcl_attribute, rtfsdrimport.cxx resolve, fly.cxx SwFlyFrame::CalcRel); .doc: not read | as Word |
| parts of a percent | kept (7.6 % of 595.3 = 45.25 pt) | rounded to a whole percent | as Word |
| what it is of, not given (.rtf / .doc sizerelh, VML mso-width-relative) | the page | the page (.rtf) | the page |
| inside / outside margin | the right / left one, on odd and even pages, margins mirrored | the same (PAGE_RIGHT / PAGE_LEFT) | the same |
| top / bottom margin | the margin of the page setup, a header or not | PAGE_PRINT_AREA(_BOTTOM) | as Word |
| an object as high as its text (spAutoFit, fFitShapeToText) | the text's height | not compared | the saved height at least, grows with the text (as before) |
| text running down or up | the width stays the saved one, the height in percent | both left out when the text is turned beforehand (TextPreRotateAngle) | as Word |
| .odt style:rel-width / rel-height, "scale", "scale-min", fo:min-width / min-height in percent, loext:rel-width-rel / rel-height-rel "page" | - | XMLTextFrameContext.cxx:925-1010; not larger than the page, a picture in proportion (flylay.cxx CheckClip) | as LibreOffice |

- Word is up to 2 pt below the percent, by no rule found; ours is the percent. groupshape-relsize.docx is 754.75 pt high in Word, 90.9 % is 765.3 (ours): not explained.
- .odt, in a table cell or a text box: LibreOffice takes the percent of that (CalcRel: the anchor's upper), which the renderer does not know: the saved length stays. It is LibreOffice's own last size, so only a file made by hand differs.
- .docx: a section's page setup comes at its end. While the index has not reached it (a long document's first open) the saved size is drawn and the block is provisional, so the host fetches it again; the side of an
  object placed by its offset the same (`DocxWindowedDocument._isSectionUnknown`). .rtf, .doc and .odt know it where the section begins.
- .odt in a section of columns: the percent of the width is of the column (`ColumnPageBoxAt`). Difference: LibreOffice's percent of the height is of the column's height, known only once the page is laid out; ours is of the text's height on the page.
- .odt frames that may break between pages do not where LibreOffice's do not (fly.cxx `SwFlyFrame::IsFlySplitAllowed`): in columns, at the foot of the page's text. In a header, footer or note nothing is broken by pages here.
- Drawn otherwise since then: 71 of the 1,581 files in test-data that hold such a size (before / after HTML of both builds compared); most by 1 to 2 pt, where the size saved was of another page much more.
- Tests: `--relative-size` (Word's answers, LibreOffice's PDFs).

### The layout beside an index still building (2026-12-28)

- **It stopped for good.** Golden run 52257367549: the .doc book ended "stalled" after 808 of 3,704 pages, twice. A pass that reached the last settled block asked the index to go on once; no
  settled block more, no page: `planExtend` gave null and the view's loop stalls on that. The settled count of a .doc stands while its known count grows (the partial index is made again every
  half second, `DocBinaryWindowedDocument.IsRefreshDue`), so it hung on the machine's speed. Since 8a11ba74. Now `PagedLayout.isSettledPast` waits until blocks past the pass are settled, the
  index is complete, or it did not grow while it was asked; the view then asks again (one frame apart, the app's own wait is 2 s) and stalls only on a complete index or an error.
- **It kept what a part of the index said.** A block drawn while the index builds can be provisional (`WordDocumentBlockHtml.IsProvisional`: a .doc's table of contents holds the headings found so
  far). The flow view reads it again once the index is complete; the Pages view has a cache of its own and was never told, here and in the app. The book had 3,939 or 3,942 pages, by the machine.
  Now `PagedBlock.provisional` says it, `PagedBlockCache.takeProvisional` keeps which were read, and the view reads those again (`provisionalRefetched`, as dirty blocks) before the last pass is in.
  Work: the provisional blocks read, once, when the index completes.
- LibreOffice has neither case (it reads the whole file before the layout); its field update at the end of a load is the nearest. Not opened for this.
- `state().editsPending`: blocks taken from the dirty ones and not in the pages yet; the golden waits for it and for `dirtyBlocks`.
- Check: `playwright/growingIndexCheck.mjs` (page-checks.yml): the pages are those of the document opened with its index whole; before, both failed.

## The browsers the Pages view is checked in (2026-12-26)

Chromium breaks the pages, so a page's start is a fact of one browser. The one place for the versions is `.github/actions/paged-chromium`; each run's log has the browser's version (BROWSER).

| Leg | Browser | Stands for | Runs |
|---|---|---|---|
| current | Playwright 1.59.1, Chromium 147 | the WebView2 most readers have (it updates itself) | the golden files, speed, Word's pages beside ours, and every check below |
| old | Playwright 1.49.1, Chromium 131 | WebView2 125 (the least the app runs on: `WebView2Requirement.cs` MinimumMajor) to 137 | `page-checks.yml`, `break-words.yml`; no golden file |

- The two differ: up to 137 no column breaks between two rows of a table and a row's first line is cut in two there; not in 143, 147 and 159 (run locally; 138-142 not looked at).
- `layoutGolden.mjs` stops at once in a Chromium below 143: `test-data/paged-golden` is the current one's alone.
- The current pin moves only together with a new recording: `paged-layout-golden.yml` with sides `["base"]` on the commit the golden files were last compared with (all shards), so
  that every document that differs differs by the browser. Then `DEFAULT_BASE` is that commit. `node playwright/recordGolden.mjs <the logs> [--write]` makes both
  files from the logs, only from a whole run of one browser, and tells for each changed document where its pages part and whether a table's row is cut there, a table stands on
  that page, or neither (`other`: read one by one). No change of the layout goes in with it.
- The golden run's shape (measured 2026-12-26, runs 51692350357, 51978873130 and 51994548211): all documents of a side take 13 to 25 minutes together, the Windows Hebrew fonts 13 minutes in
  every job. So three shards a side (24 before, 37 hours of runners for a whole run), the fonts installed beside the build (`scripts/beside.ps1`), and the long documents shared out by
  `playwright/layout-corpus-seconds.txt` (a time that is wrong there makes a shard longer, nothing else; a document that grows long is added). deep-table-cell.docx, which never opens
  (golden: timeout, no page), had 2 x 40 minutes in every side: now 120 s, and a document that did not open at the warmup is not tried again. A document the golden file has whole
  and that is stopped by the time limit fails (its first pages alone were compared before). "base" compares nothing, so it runs only when named in sides.
- For later: a short scenario in the app's notebook live test (`notebook-live.yml`, the runner's own WebView2): a table that crosses pages, each row's first line whole on one page,
  the browser's version in the log. The checks here run in Playwright's Chromium, never in WebView2 itself.

## The edges of a page: letters and notes lost or doubled there

Found reading the golden's letters in Chromium 131, 147 and 159 (147 and 159 give the same). Check: `playwright/pageEdgesCheck.mjs`; the golden's letters.

| What was wrong | LibreOffice | Ours now |
|---|---|---|
| A page's first line under contextual spacing stood half above the page (a negative margin at the page's top), in every browser | flowfrm.cxx `SwFlowFrame::CalcUpperSpace`: nothing between two such paragraphs, never less; the first of a page has none before it | the space is taken from the paragraph before (pagedFlow.ts `spaceTakenBack`) |
| A table row in the last line's gap over the notes was on no page (147 moves it whole when drawn) | - (how our page is drawn) | the page is drawn as high as it was measured (`lastLineGapAt`) |
| Headings kept with the next page's text were on both pages: the drawn page asked the keep rules again without the chain's end | - (how our page is drawn) | a page ending between two blocks is drawn without the next page's (`drawnEnd`) |
| A text box cut at a page's foot, its rest on no page (Chromium 143 on) | fly.cxx `SwFlyFrame::IsFlySplitAllowed`: split only when the frame says so (GetFlySplit) | `break-inside: avoid` |
| A mark in a raised run was raised again and stood over its line; its line's end was then read above the page and its note was on no page, or on the page before its reference (hon-yosef.doc 189, 194, 203) | swfont.cxx `SwSubFont::CalcEscAscent`: raised once, by its run | raised once; the row is the one of the text beside the mark (pagedMeasurer.ts `rowOf`) |
| The character before a note's mark was taken for its line across a page break or at the end of the line above: the note was on no page (breakWordsCheck.mjs seeds 1038, 2083) | - | a character over a break, or further off than its own height, is on another line (`besideReference`) |
| References of one paragraph counted as one line where the paragraph itself holds the mark (.odt): a page ended with a reference none of whose note it showed, where the line could go on | - | as above (`lineTop`) |
| The first line of a page, letters taller than its exact line, or a box above it, was cut at the text's top | drawn whole into the margin (24.2, measured) | the same on a page that starts whole (`.paged-page-body-open`) |

A page that begins with a whole row of a table draws that row whole too (pagedFlow.ts `openAboveRow`): a drawing turned in it reaches into the margin (tdf168017.docx: a stamp whose last four letters were on no page since drawings
go to the next page whole). LibreOffice: the rows from there on are a table frame of their own on the page (tabfrm.cxx `SwTabFrame::Split`), and a drawing is cut at the page's edge (vdraw.cxx `SwViewShellImp::PaintLayer`). Here the rows
above stand in the flow over the text's top; those that reach the paper are moved off it, their room and the columns' widths kept. Not so where a cell runs on over the page's end, or the table has a ground of its own (.odt).
Still different: what we place higher than LibreOffice does can still end above the paper itself (the stamp's last letter in tdf168017.docx moved to a page's foot: LibreOffice's stands about 15 px lower).
Still different: a page starting inside a paragraph cuts such a first line's top, and every page its last line's tail (LibreOffice draws both); the lines of the page before, or a tall
object's rest, stand there in our flow. So letters far taller than their exact line (forcepoint93-1.rtf 60, forcepoint75-1.rtf 46, with Windows' fonts; LibreOffice's own picture has the same letters over one another) are cut at both edges.
A drawing or text box in a line of its own goes to the next page whole while it fits there. One whose offset under its line and height together are more than a page's fits on none (forcepoint75-1.rtf: 262 px under its line, 563 high, a page of 725): it stays with
its line and goes on (pagedFloats.ts `markObjectsTooLow`, by the file's lengths alone); moved on it was cut there as well, and its boxes stood beyond the paper's right edge (160 letters on no page, 46 now, as before drawings went whole). LibreOffice keeps it on its
anchor's page and lifts it only where the text does not run through it (anchoredobjectposition.cxx `ImplAdjustVertRelPos`, anchoredobject.cxx `IsDraggingOffPageAllowed`).
A floating object that does not fit under its text (paged-view/src/pagedFloats.ts, one rule run over the measured flow and over every drawn page). Chromium puts it on the next page alone and leaves the text beside it,
which was then drawn on both pages. LibreOffice keeps it on its anchor's page: it lifts it until it ends at the page's foot, never above the page's top (anchoredobjectposition.cxx
`SwAnchoredObjectPosition::ImplAdjustVertRelPos`), and wraps the lines above around it. Here:
- nothing shown above the object's line in its column (its paragraph's space before, an empty paragraph): lifted as there. One higher than the page is cut at the page's foot. Chromium 147 also
  moves an object on that fits, when a large margin above it puts it far below its line (at-char-image-copy.odt): it is placed there by an offset instead, the same room kept free;
- far below its line, and fitting right under it: lifted within that room, whatever stands above the line (`fitsUnderLine`; at-char-image-copy.odt: its first page ends at the same word as LibreOffice's, and was a third empty). The room
  left above it stays free of text; LibreOffice's lines run through it;
- **named difference:** with lines above it CSS cannot lift it over its own line (they would lie under it, not wrap), so the page ends before the object's line and the line goes to the next page with it. That line breaks in the flow itself
  (`breakLine`: at its beginning an element without width or text, too high for the room left, tied to its first letter by a generated word joiner), in the measurer and in the drawn page alike, so a letter cannot be on both pages or on none. The line before it ended there
  already: justified as before, no word cut, no offset moved; the element is taken out of what is copied or stored (`removePageDrawing`);
- shown on a page before: nothing of it on the next one. A page that begins inside a paragraph with an object before that place begins the paragraph again there (pagedFlow.ts `goOnFrom`): what the pages
  before showed is hidden, objects too, with no space above and no first line's indent, and y0 is what the measurer finds in the block begun again (`goOnTop`). Pulled up by y0 alone, the object of the page
  before hung down into this page and the text went around it. LibreOffice: the rest of a paragraph is a frame of its own, formatted from its offset (frmform.cxx `SwTextFrame::SplitFrame`, `SetOffset_`), without the
  first line's indent (itrcrsr.cxx `SwTextMargin::CtorInitTextMargin`); an object belongs to the frame that holds its anchor (frmcrsr.cxx `SwTextFrame::GetFrameAtOfst`, anchoredobject.cxx
  `SwAnchoredObject::FindAnchorCharFrame`), and a line goes around the objects of its own page only (txtfly.cxx `SwTextFly::InitAnchoredObjList`);
- no width left beside the page's other objects: at its own side of the column, over what stands there, as LibreOffice lets objects lie over one another (tocntntanchoredobjectposition.cxx `CalcOverlap`). It is given no width for the
  others, and its place is found from its line (`lift`): moved by its own width alone it stood above the page (two objects in one line, wider than their column);
- what is kept with that line goes along by the browser's own keep rules. Once the kept paragraphs begin their page they stay and the line goes alone, as LibreOffice's do from there on (flowfrm.cxx
  `SwFlowFrame::IsKeepFwdMoveAllowed`); its exception for a page-high object that nothing wraps (`IsNextContentFullPage`) is not followed.
- the object's line (`anchorRect`) is the letter, picture or line end after it; before it where a page or column break or the paragraph's end comes first; the paragraph's own box where it holds objects alone. Not the
  text after a break, which is already the next page's: the object then seemed to stand right;
- in columns (`areaOf`, `moveOn`) a place is a page and a column of it, and the line goes to the next column with its object, from the page's last one to the next page. `breakLine`'s mover asks the browser what goes along
  (a kept heading, a line that would stay alone) and goes again: it would make the line as high as itself, and here the next column is on the same page. In its place stand generated boxes with a forced break. The line before them
  stays justified by an empty box as wide as the line. An object higher than columns that begin low on the page, but no more than a page, ends the page before its line. How many columns a page break passes over is counted again after every such change (`endPagesInColumns`).
  Moving a line on to the next column is our own way, LibreOffice has none. After it the object is looked for where it stands now, not where it was counted to: headings kept with the line can go back a column, and it is
  looked at again there (each object at most once more in a column it did not advance in, and never more columns than the page has: that is the end of it);
- a page of a section in columns is drawn with the blocks after its end, for the columns' height; the first of them begins the next column, as where a page ends before an object's line. Otherwise headings that keep with a text
  further on than those blocks stayed on this page and were on the next one too;
- **named differences in columns:** LibreOffice's limit is the page or its body, never the column (environmentofanchoredobject.cxx `SwEnvironmentOfAnchoredObject::GetVertEnvironmentLayoutFrame`), so there an object may reach below
  its section's columns, and the lines above go around it; here the line moves on and leaves the column's foot empty. An object that may not overlap another (`allowOverlap="0"`, `CalcOverlap`) is not moved down for it.
A page with a note that found no next page among the first blocks is laid out over all blocks of its pass (pagedLayout.ts `measurePass`): headings kept with a paragraph just past them stood at that page's foot, and the layout ended there.
Printing: the app draws a print's pages into a container that is not shown (display:none until the print), where nothing has a size, and a page is finished by reading where things stand: this rule, the columns a page
break passes over, objects placed on the page, vertical alignment (a centred or bottom page printed at the top). `PagedView.drawThumbnail` draws such a page beside the measurer, where every page was laid out, and puts it into the
container when its text is in. `hiddenDrawingCheck.mjs`: the same markup and places as in a container that is shown.
A drawing on request is finished when the page numbers of its references are in too: they come when the source has told where the bookmarks are, and a short document could be printed before that ("#" in a contents list).
Work: a few rectangles for each floating object of the pages laid out, and in columns one or two layouts for each line moved on (Chromium's own count for 40 short paragraphs opened and drawn, with 0, 10 and 30 objects of which 0, 5 and 15 do not fit: 8, 17, 33 layouts in one column over 1, 3 and 5 pages; 8, 13, 16 in two); a page that ends so costs one pass from there on. Nothing without a floating object. Not covered: an object in a table cell.
An object higher than its page (one the notes leave less of) is cut at the page's foot. Chromium 147 leaves it whole; 131 cuts it in pieces, and the piece in the next column began a page of its own, with the blocks after it
pulled up above that page (`placeOfFloat` goes by its last piece).
A word wider than the gap beside an object goes below the object, whole ("Words beside an object stay whole"). Broken between its letters there it let a page end inside a word: "W11" on one page, "0" on the next (floats seeds 532, 20287, 30181, 51220).
Checked: pageEdgesCheck.mjs (test-data/paged-float), breakLineCheck.mjs (Hebrew, points, joined letters, brackets, two directions, one column and two: letters, selected text, caret), breakWordsCheck.mjs `--floats`, keptPagesCheck.mjs `--only picture` (edits beside such a break,
up to four objects at a paragraph, objects higher than the page). An Enter above such a page lays out 31-36 blocks, of 1,000 paragraphs and of 50,000.
Shapes are whole on the next page where Chromium 143 on cut them: tdf135035.odt 2 pages (LibreOffice 2), tdf81345.docx 7 (6 before; LibreOffice 5), tdf133437.rtf 24 (22 before; LibreOffice 3): the last two were and are far from it. Only a row that holds a drawing, or an object turned or lifted, is opened: the marks lay the whole table out once more (5,000 rows, page 56 and its neighbours: 580 ms of layout with them, 440 without, local).

Named difference from LibreOffice, a line's end after a hyphen, a maqaf, U+2010 or an en dash between Hebrew letters: Chromium 147 breaks there, 131 and LibreOffice (i18npool line.txt:302-305, LB 21a,
"Don't break after Hebrew + Hyphen") do not. Real Word breaks there (build 17932, `scripts/word-hyphen-break-probe.ps1`, 34 of 34 cases, both paragraph directions), and ICU does since release-76-1 (line.txt LB 21a: only
"Hebrew + Hyphen + non-Hebrew" holds together). So nothing is done: a cure would put characters or rules against both. Two stay against Word in every browser: Hebrew + hyphen or maqaf + digits, and Hebrew +
maqaf + Latin letters break in Word and not here. A reader whose WebView2 is older has the old line ends, so the page starts of such a document differ by the browser's version (tdf113284.odt, dor-hamelaktim-shabbat.docx); the golden files are Chromium 147's ("The browsers the Pages view is checked in").

## Find and Replace All with expressions and preserve case (2026-12-26)

One route for plain text and expressions: `DocxTextFind` (`DocxPlainFind`, `DocxExpressionFind`) finds and replaces in the same windowed pass, one
undo step, one journal record of places and new texts. Changes at known places (`DocxParagraphReplaceEach`) go through the same pass when at least one block in eight is changed
(`ManyChanges`, `DenseChanges`), else block by block, the text between them not read: findModel.ts too has two ways, `_largeReplaceAll` and `_regularReplaceAll`. .NET's engine, given the page's JavaScript pattern rewritten (`DocxScriptExpression`).

| | VS Code | LibreOffice | Ours |
| --- | --- | --- | --- |
| The matches | textModelSearch.ts `Searcher`, a line at a time; an empty match is one; it moves on by a whole surrogate pair | findtxt.cxx `DoSearch`, a paragraph at a time; `RESrchFrwrd` returns an empty match | a paragraph (a cell's, a control's) at a time; empty matches as VS Code, none inside a pair |
| `\w \W \b \B` | JavaScript's: ASCII | ICU's: regexst.cpp `gIsWordPattern`; `\b` by UREGEX_UWORD | letters, marks, Nd, Nl, Pc and the two joiners, in the service and the page alike; `\b` as LibreOffice for Hebrew words |
| Whole word box | `USUAL_WORD_SEPARATORS` (ASCII signs) | textsearch.cxx `TextSearch::IsDelimiter`, cclass_unicode.cxx `getCharType`: all but letters and digits part words; not used with an expression | LibreOffice's; two differences: a combining mark (a Hebrew point) goes with its letter, and it works with an expression |
| New text | replacePattern.ts, search.ts `buildReplaceStringWithCasePreserved` | `$1`, `&` | VS Code's |
| A soft hyphen | text | findtxt.cxx `lcl_CleanStr` removes it | passed over, unless the pattern names it |
| A numbered note's mark | - | one character of the text; ndtxt.cxx `SwTextNode::ReplaceText` deletes the note with the replaced text | the same; one undo brings mark and note back |
| A field that is one character here (a number, a date, a reference, a contents list) | - | `lcl_CleanStr`: one character, 0x7F | one character no letter matches (`FieldMark`): `.*` takes it, `ab` does not match over it, the replace takes the field, undo brings it back |
| Look of the new text | - | each character keeps what stood at its place (`SwTextNode::ReplaceText`) | the first replaced character's look: OPEN, a commit of its own |
| After an edit | findModel.ts `research`: all again, 100 ms later | - | only the changed paragraphs; an expression with a line end: all again, as VS Code, in steps that give way to whatever else is asked |
| Where it runs, and for how long | findModel.ts `research` -> textModel.ts `findMatches`, Replace All `_largeReplaceAll`: on the window's own thread, no worker, no time limit | the main thread; ICU's limit is set for each call that looks for the next match, 23,000 of its steps (textsearch.cxx `RESrchPrepare`, `setTimeLimit`), then: no match, not told | the service, no limit on a match or a search (user, 2026-12-26), as VS Code; there an expression that never ends holds the window for good, here it is stopped (below). A slow one that ends gives its result. Typing and drawing of paragraphs not yet read wait for a Replace All, as in VS Code: 3,075,000 matches took 19.2 s on a cloud machine, a book's some tenths of a second. What the page searches itself has no limit for a match, as VS Code: JavaScript cannot be stopped inside one |
| What makes a search with an expression fast | V8 makes machine code of the expression | ICU reads it step by step | .NET reads it step by step too (the service is compiled ahead, so it makes no code at run time). So what every match must hold is looked for first (`DocxScriptExpression.Landmark`), when it is not at the expression's start: a line without it is passed over, and a match is tried only at the places from which it can be reached. `([\u05D0-\u05EA]*)word([\u05D0-\u05EA]*)` on the sample book's 15.75 million characters, one thread, on one loaded machine: 4,501 ms before, 192 ms after; `(\w+)word` 5,257 and 135. An expression without such a text (`\w+`) is as before. The matches are the same: random expressions with and without it (DocxExpressionFindTest `RunLandmarkCheck`) |

How a match without an end is stopped. .NET's engine takes no stop: all it asks as it goes is whether its time is up (dotnet/runtime v10.0.0 RegexRunner.cs `CheckTimeout`, not
virtual, its fields private; called from RegexInterpreter.cs at each backtrack). So a line is searched as usual for 2 s; when that is up and no stop was asked, it is gone through a place
at a time (`Searcher.NextHere`), and a match that begins there is looked for for 4 s, again from its start for 8 s, and so on, without an upper end. What is done twice: the first 2 s, and at one
place the looks cut short, together less than twice the last (measured: 5.2 s for a match of 2.2 s in a line looked at twice, once to find it and once in the look cut short); V8 and ICU look once.
Who asked does not wait for a look's end: the search runs on other threads, over bytes copied out of the document, and is left behind (`WaitFor`, `HeldFind.Stop`). What is left
behind ends at the next place of the line; when one place takes for ever, at the end of its look, so it works on for about as long as the match took so far, 2 s at least, and holds its
batch's bytes (about 0.75 MB) until then, also when the document is closed meanwhile (not the document). Long looks are taken one at a time in a search (`_longLooks`): one thread at most is left at one, others leave within
their first 2 s. Each search has its own: several stopped one after the other can be left behind together.
A thread left behind holds only what nobody else can get before it ends. A Replace All that fails leaves its threads behind the same way.
A Replace All is stopped with nothing changed (`DocxParagraphReplacePlain.Stop`, within milliseconds).
A find is asked for in steps, and a step never waits for a match: it ends when enough matches are found before the slow one, after its 50 ms, or as soon as another request waits for the
document (looked at every 20 ms). It answers with the matches up to the block it was at. The search it leaves goes on by itself (`HeldFind`), and the next step takes it up where it stands. So
whoever types or scrolls meanwhile waits for neither step nor match (in VS Code he waits for the match), and the match is found however often the document is asked for something else, also when
two windows look for something slow at once: each has a search of its own (`finder`). It is stopped when its finder asks for something else or from elsewhere, or the text is another one, which is seen at
the next step, by an edit, when the document is closed, and 2 s after the last step (the find bar closed). Up to there it holds its batch, as above.
What was stopped works on below the normal priority (`DocxSearchThreads.LowOnceStopped`), so what is left behind gives way to the rest; Windows only, .NET sets no priority on Linux.
Searches have threads of their own (`DocxSearchThreads`): on the pool, 8 slow paragraphs at once on 4 processors kept everything else there waiting for up to a second.
A thread that reads paragraphs keeps its characters in an object of its own (`SearchWorker`): reading may swap the array for a longer one of the pool, and a stop leaves by an exception. Without that
(as in `FindPlain` before this change, for any exception but a refusal after the array grew)
the array given back was the first one, in the pool already, and two readers got the same: a search found, and could have written, another paragraph's letters (`RunLeftBehindCheck`).

What is searched: paragraphs, tables, block content controls; the text a link shows is text like any other. Not searched, and left where it stands when a
match runs over its place: inline content controls, tracked changes, formulas, smart tags. Not searched at all: notes, headers, footers, text boxes, a paragraph
holding one end of a field that ends in another.

Differences from LibreOffice, named:
- `lcl_CleanStr` takes a field that shows nothing off the paragraph's ends, so `$` stands before it; here it is a character there too.
- `$1` over a field or a note's mark puts the character 0x7F into the new text there; here the group's text is without it (preserve case and `\u` do not see it either).
- A note at the very edge of a match stays. A match of nothing but the mark is none. A custom mark is text, and a match of a part of it is passed over.
- A locked content control (also one bound to a custom XML part, a prompt, a list, a check box) is found, left as it is and counted (`LeftOutMatches`):
  Word's data, a locked control is not edited. LibreOffice's Replace All asks for no lock (findtxt.cxx `SwFindParaText::DoFind`, `ReplaceImpl`); its single
  Replace asks `SwPaM::HasReadonlySel` (pam.cxx), which refuses check box, picture and drop-down controls, not the lock.
- `\w` leaves out the circled letters U+24B6-24E9.

Two of VS Code's own oddities are not taken over (findModel.ts): its `_largeReplaceAll` (a list cut at the limit) hands String.replace's own arguments on as groups, so
`$2` of an expression with one group becomes the match's place in the text (here it stays as written, as in its `_regularReplaceAll`), and it forgets the whole word box.

`\p{...}` and `\P{...}`: their characters come with the expression, each as written there, the case aside taken in (`DocxExpressionFind`, `properties`): the page asks its own engine, so neither
the names nor the Unicode version of .NET decide. Characters beyond the first plane are matched as pairs (`DocxScriptExpression.PairsOf`).

Two engines stand, because some of JavaScript's expressions have no equal in .NET. The service refuses them before any text is read (`FindNotRead`, in
`DocxExpressionFind`'s constructor) and the page searches them itself, over the texts it is handed a window at a time:

| The expression holds | Why .NET cannot be made to read it alike |
| --- | --- |
| a line end, and a repeat without a limit that takes letters over it (`a\n[\s\S]*b`) | a match may go over the whole document: all its texts would have to be joined, as VS Code does; the page does (`DocxScriptExpression.LineReach`) |
| a repeated part that can match nothing (`(a*)*`), a group inside a repeated part (`((a)b)+`) | JavaScript drops the empty round and clears the groups at each round, .NET does neither |
| a reference in a lookbehind | the two read it from opposite sides: `(?<=(a)\1)b` finds the b of aab in JavaScript only |
| a group in a lookbehind or in a negative lookahead | the few tried read alike; not shown for every pattern, so left to the page |
| a reference to a group not closed yet | in JavaScript it matches nothing and goes on; in .NET it fails |
| a reference, or letters outside ASCII and Hebrew, with the case aside | .NET folds by its culture's table, JavaScript by Unicode's simple folding |
| `(?i:...)`, one name for two groups, a count over 9 digits, half of a surrogate pair | not the same syntax, or none in .NET |

What the page's route costs, Replace All on the sample book (123,007 blocks, 52,936 matches), ms until the new text is shown, app run 52019751176, ours / Monaco in the same job:
`(?:(\u05E9)\u05D1\u05EA)+` 2,724-3,464 / 553-602, an expression with a line end 2,791-3,119 / 575-590. In the service's route: 428-584 / 523-784, with `\p{Script=Hebrew}` 500-566 / 862-1,189.
The page's route carries the texts to the page and, after the edit, all of them once more to search again, about 62 steps of 430 KB while the pages are drawn (seen in the log of run
52013261308; how much of the time that costs is not known). An expression with a line end goes to the service since 2026-12-27 (below).

### A line end in the expression: over paragraphs (2026-12-27)

| | VS Code | LibreOffice | Word | Ours |
| --- | --- | --- | --- | --- |
| What is searched | all lines of the range joined into one string (textModelSearch.ts `_doFindMatchesMultiline`, `_largeReplaceAll` on `getValue()`) | a paragraph at a time, no match over its end (findtxt.cxx `DoSearch`) | `^p` anywhere in the text | a batch of paragraphs joined at a time, with as many on each side as a match can see (`LineReach`, `JoinedSearch`), on several threads; the matches are the whole text's |
| Find next | from the line's start on (`_doFindNextMatchMultiline`): a lookbehind does not see the line before | - | - | sees the range before it, as the list does: a match in the list can be stepped to and replaced |
| Find previous | all matches up to the place, the last one of the first 9,990 (`_doFindPreviousMatchMultiline`) | - | - | all up to the place, the last one |
| A new paragraph's end | text | - | the properties of the paragraph the match begins in; what comes after the match stays in its own paragraph, with its own | Word's |
| Paragraphs that become one | text | the first one's properties; the last one's when the match begins at the first one's start and ends before the last one's end, whatever the new text is (docedt.cxx `sw_GetJoinFlags`, `sw_JoinText`) | the last one's (its mark is what is left) | LibreOffice's (the table in "What goes with the join") |
| The end of a section | - | joined without a word (`CanJoinNext`) | no `^p` finds it; `two^p` before a break alone in its paragraph is replaced, the break stays | Word's: such a match is left as it is and counted, the page tells how many |
| The document's last end | none | - | found too | none, as VS Code |

Word was asked by scripts/word-section-replace-probe.ps1 and word-replace-paragraph-ends-probe.ps1; its answers are cases in `DocxExpressionFindTest.RunSectionBreakChecks` and `RunParagraphEndChecks`.

What Replace All costs over paragraphs' ends: each paragraph is read and written by itself, several at once, and those that become one are joined in one go (`ReplaceInParagraphs`), so a cost by the
size of what is changed. Made one after the other, as before, each join read and wrote again what was joined so far: 50,250 paragraphs, `\n` to a space, did not end within a minute; now 0.75 s, and
`\n+` to `\n` 0.36 s (cloud machine, 4 processors, find and edit, nothing drawn). Paragraphs a set takes whole, as `\n+` does blank ones, are gone over once however many batches they fill
(`GrownRuns`), and the batches in such a run are searched as one, its text held while it is: 100,000 blank paragraphs, `\n+` 43 ms (1,300 before), `\n+x` 50 ms (V8 3,305).
The same inside one block, a table's cells or a content control (`ReplaceInTable`): the block is read once and written once, the paragraphs changes run over joined by `ReplaceInParagraphs`. Before, each
match over a paragraph's end read and wrote the whole block: `\n` to a space over 2,000 paragraphs in one content control 22-29 s, now 0.03-0.15 s; over a table of 500 rows of two cells of two paragraphs
10-12 s, of 2,000 rows now 0.07-0.46 s (cloud machine, 4 processors, find and edit). What lies between two joined paragraphs (`w:bookmarkStart`, `w:commentRangeEnd` ...) goes inside the paragraph made, where
the end was, as LibreOffice's bookmarks, places in the text, move with a join (ndtxt.cxx `SwTextNode::JoinNext`): put behind the paragraph, as before, a bookmark could end before it began. A match over the
end of a section in a content control is left and counted, as in the body. Which matches over a control's edge are made is decided once, for the whole block (`CellChanges.Of`); what is then made in a control
(`ReplaceOverControls`) decides nothing again and refuses nothing. A control need have neither `w:sdtPr` nor a paragraph (ECMA-376 `CT_SdtBlock`): before, one without `w:sdtPr`, or with an empty one in it,
made a match over its edge refuse the whole Replace All. One around an empty control is not one in a text: a match over its edge is left and counted. What a cell's end, a table and a content control do to a match: the next section.
While paragraphs are being made, the batches after them are searched and their own begun (16 batches at most wait, 32 MB of paragraphs in the making), so sections that are one paragraph each no longer wait
for one another; white space put at a text's end adds `xml:space` in the bytes, and a paragraph's properties are read without the rest of it. The sample book (123,007 blocks), `\n` to ` abc `: 4.7 s before, 3.0 s
now (cloud machine, 4 processors, find and edit, nothing drawn; the timing run, `--replace-expression-time`, tells undo and redo too: 0.6 s and 0.5 s).
Not as fast: an edit that adds or removes paragraphs in a document with many lists reads the lists of all it changed twice, before and after (`BeforeChangeLocked`): 1.5 s of the 2.7 s on a document of
92 MB XML and 123,000 paragraphs.

Nothing is searched, read or compared twice (2026-12-28; textModelSearch.ts `_doFindMatchesMultiline` joins the range once and goes through it once, findModel.ts `_largeReplaceAll` replaces in one call).
Batches are searched before it is known where the last match of the one before ends. When it ended inside the next (`(.)\n(.)`: in 118 of the sample book's 149 batches), that one was searched and made again whole, alone,
while all waited; now only from there to the first match the first search found too: what follows a match is told by the text and that match alone, so the rest is the same (`JoinedMatches.Known`), and only the paragraphs
up to it are made again. A batch's search begins once its margin's texts are taken, and that is waited for only for the oldest batch (`TakenFrom`). A paragraph the search handed on is not read again (`TakenOf`). An undo
step keeps that the edit left the section breaks as they were (`Splice.KeepsSections`): before, undo and redo compared all of them. The sample book, cloud machine, 4 processors, nothing drawn, ms:

| | find | Replace All | undo | redo |
| --- | --- | --- | --- | --- |
| `\n+` to `x\n`, master / now | 397-487 / 242-303 | 889-966 / 674-795 | 718-793 / 273-303 | 619-660 / 250-294 |
| `(.)\n(.)` to `$1x\n$2`, master / now | 480-582 / 257-363 | 1,290-1,418 / 766-924 | 1,089-1,211 / 265-379 | 1,418-1,472 / 270-288 |

(Two runs of six rounds each, in turns; the first rounds of the program left out.) Counted there: 56 and 154 of the 123,007 paragraphs made again, none read again. A paragraph is read again when a match goes over
a whole batch, whose bytes are let go of by then. As many batches are held as before (`ReplaceBatches`, at most 6), and nothing after the step.
The index after it: the next part. The find stage still allocates 530-610 MB (plain Replace All: 150):
a paragraph's bytes read and made 146-176, its text and the joined text 115 and characters 45-55, its tags (`DocxEditXmlTag`) 42-53, .NET's matches and groups 14-50; pauses 28-175 ms.
What the first search and the one from a match's end have in common is told by the first match both found: .NET's search goes on from its place and length alone. Batches of 1, 3 and 10 paragraphs give the bytes of
one batch, with empty matches, looks behind over the edge, groups and changed case (`DocxExpressionFindTest.RunSearchedOnceCheck`).

The index follows a Replace All that takes paragraphs out or puts some in, its undo and its redo, by what changed (`DocxReplacedRun`; before, the whole body was scanned for each of the three):

| | VS Code | LibreOffice | Ours |
| --- | --- | --- | --- |
| Lines, blocks | pieces of the text with their line counts; an edit cuts them and adds up the sums on the way to the root (pieceTreeBase.ts `deleteNodes`, `createNewPieces`, `updateTreeMetadata`). From 1,000 changes on they are one, the text from the first to the last joined anew (pieceTreeTextBuffer.ts `_toSingleEditOperation`) | nodes, which know their place | block records in such a tree: texts by their numbers in one walk over the pieces, blank paragraphs that go as pieces taken out, the others in groups whose new blocks alone are scanned |
| What went, for the undo | the old text in the step; the buffers of new text are never freed (`_buffers.push`) | the nodes themselves, moved to the undo's own (undobj.cxx `SwUndoSaveContent::MoveToUndoNds`, `MoveFromUndoNds`) | the records of the blank ones, by reference; the bytes are in the step as before |

What the edit knows already is told and not read again: text and bytes before each place (`Known`), which an opened file's own records would find by reading up to 256 KB of the body each.

The body is still scanned whole when: there are more groups than 64 and than the body has spans of 256 KB (a group taken back is read where it stands, up to a span each, so the body would be read more than once; the sample book,
474 groups: undo 344 ms, by a scan 267; 13,527: 640); the groups hold half the body or more (`IsWorthLocal`); a group only takes blocks out or only puts some in; one of its blocks reaches others (a field over paragraphs, a
section's end whose w:sectPr changed); blank paragraphs went and it is undone after a save, their records gone with the old tree; it is redone after a save and one of the index's anchors stands among them now. In the sample book
`\n+` to `x\n` and `(.)\n(.)` to `$1x\n$2` need no scan in any of the three; `\n` to a space, which makes one paragraph of nearly all, needs one in each.

A paragraph whose new text stands behind a bookmark's end, a picture or a note's mark (in a run of its own, as Word does) is no group: `TextOnlyChangesFound.IsTextChange` compares what the two versions scan to, not their markup alone. Before
that, some 550 paragraphs of the sample book (counted in the file) were groups, more than its 349 spans, and all three were scans again (888558ff: undo 264-271 ms, redo 239-242). Check: `--replaced-run`, 600 such paragraphs, no scan.

All blocks' text lengths, which the host asks for after every edit (`EstimatedTextLengths`; the pages view and the outline of the app each ask), are averages of 64 blocks, and an edit that adds or takes a block shifts those 64
against the file's own. An exact sum at each then read the lengths of the file's group there: 1,435-1,778 groups of the sample book, 254-335 ms under the document's lock. Now a place inside such a group is its share of the total the
index holds (`DocxBlockRecordTree.EstimatedTextBefore`, exact where a piece of the records starts): nothing read, 2-12 ms (cloud machine, `\n+` to `x\n`, undone, redone). The work is still a sum for each 64 blocks and a number for each block sent; the blocks on
screen have their exact lengths over it. Who needs the exact text before a block goes on asking `TextBefore`. VS Code reads no lengths after an edit: its nodes hold their sums, told by how much a piece grew (pieceTreeBase.ts `deleteNodeTail`, `deleteNodeHead`: `updateTreeMetadata`), as the pieces here. Check: `--replaced-run`, 0 groups read.

The sample book, just opened, ms, cloud machine, 4 processors, nothing drawn, before / now (rounds 4-6 of two runs in turns):

| | Replace All | undo | redo |
| --- | --- | --- | --- |
| `\n+` to `x\n` | 778-883 / 583-793 | 262-362 / 91-177 | 238-348 / 95-315 |
| `(.)\n(.)` to `$1x\n$2` | 832-964 / 613-704 | 264-271 / 47-52 | 267-297 / 48-51 |
| 345 joins, `[א-ח]\n+` to `א ` | 509-548 / 231-281 | 268-358 / 124-177 | 271-273 / 121-122 |

Counted (`--replaced-run`): 20 changes, undone and redone, scan 160,552 bytes in 1,000 paragraphs and 237,469 in 50,000 (one span more), cut the records into 21 pieces in both. The same run makes random documents (lists, notes,
headings, bookmarks, fields, SEQ, sections, tables, tracked insertions, text boxes) and holds the index after every replace, undo, redo, save and replay of the journal against a fresh scan's. A step says that its section
breaks stay as they were (`KeepsSections`); that is checked wherever the tests check the tree's bounds.

Held after the step, the book: about 3 MB more than before (which blocks changed and by how much, 12 bytes a block; the blank ones' places; their records until a save). It is bounded by the paragraphs changed. The step as a whole
holds 84-112 MB there, as before it: the new paragraphs' bytes. They go when nothing can read them any more, below.

**What a dropped step wrote is freed (2026-12-28).** VS Code's pieces name their buffer by number, and its list of buffers only grows (pieceTreeBase.ts `_buffers.push`): what a Replace All wrote stays after it is undone and
another takes its place. LibreOffice deletes what a step took out with the step (undel.cxx `SwUndoDelete::~SwUndoDelete`: `Delete` in the undo's nodes array). Ours: a piece names the buffer itself (`DocxPieceTree.Piece.Buffer`) and there is no list, so a buffer
lives as long as a tree, an undo step, a state to go back to or a snapshot reads it, and the collector does the rest; nothing decides that a buffer is no longer needed. A carried step's place in the saved body, which no
document has opened yet, is a mark (`DocxSavedBodyMark`) that is exchanged for the body when the step is next, and says so when read before.

Held, MB, the book, ten rounds of Replace All, undo, redo, undo on one open document; after each round's Replace All:

| | before | now |
| --- | --- | --- |
| `\n+` to `x\n` | 160, 258, 353, 447 ... 1,014 | 160, 258, 259, 259 ... 259 |
| `(.)\n(.)` to `$1x\n$2` | 147, 237, 321, 405 ... 909 | 147, 236, 238, 238 ... 238 |
| a plain word | 84, 129, 172, 215 ... 472 | 84, 129, 129, 129 ... 129 |

Two steps' text and not one: the redo a change drops comes back when the change's journal record cannot be written (`RestoreClearedRedo`), so it is kept until the change after it. The change buffer is one and is not freed (typing and
inserts up to 64 KB each), as VS Code's. Times and pauses are the same within what the rounds differ: Replace All, its undo and redo, and 20,000 letters and Enters typed in the middle of the book (`--typing-time`: a letter 0.82 ms as
opened, 0.68 after a Replace All, before and now).
Test: `--piece-tree` (`RunFreedBuffers`: freed only once dropped; a step of the journal taken back; an undo that fails), `--undo-across-save`.

**A key makes no buffer anew (2026-12-28).** Every edit makes a new block reader and table over the changed body (`DocxBlockXmlReader.OverLiveBody`), and each made its own buffers: the ring of 512 KB, two of 64 KB. With what it
read again, about 750 KB a letter, most of it on the large object heap, whose every few keys were a full collection. It also read the span around the paragraph again, from the file where the text is the file's (64 to 192 KB
inflated). VS Code's buffers stay with the model and an edit changes the pieces (pieceTreeBase.ts `insert`, `appendToNode`). Ours now: the new table takes the old one's buffers (`TakeBuffersOf`), and what the ring holds stays, moved
by the change (`WordIndexByteRing.Follow`, `DocxPieceTree.ChangeSince`): only the new bytes are read. Several changes at once, or another tree: the buffers alone go over. Held: what one table held before, but that the buffer of the last
read may be 512 KB, not 64. The work of a key: the span it stands in, scanned again (up to 192 KB in the test) from memory; the document's length has no part in it.

| | before | now |
| --- | --- | --- |
| bytes of the body read by a letter, 1,000 / 50,000 paragraphs | 65,536 / 196,608 | 0 / 0 |
| made by a key, KB, 1,000 / 5,000 / 50,000 / 200,000 paragraphs | 650 / - / 780 / - | 52 / 98 / 97 / 98 |
| full collections in 10,000 keys, the book as opened / after a Replace All | 690 / 57 | 0 / 0 |
| a letter, middle of all, ms (this Linux machine) | 0.83 / 0.68 | 0.45 / 0.39 |

The longest letter there: 3 to 6 ms before as opened, and now one of about 60 in 10,000 keys (2026-12-28, in 7 of 8 runs). Not the young objects: 252 MB gather on this machine before a collection, 0.4 to 0.7 MB of them live on (what the undo steps and the
pieces keep), and that takes 2.5 to 4 ms. The 57 to 73 ms are the one collection of generation 1 among them, with 2.5 MB kept. Why it takes that long is not known: not a system call (strace: none over 5 ms), and `GCRetainVM` changes nothing.
How much gathers first follows the processor's third-level cache: .NET's gc.cpp `get_gen0_min_size` takes 4/5 of it, then 5/8 of that, so half of it (504 MB here; 12 MB: 6), and `init_static_data` lets it grow to 6 MB or to that half,
if more. With 6 MB and the service's own settings (workstation, concurrent, `ConserveMemory` 9, no size of its own in KitveiHakodeshService.csproj): about 112 collections in 10,000 keys, 0.4 to 0.5 ms each, the longest letter 2.0 to 6.6 ms.
On Windows, and in the service as it is compiled: not measured.

The first letter after a Replace All, 60 to 70 ms in `--typing-time`: 38 of the book's 303 list spans, whose items `\n+` took out, are read again once (`ReadListRunsBefore`). In the app the window drawn after the command asks for them
first (`RenderBlocks`, 105 ms with them); the letter after it takes 2.2 ms.
Test: `--typing-cost` (what is kept against the body itself over 300 edits, undos, redos and windows; the ring against plain bytes; the counts above).

A look for a tag in an edit's blocks (`DocxPieceRun.IndexOf`) took a window of 64 KB each time, however few the blocks; now one of their size, from the pool. The book, `\n+`: undo 52 MB allocated before, 21 now, redo 55 and 25.

What a find of all and a Replace All allocate, the same book, MB before / now: `\n+` to `x\n` 793-804 / 638-654, `(.)\n(.)` to `$1x\n$2` 926-938 / 775-789, a plain word 282-289 / 192-199. A batch's bytes are read into the buffer of
the batch before it when that one is done with (`ReadFindBatch`; Replace All did so already), the joined text is put together in an array of the pool (`DocxJoinedText`), and a paragraph's tag list is made as long as the paragraph
has `<` (`DocxEditXmlTags.Read`; it doubled its way up). The collector's pauses in `\n+`: about 53 ms before, 18 now, in half the rounds; in `(.)\n(.)` about 148 in both, and the times are the same within what the rounds differ.
What is left is mostly the new paragraphs' own bytes, which the step keeps, a string for each paragraph searched, and .NET's match objects. VS Code makes one string of the whole range to search and one more of the new text
(textModel.ts `getValueInRange`, findModel.ts `_largeReplaceAll`).

A batch is searched again when a match of the one before ended in it: `(.)\n(.)` 140 of 157 batches, `\n+` 12 to 26. That costs little: the search ends at the first match both found, which was the very first each time.

The body's own section (`w:sectPr`) is its last block, and `DocxBlockSpans.Find` did not know it: the last batches of every find, and all of a small document's, were asked of the index, which after an edit first reads again the
spans whose list items it changed (`ReadListRunsBefore`). In the book, `\n+` after an undo: 106 to 155 ms of the 560 to 750 it took (Linux). Now the bytes tell; there, where the number of blocks alone would let through tags that do
not match, the places are held against the pairing by depth (`AreSameByDepth`, the last batch only). Test: `--replace-line-ends` counts the blocks asked of the index (12,016 before, 0 now).

Tried and not taken (2026-12-28), to make a run's work for the collector less: its buffers allocated not cleared and not moved, groups of paragraphs made several in a task, a match alone keeping its worker's array.
Turns on a Linux machine gave the first one some of `\n+` (566 and 491 ms, wide spread), the others nothing. In one Windows run beside master (52280481450, six rounds in turned order, EditSpeed) it gave nothing: 50,000 words 190.7 and
193.8 ms, 30,000 matches over paragraph ends 77.8 and 77.7. (That book is smaller than the Linux one: 50,000 and 60,000 paragraphs, not 123,007.)

Beside Monaco, the same text on the same machine (0.58, its own find widget's Replace All, a CPU profile of it): it shows the change after 470 ms, about 40 of them to find and make the text (`_largeReplaceAll`), 190 for the edit
(`pushEditOperations`), 110 to write the undo step (`pushStackElement`), 40 for the view, 40 to search again. Ours, without the page: 566. We write each changed paragraph's XML whole, 99 MB in all, and the step holds it.

Tried and dropped (2026-12-28): a changed paragraph keeps its old bytes by reference, only what is new is written. The same bytes after 1 and 10 runs; on the book, Linux, two runs each, today's way and that one:
`\n+` 351 to 398 and 475 to 534 ms, at the tenth run after one another 308 to 397 and 1,327 to 1,354, its undo 15 and 380, pieces 1,768 and 1,140,047; held after the first 91 and 44 MB, after the tenth 974 and 686. A word: 185 and 215 ms,
undo 11 and 37, 46 and 21 MB a run. The pieces pile up, and each run, undo and redo walks them. VS Code does not let them: past 1,000 edits the whole span is written anew as one (pieceTreeTextBuffer.ts `_reduceOperations`,
`_toSingleEditOperation`), in chunks of 65,535 (`createNewPieces`). So does ours.

What an undo step holds. VS Code: the old text and the new of the whole span, two bytes a character each (textChange.ts `write`; `applyEdits` makes the undo from the reduced operation): for this book's 15.9 million characters about 64 MB,
by count, not measured. No limit on an open file's steps or bytes (undoRedoService.ts `ResourceEditStack.pushElement`; editStack.ts): the 20 MB of modelService.ts `MAX_MEMORY_FOR_CLOSED_FILES_UNDO_STACK` are closed files' (`_onWillDispose`), and
textModel.ts' large-file limits (20 MB, 300,000 lines) turn off tokens, not undo. Ours: 46 MB for a word, 97 for `\n+` (the new paragraphs' XML, UTF-8; the old ones are the file's or the step's before), no limit either.

**Fault, not mended yet: the page asks for all weights (435 KB) and all sections (735 KB) again after a Replace All** (run 52255853309), work by the size of the document, beside the rows it waits for.

A picture that is a paragraph's last is a character, so new text for the paragraph's end stands behind it (`DocxParagraphEditor.RunAtEnd`, "A paragraph's end" below): where the end stayed, it was put before it, and the journal, replayed, put it behind.
A match over a section's end is left also where a content control stands before it and a bookmark after it (was: neither made nor counted).

Where the selection is after a Replace All the service tells (`Keep`, `Kept`): it knows which matches were left, where a table's cells stayed, and how many paragraphs came or went.

### What a match over paragraphs' ends meets: cells, tables, markup, content controls (2026-12-27)

A block's text says at each of its two ends what stands there (`DocxFindEdges`: the end of a paragraph, markup alone, how many texts), and the batches joined are cut by it (`DocxJoinedText`; the page: vsCodeFindPlaces.ts
`JoinedBlocks`): each stretch between two cuts is a text of its own, with its own `^`, `$` and lookarounds. The same cases run through both (find-joined-cases.txt).

| What stands there | LibreOffice | Word (asked) | Ours |
| --- | --- | --- | --- |
| A cell's end; the end of the paragraph right before a table | no match: `$` alone is a paragraph's end only when the next node in the body is the next index (findtxt.cxx `DoSearch`) | no `^p` finds it | no match (was: matched, and a table's cells left) |
| A bookmark's or a comment range's end between two paragraphs | a place in the text, no node: nothing stands between them | joins, `one^ptwo` over the bookmark's and `^p` over both | joins; the markup goes into the paragraph made, where the end was. `one\ntwo` over the comment range's end is found too: Word does not find it |
| A block content control beside the end | comes in as a control in the text, one a paragraph (DomainMapper.cxx `createPlainTextControl`), so the paragraphs join as any do | `^p`: joins, the control one in the text; `one^ptwo` is not found over its edge | joins the same way, and `one\ntwo` is found (VS Code's rule: the text is what is searched). Its whole text matched together with what is outside: it goes with the text |
| A control of several paragraphs, not all of which become one | joins (a control a paragraph) | the text goes, the end stays | the file has no control around a paragraph and a half: left as it is and counted as left, as a section's end is |
| A control that keeps its text (`w:lock`), at its edge | - | joins at `^p` | joins at `\n`; only a change of its text is left |

Each kind of block between two paragraphs, asked of LibreOffice 24.2.7 itself (its search for `$`, by UNO; tools RevKinds.cs and rev-kinds.py on wip/replace-review), and why: findtxt.cxx `DoSearch` moves one place on
from the paragraph's end and takes it for a match only when that leads to the next node (`SwNodeOffset(1) == abs(...)`), so whatever has nodes of its own in between ends a text.

| Between or beside | LibreOffice finds the end | Ours |
| --- | --- | --- |
| Table, nested table | not before it, not at a cell's last paragraph, not at the last one before a nested table; between a cell's own paragraphs yes | the same |
| Content control of paragraphs | at all its paragraphs' ends, and the one before it | the same; not where a table stands at the control's edge (there LibreOffice neither) |
| Bookmark's or comment range's end | yes | the same |
| Paragraph of a picture, or of a formula, alone | before it and after it: it is a paragraph | the same |
| Page break before (a property), section of another page | yes | the same; the section's end is found, and left when it would go |
| Continuous section with columns | not at its last paragraph (a section node) | found, and left, as any section's end |
| Page break or column break in the text | the paragraph is two there: an end for `$`; `\n` finds a line break only | passed over: no match takes it, `\n` finds line breaks and paragraphs' ends (below) |
| Paragraphs a field goes over, `w:customXml` around paragraphs | at most of them | no text here (as all of the search): a text ends there |

Page and column breaks (w:br with w:type page or column; textWrapping, or none, is a line break, and so is w:cr). Each is one line end in the text, as before, and a mark (`DocxParagraphFind.BreakMark`): a match that takes one is
passed over, as one over a part of a custom note mark (`SpansMark`; the page: vsCodeFindPlaces.ts `spansMark`), in find, steps, count and Replace All. Only an expression, or a text, with a line end in it can meet one: `\s`, `\W`
and `[^a]` alone stay in their line. (Was: `\n` found it as a line break and a replace took it out. On master, 3bd3d219, the page's search does so too: `\n` to `_` there deletes the page break.)

| `one`, line break, `two`, page break, `three`, column break, `four`, end, `five` | makes |
| --- | --- |
| Word, `^p` to `_` | `one`/`two`(page)`three`(column)`four_five` |
| Word, `^l` (or `^11`) to `_` | the line break alone; `^m` finds the page break, nothing asked finds the column break |
| LibreOffice | the import ends the paragraph there and gives the next one a break before it (DomainMapper.cxx `lcl_text`, `lcl_utext`: `m_bIsSplitPara`, PROP_BREAK_TYPE); in a table (DomainMapper_Impl.cxx `deferBreak`) and a note (`lcl_text`) the break is dropped |
| Ours, `\n` to `_` | `one_two`(page)`three`(column)`four_five` |

A difference from LibreOffice: a longer match that could stop before the break is not cut there. In `a`(page)`b` the expression `\n?b` finds nothing, the match is the break with `b`; for LibreOffice (read, not run) `b` begins a paragraph and is
found. `^` and `$` stand at a break on both sides, as at a paragraph's end there.

The quick reader (`DocxParagraphText`) tells the break's kind from the tag it is at, which only a w:br with the word page or column in it costs: 50,000 paragraphs, 1,000 of them with a page break, Linux, before and now: `שלום` to `x`
31 and 31 ms, `\n` to `x` 349-357 and 330-365 ms; without page breaks the same within the spread of one version's runs.

`a`, blank, table (`one`, blank \| `three` \|\| blank \| `four`), blank, `end`: three ends. After `a`, after `one` in its cell, after the blank paragraph behind the table; LibreOffice finds the same three. Not the blank one's
before the table, nor any cell's last.

What an expression sees at the edge of a text (`a`, table (`x`, `y` \| `z`), `b`, `c`): each edge is the start or the end of a text, as the document's own first and last places are.

| Expression | Before | Now |
| --- | --- | --- |
| Without a line end (`^a`, `b$`, `^$`, `^.*$`, `\w+$`, `\bab\b`, `(?<!a)b`...) | matched on each line by itself | the same |
| `\n`, `\w\n\b`, `(.*)\n` | after `x`, `y`, `b` | after `x`, `b` |
| `(?<=\n)\w` | x, y, z, b, c | y, c |
| `(?<!\n)\w`, `(?<!\n)^\w` | a | a, x, z, b |
| `\w(?!\n)`, `\w$(?!\n)` | none | a, y, z, c |
| `\w\n?$` | a, x, y, z, b | a, x, y, z, b, c |

Checked on 4,000 random documents (tables in tables, controls, notes, fields, tracked changes; RevPlaces.cs), 46 expressions: the 16 without a line end find the same 591,235 places as before; the page's engine finds the
service's 1,435,546 places, all of them, and steps from each to the next; Replace All and the replace of the listed places make the same document, one alone (150,492) is made or left. Only `a?` steps to places its list
has not: the empty one behind a match that ends its line, as in VS Code (textModelSearch.ts `Searcher.next`: a match up to the line's end is the line's last; a step begins anew).

Time (57,500 paragraphs, 5,000 cells in 500 tables or in one; Linux, 7 runs each, the middle one): `\n`, `\n\n`, `b\n(?=a)`, `ab$`, `ab`: 31-87 ms to find, 34-466 ms to replace, before and now within the spread of one
version's own runs.

What goes with the join. LibreOffice joins by docedt.cxx `sw_GetJoinFlags` (the next paragraph's properties stay only when the match takes the first from its start and not the last to its end), `sw_JoinText`, and ndtxt.cxx
`SwTextNode::JoinNext`, where `ContentIdxStore` moves the bookmarks. Word was asked by scripts/word-replace-over-ends-probe.ps1; its answers, with ours beside them where they differ, are the cases of
`DocxExpressionFindTest.RunOverEndsChecks` (both kinds of index, undo and redo).

| | LibreOffice | Word | Ours |
| --- | --- | --- | --- |
| Properties (indent, style), list | the first one's or the last one's: the table below | the last one's, for `one^ptwo` to X and for `^p` to a space | LibreOffice's: what a command does goes by it |
| Look of the new text | the text before it, in the paragraph being made, goes on; with none before it, its own paragraph's | not asked | LibreOffice's (was: an empty paragraph's new text looked as the text after it) |
| Picture in the line, last in the paragraph | a character: the new text for the end stands behind it | behind it | the same (was: before it, where a text stood before the picture) |
| `w:pPrChange` | with the properties | with the properties | with the properties, so the first one's where Word has the second one's |
| The paragraph's end inserted, deleted, moved in tracked changes | the redline lies over the end itself (DomainMapper_Impl.cxx `CheckParaMarkerRedline`), and goes with it | the last one's | the last one's (`DocxParagraphEditor.WithMarkOf`) (was: the first one's) |
| Bookmark in the match | places in the text: DocumentContentOperationsManager.cxx `ReplaceRangeImpl` takes no bookmark out, a join moves them (`ContentIdxStore`) | goes when all of it is in the match; `^p` leaves it where it was | LibreOffice's: stays, around the new text or beside it |
| Comment over the match | an anchor and a mark, in the text | stays; for X: `X` before the range's start | stays, around the new text: X stands where the match began, in the range |
| Field over both | - | replaced | not found, not counted: a block that a field over paragraphs goes through has no text here (as all of the search) |
| Link in the match | an attribute of the text | `one^ptwo` over its edge is not found; `^p` joins and the link stays | found and replaced, as with no line end in the match: the text is what is searched; `\n` the same as Word |
| Note, control in the text, at the first one's end | a character in the text: no match over it | no match over it; new text for `^p` stands behind it | the same (`RunAtEnd`; was: before it). Also where the new text is put in at `$`, or begins with a line's text |
| Tracked insertion at the first one's end | text as any | found | its text is not in the text searched (as all of the search): `one\ntwo` is not found; `\n` as Word |
| Tracked deletion at the second one's start | - | not found over it | found: what is deleted is no text here |

A paragraph's end (2026-12-28; `scripts/word-paragraph-end-probe.ps1`, 28 kinds of last element, each typed at and by Replace All of `^p`, 56 of 56 cases; `--paragraph-end`, 38 kinds). New text goes behind whatever stands last;
there is no list of names any more (`RunAtEnd`). LibreOffice: ndtxt.cxx `SwTextNode::Update` moves neither a bookmark's end, a tracked change's end nor an at-char anchor that stands where text is put in.

| What stands last | Word | Ours, Replace All, before | now | Ours, typed (no side in the edit: open) |
| --- | --- | --- | --- | --- |
| letters, tab, break | in or behind that run | the same | the same | the same |
| `w:hyperlink`, `w:fldSimple`, a field | behind | behind | behind | behind |
| `w:sdt`, `w:ins`, `w:del`, `w:moveTo`, picture in the line, `w:pict`, `w:object`, footnote | behind | behind | behind | before |
| `w:smartTag`, `w:customXml` | behind; Word drops the element | before | behind, the element kept | before |
| `w:dir`, `w:bdo` | inside, behind a U+202C it writes there | before | behind the element: the same place to a reader | before |
| `m:oMath` | typed: in the formula; Replace All: behind | before | behind | before |
| `w:ruby`, `w:sym`, `w:ptab`, `w:noBreakHyphen`, `w:softHyphen`, `w:pgNum`, a comment's mark, picture in `mc:AlternateContent` | behind | before | behind | before |
| `m:oMathPara`, `w:subDoc`, `w:annotationRef` | not asked | before | behind | before |
| floating anchor (`wp:anchor`, `mc:AlternateContent`, VML), bookmark's end | behind: it stays where it was | before | behind | before |

The new text's look: that of the last run with a character (letters, tab, break, symbol, hyphen, picture in the line), never a floating anchor's or a note mark's (Word, typed: the same, `-Looks`; but for a picture in the line, where
Word takes the text's before it and we LibreOffice's, a character with attributes; and a line break, which Word leaves plain). What Word's Replace All gives is the mark's look; ours stays LibreOffice's (above).
A mark between two paragraphs that become one stands where the second begins, behind the new text (Word: `[START]one [END]two`); inside a control or a cell it stood before it. So `\n` to a space gives `<one two> three` for a bookmark over both,
`(cone twoc)C three` for a comment, as Word saves them. A floating shape stays in its own paragraph when a line end is put in behind it: at once and one change after the other the same (tdf138739, shape-3d-effect-preservation), so the test
over documents no longer leaves anchors out. The fast route takes only a paragraph that ends in letters (`DocxParagraphText.EndsInText`; a spelling check's mark behind them passed over).

Text lost: new text with a line end in its middle over a control's end, two or more empty paragraphs behind the control (`{b}`, 3 empty ones, `\n` to `[\n]`: 3 told, 2 made). `CellChanges.Cut` makes two changes of one, both at offset 0 of the
empty paragraph, and `ReplaceInParagraphs` took the first alone for its end. All of them now (tdf64531; "a line end put in over a control's end, blank paragraphs behind it").

Tags that do not match (`<w:pPr>...</w:pw:r>`, ofz9934-1.docx): the index pairs tags by depth, the raw cut of a search (`DocxBlockSpans`) by name, so the blocks lay one apart, and a batch that ended between two starts the index knows was not
compared with it: a block's text was told for another one. The cut goes on to the next start the index knows and must come to the same number of blocks and the same end, else the index is asked: a cost by one anchor's gap at most, only for a
batch that ends inside one. Not covered: two such faults within one gap that cancel each other out.

Whose properties a match over `one`, `two` leaves (LibreOffice 24.2 run through its API, 2026-12-28; ours the same in all 36 cases, of two and of three paragraphs: `DocxExpressionFindTest.RunAsLibreOfficeChecks`):

| The match begins | ends at the last one's start | inside it | at its end |
| --- | --- | --- | --- |
| at the first one's start, new text or none | the last one's | the last one's | the first one's |
| later in the first one | the first one's | the first one's | the first one's |

Word gives the last one's in all six, with new text and without (`word-replace-over-ends-probe.ps1 -PropertiesOnly`, 2026-12-28; the cases "whose properties"). In the first two of the first row that is LibreOffice's too; in the
other four ours is LibreOffice's, not Word's. `sw_GetJoinFlags` is asked before the new text goes in
(DocumentContentOperationsManager.cxx `ReplaceRangeImpl`), so the new text changes nothing. A page break before the paragraph stays the first one's in both (`sw_JoinText`: RES_BREAK, RES_PAGEDESC).
A Replace All is one match after the other, from the first: ``, ``, `b` with the ends to `X` is `XXb` with the first one's properties (the first match ends at the end of an empty paragraph, the second no longer begins at
the start), with the ends to nothing it is `b` with the last one's.

The places a selection is at (`Keep`, `Kept`) do not count the text of a control that became one in a paragraph: it is in no text then. One change after the other gives the same document, but where a control joins: made alone, a
match over the edge of a control of several paragraphs is left, and the text of one already joined is gone for the next match's offsets.

A match that cannot be made is left and told, the others are made ("a locked control among others": 5 found, 2 made, 3 left). The refusals in `ReplaceOverControls` and `InText` stand behind `CellChanges.Of`, which leaves
such matches out before: none came in 900 random documents with locked controls and 2,100 without.

Many controls joined: 20,000 paragraphs, a third of them each in a control, `\n` to `x`: 1.3 s before, 0.34 s now (each of parts, changes and controls is gone through once).

A match over two paragraphs' texts is VS Code's, not LibreOffice's (its search ends with the paragraph): that is why the last rows go by what the text here is, and not by it.

A line end in the new text parts what is joined: a control ends before it (`ReplaceOverControls` `UpToLineEnd`), and the paragraph's own end, with its tracked mark, is the last one's.

A random check (branch wip/replace-review, RevCheck.cs, not to be landed) makes documents of paragraphs, tables, controls, notes, fields, links, tracked changes, bookmarks and comments, replaces, and compares the text with a model
that reads the XML by itself; the index with a fresh scan; undo, redo and the journal with the document; the file with the schema: 15,000 documents, 69,659 matches replaced, no difference; 4,000 more with page and column breaks
among them (17,228 matches), no break lost and no difference in the text; 2,800 with controls that have no properties, or nothing in them (12,520 matches), no difference; none refused. 2,370 of them (a line end put in
at a control's edge) are not in the model: of these only the rest was checked.

### Threads of a search (2026-12-27)

An edit, an undo and a redo stop the searches that go on for a find (`EndHeldFinds`): their text is about to be another one, and their threads have a lower priority from then on. So has every
search that is stopped, the look at a replaced block's text too. The threads work without the document (`BlockSearch`): what a closed one leaves behind is a batch's bytes, not the document.
There are at most four a processor, 16 at least (`DocxSearchThreads.Most`): with a query typed on over an expression without an end they added up to 129, and an edit then took up to 1.6 s where
they had the lower priority, 0.24 s where they had not (4 processors; what held it up is not known). Past that number a search waits for a thread whose look is over, 2 s as a rule.

The tables of letters are fixed, not the engine's: the 35 letters and marks of the first plane that Unicode 17 has and .NET 10 has not are written out on both sides
(`DocxScriptExpression.NewLetters`, `NewMarks`; vsCodeFindWords.ts), and so are the case pairs of Unicode 16 and 17 (`DocxReplaceText.NewPairs`; vsCodeFind.ts
`NEW_PAIRS`): a Replace All does not depend on the WebView2's version. The long s becomes S, as in JavaScript (the service has no culture data).

Open, for when the Layout view lands: an edit wholly above the shown pages should wait for idle there (written in b12ea2f5, paged-view/src/pagedView.ts and
editsCheck.mjs; LibreOffice layact.cxx `SwLayAction::InternalAction` starts at the first visible page). Not in this change.

Checks: `--find-replace`. FastDocView.Tests/find-cases.txt is one file of over 1,400 cases (expressions, plain texts, marks, fields, soft hyphens, new texts) run by the service's
engine (`DocxExpressionFindTest.RunCaseFile`; find-joined-cases.txt: the ones with a line end, over paragraphs; find-property-cases.txt: 900 more with properties and characters beyond the first plane) and by the page's (the app's vsCodeFindCases.test.ts); whole-words.txt likewise.

## Blanks and their portion (.docx, 2026-12-28)

| LibreOffice | Here |
|---|---|
| porlay.cxx `SwLineLayout::CalcLine`: with IGNORE_TABS_AND_BLANKS_FOR_LINE_CALCULATION a text portion of blanks alone (`lcl_HasOnlyBlanks`) is left out of the line's height | `DocxBlockHtmlRenderer.PlanRunLines`: a run of white space alone carries no line height, at the paragraph's end 0 |
| thints.cxx `SwpHints::MergePortions`: neighbours of the same attributes are one portion, those that differ by rsid alone too | `SpacesOfText`: white space beside a run that looks the same (its CSS, direction, scale, link) has that run's line. Before, the file's own cut into runs decided, so two files that look the same had lines of two heights |
| a tab or a break is a portion of its own | different, on purpose: a run with a tab or a break has a line here, and blanks beside it that look the same go with it (the drawing does not say how the file cut them) |

Not done: the .doc and RTF paths (`WordParagraphLineBoxes.NoteSpace`) still go by the file's runs. Check: `--line-height` (line-height-blanks-v1).

## What a drawing tells the app's page beside its look (2026-12-27)

The app's page draws a format (bold, underline, superscript...) itself, at the key, and compares it with the service's drawing when that comes. Four things of a
.docx paragraph did not stand in its HTML, so those formats waited for the service and showed a frame later:

| Attribute | On | Says | Written only where |
| --- | --- | --- | --- |
| `data-own-size` | a raised or lowered run's span, a list's label | the size (points) it has without the raise; its CSS says `smaller` (`WordRunFormatting.HiddenSize`) | it is not the paragraph's |
| `data-cleared` | a right-to-left paragraph, for its runs; a run's span, where it has another | how it looks without its direct formatting (what `DocxRunFormat.Clear` leaves: a character style's look, the size of w:rtl text), the line under it first; no value: as it looks now, `none`: as the paragraph (`DocxBlockHtmlRenderer.ClearedLookAttribute`) | that is not the paragraph's look |
| `data-level-css` | a list's label | how many of its declarations, the last ones before `min-width`, are its level's and not the paragraph mark's (`DocxBlockHtmlRenderer.LabelAttributes`) | the level sets bold, italic, a line, a raise or a size |
| `data-line` | a paragraph | its automatic line spacing, w:line (240ths): how many times its face's line the written line height is | it is not one line (240) |

`data-enter-space="none"` is written for every paragraph with contextual spacing, one without a space of its own too: a space put there may not show (on the same file 13,331 blocks have it, `data-line` 110; together 0.1 %).

Only for .docx: the app edits nothing else. On samples/dor-hamelaktim-shabbat.docx (123,007 blocks) the HTML grows by 1.1 % (73.0 to 73.8 million characters: 42,404 labels, 230 runs).
Checks: RaisedStylesTest, DocxFidelityTest (list labels); in the app, `format-drawing` (e2e-hosted) compares the page's drawings with the service's.

### The page's copies of the renderer's rules, and what a renderer change has to run

Two files of the app draw what this library will, before its answer: `fastDocViewFormatDrawing.ts` (formats) and `notebookDomText.ts` (Enter, joins, a delete or a letter over paragraphs).
The answer always takes the place of what they drew, so a rule that is changed here alone shows as a flash at the key, not as a wrong page. No unit test holds the two languages
together; these scenarios of the app do (`node e2e-hosted/run-linux-rig.mjs <name>`, or notebook-live.yml), and a change to a rule in the table has to run its scenario:

| The rule here | Its copy | Scenario |
| --- | --- | --- |
| `WordRunFormatting.ToCss` (order and names of a run's declarations), `DocxBlockHtmlRenderer.RenderRun` (which span is in which) | fastDocViewFormatDrawing.ts `read`, `write`, `drawRunFormat` | `format-drawing` |
| `DocxBlockHtmlRenderer.PlanRunLines`, `WordParagraphLineBoxes.ApplyRuns` (which runs carry a line height) | fastDocViewFormatDrawing.ts `withLineHeights`; notebookDomText.ts `joinedDrawing`, `giveLineToRuns` | `format-drawing`, `join-at-key` |
| `DocxParagraphEditor.JoinContents` (whose look a joined paragraph has), `RunAt` (the run typed text goes into) | notebookDomText.ts `joinedDrawing` | `join-at-key` |
| `DocxParagraphEditor.LookAt` (text put over other text has the look of the first character it takes the place of) | notebookDomText.ts `inLookAt` | `join-at-key` |
| `DocxParagraphFormatter.WithFormat` (size, grow and shrink, colour, highlight), `DocxRunFormat.KeptByClear`, `WordHtmlColor.Css`, `WordHtmlText.HighlightCss` | fastDocViewFormatDrawing.ts `drawRunFormat`; fastDocViewThemeColor.ts | `format-drawing` |
| `WordParagraphFormatting.ToCss`, `TabStopsAttribute`, `SetAutoLineHeight`, `BorderGroupKey` and the joined borders (alignment, indents, spaces, line spacing, shading, borders), `DocxParagraphFormat.Decided` (a space button), `AfterEnterAttributes` | fastDocViewParagraphDrawing.ts `drawParagraphFormat` | `format-drawing` |
| `DocxLinks.WithoutEmptiedRuns` (a run a deletion empties goes), `AppendTypedLook` (the run a letter goes into in a paragraph without text) | fastDocViewFormatDrawing.ts `drawWithoutLook`, `drawOwnLines`; notebookDomText.ts `dropEmptyRuns`, `takeOwnLineOfTyped` | `empty-runs` |
| `WordLastLineHtml`, `DocxBlockHtmlRenderer.AppendLastLine` | notebookDomText.ts `withLastLine`, `moveIntoBreaksRun` | `justified-break` |

Paragraph formats the page leaves to the service, as the drawing does not tell what they need: a direction (which letters of a right-to-left paragraph are marked w:rtl), a list (its
number, its level's indents), a style, spaces of a paragraph with contextual or automatic spacing or in a box of borders, a line spacing over an exact or a least one, borders where there
are some or beside such, or on several paragraphs with a list's item among them, a shading taken off (the style's).

## OPEN: list items in one box of borders (2026-12-28)

Two bordered items of a list whose indent is the list's own are drawn here each in a box of its own; Word draws one box. Read, not mended: `DocxBlockHtmlRenderer.BorderGroupKeyOf` reads the
neighbour without its list's level (`ResolveParagraph` with no `levelProperties`), while the paragraph itself has them, so `BorderGroupKey`'s `LeftIndentTwips` differ. Not from this change: so before it too.

| Two paragraphs, four borders each | Word (scripts/word-refused-edits-probe.ps1, run 52346606104: the lines in its PDF) |
| --- | --- |
| no list, the same indent / 36 and 72 pt | one box / two |
| items of one level, the list's indent (36, hanging 18) or 50 pt of their own | one box, its edge at the hanging line's start |
| levels 1 and 2, the list's indents | two boxes that share the line between them |
| levels 1 and 2, both 50 pt, hanging 18, of their own | one box |
| an item (36, hanging 18) and a paragraph without a list at 36 | two: the hanging line's start is what counts |

LibreOffice (frmtool.cxx `SwBorderAttrs::JoinWithCmp`, `CmpLeftRight`): shadow, the four lines and `CalcLeft` / `CalcRight` alike; `CalcLeft` has the list's margin in it (`GetLeftMarginWithNum`), in a
left-to-right paragraph alone. For the mend: the neighbour's level read as the paragraph's own is, the first line's indent in the key where it hangs, and the page's own drawing by the same
(fastDocViewParagraphDrawing.ts). Not asked: a positive first line indent, items of two lists, right to left.

## Contextual spacing: each paragraph drops its own space (2026-12-27)

The fault: a paragraph took back, with a negative margin, its OWN space after in place of the one that stood above it, and kept the space it should have dropped. Where the two
differed the paragraphs lay over one another (12 points of 20 at after 4 / after 16) or stood apart, and paragraphs with no named style kept their whole space.
Now `WordParagraphFormatting.ResolveContextualSpacing` leaves out the space before of a paragraph with the setting when the one above is of its style, and its space after when the
one below is.
Nothing is taken back, there are no negative margins.

| | LibreOffice | Ours |
|---|---|---|
| this paragraph has the setting, the one above is of its style; the larger of two spaces counts | its space before counts for nothing: flowfrm.cxx `SwFlowFrame::CalcUpperSpace` (`bHalfContextualSpacing`; both: 0) | `DropsSpaceBefore` |
| the same, two spaces are added up (doNotUseHTMLParagraphAutoSpacing, PARA_SPACE_MAX) | only when the one above has the setting too ("FIXME: apply bHalfContextualSpacing" there) | the same |
| the one below is of its style | its space after counts for nothing: frmtool.cxx `GetSpacingValuesOfFrame` (`bIdenticalStyles`) | `DropsSpaceAfter` |
| the same style | flowfrm.cxx `lcl_IdenticalStyles`: the two paragraphs' styles; none named is the default one | `StyleKey`: .docx the style or the default one, .doc its number |
| what stands between | a table is not a text frame; bookmarks and content controls are no frames | a table ends it; bookmarks passed over, a content control's edge paragraph compared (`DocxBlockNeighbours.Beside`, asked only by a paragraph with the setting) |
| a continuous section break between | `lcl_IdenticalStyles`: another section, so the spaces stay | `WordDocumentPageSetup.StartsOnSamePage` |
| a section on a new page | `lcl_PartiallyCollapseUpper`: the space goes "even at a sectionPageBreak" | the same |
| in one border box | the space is inside the box | the box's padding follows the same rule |
| a change redraws | wsfrm.cxx `SwContentFrame::UpdateAttr_`: both neighbours | `BesideReach`: the block above and below, past bookmarks; a content control by its edge paragraphs (`EdgeFactsOf`) |

The work of an edit: at most the block above and the one below, whatever the document's length, and of a content control only its edge paragraph's properties, read from that edge
inwards (`DocxContentControlEdge`). Allocated by drawing the paragraph above a control of 10 / 10,000 paragraphs: 32 / 34 KB (the whole control read: 48 KB / 11.9 MB); typing there 756 / 756 KB.
The neighbours' styles are compared by name; the paragraph above is resolved only where spaces are added up and the style is the same.

While a first open's index is built, a block that goes by one not read yet (the last known block; a paragraph at a section's end, as how the next section starts stands at that one's end) is
told provisional (`WordDocumentBlockHtml.IsProvisional`), as .doc does, and drawn again when the index is complete.

Measured with test-data/paged-spacing/contextual-spacing-v1.docx and -add-v1.docx (the same with doNotUseHTMLParagraphAutoSpacing, which adds two spaces up; 66 cases each):
real Word 16.0.17932 (ask 20261227-202815, scripts/word-contextual-spacing-probe.ps1), LibreOffice 24.2.7's PDF, and our Pages view and continuous view in Chromium.
Space between two paragraphs, points, the first with 10 after (or 18), the second with 14 before:

| | Word | LibreOffice | ours, Pages view |
|---|---|---|---|
| both have the setting, all cases in the text and in one cell | 0 | 0 | 0 |
| the first alone, 10 after / 18 after | 4 / 0 | 14 / 14 | 14 / 14 |
| the second alone | 10 / 18 | 10 / 18 | 10 / 18 |
| the first alone, spaces added | 14 / 14 | 14 / 14 | 14 / 14 |
| the second alone, spaces added | 10 / 18 | 24 / 32 | 24 / 32 |
| both, a continuous section break between | 0 | 14 | 14 |

Where Word differs from LibreOffice we follow LibreOffice (layout goes by it):
- The second alone, spaces added up: Word drops the second one's space before, LibreOffice keeps it (its own FIXME).
- The first alone, the larger space counting: Word takes the first one's space after off the second's space before all the same, though it does not draw it.
- A cell's edge (`into`, `across`, `rows`, `outof` cases). Word 2013+ documents: the setting reaches from the text into the first cell and from cell to cell in a row, not from row to
  row nor out of the table. In an older document's cells (the .doc and .rtf Word saved) it does nothing. LibreOffice 24.2.7: never over a cell's edge. LibreOffice's master: over every one
  (`CalcUpperSpace`, `CalcAddLowerSpaceAsLastInTableCell`). Ours: not over a cell's edge, as 24.2.7, and in the cells of every document.

Not read: the setting in .rtf (`\contextualspace`) and .odt (`style:contextual-spacing`); their paragraphs keep their spaces.

The Pages view (paged-view/src/pagedFlow.ts) needs no change: what it did for a negative space before (master: a `calc(...)` margin and one at a page's top; `spaceTakenBack` on wip/golden-read)
finds none any more in these documents. Both versions were measured with the new HTML and give the same places.

Seen beside it, not of this rule: where spaces are added up, two paragraphs in a cell still stand the larger of the two apart (Word and LibreOffice add them there too), automatic
spacing is 0 and 8 points in Word where LibreOffice and we have 5, and a page that begins without a break keeps its first paragraph's space before in our Pages view (none in Word and LibreOffice).

Checks: `--contextual-spacing` (37 cases, .docx and Word's .doc of it; the .docx also against Word's places, contextual-spacing-word.txt, the known differences listed; the edge paragraph against 4,000 random controls; small windows drawn while the index is built against the finished one;
the cost beside a control of 10 and of 10,000 paragraphs), `--undo-range` (500 random steps in a document of such paragraphs with bookmarks and content controls between them;
it fails without the two redraw rules), vue-demo/playwright/contextualSpacingCheck.mjs (no line over another).

## Words beside an object stay whole (2026-12-28)

The fault: `overflow-wrap: anywhere` cut every word wider than the gap beside an object, though it fitted the line below it.

| a word wider than the gap beside an object | |
|---|---|
| Word 16.0.17932 (195 cases, scripts/word-words-beside-objects-probe.ps1, test-data/words-beside-objects/word-answers.txt) | whole, below the object, on both sides |
| LibreOffice's code | whole: portxt.cxx `SwTextPortion::Format_`, case B2 |
| LibreOffice 24.2.7 as run | whole below an object at the right; beside one at the left cut in the gap, cause not found |
| ours | whole, below the object |

`WordWholeWords.Mark` (last step of a block's HTML, all four formats) puts `data-whole-words` on a paragraph whose block holds an object and whose every word surely fits its line; the stylesheet
gives those `overflow-wrap: normal`, all others keep `anywhere`. Only such a block is looked at: every view draws a block as a formatting context of its own (`display: flow-root`: pagedFlow.ts,
the app's FastDocViewBlock.vue), so an object's gap reaches no other block's text. In a block of several paragraphs (a content control), and in a header or footer,
which is one such context as a whole, every paragraph is marked by its own words. A block that runs on in the paragraph before (`data-paged-inline`) comes from no Word format; one made by a host
stays as before. A paragraph on two pages is drawn on each from the same HTML, so both parts have the mark (157 such paragraphs of the floats check: all alike).
- A word's width is taken from above: all between two spaces, over runs and past an object in it; a letter 1 em, more where its face says so, 1.25 em where the face is not known; plus letter spacing.
  A mark takes nothing over a letter of its alphabet; a Hebrew point on a Latin letter counts as a letter, since the browser draws it by itself with its own spacing (wholeWordsCheck seed 4068).
  Taken off the line: indents, first line, the paragraph's frame. In a section of columns the line is one column's.
- So it marks too seldom, never too often: where a line may also end after a hyphen, a slash, between Chinese letters, at a soft hyphen or a zero-width space, the word is counted as going on.
- No mark, as before: scaled text, a frame around letters, formulas, ruby, a list label counted as a box of its own; a paragraph in a cell or a text box (its width is not known here); notes' text.
- `data-whole-words="small"`: the words fit 160 pt too. The flow view, whose column narrows with its window, uses only these; the Pages view uses both. The 160 pt are our own choice, from no
  source: what a narrower column shows is the last of the open differences.
- Headings never had `anywhere`: they stand whole below an object already, and a word longer than the line runs over, as before.
- The mark is made at each drawing, so undo, a join or a split never leaves an old one in what the service draws. What the page draws itself until then (a letter typed, a join) keeps the mark it had.

Open differences:
- A word longer than the whole line beside an object is still cut in the gap. Word starts it below the object, on a full line, and cuts it at that line's end; no CSS value does both.
- Gaps under 18 pt hold text here and in LibreOffice 24.2.7; Word puts none in a gap of 17 pt or less and does in one of 19.
- An object in the middle of the line has text on one side only here; in Word on both.
- In the flow view a column narrower than 160 pt breaks the words again, as before the rule: a host's part. The app does it with a container query on the text element
  (FastDocViewBlock.vue; its width is read inside its CSS zoom, so in the document's points); a host without it lets such a word run over its column. LibreOffice was not asked: it has no such view.

Measured in Chromium 131 and 147, the same lines in both: of 78 cases with an object at a side and words that fit the line, 66 as in Word (44 before); the 12 others are letters in gaps under 18 pt.
In the test files 382 of 385 paragraphs of text beside an object are marked; the three others hold words of 29, 48 and 223 letters. The mark is one pass over the HTML of a block that holds an object: 100 paragraphs of 2,000 letters, an object
in each, 0.9 of 5.1 ms; with no object 0.04 of 4.3 ms (one machine, one run).
Checks: `--whole-words` (samples, rules, 400 random edits, cost); paged-view/playwright/wholeWordsCheck.mjs (random paragraphs: no marked one has a word wider than its line).
Marked too seldom: of 3,600 random paragraphs beside an object 3,308 had no mark, 2,499 of them rightly (a word wider than the line); of the other 809, 384 had their width taken too large, 275 held
scaled text, 81 a list label, 69 framed letters. The random words are far longer than real ones: in the test files 3 of 385 had none.

## Why more pages than Word (2026-12-28, measured; nothing changed)

samples/dor-hamelaktim-shabbat.docx: 4,242 pages in the golden record, 2,973 in the file's app.xml. That number is no measure: Word's own page marks (`w:lastRenderedPageBreak`)
stop at block 89,026 of 123,007, where Word had laid out when it saved. Real Word 16 lays out the whole document in **4,084 pages** (word-page-starts-probe.ps1), so we have 158 more, 3.9 %.
Both sides there are Windows runners. Word's has Times New Roman, Arial, Calibri and SimSun of the document's fonts, not David, FrankRuehl, Guttman Rashi and HadasaNewLight; the golden runner
installs Hebrew fonts, so part of these 158 can be fonts. Everything below has one font on all sides, Liberation Serif embedded in the file (make-page-count-slices.py).

The whole document in one font: Word 4,340, ours 4,515 (+175). What it is made of, each measured by taking the cause away:

| Cause | Pages | How measured | Word / LibreOffice |
|---|---|---|---|
| A framed paragraph in the header (`w:framePr`, the page number: 989 of 991 headers, 4,239 of the golden record's 4,242 pages) takes a line of its own; the body starts 13.8 pt lower | 86-87 | the frame taken out of the headers: 4,515 -> 4,429 (4,509 -> 4,422 with tabs) | both put the text beside it: body text begins at 45.75 pt in Word, 46.1 in LibreOffice 24.2.7, 59.4 with us |
| Word squeezes the spaces of a justified line when one more word fits so | 59 in Word | Word on the document with no paragraph justified: 4,399 against 4,340 | 37 of 115 lines measured were wider than their paragraph, by up to 22.6 % of a space. Only from compatibility mode 15 (a slice of 3,000 paragraphs: 106 pages, 107 in mode 14). LibreOffice master has it: DomainMapper_Impl.cxx sets `JustifyLinesWithShrinking` from mode 15 on ("typesets the same text with less lines and pages"), portxt.cxx `SwTextPortion::Format_` shrinks to 75 % of a space |
| Pages left nearly empty by footnotes | about 19 | 20 pages with a body under 300 px, in a part of the document with 209 of its 234 notes: 17 more than Word there. Slice 118686:1800: Word 61, LibreOffice 60, ours 77 | see below |
| Right tabs in columns (the index: name, dots, page number) put the number on a line of its own | 6-7, **only in the demo** | the app's `layoutTabs` given to the demo: 4,515 -> 4,509; slice 60558:1150: 31 -> 27, as Word and LibreOffice | the app lays tabs out, the demo does not, and the golden record is made with the demo: its page starts are not the app's where tabs matter |
| Left over | about 4 | 4,515 - 4,340 less the above | not looked for |

Not a cause: page size, margins, line height (13.79 pt with us; 13.5 and 14.25 in Word, which rounds what it tells), lines a page once the frame is out.

The footnotes: `footnoteFixpoint` (pagedLayout.ts) lays the page out at the full height, 1,019 px, and takes off the notes of every reference it finds there; many short paragraphs with a note each
need 882 px of notes, so it tries 137. There one note is left, needing 37, so it tries 983, finds the 882 again, and a height tried before ends the search: the page stays 137 px high (block 1437
of that slice; pages of 64 to 79 px after it, some without any note). The heights between the two are never tried.

Ways to ask again: `scripts/make-page-count-slices.py <docx> <folder> first:count ...`; `node paged-view/playwright/pageLines.mjs <docx>...` (ours); `scripts/ask-word.sh scripts/word-page-count-probe.ps1
--file <folder>/slices` (every line, for short documents) and `scripts/word-page-starts-probe.ps1` (page starts, long ones). Not checked: LibreOffice on the whole document (no result after 20 minutes),
the other documents, the app itself on this one, what each cause makes of the 158 pages with the document's own fonts.

## Framed paragraphs in headers and footers (2026-12-28; .docx, .doc, .rtf)

A paragraph with `w:framePr` and no drop cap (a page number, mostly) took a line of its own, and every page's body began that much lower: 86-87 pages of the 4,515 above. Now it stands at its place.
`WordParagraphFrame` holds what the frame says (.docx `DocxStyleCascade.FrameOf`; .doc `DocBinaryPropertyModifiers.ApplyParagraphSprms`; .rtf `RtfBlockHtmlRenderer.FrameOf`, from the parser's
state) and `OfStory` tells for all three which paragraphs stand in one frame and what opens it. Nothing new in the Pages view: a header's floats and `placeStoryObjects` were there.

| | Word 16 (scripts/make-frame-cases.py; word-frame-probe.ps1, word-frame-formats-probe.ps1) | LibreOffice, read | ours |
|---|---|---|---|
| Text beside it in a header | goes round it in compatibility mode 15 only; in modes 14, 12, 11, none, .doc and .rtf it keeps its whole width and runs under the frame | the same: txtfly.cxx `SwTextFly::InitAnchoredObjList`, `bWordCompatibility` (there: the paragraph it is anchored to alone) | as Word |
| Height of the header | its paragraphs; a frame counts for nothing | the same: hffrm.cxx `SwHeadFootFrame::FormatSize` | the same, but for a frame that hangs lower than the text (below) |
| A frame that is the story's last block | keeps its place, no empty line after it | - | as Word |
| No width said | as wide as its text; the column with two paragraphs or more | the same: fly.cxx `lcl_CalcAutoWidth` | the same |
| Paragraphs one after another | one frame when all their properties are the same | the same: DomainMapper_Impl.cxx `finishParagraph` | the same |
| A place and an alignment on one axis | the place | OTHERWISE: the later one (DomainMapper.cxx `LN_CT_FramePr_x`, `_xAlign`) | the place: it is what the file says, so Word's |
| No origin across the page's height | mode 15: the margin; older files: the text when no place is given, else the margin | OTHERWISE: the text, when no place or 0 is said (DomainMapper_Impl.cxx `MakeFrameProperties`); .doc as Word (ww8par6.cxx `WW8FlyPara::Read`) | data again, so Word's |
| At the right of the page | beside the text, in the margin | .doc: the same (ww8par6.cxx `WW8SwFlyPara`); .docx: at the paper's edge | as Word |
| `inside`, `outside` | change sides on every even page, mirrored margins or not | not checked | as Word where text does not go round the frame; else below |
| Lines at its sides | hang out of it, its text at its place; text beside it 1.5 pt from the line | inside its width | as Word |
| Text running down or up (`w:textDirection`, sprmPFrameTextFlow, \frmtxtbrl ...) | in a frame only | .docx: DomainMapper.cxx `LN_CT_PPrBase_textDirection`; .doc: not read (ww8par6.cxx, `PFrameTextFlow` without a function) | as Word in all three |
| `inline`; a frame in a table cell | an ordinary paragraph (a frame in a table's first cell: Word moves the whole table there) | an ordinary paragraph: DomainMapper_Impl.cxx `CheckUnregisteredFrameConversion` | an ordinary paragraph |
| A style's frame | counts; the paragraph's own values go over it | read so; 24.2.7 as run: at the left on a line of its own | as Word |

Not as Word, told one by one in paged-view/playwright/frames-differ.json (42 of 208 .docx cases, 6 of 82 .doc and of .rtf; the others stand within 0.8 pt, the body too):
- Mode 15, a frame centred or inside the line, or placed on the page over the text: CSS has text at one side of an object only, so it takes no room and long text runs under it.
- A frame that hangs below the header's text: Word lets the body begin beside it, here the body begins under it. The same place when the frame is as wide as the column.
- Mode 15, `inside` / `outside` with text beside: a float keeps the side of odd pages (the Pages view would have to change it per page).
- Turned text without a height: Word makes the frame about 25 pt high, breaks its words and cuts them off; here it is as long as its text. Upward text needs Chromium 132 (`sideways-lr`, as in table cells).

Text over text in real files (a search for its words and sprms found 234 test files with a frame's properties; 206 open; first 5 pages, in the demo page): 47 draw a frame in a header or footer, and
text reaches it in two. testOuterShdw.docx: the frame holds a blank only, as in Word's print. forcepoint50-rows-1.doc: turned text in the right margin; on odd pages it stands at a right tab stop,
which the demo page does not lay out, so its lines are twice as many and reach the table (in Word they stand at the frame's lower end); on even pages it is as in Word.
Golden page starts (made without the page's tab layout) differ from the app where tabs matter.

In the body (`WordParagraphFrame.BodyCss`) a framed paragraph stays a block of its own, in the text and editable as before; it has the frame's width, its side or distance in the column and at least
its height. Two or more in one frame without a width are as wide as the column, so a paragraph asks the one above and the one below (.rtf: `FrameJoinedBlocks` of the index, FormatVersion 38), as
borders do; an edit tells those two (`BesideFactsOf` holds w:framePr). Across the page as in Word in 41 of the 45 body cases, in .doc and .rtf too; told in frames-differ.json: a place outside the
column is its edge, lines at the sides stand inside the width. Not as Word on purpose: a text higher than an exact height is shown, not cut; turned text runs across.

Cost: a story is drawn whole and once; finding its frames looks at each of its paragraphs once more. The .rtf index holds 12 bytes more for each different state (FormatVersion 37).
Checks: `--frames` (the boxes, modes none, 12, 14, 15); paged-view/playwright/framesCheck.mjs (the places against Word's, and a page number that grows; `Pages view checks`, floats job): all .docx
cases, and 15 of the files Word saved as .doc and .rtf (test-data/word-frames).
Open: text beside frames in the body and their place down the page (beside them the next block must not be a formatting context of its own; after the floats' work in paged-view/src),
turned text there, tracked changes in a frame, tab stops in turned text (the app's
tab layout was not checked with it).

## One undo step over several places and the parts beside the body (2026-12-28)

`DocxWindowedDocument.PartSteps.cs`, `DocxHeldParts.cs`, `DocxPartElements.cs`: for the commands that change more than one place or a part beside
document.xml (headers and footers, comments, section settings, tracking). `StepLocked` takes block ranges and a `DocxStepParts` (settings, elements of a
part, a part's text, a part made or taken out) and makes one undo step of them.

LibreOffice (sw/source/core and svl/source/undo at 519be9d0), read for it:

| | LibreOffice | Ours | Difference |
| --- | --- | --- | --- |
| Several changes, one step | docundo.cxx `UndoManager::StartUndo` -> `EnterListAction`, `EndUndo` -> `LeaveListAction`; undo.cxx `ImplLeaveListAction`: an empty list action is deleted and redo stays, else redo is cleared | `BeginStep` / `EndStep`: the changes carry one group id on the stack; a step that changes nothing is none, redo stays | a step of one change is that change |
| Undo and redo | docundo.cxx `impl_DoUndoRedo` -> undo.cxx `SfxListUndoAction::UndoWithContext`: the actions last to first; `RedoWithContext`: first to last | `UndoOrRedoStepLocked`: the same (made from the last place to the first, so undone from the first place on) | - |
| An undo that fails | undo.cxx `ImplUndo`: the whole undo stack is cleared | `TakeBackHalfStep`: the changes made of it are taken back, the history stays | no history is lost over one failure |
| A switch without undo | DocumentRedlineManager.cxx `DocumentRedlineManager::SetRedlineFlags`: `SetModified`, no undo object made there | `SetSettingOutsideUndoLocked`: the document has edits, undo goes past it | logged for the crash journal |

- What is told: every place by itself (`DocxUndoneChange.Blocks`) and the parts (`Parts`), the step made, undone and redone
  alike; the caret goes to the first place changed, or where the change that names a place says. Told whole only when the index could not follow.
  The list is taken in its order: a change's First and OldLast count in the document as the changes before it in the list left it, its NewLast as it is once this one is
  made too. Case (`RunToldInOrder`): block 5 made three and block 100 another in one step. Its undo tells 5-7>5, then 100-100>100 (not 102: the two more are gone
  by then); its redo, made from the last place on, 100-100>100, then 5-5>7. A host may drop and shift for all of them, then draw what is missing from the document as it is.
- The index follows a changed `w:sectPr` in its note properties, header and footer references and w:titlePg (below); for anything else in it the body is scanned
  once, as for any page setup command.
- What is held: a part or element only from its first change on, its text once and each step's changed range; never the package. A save writes the held ones
  over the file's own bytes (`HeldPartsForSaveLocked`), so what no step touched stays as it is; refused when the file changed outside at that place.
  A part that comes or goes has the content types and the document's relationships written anew (the same entries, other white space), as for the notes parts.
- A part's name and relationship id are never given out twice in a history (`AddPartLocked`): an undone header can come back by redo.
- A settings part a step makes follows its settings: there as long as one of them is, so tracking set outside undo stays when the step is undone.
- Work, by the step: its block ranges (O(log n) each, their own bytes; one scan of the body only when the index cannot follow, as for any edit), its parts'
  texts, and one read of each part it touches for the first time (all its elements in that read; up to the last of them). Undo and redo: the same changes,
  no copy of the body or the history. Save: two reads of each changed part, a lookup an element. An index of a big part's elements (comments) goes in
  `ReadHeldPartsLocked`.
- UTF-8 parts in the transitional namespaces only; any other is refused.
- Journal, format 15: kinds 11 (a step of n changes), 12 (a change of parts), 13 (a setting outside undo),
  14 (before the first record: names, ids and settings part that a history taken over a save holds and the file does not tell). A step is replayed whole or not at all, also when its
  records are torn. Its head says made, undone or redone: after a crash a redo step is kept only when no undone step from before the save lies under it
  (that one is lost, and the redo would hit the wrong text). A command logs its own record; 11 and 12 log an undo or redo past a save, whose steps the journal does not know.
- Not in a step: notes. Styles an edit brings are a change of the step, its first (`PushStyles`).
- Measured (`RunCost`: a step of three places, a setting and a header, near each other or as far apart as the document goes): made, undone and redone each scan 12 blocks, tell 4 and
  read no part again, in 1,000 paragraphs and in 50,000. Finding where the blocks begin reads on from the index's anchor before them, at most a span (256 KB) a place, as for every edit.
- The program really killed inside the journal's write of a step, every 41 bytes, a step made or one undone past a save (`RunKilled`): the step is there whole or not at all.
Check: `--part-steps` (also in `--editing`), small and big documents.

## The text of headers and footers edited (2026-12-28)

`DocxWindowedDocument.HeaderFooterEditing.cs`: `HeaderFooterForEditing(id)` gives a part's HTML and its paragraphs' texts, `DocxEditHeaderFooter` changes them with
the notes' editors (`NoteStepLocked`), one undo step of a changed part (`StepLocked`). LibreOffice at 519be9d0:

| | LibreOffice | Ours | Difference |
| --- | --- | --- | --- |
| Where the text is | DocumentLayoutManager.cxx `MakeLayoutFormat`: `MakeTextSection` with `SwHeaderStartNode` / `SwFooterStartNode`, nodes of the document like the body's | the part's own text, held from its first change | - |
| Typing, Enter, joins, character and paragraph format, styles | the functions of the body, the nodes being the same kind | the body's paragraph editors, on the part's paragraphs, those in tables and content controls too | - |
| Text over cells, out of or into a table | eddel.cxx `SwEditShell::DeleteSel`: with an end in a table, each box's text goes and the boxes stay; from outside, all is one range (`DeleteAndJoin`). Measured (24.2.7, UNO): the cells touched are emptied whole, a range from a paragraph into a table takes the table whole and joins | the body's rule ("Editing tables"): only the covered text goes, the cells stay, new text goes into the first; a table covered whole goes, text and table are never joined | named, as in the body: LibreOffice and Word empty the whole cells. Word puts typed text into the first cell, LibreOffice into the last |
| Text over an end of a content control | measured: the paragraphs are joined, the control's rest inline. Its import keeps a control over several paragraphs in the first only | the control stays with its rest, not joined; new text goes where the range starts | named; as Word: a paragraph cannot be half in a block's control. Word puts typed text beside the control in a paragraph of its own when the range runs into it |
| A new list, `DocxParagraphFormat.List` | ednumber.cxx `SwEditShell::SetCurNumRule`: `SwDoc::SetNumRule` on the whole range | every paragraph of the range, those in cells and controls too, in the list of the item above when it is of the same kind | - |
| A new note in a header | textsh1.cxx `GetState` FN_INSERT_FOOTNOTE: off in `FrameTypeFlags::HEADER` / `FOOTER` | refused | - |
| Sections that share a header | sections of one page style show one header; others hold copies | data as Word's file: the edit is made in the part shown, so every section that refers to it or inherits it shows it | named: Word's file has one part there |

- Work of an edit: the part's text (a page's header), its paragraphs read once; no block of the body, no index. Only that part is drawn again.
- Typing joins the last step when it goes on in the same part at the same block. The journal keeps the edit itself (paragraph kind 80).
- Real Word does the same with a shared header: edited in a section linked to the one before, the text goes into the first section's part and the second
  keeps no reference (run 51456381298, Word 16.0.17932, case linked-second-edited). It refuses comments and notes in a header (case comment-in-header).
- A style the document lacks comes with the edit, as in the body (`StylePutLocked`): a change of its own, first in the step (`DocxLiveBody.PushStyles`), so undo,
  redo, a crash and a save keep it with the text that uses it.
- Ranges are cut by the tables' own engine (`DocxTableEditor.ReplaceRange`), a header read as a table's text is (`DocxTableText.IsStory`). 1,190 ranges between the paragraphs of a header with
  two tables, deleted, typed over and made bold, give what the same ranges give in the body (`RunRangesAsInTheBody`). It showed a fault of the body's: a range that begins in a table's last cell
  and goes on past the table left the mark of that cell's last paragraph as it was; Word formats it (scripts/word-header-ranges-probe.ps1, run 52205771908, Word 16.0.17932, 64 of 64 cases).
- Refused: a range that would leave half a field, and one over content that is no paragraph, table or control. Over cells or a control's edge a footnote's text still refuses both, and a new list.
- A list made is the last step of its edit, else refused: the numbering it writes is not taken back when a later step is refused.
- Work: the header's text, read once; no block of the body.
- The runs of Word named here and below are of 2026-12-24, on the same commands before they were moved onto the one undo step; only the check of the written files was repeated since (below).
Check: `--header-edit` (also in `--editing`), small and big documents.

## Headers and footers on and off, different first page, odd and even pages (2026-12-28)

`DocxSwitchHeaderFooter` (one undo step): `DocxHeaderFooterSwitching` decides on the sections' references, `DocxSectionReferences` says which sections share a
page and what each shows, `DocxSectionReferenceXml` writes them, `DocxWindowedDocument.HeaderFooterSwitch.cs` makes the step. LibreOffice at 519be9d0; Word 16.0.17932
from run 51456381298.

| Command | LibreOffice | Ours | Difference, and what Word does |
| --- | --- | --- | --- |
| On | wrtsh1.cxx `SwWrtShell::ChangeHeaderOrFooter`: a new header in the page style named, or in all; docdesc.cxx `SwDoc::CopyMasterHeader`: the first and left ones not active yet are made, empty (`MakeLayoutFormat`), the first not with `IsWithoutFirstHeader` | an empty part and reference; the first one too with w:titlePg, the even one with w:evenAndOddHeaders | one there already is kept: LibreOffice puts an empty one over it (`SwFormatHeader(bOn)`). w:pgMar stays: LibreOffice adds 5 mm between header and text; Word leaves the margins (run 51417810381) |
| Off | the same functions; `CopyMasterHeader` with `!rHead.IsActive()`: the first and left ones take the master's, off too | the section's references go, and a part nothing names any more; where it would inherit one, an empty part | LibreOffice's export writes the empty ones after a next-page break only (docxexport.cxx `WriteHeadersFooters`, `nBreakCode == 2`); ours for every break type, as Word (cases second-without-header) |
| Different first page | docdesc.cxx `SwDoc::ChgPageDesc`: the stashed header is brought back, else `CopyMasterHeader` copies the default; off stashes it | w:titlePg; the part there, own or inherited, is used; else a copy of the default, header and footer; off takes only the flag | Word makes empty ones and leaves the parts when switched off (first-on, first-on-off). Copy or empty is decided in one place, `CopyDefaults` |
| Different odd and even | the same, for each page style | w:evenAndOddHeaders of the document; each section copies its own default; one that inherits its default goes on following | Word makes empty ones (even-on, even-on-off) |
| What a copy takes | `CopyMasterHeader`: `GetNodes().Copy_`, `CopyFlyInFlyImpl`, `CopyBookmarks`; names by docbm.cxx `getUniqueMarkName` ("X Copy 1") | the part's text with its relationships (links, pictures); bookmarks X_Copy_1 | Word refuses a space in a bookmark name and takes 40 characters (bookmark-names). Paragraph and control ids left out. Tracked changes stay marked, being Word's data: LibreOffice's node copy does not look at them (nodes.cxx `CopyNodes`) |
| The sections after | ChangeHeaderOrFooter changes one page style; PropertyMap.cxx `InheritOrFinalizePageStyles`: a section no page style was made for (`CloseSectionGroup`, a continuous one) takes the name of the one before | sections that share the page go along; the first after them gets a reference to what it showed | Word lets the ones after follow (second-linked-third-kept) |
| Linked to the one before, `DocxLinkHeaderFooter` | no such command: PropertyMap.cxx `CopyLastHeaderFooter` copies at import what a section does not name | off: an own reference to a copy of the part it inherits; on: the reference goes, and a part nothing names any more | data, so Word's (unlinked, unlinked-and-linked, linked-second-edited). The sections after keep what they showed (the row above), Word lets them follow |
| Ids of a copy's drawings | every drawing written with its own: docxattributeoutput.cxx `CreateDocPrAttrList` (`GetUniqueId`), vmlexport.cxx `GenerateShapeId` | wp:docPr by a number of its own, a VML shape the next free one of its block of 1024, and what names it | saving our file (run 51538536388) Word keeps every wp:docPr id (its own only tell the parts apart: 3, 1641660415, 1641660416) and numbers the shapes anew from _x0000_s1025 |
| A field in a header, `DocxInsertField` in a `DocxNoteStep` | a field is a character of the text: textfld.cxx `FN_INSERT_FLD_PGNUMBER`, `InsertField` | w:fldChar runs with the look of the text it is typed in (`DocxNoteFields.WithField`); beside, in and over other fields as a typed character | Word writes PAGE the same way, NUMPAGES, DATE and TIME as w:fldSimple (run 51456381298): both are Word's own data |
| A page break in a header | allowed, starts no page: flowfrm.cxx `SwFlowFrame::IsPageBreak` needs `IsInDocBody` (what its export does with it: not checked) | w:br and w:pageBreakBefore kept by edits and copies; no command puts one in yet | Word keeps one, one page (page-break-in-header); its own command refuses |

- Every section is judged as it was before the command: with A and B as defaults, the even pages show A and B, not A twice.
- w:titlePg and the references are put where the schema has them; what else w:sectPr holds keeps its bytes.
- Asking first. LibreOffice asks (yes / no, once for the whole command) only when an active header or footer goes: `ChangeHeaderOrFooter` with bShowWarning.
  Its callers: HeaderFooterWin.cxx, the header control's menu "delete" (asks) and a click on its "+" (on: nothing to ask); textsh1.cxx
  FN_INSERT_PAGEHEADER / FN_INSERT_PAGEFOOTER, the menu command (asks, unless a macro calls it). The host asks; the library does as told.
- An undo keeps the redo here; LibreOffice clears the redo after undoing a page style's change (docdesc.cxx `ChgPageDesc`, tdf#141613).
- An empty part's paragraph has Word's Header / Footer style, made when the document lacks it (`BuiltInStyleLocked`).
- What is told: the blocks that end the sections changed, and `DocxBlocksChange.HasOtherHeaders`: the pages change, no block's drawing does, so the host asks for
  the sections again and keeps its blocks. A w:sectPr changed in anything else is still told whole.
- Work: one read of each section's w:sectPr, those changed written, a copied part's text and relationships (all header parts read once a command when it holds bookmarks or drawings, never for a key),
  O(log n) an index change. The stories are followed once a step (`FollowStoriesLocked`), from each changed section to the first that shows what it showed, each
  section read once; the document's relationships are read once a step. No block of the body is read, no scan again, but for a body without any
  w:sectPr: scanned whole once, when its first one is written. Undo and redo: the same changes.
- Measured (`RunCost`, on this Linux machine): typing in a header, header off, first page, odd and even, a header of its own - made, undone, redone each scan 0 to 8
  blocks, the same in 1,000 paragraphs and in 50,000. `RunManySections`, 2,000 sections: a footer on in ONE of them made 71 ms, undone 13 ms (every section's w:sectPr read once,
  one changed); in all of them, 2,000 new parts, made 1.6 s, undone 1.0 s (19.4 s and 5.1 s before the stories and relationships were read once a step).
- The journal keeps the command (paragraph kind 81).
- The page itself: next section.
- `--header-edit` writes files and what each page must show (TestOutput/headers-word); scripts/word-headers-check.ps1 opens them in real Word and in LibreOffice:
  run 52205771908 (2026-12-28, Word 16.0.17932), 15 of 15 cases (no repair, no schema error, every page's header and footer as expected; three sections with A and B on their even pages; ranges
  over cells and a control with a new list, then without the cells: its expected text changed with "Lists in table cells and content controls", to be run again).
Check: `--header-edit` (also in `--editing`): 20 switches, small and big: before, after, the index against a fresh scan, undone, redone, after a crash, saved; a copy with a link, a
picture, a VML text box, a bookmark and a content control; linked and not; fields; page breaks in a header.

**The caret of its undo.** `DocxUndoneChange.KeepsCaret`: a step beside the body's text (which headers are shown, a header's own text) leaves the body's
caret where it is. LibreOffice: SwUndoPageDesc.cxx `UndoImpl` / `RedoImpl` give the undo's cursor no place (they only leave the header,
`ExitHeaderFooterEdit`), and edundo.cxx `SwEditShell::Undo` keeps the cursor there was. Before this the caret went to the paragraph that holds the
section's properties, its last one. `Caret` then names a block of the section the step was made from: a header's text undone goes to that header
(unins.cxx `SwUndoInsert::UndoImpl`), which the host opens there. Several steps undone at once: the place of the last one that has one.

**And its caret in the header.** `DocxUndoneChange.InStory`: the place in the header's own text (its paragraph, an offset), kept by the step as the body's is (`DocxStepCarets`,
`InStory`), so a journal's replay gives the same. LibreOffice: the header's nodes are the document's, so its undo's cursor goes there: what was typed taken out, where it began
(unins.cxx `SwUndoInsert::UndoImpl`); what was deleted back, its end (undobj.cxx `SwUndRng::SetPaM`); a look, its range selected both ways (unattr.cxx `SwUndoAttr`). Differs: deleted
text that comes back is not selected, as the edit does not say that it was selected (`OfSelection`, which the body's edits have). Test: `--header-edit`, RunUndoneCaret.

**For the host:** `HeaderFooterId(partName)` tells which story a changed part is; each page element has `data-header-kind` (`default`, `first`, `odd`, `even`),
which header it shows or would show (HeaderFooterWin.cxx `SwHeaderFooterWin::SetOffset` names it so).

## Headers and footers on the page (2026-12-28)

`paged-view`: each page has the room its own header and footer leave it, and an edited header is drawn where it is shown. LibreOffice at 9360d142:

| | LibreOffice | Ours |
|---|---|---|
| which header a page has | its page style's right, left or first format (pagechg.cxx SwFrame::CheckPageDescs, WannaRightPage; hffrm.cxx SwPageFrame::PrepareHeader / PrepareFooter) | the section's default, even or first story, by the page's number (`PagedHeaderFooters.stories`) |
| the text's room | what the page's own header leaves (hffrm.cxx SwHeadFootFrame::FormatSize, GrowFrame / ShrinkFrame) | the same (`bodyGeometry`); before: the smaller of the odd and even pages' on both |
| a page comes to the other side | gets the other format and is formatted again, then those after it (CheckPageDescs, case 5) | the run is cut there (`cutBefore`) and laid out on until a page starts where a kept one does and has the right room (`joinFollowing`, `isKeptStart`) |
| a header of another height | the body gets the difference, the visible pages first (layact.cxx SwLayAction::InternalAction) | the pages shown at once (`relaidIfOther`), the rest by the layout as it goes on |
| the same height | no body changes | nothing is laid out |

- A page's number is the strip's (`PagedStrip`), counted nowhere else; a pass counts on from it by the same rule (`numberAfter`). A page on the wrong side is found by the slices of 16 pages, each read once a side (`firstWrongBody`).
- While a page waits for its layout it shows the header it was laid out for (`isEvenPage`), so none stands over the text.
- Where odd and even pages have different room, each page is a layout of its own: as many as fit in a pass's 25 ms. A long table of plain text stays in the measuring box from page to page and is only pulled up (`isPulledOnly`), also with
  header rows (below); one with objects or breaks is laid out anew for each page.
- `PagedView.headersChanged(stories, refresh)`: `stories` = those whose text changed; null = any may have. With `refresh` (a command, an undo) the sections are read again, and of the stories only those told and those a section shows for the first time. The service tells them: `DocxEditOutcome.Parts` / `DocxUndoneChange.Parts` through `HeaderFootersOf` (null when a changed part is none of the headers', such as the styles).
- Cost (`headerEditCheck`), 1,000 and 50,000 paragraphs alike: a word typed in a header 0 passes, 0 blocks read, 0 drawn; nine lines more 3 passes for the pages shown.
- A jump to the end, this tree against 94449644 taking turns (`jumpSpeed.mjs`, Linux, local, median of 3). One height or no headers: the same. Two heights: 6,000 paragraphs 402 ms against 440. A table of 2,000 rows 831 against 659 (longest frame 203 against 657);
  a picture in every row 1,227 against 901 (199 against 901); a page break in every 100th row 811 against 507. The base laid a table out once, with the wrong room on every second page (62 pages; 57 now, as LibreOffice).
  LibreOffice 24.2.7 on the same machine, .docx of the same rows, two heights: 0.4 s to read, then 1.2 s to lay out to the last page (1.7 s with a header row; no pictures measured); all pages again after another paper height 0.2 s.
- A long table begun again on every page (`PagedTableRows`): only the rows near the page are laid out, the columns held at the widths all rows gave them, so a page costs what it holds. As LibreOffice's table goes on in a part of its own on each page (tabfrm.cxx `SwTabFrame::Split`). Before: every page laid all 2,000 rows out,
  2.2 s, and with pictures 17.7 s (a picture took the table out of `isPulledOnly`, for no reason: it is part of its row). The rows laid out are compared with the whole table's; one that differs and the table is laid out whole from there on. Not so (as before): a table with spaces between its cells, shapes or floating objects.
- A table whose header rows repeat goes page by page, at one height too (`PagedLayout.isOneByOne`; PAGED_LAYOUT_VERSION 52), and stands in the box like any other:

  | | LibreOffice (tabfrm.cxx) | ours |
  | --- | --- | --- |
  | the part on the next page | a follow frame of the same SwTable, only the rows from the cut on moved into it (`SwTabFrame::Split`, 1171) | the header rows and the rows near the page in the box, the others out of it (`PagedTableRows.show`) |
  | the columns | the one SwTable's on every page | the widths all rows give, held on every page (`alignColumns`), in the measurer and as drawn. Before: those of the rows left on the page, so a column could be 17 px on one page and 177 on the next |
  | the header rows | made for the follow (`SetRepeatedHeadline`, 1484) | shown in the table itself; over a cut row one copy above it (`repeatedHeader`), kept from page to page |
  | a cut row | a follow flow line (`lcl_InsertNewFollowFlowLine`, 284 and 1522; back by `RemoveFollowFlowLine`, 1003) | the row pulled up under the copy (`standOver`) |
  | a row that does not fit under the header rows | they are left out on that page (`RowFitsUnderHeadline`, 6864; `bOmitHeadline`, 1281) | not done, as before |

  Rows laid out for a page (`headerHeightsCheck`): one-line rows at most 131 of 200 and 131 of 20,000; rows of eight lines, which pages cut, 19 of 200 and 19 of 2,000. Before, all of them for every page, and once more in the probe.
  To the end of the document (Linux, local, before -> now): 1,000 one-line rows 1,077 -> 181 ms; 1,000 rows the pages cut 110,300 -> 840 (two heights 36,400 -> 850); 20,000 one-line rows no end in 280 s -> 6.2 s.
  Page starts, 23 tables: 19 the same as before. The four others are tables whose columns go by their text (`table-layout` auto), one of them with one wide cell far down, each with one height and with two. With one height they now begin at the rows LibreOffice 24.2.7
  begins them at, on every page (a .docx of the same rows and column widths); before, on 6 of 17 and 2 of 26 pages. With two heights: not compared with LibreOffice.
  305 documents of `test-data` (paged-*, word-tables, LibreOffice's layout ones), 10 of them with header rows that repeat: every page start as before.
  Drawing: a page has the table's columns from the block cache, beside its height (`PagedBlockCache.columnsOf`), or lays the table out once more to learn them. As before it has the whole table in it, only the rows before it hidden.
  Known, as before: rows without a letter (pictures alone, empty) do not repeat the header rows, LibreOffice repeats them. The first pass that meets a table lays it out whole in columns, for which Chromium keeps the table's rows once a column:
  20,000 rows of eight lines (3,900 pages) end the page process out of memory, with or without header rows.
- `PagedLayout.isSectionFirst` goes by the offset alone: a page that begins below rows without text has a place as its offset (`placeOffset`, > 0), and its y0 may be 0 (one row higher than a page). Tried: empty rows, picture rows, one tall row of each.
- A whole document of 9,000 paragraphs, 621 pages, two heights: 1,686 ms; with equal heights (567 pages) 1,407, the base with two heights 1,624.
- A page break put in before a section deep in the document, whose first page comes to an even side (`headerEditCheck`): 6 passes, 1 block read, 124 drawn, at 1,000 and at 50,000 paragraphs; the pages after it by the layout as it goes on, those of a document opened that way.
- LibreOffice's pages: 12 of 12 documents the same (`headerPagesCheck`, LibreOffice 24.2.7; 1 of 12 before).
Checks: `headerHeightsCheck`, `headerEditCheck`, `headerPagesCheck`, `hiddenDrawingCheck`.

## A run that draws nothing has no element (2026-12-28)

A w:r without text (left by a deletion, or holding only a field's marks and code, an empty w:t, a layout hint) was drawn as an empty span. In the browser that is as high as its own font size,
so a deleted 20 pt word left its line of 11 pt text tall; and a paragraph with nothing but such a run was no empty paragraph to the page's stylesheet (`p:empty`): in the continuous view it had no line at all.

| | an empty run of 20 pt at the start, in the middle, at the end of 11 pt text | alone in the paragraph (mark 11 pt) | big word deleted |
| --- | --- | --- | --- |
| LibreOffice 24.2 (its PDF) | the pitch of 11 pt lines (12.65 pt) | one line of 11 pt | the import makes no text portion of it (OOXMLFastContextHandler::text, DomainMapper_Impl::appendTextPortion); CalcLine goes by portions |
| Word 16.0.17932 (scripts/word-empty-runs-probe.ps1) | 12 to 12.75 pt, as without it (its places come in steps of 0.75) | 12.75 pt | the line is 12.75 pt at once, the run is gone from its XML, a letter typed there is 11 pt |
| here, before / now | 30.67 / 16.86 px (.docx, Chromium) | none / a line of the mark | as the empty run |

Per format (`Html/WordEmptyRunHtml.cs`): .docx `RenderRun`; .odt an empty text:span (one that holds bookmarks alone leaves them). .doc and .rtf cannot have one: both open a span only for characters
(`DocBinaryParagraphHtmlRenderer.AppendRunHtml` Flush, `RtfBlockHtmlRenderer.FlushRun`). Kept: a run opened again after the last break of a justified paragraph that ends there (that line is the run's), a span
around a picture or a shape. The file keeps an empty run nobody edits.

One exception (.docx, `AppendTypedLook`): a paragraph that draws nothing at all has the empty element of the run its first letter goes into, or of its mark's look where it has no run. Such an element makes
no line there, and the page draws a letter typed after "bold word, Enter" bold at the key; without it the letter was plain until the service answered.

Corpus (931 documents, HTML before and after): 34 differ, in empty elements alone. Laid out with 28 more whose headers, footers or notes have such runs, page starts move in samples/dor-hamelaktim-shabbat.docx only
(28 of 4,428 pages differ), and the body of tdf83309.docx is 9.2 px higher (its header's field marks were of a bigger size). Against LibreOffice's PDF: 56392.docx (two empty paragraphs, 13.8 pt each there; 0 and now 18.39 px),
fdo76098.docx (block 12: 19.8 pt with its space after; 8 and now 26.39 px). tdf83309.docx, the lines of its
header (18 pt, one font each, not the same one): LibreOffice's tops 36.03, 57.83, 79.63 pt, 21.8 apart; here 36, 56.7, 77.39 and the body from 98.09, 20.7 apart, all alike; before, the third was 41.39 pt high and the body began at 118.78. The sample book was not compared with LibreOffice.

Check: `--empty-runs`; the app's scenario `empty-runs`.

### A run an edit empties is gone from the file (Word; 2026-12-28)

Asked in Word 16.0.17932 (scripts/word-emptied-runs-probe.ps1, file: scripts/make-emptied-runs.py): 12 pt, a word of 20 pt, 14 pt; the paragraph's mark 11 pt. Size of the letter typed next, in points:

| The word deleted | at the start | in the middle | at the end | alone |
| --- | --- | --- | --- | --- |
| Word: Delete, Backspace, letter by letter both ways, cut, Replace with nothing | 14 (text after) | 12 (text before) | 12 | 11 (the mark's; 30 where the mark is 30) |
| here (`DocxParagraphEditor.ReplaceTextKeepingRuns`, `DocxLinks.WithoutEmptiedRuns`) | 14 | 12 | 12 | the mark's |
| LibreOffice 24.2 (.uno:Delete, InsertText) | 20 | 20 | 11 | 11 |

What is saved follows Word, so LibreOffice's 20 at the start and in the middle is a named difference. Text typed or pasted over a range, over several paragraphs too, has the look of the first character
it takes the place of, on every line (`LookAt`, Word the same). A link emptied leaves no run. Undo gives the run back byte for byte, redo takes it.

Word otherwise, ours LibreOffice's ("What a deletion takes beside the text"): in Word a bookmark goes when all the text it covers is deleted, letter by letter too, `_Toc`
and `_Ref` ones as well (undo brings it back), and one that covers nothing when it stands inside what one deletion takes, not at its ends.
Two paragraphs both emptied, or empty and joined: the first one's properties, the last one's mark (docs/EDIT-FIDELITY.md).
(A letter typed beside a comment's mark has the look of the text before it, 12 pt, as here.)
Track changes: Word keeps the run in a `w:del`; no edit here writes one.

In the page at the key: a deletion that takes all of a look draws the paragraph again without it, its line heights by the sizes left (`deleteLookInPage`). Left to the service's answer, a frame later: a
paragraph emptied whole (its mark's look is in no HTML), a letter at the start of text where the file has an empty run there, a letter of a composition, a run of another face in an empty paragraph,
a big run in an empty list item (its label's line).

Check: `--empty-runs`, `--editing` (DocxEmptiedRunsTest, DocxRangeDeleteTest, DocxLinkEditTest); the app's scenarios `empty-runs`, `join-at-key`.

## Lists in table cells and content controls (2026-12-28; docx, index version 37, journal version 17)

A list item in a cell showed no number, was not counted, and could not be made there. One count now runs through the document, as in LibreOffice and Word (both asked:
scripts/word-cell-lists-probe.ps1, and LibreOffice 24.2 by UNO).

| | LibreOffice | Here | Word |
|---|---|---|---|
| Order | the nodes' order: cells row by row, a table in a cell, controls | the same (`DocxBodyBlockScanner`, a paragraph counts at its w:pPr's end) | the same |
| Empty items; deleted rows (tracked) | counted | counted | counted |
| Cells merged away (w:vMerge without restart) | none counted: unotbl.cxx `SwXCell::setPropertyValue` "VerticalMerge" -> ndtxt.cxx `SetCountedInList(false)`, set from unotext.cxx `lcl_ApplyCellProperties` / `lcl_MergeCells` | none | DIFFERENT: counts those with text |
| Text boxes | a text of its own | not counted with the body, no label, as before | a story of its own |
| The list command | every paragraph of the range: ednumber.cxx `SetCurNumRule` | the same; every other paragraph format reaches cells and controls the same way | the same |
| Which list a new item joins | docnum.cxx `SwDoc::SearchNumRule`: back over every paragraph, whatever its cell, past empty ones, to the first item (joined when of the same kind) or the first with text | the same (`DocxParagraphsBefore`); it also passes over covered cells and deleted rows, as LibreOffice does | not asked |
| A content-locked control | pam.cxx `HasReadonlySel`: only a checkbox, picture or drop-down control at the selection's start is read-only | paragraph formats do not look at the lock | not asked |

- An .odt written by LibreOffice has empty covered cells, and our .odt renderer skips covered cells: numbers in cells of .odt, .rtf and .doc were not checked here.
- The rule that an item that only ends a section counts with text in it only is unchanged. When a control or a table holds that paragraph, its other text says nothing about it: both forms
  are scanned (`DocxTextOnlyChanges.MayChangeSectionEndItem`).
- A label carries `data-paragraph` (which of the block's paragraphs) in tables and controls. `DocxWindowedDocument.ListNumbers(block, first, end)` gives the numbers of those paragraphs alone, for the rows a page
  shows; labels are made only for them (20 of 1,000 rows: 0.03 ms; the whole table drawn: 31 ms). What an edit tells (`DocxBlocksChange`: list, levels, up to which block) says which
  kept tables have old numbers; the page asks when it shows a row, and measures the row again when a number's text got longer. The page's part is not written yet.
- The search back for a list reads the body in pieces from the place up. Nothing bounds a run of empty paragraphs but its own length, as in LibreOffice: below 20,000 of them the command took 25 ms, below 100 33 ms
  (one run each on Linux: no difference to see).
- A saved index of version 36 is not read; the book opens as one never opened: the first blocks at once, the rest as it is read on (`WordIndexPolicy.IndexesOnDemand`). First index of 1,000 tables of 100 rows
  with 101,000 items (Linux, 3 x 9 runs side by side): 209-219 ms before, 243-262 ms after: about 36 ms for 100,000 items that were not counted before.
- The corpus, all 2,132 .docx of test-data, numbers before and after: 29 files changed, all by labels in tables and controls, and the items after them. Compared with LibreOffice: 28 give the same numbers in the
  same order (it tells no text for bullets, so of those only that they are drawn); tdf38575_fullWidthLine.docx (bullets only) did not open in the LibreOffice here.
- Rows edited stay local, items or not: the rows read are 1 for a letter, Enter and list off, 2 for list on, in 100 and in 20,000 rows. The numbers
  after them cost the same in both: "What a table does to its lists" below.
- Told more than needed: a table with items of several lists is drawn again when any list with the same level changes; an item of a list not used before the table tells that list to the document's end.
- Not considered: paragraph tags inside XML comments. Notes draw no list labels, as before.

### REF \n \r \w and cells (2026-12-28)

A number was looked up by block, so a bookmark in a cell gave none and a field in a cell had no number of its own. Both are paragraphs now (LibreOffice reffld.cxx `MakeRefNumStr`: the field's text node and
the one referred to): `DocxBlockParagraphs`, `WordFieldContext.CurrentParagraph` / `BookmarkParagraph`; the search's two readers count the same paragraphs.

- `\r` from a field outside the list was wrong in the body too: it showed the item's own level. Word and LibreOffice (SwNodeNum.cxx `GetPrecedingNodeNumOf`) take the list's last item before the field, and give the
  full number when there is none. Asked: scripts/word-cell-refs-probe.ps1 (run 52205771908, Word 16.0.17932), 8 places with 19 references, all as here. In .doc and .rtf it still shows the own level: not done.
- A field in a note or a header: not asked, as before (a note's stands at its reference's block).
- Work: a bookmark in a table reads that table once a reference, as its text does; the number before a field reads that field's span, and the spans before it by what they do to the list.

### What a table does to its lists (2026-12-28, `DocxTableRowItems`, `DocxBodyBlockScanner.PassTable`)

An edit that changed an item in a cell had the table's whole span scanned again for the numbers after it: 7.9 MB at 20,000 rows for an Enter. Now the changed rows are read, and nothing else of the table.

| Step | LibreOffice / VS Code | Ours |
|---|---|---|
| what is held | LibreOffice list.cxx `SwList` (`maListTrees`): a tree per list, SwNumberTree.cxx a node per item (`mChildren`) | per row with items its `DocxListRun`; up to 32 such rows are a part, the parts a balanced tree, each node with its subtree's runs composed |
| an item changes | SwNumberTree.cxx `SwNumberTreeNode::NotifyInvalidChildren`: the ones after it are told | its row's run, its part's, and those of the nodes above: at most 45 compositions for an edit at 20,000 rows |
| a sum on the way up | VS Code rbTreeBase.ts `updateTreeMetadata` | the same with runs (`Part.Sum`) |
| the numbers after the table | counted on from the last valid one | the span's scan passes over the table: it is told what the table holds (`PassTable`), and scans its other blocks |
| the number of a shown row | ndtxt.cxx `SwTextNode::GetNumString` when it is drawn | what stands before the table, then the run of the rows before (down the tree), then the shown rows are read |

- What a span's scan takes from a table, field by field of `DocxBodyBlockScanner`. Told: `BlockStartOffsets` (where the scan stands), `BlockKinds` (a table), `BlockTextLengths` (`ScannedTextLength`), `BlockStyleIds`
  (none), `BlockListStarts` / `ListLabels` and the labeller's counters and used overrides (`ItemsRun`). Not asked of a span's scan, the index's records have them, kept by the edit itself: `Headings` (none in a
  table; not looked for in a span), `NoteReferences`, `BookmarkNames` / `BookmarkBlocks`, `PageAnchors`, `Section*`, `HeaderFooterParts`, field counts, `BlockOpenFieldIds` / `OpenFieldStacks`. Open fields are the only state that goes on
  after a table; a span's scan starts without those open before it, so its own were never right and are read by nobody.
- Scanned as before, by an exact test (`DocxTableRowIndex.IsKnownToScan`, `TakeScanned`): a table in which the scan does not find the rows the editor finds, each at the same byte; one with paragraphs before its first
  row (rows in a content control at its top); a namespace prefix other than w.
- The same edit that changes the rows changes all that is held of them (`DocxTableRowIndex.Replace`), an undo and a redo too. An edit of other blocks keeps them; one of the table as a whole and Replace All let go of them.
- What a run is made from does not change under it: a w:num or w:abstractNum there is never changed, a new one is only added (`DocxNumberingDefinitions.Add`: FormatListNumIdLocked, PastedListNumIdLocked, AddBuiltInListLocked; "new from" a number
  is a new list too). A style changed or deleted has the index made anew, which lets go of the rows and the known tables: `ChangeStylesLocked` sets `_stylesChanging` (or tells `StylesChangedLocked` to), `UndoOrRedoLocked` and
  `ReplayBodyChangeLocked` the same -> `ReindexLiveLocked` -> `UseLiveIndexLocked` without an edit.
- The start overrides stay open in a run, since what was used before the table can change. A run therefore names each override used in its rows: with a w:num of its own that starts anew in every row, an undo of Enter took 0.9 ms
  at 1,000 rows and 3.3 ms at 5,000. That grows with such nums, as the spans' runs do (`DocxListSpans`); nothing else here grows.
- Undoing the first list of a document takes back the "List Paragraph" style as well; that read the table whole. A style the step made that names no list is no reason to (`NamesListLocked`).
- Measured (`--cell-lists`, Linux, one run each; before: 7,878,313 bytes and 30-190 ms at 20,000 rows). Bytes scanned: 225 for Enter, list on, list off, undo and redo, at row 1 and at the last but one, in 100, 1,000 and 20,000
  rows; 0.1-0.6 ms each. The numbers of 40 paragraphs at the end of 20,000 rows: 0.1 ms, was 2.1. Held with two items in each row: 27 bytes a row; without items 9.2, and Enter scans 0 bytes.
- An item changed in a paragraph beside a big table, in the table's span (`DocxKnownTables`): the table is passed over as well. Its rows are held when the caret was in it last; of any other table longer than a span (256 KB) the last
  scan of its span leaves four numbers and what the whole table does to its lists, 83 bytes at 20,000 rows of one list, no rows, items or labels. An edit lets go of those in its range, the others move with their blocks.
  Enter, list off, undo, redo in the item before the table, with the item after it drawn: 259-398 bytes scanned at 5,000 and at 20,000 rows, mostly 0.1-0.5 ms (two single runs 2.4 and 4.4). Before: 7.9 MB, 80-125 ms, the same on
  master before lists in cells were counted. The first such change since the book was opened still reads the span with the table, once: 7.9 MB at 20,000 rows, 33 ms; the saved index has nothing of this. The numbers of shown rows
  in such a table, asked for after an edit while its rows are not held, read the table once for each body: to be settled with the page's part, which is what will ask.
- The same for a content control longer than a span (2026-12-28; before, only tables): Enter, undo and redo in the paragraph before one read all of it, to find where the numbers are the same again (`EndOfListDifference`). A scan takes the same
  from it as from a table, its kind aside: no style of its own, no heading. Bytes scanned by Enter before a control of 10,000 and 100,000 paragraphs: 3,289 (was 1,602,233 at 10,000). The first such change after the book is opened, and after an
  edit inside the control, reads it once. A plain paragraph of over 256 KB is not known this way and is still read. Open; its cost beside one plain paragraph
  of 1 MB (Linux, least of 9, the edited block drawn, 2026-12-28): no list: a letter above it 20.8 ms, below 19.0, Enter above 1.2, below 31.8; all in one list: 13.7, 11.9, 8.5, 10.9; beside one of 1,000 bytes 0.9 to 2.3. The letter
  below scans 157 bytes only, so there the time is something else (not traced). Checks: `--contextual-spacing` (allocated and scanned beside 10, 10,000 and 100,000 paragraphs), `--cell-lists` (random edits beside
  and in three such controls). `--contextual-spacing` runs without `VerifiesTreeBoundsForTest`, which reads all the table holds twice at each key (850 KB of the 954 it told); the 640 KB of buffers made by every key before had hidden the reading of the control.
- A range from outside a table into it puts another table in its place and lets go of its rows: `TableRowsLocked(isScanned: false)` finds where its texts are and leaves out the scan and the rows' items. From the end of the paragraph
  before into the first cell of 20,000 rows of items, median of 20, order swapped (local): 380-391 ms with the scan, 229-238 without, 255-278 on master before lists in cells. The undo reads the table once, as there: 32 ms against
  25, the 20,000 items now counted; the same items as body paragraphs cost a scan the same 6 ms there. (This table is over half the body, so the index is made anew: `IsWorthLocal`.)

Next piece: the table drawn whole after a key. The rows are read alone, the page draws them all again.

Check: `--cell-lists`: 17 bodies in compatibility modes none, 12, 14 and 15; the references above, drawn and searched; 17 commands with undo and redo; 4 x 400 random edits, what is told against a fresh drawing and a fresh scan; 3 x 300 in one table of 150 rows with
start overrides, whose held rows are compared with a fresh read after each; `ListNumbers`; the rows read and the bytes scanned; the first use of a start override emptied, deleted, moved and taken from its list; a style's list deleted beside a held and a known table; a delete into a table only checked. `--list-function`: 9,000 random changes of a table's rows against its rows composed one by one.

### Lists and styles named but not there (2026-12-28, `DocxNamedIds`, `--named-ids`)

A paragraph can name a w:numId or a w:pStyle the document has no definition of. A new list took the highest defined id + 1, a new built-in style Word's own id, so such a paragraph became an item of a list, or took the look of a style, made
elsewhere; no block was told, and the index and the held rows did not know. A new id is now above every one named too.

| | Word (scripts/word-dangling-ids-probe.ps1) | LibreOffice | Ours |
|---|---|---|---|
| a list that is not there | shown "1.", a list of its own; saved with a w:num made for it; "Number" on the next paragraph joins it | no list, the id not kept (DomainMapper.cxx, `LN_CT_NumPr_numId`) | no number, as LibreOffice; the id kept in the file. **Differs from Word** |
| a style that is not there | Normal, the w:pStyle dropped on save | not checked | the default look, the id kept |
| a new List Bullet style, that id named before | the paragraph is not touched | not checked | not touched: the new one is `ListBulletn2` (Word finds a style by its w:name) |
| ids of any height | 32768 and 2147483647 open; saved as 1 | not checked | one above the highest; when that is 2147483647, the lowest free one |

- Where they are looked for, and when. The body with its cells, controls, text boxes and tracked changes of properties, and the footnotes and endnotes: by the pass that makes the index, which keeps those without a definition (index format 38).
  Headers, footers and comments: read from the file, each once from start to end, at the first list or style an edit makes, and at the save of a document with an edited header (its undo can bring back what the file has no more). A document
  that gets no new list or style never reads them for this. Styles' own w:numPr, w:basedOn, w:link and w:next: the styles are held; gone over each time an id is made.
- They only grow, and go with the undo history over a save (`DocxLiveBody.NamedIds`, `DocxCarriedHistory`): a deleted paragraph can come back. An edit brings none of its own: the ids it writes are defined.
- While the first index is still being read, what the document names is not known: a list or a style is refused then (`DocxEditRefusal.Indexing`), as every edit of paragraphs.
- Cost of the pass (local, 54 MB each, old and new taking turns, best of 5 in 3 runs): 200,000 paragraphs with a style and a list 196-203 ms against 186-192, within the noise of the medians; 200,000 notes with the same 175-184 ms against
  140-156, once when the index is made. An edit: nothing, but for the one that makes a list or a style.
- Not covered: a prefix other than w for the main namespace, as the scan has it everywhere; an unsaved journal of an earlier build of such a document gives its lists other ids when it is replayed.
