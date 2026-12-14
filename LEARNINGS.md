# Learnings

Append-only. Date, what we learned, what it changed.

## 2026-10-28 — first version

- **Word keeps no layout cache in the file.** `w:lastRenderedPageBreak` is written, never read
  back, and drifts with fonts/printer/version. Page-exact rendering needs Word (COM) or our own
  layout; "fast preview" therefore means flow rendering, no pages.
- **Deflate can't seek; zran can.** Checkpoints at block boundaries (compressed byte + leftover
  bits + 32 KB window) every ~1 MB cost ~3 % of the XML size and give ms seeks. .NET's
  `DeflateStream` can't be primed, so a managed inflater was written (~400 lines). It runs at
  ~40 MB/s — fine for a one-time index, slow for a full-document scan on every open.
- **zran is only worth it for big files.** For a 1 MB docx the index pass costs more than parsing
  the whole body. Threshold to be measured; expect tens of MB of uncompressed XML.
- **.doc already has random access** via the piece table; the only pass is the paragraph-mark
  scan (linear over text, no decompression). Formatting is looked up per paragraph through
  PlcfBtePapx/PlcfBteChpx → 512-byte FKP pages.
- **`.doc` extension lies.** Found MHTML ("MIME-Version") and RTF (`{\rtf`) saved as `.doc`.
  Detect by signature, never by extension.
- **`IsOn(null)` trap.** For `<w:b/>` a missing `w:val` means on; for `w:default` a missing
  attribute means *not* default. Applied blindly it made Heading1 the default paragraph style
  and Emphasis the default character style — everything rendered bold-italic-blue. Any
  attribute-presence check must be explicit.
- **Styles.xml is small, body is huge.** Load styles/numbering whole once; stream the body.
  Body-level block offsets + `w:pStyle` captured at index time give headings/TOC without reading
  blocks.
- **Namespaces for isolated blocks.** A block parsed alone needs the root element's opening tag
  (its xmlns declarations); the scanner captures it in the index pass.
- **Windowed numbering is unsolved.** A paragraph's list number depends on paragraphs never
  rendered. Needs an index-time counter per (numId, level) — cheap to add to the scanner.
- **Robocopy, not `mv`,** to move a folder that a shell has as cwd on Windows; and a stray
  `git init` in a subfolder silently breaks `git add -A` of the parent ("does not have a commit
  checked out").
- Measured (synthetic, 50 000 blocks, 22 MB XML): build 0.5 s, index 1.2 MB, reopen 50 ms,
  random 40-block window worst 30 ms, consecutive ~2 ms. Real Hebrew docx (250 KB): cold open
  120 ms, cached 9 ms, 30-block windows 6–34 ms.

## 2026-10-28 — policy, numbering, stream-based core

- **Indexing only pays above ~8 MB of body.** The one-pass open (scan + keep the inflated body)
  runs at ~40 MB/s; below 8 MB that is ≤ 200 ms and beats building, writing and loading a
  sidecar. Default threshold set there; a cached sidecar is still used below it.
- **List numbers must be counted in the same pass that finds the blocks.** Storing the finished
  label per block (string table) is simpler than storing counters and re-formatting: the label
  needs the whole counter vector for `%1.%2` patterns anyway.
- **`IsOn(null)` strikes twice.** Same class of bug would hit `w:lvlOverride`/`w:start` parsing
  — every "attribute present?" check is explicit now.
- **A stale test fixture hides a regression.** The 50k synthetic docx was reused from disk and
  had no numbering; the "lacks list marker" failures were the fixture, not the code. Fixture
  file names now carry a version suffix.
- **net48 has no `EnumerationOptions`.** Folder walks that must skip inaccessible directories
  need a hand-rolled stack walk when the library multi-targets.
- **WASM readiness is mostly about entry points.** Once the documents take a `Stream` and the
  index serialises to a `Stream`, nothing else in the core cares about files; the workload
  install is the remaining blocker.

## 2026-10-28 — real big files (found through the KitveiHakodesh service's local-file index)

- **The service index has paths, not sizes.** Listing the largest Word files = read the Lucene
  index read-only (`DirectoryReader` over `%LOCALAPPDATA%\KleiKodesh\KitveiHakodeshService\filesystemindex`,
  stored field `path`) and `FileInfo` each hit. 5,667 Word files on this laptop; a full-drive
  `Get-ChildItem -Recurse` never finished.
- Measured on real files: 40 MB `.doc` (107k paragraphs) cold 445 ms / reopen 175 ms / windows
  3–100 ms; 12 MB `.docx` with an **87 MB body** (123k blocks) index 5 s once, reopen 420 ms,
  windows 7–60 ms. Heap stays flat.
- **Block size, not body size, drives render cost.** A 15 MB docx with only 64 blocks (7 MB of
  drawing XML) takes 165–260 ms per window because each block's XML is parsed whole. Policy by
  body size alone misjudges such files; a per-block byte size is already in the index
  (start offsets) — a "largest block" signal should feed the decision and the renderer should
  skip `w:drawing` subtrees before parsing.
- `.doc` paragraphs: ~40 % of sampled blocks had no visible text (empty paragraphs / cell marks).
  Expected for table-heavy halachic compilations; reassembling `.doc` tables would fold those.
- OneDrive placeholder files throw "cloud file provider is not running" — surface as a clear
  "file is not downloaded" message rather than a failure.

## 2026-10-28 — live rig (C# localhost + Vite + the app's WindowedScroller)

- **Screenshots are out; the rig is the truth.** `vue-demo` runs the app's own `WindowedScroller`
  over `/api/documents/{id}/blocks`, Playwright reads `__wordDemo.state()` (rendered range,
  first visible, cache size, last fetch) and the console. First live run found what no harness
  or screenshot had: a jump into a run of empty `.doc` paragraphs (cell marks → zero-height
  rows) lands ~9 rows early (`scrollToIndex(104608)` → firstVisible 104599). Empty blocks need a
  minimum height in the row, or the `.doc` reader should fold cell-mark-only paragraphs.
- Live numbers through the browser: 40 MB `.doc` reopen 92 ms server / 630 ms wall (headings 250
  ms, weights 50 ms); 87 MB-body `.docx` reopen 710 ms server / 2.1 s wall — headings (1 s, reads
  every heading block) and the 123k-int weights array are now the biggest costs, not the index.
  Both belong in the index (heading text at scan time; weights as a binary endpoint or omitted).
- Block round trips are 15–90 ms, render 4–70 ms; the scroller keeps 36–105 rows mounted and the
  block cache stays in the low hundreds. Server heap 5–17 MB after GC with a document open.
- Playwright in a side project must pin the app's version (1.59.1) — its browsers are already in
  `%LOCALAPPDATA%\ms-playwright`; a newer package wants a download. Vite binds `localhost`, not
  `127.0.0.1`, and its ready line carries ANSI codes — don't grep for `Local:`.

## 2026-10-28 — notes, formatting audit, text-first open

- **Audit before implementing.** Streaming every part / every FKP run and counting unhandled
  constructs turned "full coverage" from guesswork into a 42-item (.docx) / ~80-item (.doc) list;
  most of it was pagination/proofing to ignore on purpose. Both now read 0 on the samples.
- **A desynced grpprl shows up as garbage opcodes** (0x0000, 0xFFFF, 0xD9D9…). The cause was
  `sprmTDefTable`'s 2-byte cb, which counts the operand PLUS ONE. Every sprm after it in a table
  row's PAPX was being misread — widths, borders, shading, all of it.
- **FIB arrays are longer than 0x200 bytes.** fcPlcfendRef/Txt are FibRgFcLcb97 entries 46/47
  (offset 0x212+); always bound by the file's own cbRgFcLcb.
- **.doc table rows must be one block.** Cell-mark paragraphs as rows produced runs of empty,
  zero-height rows the windowed scroller could not land on (jumps 9 rows early). Rows are now
  detected at index time (PAPX sprmPFInTable / sprmPFTtp) and rendered as one `<tr>`.
- **Notes ride with their block.** Delivering each block's note bodies in the same response keeps
  the notes pane exact for the visible text with no extra requests; numbering is index-time.
- **Text first.** Mounting the scroller before headings/weights and sending weights as raw Int32
  (not JSON) took reopen-to-text to 74 ms (.doc) / 147 ms (.docx 87 MB body) in the browser.
- **Drawing XML is skipped before parsing** (byte-level strip of w:drawing / w:pict / w:object):
  a drawing-heavy block no longer costs its DrawingML in XElement parsing.

## 2026-10-28 — notes streamed like the body

- **"Small part" is an assumption, not a fact.** footnotes.xml was 330 KB in the sample, so loading
  it whole looked harmless — but commentary-style seforim can have notes bigger than the text.
  The notes parts now get the same treatment as document.xml: scanned once (id → byte range),
  checkpointed, read one note at a time. Proven on a 113 MB footnotes part: heap +5 MB at open.
- **The policy must weigh every part a reader inflates**, not just document.xml — otherwise a
  small body with huge notes is opened "in memory" and inflates the notes whole.
- One package stream is shared by the block and note readers; their views re-seat the file
  position on every read, but concurrent requests still need a lock around rendering.

## 2026-10-28 — corpus audit over the whole laptop

- **Coverage is measured over every Word file on the machine** (5,355: 1,850 .docx, 3,339 .doc),
  listed from the KitveiHakodesh service's file index. First pass: 248 files with paragraph
  borders, 50 with text boxes (their text was being dropped), ~400 .doc with border sprms; 3 crashes.
  After the fixes: 0 unhandled in both formats (bar one revision construct, ignored on purpose), 0 crashes.
- **Drawings nest.** A picture inside a text box inside a shape: the drawing stripper's "these
  don't nest, first close tag wins" assumption broke the XML of such blocks. Matching is depth-aware
  now, and text boxes inside drawings are kept (their text is document text).
- **Table styles layer under paragraph styles** (defaults → table style → paragraph style →
  direct); cell margins / borders come from the table style first, the table's own tblPr last.
- **A .doc can have junk before its Pcdt, or no Clx at all** (non-complex file: text is one
  contiguous run from fcMin). Scanning forward for a plausible Pcdt and the contiguous fallback,
  as LibreOffice does, opened the last failing file.
- 145 files could not even be read (OneDrive placeholders / locked files): an OS state, not a
  parser bug — report it as "file not available", never as a format failure.

## 2026-10-28 — first-open profile: the scanner, not the inflater

- `--profile-index` on the 87 MB body (machine shared with two agent builds, so ±30 %): our
  inflater alone 0.5–0.9 s (100–170 MB/s), .NET's zlib 0.12–0.2 s (500–700 MB/s), the
  byte-level body scanner alone 1.8–2.5 s. **The scanner was the bottleneck**, at ~300 ns per
  tag: 4–6 state-machine iterations and a string allocation per tag.
- Fixes: text skipped with a vectorised `IndexOf('<')`, tag names compared as bytes against the
  dozen that matter, and a whole-tag fast path (one `IndexOf('>')` per tag, quote-parity check,
  fallback to the state machine for comments / CDATA / chunk-edge tags). Scanner now ~0.9–1.1 s.
- Inflater: 7-byte refills, mask instead of modulo, bulk + chunk-doubling match copies took it
  from ~35 to ~100+ MB/s. zlib is still 4–5× faster; a progressive first open (text before the
  index finishes) matters more than closing that gap, since reopen already reads no body.
## 2026-10-28 — theme fonts and colors

- **Word's Office theme has an empty `a:cs` face.** `cstheme="minorBidi"` only yields a Hebrew font
  through the supplemental `a:font script="Hebr"` entry, picked by `settings.xml`
  `w:themeFontLang/@bidi` (he-IL). Resolving `minorBidi` to `a:cs` alone — the obvious reading of
  the spec — gives "" and Hebrew falls back to Calibri. LibreOffice does the supplemental lookup
  first (ThemeHandler.cxx); so do we.
- **The spec's tint/shade formula is an image.** Every HTML rendering of ECMA-376 §17.3.2.6 loses
  it; the worked examples (C0504D tint 99 → D99694) pin it down as a per-component linear blend
  toward white / black. Verify formulas against the examples, not the prose.
- **Theme vs explicit value is spelled out per attribute** — theme wins for fonts and colors alike
  ("shall be ignored" / "is ignored"). LibreOffice still uses the explicit `val` for the character
  color (and keeps the theme reference beside it), because Word writes the precomputed value; we
  follow the spec when a theme part exists and fall back to `val` when it does not.

## 2026-10-28 — .doc list labels and fast-saved Prm

- **`lcbPlfLst` lies by design.** The LVL array that gives every list its levels follows the PlfLst
  but is not counted by its lcb; its size is only known by walking it (one LVL per simple list,
  nine otherwise, each with variable grpprls and an xst). Reading "offset .. offset + lcb" gets the
  LSTFs and nothing else.
- **A .doc list placeholder is a character whose value is the level.** The xst holds the number
  text with 16-bit level indexes at the offsets `rgbxchNums` names (one-based); there is no `%1`
  syntax. Bullets store the symbol-font code as 0xF0xx in the first char.
- **The .doc sample is 78 % list paragraphs** (siman / seif numbering), the .docx twin 81 % — so
  list labels are not a nicety for halachic compilations, they are most of the visible structure.
  Interning the labels (536 distinct for 83k items) keeps the index small; the .docx index still
  stores one string per item.
- **Counting lists in the index pass costs nothing measurable** (cold open 1.6–1.9 s with or
  without; the PAPX lookup per paragraph was already there for headings and table rows).
- **`git checkout -- <file>` to undo a one-line experiment undoes the whole file.** Lost three
  edits that way; use a targeted revert (sed back, or Edit) when the file carries uncommitted work.
- Prm0 isprm → sprm: the spec names the sprms (§2.9.215) but not their opcodes; each name was
  resolved against §2.6.1/§2.6.2 and cross-checked with LibreOffice `ww8scan.cxx` `aSprmId`
  (which uses sprmPJc80 0x2403 where the spec names sprmPJc 0x2461 — both are handled alike here).

## 2026-10-28 — every sprm opcode checked against sprmids.hxx

- After the 0x4845 slip, all 70 .doc opcodes the renderer interprets were looked up in LibreOffice's
  sw/source/filter/ww8/sprmids.hxx. Two more were wrong, both written from memory:
  0x0868 is CFUsePgsuSettings (we hid the text — 7,399 runs in 34 corpus files), web-hidden is 0x0811;
  0x245B is PFDyaBeforeAuto, contextual spacing is 0x246D. The other 68 matched.
- Lesson kept in CLAUDE.md: an opcode table is looked up, never recalled.

## 2026-10-28 — "why not zlib?" answered with measurements

- .NET's DeflateStream (zlib-ng since .NET 9) cannot checkpoint or resume: no inflatePrime /
  inflateSetDictionary / Z_BLOCK in the public API, and no proposal to add them was found.
- ZLibDotNet 0.1.1 (managed zlib 1.3.1 port, zlib license, dormant since 2024-03) has all three
  APIs and resumes correctly — but **fails with "invalid bit length repeat" on our real
  document.xml** and on zlib levels 1/6/9 output (only .NET "Fastest" output decodes), and is at best
  1–1.5× our inflater, slower on random reads. Rejected. Evaluation code kept on branch
  work/zlib-evaluation (b70a54e), not merged.
- Measured on the 91.6 MB XML: ours ~225–305 MB/s, .NET zlib ~830 MB/s, random 64 KB read ~2.2 ms.
  The path forward is our own inflater rebuilt on zlib's inflate_fast ideas (combined
  length/distance table entries, fewer bounds checks), one managed code path for every target.

## 2026-10-28 — OpenDocument text

- **A LibreOffice conversion of a Word file carries every Word list definition as a list style**:
  the sample's styles.xml is 15 MB, 14.5 MB of it 3058 `text:list-style`s. List styles are only
  needed while counting labels, so the index keeps a reduced style table (handled attributes only);
  reopen went from ~830 ms to ~150 ms.
- **ODF lists number the first paragraph of an item only**, and the restart / continue rules live in
  the importer (XMLTextListBlockContext.cxx), not in the element alone — continue-numbering looks at
  the *last processed list* and its style.
- **Footnote "start-value" is an offset** in LibreOffice's importer (`StartAt`); whether the first
  note shows offset+1 was not verified — the citation text the producer wrote is shown instead.
- Converting the 12 MB sample with headless LibreOffice took ~7 minutes; the converted file is
  cached in TestOutput (gitignored) and reused while newer than its source.
## 2026-10-28 — coexisting with Word

- `File.OpenRead` / `FileShare.Read` deny other writers: with a document open in the reader, Word
  would open the file read-only or fail to save. Word saves by writing a temp file and replacing
  the original, so delete/rename must be shared too: every open is now `FileShare.ReadWrite |
  FileShare.Delete`, through one helper.
- Index-mode documents used to keep the file open for their whole life. Now the handle exists only
  while a window is read (released after every render) — measured cost: none visible.
- After Word saves, the old index's offsets point into a different file: rendering on would show
  wrong text silently. Renders now check size + write time first (microseconds) and throw
  `WordDocumentSourceChangedException`; the dev server answers 409 and the demo reopens in place.
  An in-memory .docx keeps showing the version it read; it still reports the change.
- A build in progress keeps its handle (shared) — if Word saves mid-build, the handle keeps reading
  the old file object, and the saved index fails its size/time check on the next open (re-index).
## 2026-10-28 - on-demand index for the first open

- **The scan is resumable for free.** The scanner was already chunk-fed and the inflater already
  pauses between symbols, so "index on demand" is a pull loop in the reader's thread, not a
  background pass. Checkpoints depend only on deflate block boundaries and output offsets, never on
  read sizes, so the pulled index is byte-identical to the one-go build.
- **A process-cold first render costs ~300-400 ms of JIT** (zip, XmlReader, the renderer) on top of
  the scan. Timings in the harness are taken after a small warm-up file; a real host is long-lived.
- **Heap "bounded" means "no more than a sidecar reopen".** A 1M-block index itself is ~45 MB of
  managed arrays/strings; comparing against 1/8 of the body was the wrong yardstick.
- Worktrees need `..\SeekableDeflate` next to them since the split: a junction
  `FastDocView-work\SeekableDeflate -> ..\SeekableDeflate` makes them build.

## 2026-10-28 — on-demand index, live-checked

- A cold first open of the 87 MB-body sample shows text after ~0.26 s in the browser (server
  ~0.07 s) with ~440 of 123,007 blocks known; a jump to the middle pulls the scan there (~1.8 s);
  reaching the end completes and saves the index (identical to a full build).
- The live check caught what the harness could not: a jump to the *estimated* last row completed
  the index, the real count shrank (154,146 → 123,007), and the scroller mounted an empty window
  past the new end — a blank screen. Cause in the scroller's landing: its window was computed from
  the count before the rows were fetched. `landAt` now re-checks after the fetch and re-lands on the
  new last row. The app's own WindowedScroller has the same latent race when a count shrinks mid-landing.

## 2026-10-28 — plain text and web archives

- **A .txt can be 4.6 GB** (a corpus file in the machine's index): one raw-byte pass at ~800 MB/s
  indexes it in 5.7 s; reopen 0.1 s. Short tag-dense lines are the slow case (~120 MB/s).
- **Scanner and renderer must agree on what a tag is** — limits counted in the same units (code units,
  not bytes), an abandoned '<' re-scanned from the next unit, comment caps on both sides. The review
  found five ways they disagreed; each one shifts every later block's reopened stack.
- **Sanitising needs entity decoding**: `java&#115;cript:` is a working link after the browser decodes it.
- **Transfer-encoded HTML needs no decoder snapshot** when block starts are mapped to token starts:
  quoted-printable has no state across tokens, base64 only a 4-character alignment (encoded offset + skip).
- `UnicodeEncoding(bigEndian, byteOrderMark: false).GetPreamble()` is empty: a fixture "with BOM" had none.
## 2026-10-28 — RTF reader

- **The group-state stack is the whole resume point.** RTF has no random access of its own, but every
  property lives in the group state, so "state at block start" = the stack (plus the current row
  definition and three open-context depths). Stored as raw structs and interned, it costs almost
  nothing: real files have a handful of distinct stacks.
- **Sources disagree on `\highlightN`**: the RTF 1.5 spec gives a fixed 16-color palette, LibreOffice's
  importer reads it as a color-table index, LibreOffice's own exporter writes the palette number
  (`TransColToIco`). Spec + exporter win.
- **`\qr` is the start side of a Hebrew paragraph** — not stated anywhere we could read; the corpus
  settles it (2,147 `\rtlpar\qr` vs 3 `\rtlpar\ql`).
- **RichEdit Hebrew has no `\rtlch`**: font and size come only via `\f`/`\fs` (Latin slot), so a strict
  "Hebrew uses the complex-script slot" rule renders it in the default 12 pt. The complex slot wins
  only when it was set since `\plain`.
- **Hebrew text is a run of `\'hh` escapes**: handling them one token at a time halved the parser's
  speed on the real files; gathering the run in one go fixed it.
- The RTF 1.9.1 spec download is NetFree-blocked; the 1.5 spec (biblioscape mirror) plus LibreOffice's
  rtftok sources (raw.githubusercontent.com works) covered everything implemented.
- Tooling trap: the file-writing tool turns a backslash-u followed by four hex digits into that
  character — RTF test strings like `\uN` with a 4-digit N silently became other characters. Write
  such strings with escaped backslashes or check with `grep -P "[^\x00-\x7F]"` after writing.
- Corpus files on OneDrive can be placeholders: opening succeeds, the first read throws "The cloud
  file provider is not running". The corpus pass counts them as unreadable, not as crashes.
- **Notepad++'s uchardet is not uchardet** (2026-10-28): it bundles an old Mozilla-derived copy
  (an update to freedesktop 0.0.6 was reverted) whose multi-byte probers ignore eError, and its name
  mapping silently drops KOI8-R, EUC-JP and ISO-2022-*. Parity means porting that copy; the
  only trustworthy check was compiling it with MSVC as an oracle (TextEncodingDetection/tools).
- IsTextUnicode with only IS_TEXT_UNICODE_STATISTICS is undocumented arithmetic; ReactOS's
  RtlIsTextUnicode (3 x high-byte variation < low-byte variation, first 256 units) matched Win32 on
  22,628 inputs.

## 2026-10-28 — third-party corpus (LibreOffice / POI / Tika, 4,971 files)

- **ODF mimetype is looked up by name**: 15 real .odt/.ott deflate it or store it late; LibreOffice
  (ZipPackage::parseManifest) does no position/compression check and falls back to the manifest root.
- **.docx part names come from relationships** (_rels/.rels → main part → its rels), not word/... names.
- **Every FIB (fc, lcb) is untrusted**: range-check against the stream, truncate PLCs at the first
  unsorted CP, clamp FKP crun to what fits the page (all as LibreOffice ww8scan.cxx does). Raw
  Overflow/IndexOutOfRange exceptions were all unchecked FIB values.
- **LibreOffice's CVE-*/EDB-* test files are RC4-encrypted (key "CVE")** by its filters-test harness —
  not documents as stored; they show up as Unknown.
- The corpus pass now fails on any raw exception type; `--corpus-sample 300` is the quick run.

## 2026-10-28 — malformed XML

- **LibreOffice does not recover malformed XML.** fastparser runs libxml2 without
  XML_PARSE_RECOVER; the first fatal error stops all events. A broken .docx opens only after the
  user approves the repair prompt, and then holds what preceded the error; a broken ODF
  content/styles part never opens. LibreOffice's own tests assert both (testMathMalformedXml,
  testForcepoint108). "Open it like LibreOffice" = keep the content before the first error.
- **`<!DOCTYPE … [ … ]>` in a .docx part** (apache-poi ExternalEntityInText.docx) broke the byte
  scanner: "<!" was taken for a comment waiting for "-->". Its internal subset can hold '>' and ']'
  inside literals and comments.

## 2026-10-28/29 - Word fidelity (checked in Word 16)

- **Toggle properties are not what ECMA-376 says**: inside one basedOn chain Word takes the last value (MS-OI29500
  says so for paragraph styles; character styles behave the same), and only the table / paragraph / character style
  results XOR. Bold docDefaults stays on whatever the styles do.
- **Word picks the cs property set by the run's w:rtl / w:cs, not by the characters**: Hebrew letters in a run
  without w:rtl draw with the ascii font, sz and b - even in a bidi paragraph. CJK characters do switch to eastAsia.
- A bare `<w:u/>` (no w:val) draws no underline. Word leaves the spaces that end a paragraph un-underlined, but
  underlines spaces between words and tabs.
- hebrew1 numbering has no geresh / gershayim and wraps after 392 (500 -> kuf-chet).
- Easy Word checks: build the .docx with a small zip script, read properties through COM
  (Range.Bold / BoldBi / ListFormat.ListString) or export to PDF and read fonts / underline rectangles with PyMuPDF.
  A Word COM call can hang on a dialog: run it with a timeout and kill by PID.
- **Speed trap**: one object per list paragraph in the index made the first garbage collection after an open land in
  the first window (27-45 ms instead of ~5). Index tables must be arrays of structs / strings, not object graphs.
- NetFree blocks API traffic that carries some Hebrew text: keep tool output ASCII (filter test output, use \uXXXX in
  code and tests).

## 2026-10-29 - comparison against LibreOffice's PDF

- **Word COM cannot paginate a 3,900-page .doc in a few minutes** (ComputeStatistics / page-range export ran
  15 minutes and was killed). LibreOffice headless converts it in ~19 minutes once, then every comparison reuses the PDF.
- **A first soffice run with a new profile exits early** (profile set-up restarts the process): the first conversion
  "finished" in 11 s without a PDF. Run it again; and two soffice calls on one profile queue behind each other.
- **MuPDF splits an RTL visual line into pieces** at direction changes; merge pieces by vertical band before reading
  line edges, but match text by the pieces (merged text order is not reliable).
- **Line-edge heuristics need the paragraph's own median edges**: hanging list labels and first-line indents move
  the extremes; a page-wide column from the most frequent outer edge (3 pt buckets) survives headers and labels.
- **LibreOffice is not a safe reference for the whole .doc sample**: from ~page 1900 it draws no underline, bold or
  list label at all. Count drawings per sampled page; a document-wide cliff marks the reference, not us.
- **"Dominant run" must be counted by letters across text nodes**, not the longest node: a short bold lead-in in one
  node beat a regular body split over many nodes.
- **Physical vs logical is per sprm, not per paragraph**: Word writes both sprmPJc80 and sprmPJc (agreeing), but the
  80 indents alone are common; a "left" indent in an RTL paragraph is the end side.
- **`dir` on an inline element is an isolate** (HTML's UA style sheet): fine for a single run, wrong for a sequence of
  RTL runs inside an LTR paragraph - each becomes its own neutral island in LTR order. `unicode-bidi:embed` with
  `direction:rtl` behaves like RLE..PDF and matches Word's run-level rtl.

## 2026-10-29 - list indents against LibreOffice's PDF

- **A PDF has no column**: the edge-histogram estimate was off by ~3 pt per page, enough to call every list label wrong.
  Compare per page after removing the median start-side shift; then the real classes stand out.
- **A zero-width inline-flex label wraps per character** unless it is nowrap - two-line labels doubled the line height.
  Its flex items are blockified, so a measuring script that looks for block leaves must skip the label.
- **Right-aligned labels are common in Hebrew lists** (.doc LVL jc 2, RTF \leveljc2): the label ends at the first-line
  position and reaches towards the start side. LibreOffice reads \leveljc and ignores \leveljcn.
- **sprmPChgTabs is not sprmPChgTabsPapx**: rgdxaClose follows rgdxaDel (ww8scan.cxx GetSprmTailLen), even though
  LibreOffice's Read_Tab reads both alike.
- **Word's auto line spacing counts single lines, not ems**: 12 pt text at line=240 is 13.8 pt apart.
- The file-writing path through a bash heredoc eats one level of backslashes: write edit scripts with the Write tool.

## 2026-11-03 - compact-sidecar speed work: measure with the tiered JIT off

- **A throughput number from a fresh process is a tier-0 number.** The "managed inflater at 95 MB/s"
  of 2026-11-02 was the same loop that runs at ~400 MB/s once promoted; with
  `DOTNET_TieredCompilation=0` old and new inflaters are on par. Hot loops that must be fast in a
  short-lived process (a reopen's first windows) get `[MethodImpl(AggressiveOptimization)]`;
  before/after claims are taken with tiering off, best of N, A/B alternated in the same minute.
- **A ring that restarts on a miss misses forever.** After one non-contiguous read the ring never
  covered the next window's start again, and every window re-inflated from a checkpoint. Count
  the misses (one `Console.Error` line per miss) before optimising the hit path.
- A shared worktree with another agent's half-written files breaks the build at random moments;
  measurements of "base" need their own worktree pinned to the base commit (and the sibling
  SeekableDeflate pinned too - the symlinked one follows master).

## 2026-11-03 - Markup compact index: the .txt scanner is not chunk-agnostic

`MarkupBlockScanner` in Lines mode decides "watch for a split space" once per text run: a run that starts before the
64 KB mark is skipped vectorised past it, so where a line over 64 KB splits depends on where the fed pieces begin.
A span rescan that fed different pieces would find different blocks. Fix: the pass and every rescan feed the same
fixed pieces (detection sample, then 64 KB), and anchors sit only at piece boundaries. MHTML's Elements mode has no
such rule and is fed in any pieces. (Also: a shared scratchpad helper script was overwritten by a concurrent session
mid-run, so a "byte-identical" compare once ran the old binary - name helpers per task and check the sizes printed.)


## 2026-11-03 - Markup compact index: a single first-window timing is mostly JIT

The v6 report's "first window" (one call per process) read 4.7 ms before and 22 ms after on MHTML base64, but the base
build itself showed 22.5 ms on that first call in another run: with TieredCompilation=0 the first call pays the JIT of
the whole decode + scan path. Best of N fresh reopens in one process showed the real change (0.85 -> 3.5 ms): a span
rescan scanned all 64 KB on first touch. Rescans now stop at the asked-for block. Measure first windows as best of N
reopens, never one call.

## 2026-11-03 - MHTML: Internet Explorer nests multipart/alternative in multipart/related

IE 8 "Web Archive, single file" can write `multipart/related; type="multipart/alternative"` whose first part is a
multipart/alternative (own boundary) holding text/plain and text/html (RFC 2046 §5.1.1 allows nesting; §5.1.4 orders
alternatives plainest first). Taking only top-level parts found no text/html. The container now follows nested
boundaries. Tika's testUserDefinedCharset.mhtml has that structure but is cut off after the html part's headers
(621 bytes, empty body, no close delimiters): it now fails with "no <body>", which is right - there is no document.

## 2026-11-03: the stylesheet never reached the app

Every rule of `WordDocumentHtmlStylesheet` is `.word-document ...`, and the app page injected it inside `@scope` but no
element carried that class - so list labels were inline spans (their min-width did nothing: "no space after the
number"), tables had no collapse / borders, paragraphs browser margins. Unit checks on HTML strings could not see it;
only a computed-style check in the live page did (`display` of `.list-marker`). Check computed styles, not markup.

- 2026-11-03: the attribute `data-word-picture` contains the text "word-picture" - count `class="word-picture"` in
  tests. LibreOffice's .doc export overflows PICF mx (16 bits) when a tiny bitmap is shown large; a PICF that looks wrong
  may be the writer's bug, not the parser's. The vue-demo stubs serviceClient: every new export the app's fastDocViewApi
  imports must exist in serviceClientDemoStub.ts or the demo page does not load.

## 2026-11-03: a file pending delete is access denied, not in use

On NTFS (Windows 10 1809+) `File.Delete` is a POSIX delete: the name goes at once even while others hold the file, and
a later open is FileNotFound. But when POSIX delete is not used (other file systems, delete-on-close, some filter
drivers) the name stays until the last handle closes, and opening, deleting or renaming onto it fails with
ERROR_ACCESS_DENIED -> `UnauthorizedAccessException`. Code that treats only `IOException` as "busy" lets it through.
Reproduce: hold a handle with `FileShare.Delete`, open and close a `FileOptions.DeleteOnClose` handle beside it.

## 2026-11-03: random-window timings: median and p95, not the worst

"Worst of 40 windows under 500 ms" failed at 787-1640 ms under idle priority on a loaded machine - also on d40cbde (the
commit before the day's work), A/B in the same minutes: base worst 88 / 103 / 1640 ms, head 45 / 82 / 133 ms. One
window that loses the CPU decides a worst-of-N check. `WindowTimings` checks the median (a real slowdown moves every
window) and the p95 (a slow path hit by more than one window in twenty); the worst is printed only.

- **2026-11-03, shapes:** text inside a drawn shape must not reuse the plain `.text-box` class alone - the stylesheet gives
  `.text-box` a margin and a border (the frame for boxes without a placement), which shifted every group text box by 2pt in
  the live rig while the harness strings looked right. Measuring boxes in the DOM caught it; inline `margin:0;border:0`.
- **2026-11-03, shapes:** LibreOffice maps DrawingML tx1 / bg1 straight to dk1 / lt1 (color.cxx), unlike w:themeColor,
  which goes through w:clrSchemeMapping; the two theme lookups stay separate methods.
- **2026-11-03, drawing details:** a:prstClr names are not CSS names: DrawingML dkGray is A9A9A9 (LibreOffice
  constDmlColors), and "dkgray" is no CSS colour at all, so passing the name through drew nothing. Guide names are looked up
  after the built-ins (l t r b w h hc vc ...), so a guide called "b" is the shape's height; a test fixture that used it
  proved the lookup order, not the formula. arcTo stAng / swAng are angles on the ellipse, not its parameter (LibreOffice
  lcl_getNormalizedCircleAngleRad); the earlier parametric reading put 45-degree arcs on 2:1 ellipses off the 45-degree ray.
  A theme a:ln without its own fill draws no line (getActualLineProperties) - fixtures need the solidFill phClr Word writes.


## 2026-11-04: Word fields - what Word 16 really does

- Word marks form fields \fldpriv in RTF (fPrivateResult in .doc): a "private result" rule that hides results must not
  hide the checkbox / drop-down Word draws from the code.
- A .doc form field's 0x01 carries sprmCFData, which the picture reader takes as "an object, no picture"; the FFData
  location must be read regardless (DocBinaryParagraphHtmlRenderer.DataLocationAt).
- Field hebrew2 is not list hebrew2: 23 → תא, 45 → תתא (one ת per full 22). Field hebrew1 stops at 392 with an error.
- A formula's default precision is max(2, decimals written in it): = 1/3 → 0.33 but = 0.001 → 0.001.
- MACROBUTTON keeps the code's trailing space; GOTOBUTTON shows only the first word unless quoted.
- Error and DollarText strings follow Word's UI language (Hebrew on the dev machine); day / month names follow the
  system's regional settings, not the text's language.
- The harness's minimal .docx packages open in our readers but Word calls them damaged: build Word fixtures with Word
  itself (test-data/word-fields/make-fields-fixtures.ps1), not by converting the harness's files.
- Old harness checks used PAGE as "a field with a result": page fields are placeholders now, so such fixtures use AUTHOR.

## 2026-11-05: the gap after a Torat Emet heading was a pseudo-element, not a blank block

- The app's page styles give `.text-line::after` a zero-width space. A `.text-line` that holds a block-level `h1`-`h4` got an anonymous line after it: about 25 css px
  (one line-height), the same for every level. Dropping the blank blocks (658e68c) could not remove it. Measure heading bottom -> next block top with
  `playwright/toratEmetGapCheck.mjs` (it lists every contributor); the wrapper's height was far larger than its heading's.
- Corpus: 1,246 books have a title and a later section heading; 416 have plain short lines between them, 603 distinct texts, 523 of them in one book only.
  47 texts occur in 3 or more books (the notes list). Many are credits ("Rav X shlita"), not remarks about the book.

## 2026-11-16: Word's XML formats and malformed ODT

- Word 2016 still saves both: SaveAs2 FileFormat 19 = Flat OPC ("Word XML Document", pkg:package), 11 = Word 2003 XML.
  Flat OPC parts carry their own namespace declarations, so a pkg:xmlData's inner bytes parse alone; binary parts are
  base64 with line breaks.
- Word 2003 XML writes `xml:space="preserve"` once, on the root: split into parts, every w:t needs its own or leading /
  trailing spaces vanish. The run fonts of complex-script text come from w:fonts/w:defaultFonts (docDefaults in .docx);
  without them a right-to-left run loses its font.
- The ODT body scanner never checked end-tag names: a mismatched end tag silently closed the wrong element and could end
  office:text early, dropping the rest of the body without any sign. Name hashes per frame catch it.

- 2026-11-17: Word's own .doc / .rtf of a chart disagrees with LibreOffice's reading of CHCHART3D's eye distance: Word saves
  c:perspective 30 as 30, LibreOffice treats it as its 0..100 scale (twice the OOXML angle). When LibreOffice and Word's own
  round trip disagree, the round trip wins. And the BIFF8 colours of an Office 2007+ chart are only palette approximations even
  in their RGB fields; the exact colours sit in the DrawingML future records (0x08A4 / 0x08A5 / 0x08A6).
## 2026-11-17 - Word 6/95 .doc: fExtChar makes every piece UTF-16

A Word 6/95 piece fc has no "compressed" bit. Whether the text is 8-bit or UTF-16 is one FIB flag for the whole file
(fExtChar, 0x1000 at 0x0A; LibreOffice ww8scan.cxx WW8Cp2Fc for nVersion < 8). Reading Bug51944.doc (wIdent 0xA699, a
far-east Word 95 save) as 8-bit showed every other byte as a NUL and cut words apart; the check is in Word6DocumentsTest.

## 2026-11-19 - Word 2003 XML: translate per block, not per file

A one-file XML format that needs translation can still be windowed: cut the body into its elements by bytes, translate
each element alone (XmlReader fragment with the root's namespaces, one XmlWriter whose root start tag is the part's
prefix) and checkpoint (file offset, translated offset) pairs like deflate. It only works when a block's output depends
on nothing before it: ids counted in document order (notes 1, 2, ...; relationships as met) had to become ids from the
block's offset and relationships fixed by the open pass. The open pass must not stop at every '<': a vectorized
sequence search per wanted tag (keeping each tag's next hit) reads 91 MB in about 100 ms. Python edits on CRLF files
read in text mode see '
' only - match on '
', then normalise the line ends.

SmartArt text fonts (2026-11-22): Word measures Hebrew in DrawingML text with the theme's supplemental script font
("Hebr", Arial in the Office theme) even when the theme's a:cs names another face (David gave 32 pt, Word 29 = Arial);
LibreOffice ignores the supplemental fonts there. A DrawingML line is hhea ascender - descender + line gap high, not the
win metrics (Times New Roman: 1.1499 vs 1.1074 em decides 29 vs 30 pt). Current Calibri has Hebrew glyphs, so "has the
glyph" alone can't pick the Hebrew face: the slot (complex script) decides first. A search-count check over node texts
must count a text inside a longer one too (two Hebrew node names shared a word).

SmartArt fonts, sixth round (2026-11-23): whole-point autofit sizes hide width changes - fixtures must be one long word
per node (width-limited) or several lines (height-limited), and each needs a "switch the step off, the size must move"
check, else it proves nothing (the first bold / Georgia / Arabic fixtures matched with and without the fix). Word's PDF
/BaseFont names show which face Word really used: Japanese was Yu Mincho from Office's cloud font cache even with the
theme's a:ea set, not the a:ea face. Georgia's GPOS kerns almost nothing; Bahnschrift kerns a lot. The Bash tool turns
backslash-u escapes in a command into real characters: write fixture sources with chr(92) + 'u' or a placeholder.

Shaping, seventh round (2026-11-24): HarfBuzz's x advances (uharfbuzz installed with pip --target into a scratch folder)
are a cheap exact oracle for shaped totals. Nirmala UI's Indic widths are the hmtx sums of the shaped glyphs except where
GPOS 'dist' moves them (Kannada below-base forms, Gujarati vowel signs) - same glyphs, different total, so compare glyph
ids before blaming the reordering. A reverse chaining rule can look ahead to glyphs no character sequence produces; search
with the shaper before building a fixture around one.

Sanitizer (2026-11-25): System.Net.WebUtility.HtmlDecode knows only the HTML 4 entity table and needs the ';' - a
browser decodes HTML5 named references (&colon; &Tab; &NewLine;) and unterminated numerics (&#58) in attribute values,
so "javascript&colon;x" passed the .txt / MHTML URL check as a scheme-less value and ran as javascript: in the page.
Any '&' left after decoding, before the path / query / fragment, now makes the URL unsafe. The --text check had been
failing on a stale style expectation, which hid that it never covered these forms.

## 2026-12-02 - an anchor rule that is only checked at piece ends can silently never hold

The .txt compact index took span anchors only between 64 KB pieces. For Torat Emet books whose scanner carries the current
line (rule tags), a piece end is almost never a line start, so most large books had a single anchor and every read
rescanned from the file start - correct output, no error, just 10-100x slower. Count anchors per file when changing the
span-point rule (anchors per MB is a cheap health check), and take the span point where the format breaks naturally (a block
start) rather than where the bytes happen to be cut.

## 2026-12-09 - "one pass" claims need a byte counter, and every per-block side read counts

Building IndexWithText (index + text in one read) the sample .docx looked fine until the cursors and the random-access
stream were counted separately: the on-demand search re-inflated every batch from a checkpoint (the builder had the bytes a
moment earlier), the batch that ended the scan was read again from the finished table, and the notes were inflated by the
index pass and again by the note reader. Each fix was small (keep the scan's last bytes; complete after the batch; hand a
note as the pass passes it), but none showed in timings alone - only `DocxEntryInflationCursor.ProcessBytesInflated` vs
`DeflateRandomAccessStream.ProcessBytesInflated` vs `WordDocumentFileStream.ProcessBytesRead` did. The same counters found
the hidden side reads: .odt computed fields parsed their block from the index (one random read per block with a field -
6x content.xml with a kept index), .txt span rescans re-read the file under the builder, .doc re-made its partial index per
batch (O(n^2) copies, the extra heap). Measure the live heap with forced collections (GetTotalMemory(true) sampled), not
GetTotalMemory(false): the latter is mostly garbage timing and swung 35-70 MB between identical runs.

- 2026-12-14, select-all bold (50k paragraphs): most of the time was the compact block table re-finding block starts by
  rescanning spans (the edit loop, the original buffer's starts, and the post-splice tree/index check), each a hidden second
  pass over the body. Block bounds now come from the piece tree's metadata; the original buffer and the check use the
  block starts the in-memory pass already holds; the shape memo's text-element regex is a hand matcher (fuzz-checked
  against the regex). Local median 95 -> 55 ms.
