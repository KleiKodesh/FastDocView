# Paged view: recommendation and design (research, 2026-11-30)

Status: designed 2026-11-30. **First implementation on branch `paged-view`**: the library data (PAGINATION-CONTRACT.md, all four formats) and the windowed paginator in `paged-view/` (NOTES.md "Paged view: the windowed paginator"). Since then the document is laid out whole in the background, positions only (§2.5, "What was built instead"). This is the design for a paged
view of .docx / .doc / .odt / .rtf next to today's windowed flow view.

Sources, in this folder:

- [research-pagedjs.md](research-pagedjs.md): Paged.js and its successor `pagedjs/fragmentainers`,
  read from source (pagedjs `bbdc751`, fragmentainers `171ad9d`) and from the issue tracker.
- [research-libreoffice-pagination.md](research-libreoffice-pagination.md): LibreOffice Writer's
  pagination rules, read from source (core `02771464241b`, 2026-11-30), with file:line for each.
- [research-chromium-multicol.md](research-chromium-multicol.md): experiments on Chromium
  158.0.8127.36 (multicol features, speed, RTL, nested sections, zoom, HarfBuzz). The scripts are
  in [experiments/](experiments/).

Labels: **[LO]** LibreOffice source, **[EXP]** measured by us, **[SRC]** Chromium or Paged.js
source, **[ISSUE]** from an issue tracker. **[MEM]** marks the few facts that come from memory and
were not checked; each one is also listed under Open questions.

---

## 0. Decisions made before this research, and corrections to them

| Decision (from the brief) | Result of the research |
|---|---|
| We compute pages ourselves; we do not use Paged.js | **Confirmed.** See §1. |
| The measurer is Chromium multicol: one column = one page, breaks read with getClientRects | **Confirmed and measured** [EXP]. It is about 1.0–1.6 ms per page, and Chromium's own widows, orphans and avoid rules apply. Two changes: write a Word page break as `break-before: column`, because Chromium ignores `break-before: page` inside multicol; and never use `column-span: all`. |
| Zoom is a PDF-style `transform: scale`, with no reflow | **Confirmed** [EXP]. Changing the transform costs 0–3 ms; changing CSS `zoom` costs about 300 ms on 345 pages. Measure in a box that has no transform, because rects come back scaled. Do not leave `will-change: transform` on, or zoomed text stays blurry. |
| Saved Word / LibreOffice page breaks are anchors | Still useful, but they are **our** idea. LibreOffice reads neither `w:lastRenderedPageBreak` nor `text:soft-page-break` on import, and never writes `lastRenderedPageBreak` [LO]. The index records neither today. |
| Footnotes: the body keeps at least 20% of the page (5% for Word documents) | **Correction: the 5% applies to .docx only.** LO ties it to `TAB_OVER_SPACING`, which only the .docx importer sets (WriterFilter.cxx:328). .doc and .rtf get 20%. The base is the page's print area inside the margins, not the paper (ftnfrm.cxx:2721-2724) [LO]. |
| The reference line moves with its footnote unless it is the first line | **Confirmed** (txtftn.cxx:796-931; the exception is at :867). Footnotes inside table cells never push their line [LO]. |
| Pagination rules come from LibreOffice source | Collected with citations in research-libreoffice-pagination.md. One surprise: **keep-with-next also stops the paragraph itself from splitting** (widorp.cxx:76-77). |
| The paged view is a separate module, joined to the flow view by calls only | The design keeps it separate (§2). |

---

## 1. Paged.js: use, adapt or reject?

**Reject it as a dependency or a fork. Take specific ideas.** Also follow and read
`pagedjs/fragmentainers` (MIT, Fred Chasen, v0.0.8, active in 2026), whose design is better.

Why not use it:

1. **It is sequential and cannot be windowed.** Each page needs the previous page's break token,
   and that token holds DOM cut out of the previous page (`overflow.js:18`, `layout.js:1716`).
   Every page stays in the DOM, and page numbers are CSS counters over all pages
   (`base.js:474`). Our rule is "windowed, always", so this is not compatible.
2. **Speed is poor and getting worse** [ISSUE]
   [pagedjs#247](https://github.com/pagedjs/pagedjs/issues/247): one test went from 100 ms on
   0.4.3 to 1759 ms on 0.5.0-beta.2 (8.8 s with flexbox), and it is still open. Tables with
   `avoid` hang in [#340](https://github.com/pagedjs/pagedjs/issues/340). Table rows are lost in
   [#351](https://github.com/pagedjs/pagedjs/issues/351).
3. **RTL is broken at the root.** With `dir=rtl` on the body only one page renders
   ([#25](https://github.com/pagedjs/pagedjs/issues/25), open since 2020;
   [#308](https://github.com/pagedjs/pagedjs/issues/308)). The code assumes the overflow column is
   on the right (`layout.js:1640-1655`). Hebrew is our main content.
4. **It models CSS Paged Media, not Word.** Word's rules (footnote body minimum, keep chains,
   columns per section, linked headers, odd/even section starts) would all have to go into hooks.
5. **Maintenance is uncertain.** The last release is 0.4.3 (2023-07); the beta is from 2024-10.
   Coko stopped funding it in 2025 and NLnet grants fund it now. A breaking "2.0" is planned. The
   license (MIT) is fine.

Ideas we take, with where each one is used in §2:

| Idea | Where it comes from | Used in |
|---|---|---|
| A multicol box with `column-fill: auto` as the overflow detector, so the browser applies widows, orphans and avoid | pagedjs `page.js:59-63`, `base.js:385-390` | §2.3, but many pages per pass instead of one box per page |
| A break token as **pure data** (block id, text offset, container state), never extracted DOM; strict equality | fragmentainers `BlockBreakToken` / `InlineBreakToken`; pagedjs' weak equality as a pitfall (`overflow.js:34`, #351) | §2.2 |
| `reflow(fromIndex)` with a convergence stop: re-paginate from a page and stop once a new token equals the old one | fragmentainers `docs/architecture.md` | §2.5, §2.6 |
| Binary search for the text offset where a line starts, with one reused Range and `getClientRects` | fragmentainers `measurement/line-box.js:359-405` (pagedjs instead scans word by word and letter by letter, `dom.js:811,851`, which is slow) | §2.3 |
| Break scoring (perfect < orphans/widows < avoid < last resort) with fallback to the best earlier break; cap any chain that cannot fit on one page | fragmentainers `fragmentation/break-scoring.js` | §2.4, only where Chromium does not already decide |
| Post-layout iteration with a cap (`MAX_POST_LAYOUT_ITERATIONS=3`) for space taken at the block end (footnotes) | fragmentainers architecture §3 | §2.7 |
| Styling for continued pieces: no first-line indent, no top margin, no list marker, no `::first-letter`; justify the last line of a paragraph cut mid-way | pagedjs `base.js:594-631,668` | §2.8 (mostly unnecessary there, because we clip instead of splitting the DOM) |
| Split the document into segments at forced breaks and named-page changes; measure each segment once | fragmentainers | §2.5 (our segments = forced page breaks and next-page section breaks) |
| Repeated table header made visible, column widths copied, breaks at rowspan boundaries | pagedjs `dom.js:470-500`, `layout.js:1365` | §2.9 |
| A zero-progress guard: every page takes at least one line or block | pagedjs and fragmentainers | §2.4 |

Pitfalls from Paged.js we must avoid: checking for overflow node by node; scanning rects word by
word; mixing style writes with geometry reads; adding or removing stylesheet rules during layout
(each one restyles everything); random UUIDs with `querySelector` lookups (use block indices and a
`Map`); waiting for images at each check (give images their size from the file's extents);
`line-height: normal`, which differs between device pixel ratios in Blink; recto/verso mirroring
and `/\w/` hyphenation, both of which assume Latin script.

Vivliostyle (only checked from memory [MEM]): a fuller paged-media engine, also sequential, with an
AGPL core. Not a candidate.

---

## 2. Design: our own page calculation

### 2.1 Module boundaries

```
FastDocView (C# library)                      vue-frontend
  index + RenderBlocks/RenderNotes  ──calls──▶  features/fast-doc-view/   (flow view, unchanged)
  + new page facts (§3)            ──calls──▶  features/paged-doc-view/  (new, own folder/stores)
                                                   PagedDocViewPage.vue
                                                   pagination/  (measurer, page index, footnotes,
                                                                 sections, fields) — plain TS, no Vue
```

- The paged view uses the same block API (`index`, `RenderBlocksForDisplay`,
  `RenderNotesForDisplay`, `Sections`, `NoteReferences`, `FindBookmark`) plus the new data
  listed in §3. It never imports from the flow view's folder. Shared CSS such as `.word-document`
  and the theme colours comes from the shared folder, as the book view already does.
- `pagination/` is framework-free TypeScript with one input interface (`BlockSource`: render
  blocks, render notes, sections, anchors) and one output (`PageIndex`). This lets the harness
  drive it with Playwright without the app.
- Everything the library adds is extra data. The flow view ignores it and does not change.

### 2.2 The page index (the only whole-document structure)

The page index follows the same rule as the block index: it holds counts and positions, never
content.

```ts
type PageStart = {            // pure data, compared field by field
  block: number;              // block index
  textOffset: number;         // UTF-16 offset into the block's rendered text (0 = block start)
  row?: number;               // for a .docx/.odt table block: the row index the page starts in
  noteCarry?: NoteCarry;      // a footnote continued from the previous page (note id + offset)
  section: number;            // index into the full section list (§3)
};
type PageEntry = {
  start: PageStart;
  geometry: number;           // index into a table of distinct page geometries
  kind: 'normal' | 'blank';   // a blank page added by an odd/even section start
  notes: NoteSpan[];          // footnotes (and continuations) on this page
  bodyHeightPx: number;       // the body height actually used for layout (after footnotes)
  numberLabel: string;        // the printed page number (restarts and format applied)
  exact: boolean;             // false = estimated or computed from an anchor, not yet confirmed
};
```

- The index costs a few dozen bytes per page, so about 1 MB for 20,000 pages. It may be persisted
  as a sidecar next to the index cache, keyed by file, renderer version, text width, page
  geometry and font set. A reopen then shows exact page numbers at once.
- Page N's first block and line are found by a binary search on `start`. A block and offset
  (from search, a bookmark or the flow view's position) map to a page the same way. This is also
  how the two views keep the reading position when switching.

### 2.3 The measurer

A hidden box in the same document as the display. It has no transform and is placed off screen
with `position: fixed; left: -100000px` (not `display: none`). It holds only the blocks being
measured.

```html
<div class="paged-measure word-document" dir="ltr"
     style="width: Wpx; height: Hpx; column-width: Wpx; column-gap: Gpx; column-fill: auto">
  <!-- one wrapper per section part; nested multicol for a columned section (§2.6) -->
  <div class="paged-measure-block" data-block="1234" dir="rtl"> …RenderBlocks html… </div>
  …
</div>
```

- `W` is the section's text width and `H` is the body height of the page (§2.7). The **outer box
  is always LTR**, so the column index is simply `round((rect.left - box.left) / (W + G))`; each
  block keeps its own `dir`. RTL containers also work [EXP] (the column order reverses and break
  offsets are the same), but LTR keeps the arithmetic simple and avoids the class of bug Paged.js
  has. Columned *sections* inside use their own direction (§2.6).
- **Many pages per pass.** Append the blocks for about 20–40 pages (counted from
  `EstimatedTextLength` and a calibrated characters-per-page figure), run layout once, then read:
  - `getClientRects()` on every block (about 2 µs per block [EXP]). The column of the first and
    last rect tells which pages the block is on.
  - For each block split across columns: the text offset at the column boundary, found by binary
    search with one reused Range (about 50 µs per split [EXP]). For a table block, the row
    instead: the first `tr` whose rect is in the next column.
  - Do every write before any read, so there is one forced layout per pass.
- The last column of a pass is not trusted (its content may continue). The next pass starts at
  the block holding the last trusted page's end. Passes overlap by one block, never by pages.
- **Why this way and not a tall box with JS page filling:** a single tall box was 14–30% faster,
  but it disagreed with Chromium on 11 of 36 page starts [EXP]. Rects sit about 1 px off, margins
  are cut at breaks, and positions are fractional. Multicol also gives us orphans, widows,
  `break-inside: avoid`, row splitting and image moves for free [EXP].
- Budget: 1.0–1.6 ms per page for layout [EXP], plus the library's render cost of about 0.13 ms
  per block when reading sequentially (full sequential render of the 123,007-block .docx sample:
  ~16.4 s, NOTES.md:97). A 20-page window is about 20–35 ms. A 123,000-block
  document of roughly 15,000–20,000 pages [MEM: the pages-per-block ratio is a guess] is about
  20–40 s of idle-time background work, see §2.5.
- Limits: Chromium's coordinates overflow at 33,554,432 px, which is about 53,000 side-by-side
  columns [EXP]. A pass never has more than about 40 columns, so this never applies.

### 2.4 Pagination rules as CSS (Chromium decides) and where JS must decide

The library emits the paragraph and row properties as attributes (§3). The measurer stylesheet,
which only the paged view loads, maps them to CSS:

| Word / ODF property | CSS in the measurer | LibreOffice behaviour to match [LO] | Status |
|---|---|---|---|
| widowControl on / off | `orphans: 2; widows: 2` / `1; 1` | The import sets both to 2, or 0 when off (DomainMapper.cxx:2075-2081). Orphans only apply when > 1 (widorp.cxx:343). | Chromium honours both in multicol [EXP] |
| keepLines | `break-inside: avoid` | Ignored for the first item on a page, so a paragraph taller than a page still splits (widorp.cxx:327-330) | honoured [EXP]; behaviour when taller than a column: Q4 |
| keepNext | `break-after: avoid` **and** `break-inside: avoid` | keep-with-next also forbids splitting (widorp.cxx:76-77). Ignored in footnotes and table cells, before a forced break, and before a page-style change (flowfrm.cxx:257-362). A chain that reaches the top of the page is not honoured; it flows normally (flowfrm.cxx:124-147). | `break-after: avoid` in multicol was **not tested** (Q4). If Chromium handles over-long chains differently from LO, JS must check the chain and drop the `avoid` from the earliest paragraph. |
| pageBreakBefore, `w:br type=page`, RTF `\page`/`\pagebb`, ODF `fo:break-before=page`, .doc 0x0C | `break-before: column` on the block (**not** `page`, which is ignored [EXP]) | flowfrm.cxx:1304-1351; a page-style change is also a page break | ok. A break **inside** a paragraph needs the library to emit the paragraph as two blocks (§3, item 4). |
| Column break | `break-before: column` inside the section's nested multicol; with no columns it is a page break (`TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK`, .docx: WriterFilter.cxx:333, used at flowfrm.cxx:1330-1337) | `IsColBreak`, flowfrm.cxx:1366-1405 | ok |
| Table row cantSplit | `tr { break-inside: avoid }` | Fixed-height rows and repeated header rows never split; a `cantSplit` row taller than the page is force-split (tabfrm.cxx:5921-5942, 1222-1233) | honoured [EXP] |
| Repeated header row (tblHeader) | JS, not CSS: Chromium repeats a `thead` only if it has `break-inside: avoid` and is at most 1/4 of the column height, and its rects come back wrong [EXP] | If the header rows don't fit, repetition is turned off for the table (tabfrm.cxx:1275-1296) | JS: subtract the header height on continuation pages and draw a copy (§2.9) |
| Widows and orphans in table cells | `td { orphans: 1; widows: 1 }` when the row may split | LO turns widow control off in rows that may split (widorp.cxx:365-377) | ok |
| Row keep | row `break-after: avoid` when the first paragraph of its first cell has keepNext (TABLE_ROW_KEEP, all three Word formats); the keep of the whole table with what follows it is skipped above 64 rows (tabfrm.cxx:2462-2465) | tabfrm.cxx:5943-5954 | ok |

Zero-progress guard: if a pass would make a page with no content (for example a monolithic image
taller than the page), the page takes that one block and overflows. Chromium already does this for
images [EXP]; we clip.

Space before at the top of a page: Chromium truncates margins at unforced breaks and keeps them at
forced breaks (CSS Fragmentation 3). Whether Word suppresses space-before at the top of a page
depends on compat settings [MEM]; this is Q5.

### 2.5 Windowing: segments, anchors and the background pass

**What was built instead (2026-12-25).** The document is laid out whole in the background, page after page from block 0, and only
page starts are kept (`PagedLayout`). Nothing starts anywhere else: no segments, no saved page breaks as restart points, no
pages marked provisional ahead of the layout; a jump past the laid-out pages waits for them. Point 3 below, convergence, is what an
edit uses: the pages after it stay, renumbered, and the layout goes on from the edit until a page starts where one of them does
(`joinFollowing`; NOTES.md "the pages after an edit stay, moved"). The rest of this section is the plan as it was designed.

Pagination is a chain: each page depends on where the previous one ended. Three facts make it
windowed anyway:

1. **Forced page starts are exact restart points.** No keep, widow or footnote rule crosses an
   explicit page break, a next-page / odd / even section break, or a `pageBreakBefore`. The
   document is therefore a list of **segments** that can be paginated independently and in any
   order. The library must list these breaks in the index (§3). An odd/even section break only
   adds a blank page depending on parity; that is fixed when the page numbers are summed, not
   inside the segment.
2. **Saved page breaks are approximate restart points.** In files saved by Word,
   `w:lastRenderedPageBreak` (.docx) and `text:soft-page-break` (.odt, files saved by
   LibreOffice) give Word's or LO's page starts. To show page 900 before the background pass has
   got there, start measuring at the nearest anchor at or before the target. Mark those pages
   `exact: false`, and number them from the anchor's count (anchors before it + forced starts),
   also marked provisional.
3. **Convergence.** When the background pass computes a `PageStart` equal to a provisional one,
   every provisional page after it in that segment is exact, and the pass jumps to the segment's
   end. This is fragmentainers' reflow stop applied to anchors. Paragraph boundaries usually
   realign within a few pages, so the visible correction is small and stays local.

**This needs explicit approval.** Exact page numbers for the whole document (NUMPAGES, PAGEREF,
the TOC, a jump to "page 900") need every block measured once. That is a whole-document read,
done in bounded chunks (one pass of blocks at a time, nothing kept but the page index), and it
departs from CLAUDE.md's "windowed, always" rule. Without it, pages beyond the parts the user has
visited stay estimated (anchors and characters per page). The page-index sidecar is the same
kind of whole-document fact as the block index, and needs the same approval. The proposal:
optional, cancellable, idle-time only, and never on the path to first paint.

The background pass is **progressive, not threaded**. It runs one measurer pass (about 20–40 ms)
per idle callback, in this order: the visible segment around the viewport first, then the
remaining segments in document order. It never holds more than one pass of blocks; it uses the
library's bounded caches. Until it finishes:

- NUMPAGES, `SECTIONPAGES` and the scrollbar use the estimate: computed pages + (remaining text
  length ÷ characters per page measured so far), or the saved page count
  (`WordDocumentProperties.Pages`) while nothing has been measured. Provisional values are drawn
  with a quiet marker.
- Scroll position is exact for computed pages and estimated beyond them. Every page has a known
  height (from its section geometry), so a virtual scroller of pages is cheap.

Files without anchors (LibreOffice-saved .docx, most .rtf, .doc) fall back to estimated
positions for a jump far ahead. Jump accuracy is then a characters-per-page estimate, corrected by
the background pass. For .doc, the binary page descriptors (Pgd/Bkd) may hold Word's page layout;
whether they are written reliably is Q7.

A bonus for testing: in Word-saved .docx files, `lastRenderedPageBreak` *is* Word's own page
layout. The test corpus therefore gives a free page-start oracle (fraction of page starts that
match Word) without running Word for every file. It inherits Word's font metrics; Oxi found Word
uses GDI integer-pixel metrics (REFERENCES.md §4b).

### 2.6 Sections and columns: single ↔ multi-column mid-page

The section model has to become complete: one record per real section, no merging. Today
`HasSameLayout` merges sections (§3).

- **Next-page / odd / even section break:** a segment boundary with possibly a new geometry (page
  size, orientation, margins). Each distinct geometry has its own measurer box width and height.
  This is how mixed page sizes and orientations are handled: page size is constant inside a
  segment.
- **Continuous section break:** the section becomes a wrapper inside the page column [EXP]:

  ```html
  <div class="paged-section" dir="rtl|ltr"
       style="column-count: n; column-gap: g; column-rule: …; column-fill: balance|auto">…</div>
  ```

  - Nested multicol inside the outer page column fragments correctly in Chromium. A short
    section balanced 8/7 lines; a long one filled whole pages and balanced only its last part
    (5/5); content after it continued below on the same page [EXP]. This is Word's behaviour at a
    continuous break.
  - Balance rule [LO]: balanced, **except** with `w:noColumnBalance`, for the **last section of
    the document**, and for the section before a page-type break (PropertyMap.cxx:901-904,
    1935-1937). Note that LO's `GetBalancedColumns()` means the opposite of its name
    (wsfrm.cxx:3985).
  - A continuous break where the **orientation** changes becomes next-page (PropertyMap.cxx:1679-1697).
    Only orientation is compared; a different page size with the same orientation is Q8.
  - A column break inside a section: `break-before: column` on the following block, which breaks
    the inner multicol only [EXP]. A *page* break inside a columned section must split the section
    into two wrappers with `break-before: column` on the second [EXP]; the library does not
    split, the measurer builds two wrappers.
  - **RTL sections:** the inner wrapper gets `direction: rtl`, so its first column is on the
    right, as in LO (colfrm.cxx:351-352). Breaks are the same in both directions [EXP]. Reading
    a split inside a section: the inner column comes from the rect's x relative to the wrapper,
    with the direction taken into account. The outer page column still comes from the LTR outer
    box.
  - **Footnotes in columned sections** go to the page's footnote area at full page width for all
    three Word formats (`FOOTNOTE_IN_COLUMN_TO_PAGEEND`, DomainMapper.cxx:146, ww8par.cxx:1965)
    **when the section is balanced and does not collect its notes at its end**
    (findfrm.cxx:580-610). An unbalanced section, such as the document's last one, keeps its
    footnotes per column [LO]. ODF may collect them per column or at the section end (Q9).
  - **Unequal column widths** (`w:cols w:equalWidth=0`) cannot be expressed in CSS multicol.
    Use equal widths of the average width as an approximation and flag the page as approximate
    (Q10).
  - **Do not use `column-span: all`.** After a spanner, every following page starts at the
    spanner's bottom [EXP].

### 2.7 Body height per page: footnotes and headers

Multicol gives every column the same height, but Word's body height varies by page: it depends
on the footnotes on that page and on the height of the first / even / odd header. Hence two
paths:

- **Fast path:** a pass at full body height H. If no page in the pass has note references, and
  no header on those pages is taller than the space set aside for it, accept the whole pass.
- **Per-page path,** from the first page that has a note reference or a different header height:
  measure one page at a time with a box of two columns (the page and the overflow) holding about
  1.5 pages of blocks.

**The footnote fixpoint, per page** (rules [LO], ftnfrm.cxx and txtftn.cxx):

```
printArea = page height − top and bottom margins
Hmax  = printArea − header/footer intrusion (below)
Hmin  = printArea / 20 (.docx: TAB_OVER_SPACING)  |  printArea / 5 (.doc, .rtf; .odt see Q17)
                                                       -- body minimum, ftnfrm.cxx:2721-2724
Nmax  = Hmax − Hmin, further limited by an ODF/page-style maximum footnote height when set
        (pagechg.cxx:210-211; 0 = unlimited)
carry = footnote continued from the previous page (placed first)
H     = Hmax − (carry ? separator + area(carry) : 0)
repeat (at most 4 times):
    lay out the page at height H; refs = note refs whose line is on this page
    apply the ref-line rule (below); if it moved a line, refs changes: lay out again
    need = separator + carry + Σ height(note) for refs        -- notes measured at page text width
    H'   = max(Hmin, Hmax − need)
    if H' == H: stop        -- same height means same layout, so the same refs
    H = H'
if need > Hmax − H:
    split the last note (its continuation is measured with the same column trick in a note box;
    no number on the continuation) → noteCarry of the next page
ref-line rule: the line holding a reference stays on the same page as the start of its note.
    If even the note's first line does not fit, the ref line moves to the next page, unless it is
    the first line of the page (txtftn.cxx:867-919). Refs inside table cells never move their line.
```

- If two iterations alternate between two reference sets, take the smaller set. The loop then
  ends, and the dropped note's line is pushed to the next page. We expect LO to end the same way,
  but this was not traced in its source [MEM].
- Footnotes inside a section with columns are also limited by the space left in that section
  (LO GetVarSpace, ftnfrm.cxx:2661-2738); this matters only with collect-at-end sections.
- LO also counts the footnotes of later paragraphs on the page when deciding a split
  (widorp.cxx:160-201). The fixpoint gets this automatically, because it lays out the whole page.
- Note bodies come from `RenderNotes` (windowed). Their heights are cached by note index and page
  text width.
- **Separator** [LO]: in Word mode (`CONTINUOUS_ENDNOTES`, set for .docx and .doc) its height is
  the default paragraph font height (ftnfrm.cxx:258-272), and the line is drawn 2 in long at 60%
  of the space above it (paintfrm.cxx:5807-5873). An endnote continuation separator is as wide as
  the print area. RTF was not traced. In RTL documents the .docx importer right-aligns it
  (PropertyMap.cxx:1289-1312). Both separators also exist as notes in the file; they are dropped
  today (§3).
- Footnote numbering restarted per page (EachPage) becomes exact here: the label depends on the
  page's first note. A label width change could in theory move a break; that is ignored (Q11).
- Endnotes: placed at the end of the section or the document from `endnotePr/pos` and `\aenddoc`
  etc. (not read today, §3). They are paginated as an extra segment of note blocks.

**Headers and footers** (later phase; the design reserves room for them now):

- Word's rule [MEM, Q6]: body top = max(top margin, header distance + header height), and the same
  at the bottom. LO's version: hffrm.cxx:114-218 with dynamic spacing, and the header height is
  computed from the top margin minus the header distance (PropertyMap.cxx:1149-1218) [LO].
- The header type is per page: first (titlePg) / even (with evenAndOddHeaders) / odd. LO copies a
  linked-to-previous header from the previous section (PropertyMap.cxx:1050-1147). **We resolve
  links at index time in the library**, so the paged view gets, per section, three resolved
  header ids and three footer ids. An ODF master page gives the same three-way choice.
- Header height is measured once per (section, type), because it doesn't depend on the page
  number except through the width of a PAGE field. So `Hmax` is known per page before the page is
  laid out, and only pages whose `Hmax` differs from their neighbours need the per-page path.

### 2.8 Display: what is shown is exactly what was measured

Each visible page is a fixed-size `div.paged-page` (paper size, with margins, header, footer,
footnote area). Its body is a clipping box:

```html
<div class="paged-page" style="width: paperW; height: paperH">
  <div class="paged-header">…</div>
  <div class="paged-body word-document" style="height: usedBodyHeight; overflow: clip">
    <div class="paged-body-flow" style="margin-top: −y0">   <!-- y0 = top of the page's first line -->
      blocks start.block … end.block, rendered whole, at width W (nested section wrappers as measured)
    </div>
  </div>
  <div class="paged-notes">separator, carry, notes</div>
  <div class="paged-footer">…</div>
</div>
```

- **We clip and do not split the DOM.** A paragraph that crosses a page is rendered whole on both
  pages. Each page shows only its lines: the first page clips below the break and the next page
  shifts it up by `y0`. `y0` comes from one Range rect at `start.textOffset` in the display copy.
  Line breaks are identical because the width is the same.
  - We need none of Paged.js' continuation CSS (indents, list markers, `::first-letter`), because
    nothing is cut.
  - Justification of the last line before the cut is correct automatically, because the
    paragraph is not cut.
  - The cost: one duplicate paragraph per page boundary. The clipped copy is marked so that
    search highlighting and selection count each character once (the page index says which page
    owns which offsets). Q12 covers the risk to text selection and copy.
- **Pages are virtualized by the host's scroller.** The view owns no scroll box: it hands the host
  ROWS - one leaf of the arrangement each (a page, a pair of pages, a row of wrapped pages), laid-out
  pages only, each with its exact size (`pagedRows.ts`) - through the `PagedViewport` port, and draws
  a row's pages into the element the host's scroller shows it in (`attachRow` / `detachRow`). The app's
  scroller is its WindowedScroller (vertical or horizontal axis, snapping for page at a time). Each page
  asks the library for its blocks through the same bounded block cache. Rendering a page reuses the
  block HTML the measurer already requested.
- **Zoom:** `transform: scale(z)` on each row's page layer, with `transform-origin` at its top left;
  the rows' sizes are `z × content`, so the scroller's bar is exact. Changing zoom
  re-lays out nothing [EXP]. Set `will-change` only during a pinch gesture and remove it at the
  end [EXP]. The flow view keeps its CSS `zoom`; the two views don't share zoom code.
- **Page geometry:** mirrored margins and the gutter (`rtlGutter` puts it on the right,
  frmtool.cxx:2421-2433 [LO]) are applied in the page frame, not in the measurer. They don't
  change the text width.
- **Page-relative floats** (vertical position relative to page or margin, frames, `tblpPr`): see
  Q13. The first version places them relative to their anchor paragraph, as the flow view does.

### 2.9 Tables

- **.doc / .rtf:** each row is already a block, so a page break between rows needs nothing more.
- **.docx / .odt:** a whole table is one block, so the page start needs `row` (§2.2). With
  clipping, a table split between rows is shown like a paragraph: `y0` is the top of the row.
  A split *inside* a row (a tall row that may split) is clipped at the measured line inside each
  cell, which works because the row is rendered whole.
- **Repeated header rows:** on continuation pages, draw a copy of the `thead` rows above the
  clipped body, and give the measurer the same continuation height (body − header height). The
  measurer itself cannot repeat them reliably [EXP]. Turn repetition off for the table if the
  header doesn't fit on a page (tabfrm.cxx:1275-1296 [LO]).
- Very tall single tables (thousands of rows in one .docx block): the block must be renderable by
  row range, or a pass would hold the whole table. This is a library change (§3, item 10).
  Design: [TABLE-ROWS-DESIGN.md](TABLE-ROWS-DESIGN.md).

### 2.10 Page numbers, page fields and the TOC

- Page number label = physical page − first page of the numbering range + the restart value,
  in the section's format (trvlfrm.cxx:1904-1930; .docx `pgNumType@start/@fmt`,
  PropertyMap.cxx:2033, 2103-2108) [LO]. Computed from the page index, never from CSS counters.
- `PAGE` (body and headers), `SECTIONPAGES`, `NUMPAGES`: filled when a page is displayed, from
  the page index. Provisional values while the background pass runs (§2.5).
- `PAGEREF` and TOC lines: bookmark → (block, offset) → page by binary search. This needs the
  placeholders to carry the bookmark name and the format switches (§3, item 7).
- LO re-lays out page fields until the layout settles (pagechg.cxx:1487-1490) [LO]. We only
  re-measure a page whose blocks hold page-number placeholders, and only if the number's digit
  count changed since it was measured. We stop at the first page whose break is unchanged.

### 2.11 RTL and LTR (Hebrew, English, mixed)

Summary of the RTL rules, all covered above:

- Break positions do not depend on direction. Same text in RTL and LTR boxes gave the same break
  offsets and fragment heights, with mixed Hebrew/English and with nikud [EXP].
- The outer measurer box is LTR and each block keeps its `dir` (§2.3). Columned sections use the
  section's direction, so RTL sections run right to left (§2.6). **The section `bidi` flag must be
  read by the library**: `w:sectPr/w:bidi`, `\rtlsect`, .doc sprmSFBiDi (§3).
- The page strip, the gutter side, the footnote separator alignment and the header/footer
  alignment follow the document's direction (§2.7, §2.8).
- What is still open: whether Word puts odd pages on the left in an RTL book layout, and whether
  page-number formats in Hebrew letters are needed (Q14).

### 2.12 Does calling HarfBuzz directly speed anything up? No.

Measured with harfbuzzjs 1.6.4 [EXP]:

- Shaping alone took 190–270 ms for about 1M characters (about 600 ms with nikud).
- Chromium's **complete** layout of the same text took 244–460 ms. That includes shaping, line
  breaking, bidi, justification and the page splitting, and it already caches shaped words.
- Doing it ourselves would also mean re-implementing line breaking (UAX #14), bidi, font
  fallback, hyphenation, justification and Chromium's margin rules exactly, or the page breaks
  would drift from the text on screen.

There is no speed gain and a real accuracy risk. The same reasoning applies to HarfBuzzSharp in
.NET; that was not measured. The one place HarfBuzz might matter later is matching *Word's*
metrics (GDI integer pixels) for fidelity, which is a separate question (Q15).

---

### 2.x Inline blocks (a host's paragraph view)

A host can mark a block as running on in a paragraph: its rendered root carries `data-paged-inline="<classes>"`. `buildFlow`
puts consecutive such blocks, each an inline `.paged-block.paged-inline`, into one `div.paged-paragraph` with those classes.
A page start inside the paragraph is `{block, offset, y0: 0}` at the first base letter on the page (the measurer skips spaces
and combining marks); the page's flow hides the block's content before that offset in place (`.paged-cut-hidden`, text
nodes split, nothing moved - text offsets stay those of the whole block), so the page starts the paragraph again there. This
matches the measured layout because a page's first line starts at a line start anyway; it requires no first-line indent on
the paragraph. Used by the app's book view (one block per book line). Word documents never carry the attribute.

## 3. What the library index must add (all data-only; the flow view ignores it)

Each item comes from the repo inventory: what is missing today, with file:line where relevant.

1. **Full section list, no merging** (`WordDocumentSection.HasSameLayout` merges today,
   WordDocumentSection.cs:17,130,146), with:
   - page height (`w:pgSz w:h`, `\paperh`/`\pghsxn`, sprmSYaPage, ODF page-height);
   - orientation; header and footer distance;
   - columns: count, gap, separator, equal width / per-column widths, `noColumnBalance`;
   - break type (continuous / next / even / odd);
   - `titlePg`, `pgNumType` start and format, section `bidi`, vertical alignment;
   - the public note rules (`WordDocumentNoteNumberRule` is internal today) and endnote position.

   The dev server's `/sections` also drops `ColumnLeftTwips` today.
2. **Pagination attributes on the HTML:** `data-keep-next`, `data-keep-lines`,
   `data-widow-control`, `data-page-break-before`; on rows `data-cant-split`, `data-header-row`, `data-row-keep`.
   All are dropped today (FastDocView.Tests/WordFormattingAudit.cs:23-25,
   FastDocView.Tests/RtfFormattingAudit.cs:52-65; for .doc, sprmPFKeep / KeepFollow /
   WidowControl appear only in the opcode maps, e.g. DocBinaryWord6Sprms.cs:99,108, and no
   paragraph-property reader uses them).
3. **Forced page starts in the index**, to define segments: explicit page breaks,
   `pageBreakBefore`, section breaks of type next / even / odd. .doc 0x0C currently emits nothing
   at all (DocBinaryParagraphHtmlRenderer.cs:965). In .docx a page break inside a paragraph is only
   an inline `span.page-break`, and `w:br type=column` becomes a plain `<br>`
   (DocxBlockHtmlRenderer.cs:835).
4. **A page or column break inside a paragraph splits it into two blocks** (or two block-level
   pieces of one block), so CSS can break there.
5. **Saved page breaks as sparse anchors:** (block, text offset) for each `w:lastRenderedPageBreak`
   and each `text:soft-page-break`. Both are skipped today (DocxBlockHtmlRenderer.cs:927,
   OdtBodyBlockScanner.cs:614). They are recorded at index time and cost a few bytes each.
6. **Header and footer stories** for all formats, with linked-to-previous resolved in the index,
   rendered through a block-like call. None is read today, except .doc header shapes
   (`HeaderDrawings`, DocBinaryWindowedDocument.cs:298).
7. **Page-field placeholders with data:** `data-field="PAGEREF"`, `data-bookmark`,
   `data-format` (`\*` switches), and for TOC lines the target block. Today the placeholder only
   has `title` (WordFieldEvaluator.cs:47-48,103-107).
8. **Footnote separator and continuation separator notes**, and the endnote position (both
   dropped today).
9. **Page- and margin-relative float offsets kept in the HTML** (now set to 0,
   DocxBlockHtmlRenderer.cs:1181-1194; DocBinaryFloatingPictures.cs:143-150).
10. **Row-range rendering for a .docx / .odt table block**, so a pass never needs a whole
    thousand-row table. Design: [TABLE-ROWS-DESIGN.md](TABLE-ROWS-DESIGN.md).

Per CLAUDE.md, each item needs its own LibreOffice-source check, harness check, NOTES.md entry and
feature-list update when it is built.

---

## 4. Suggested build order (for when implementation is approved)

1. Library: items 1–3 and 5 (sections, attributes, forced starts, anchors), with harness checks.
2. `pagination/`: the measurer, page index, segments and background pass, for body text only
   (no notes, one column), plus a Playwright check that compares our page starts with
   `lastRenderedPageBreak` on Word-saved corpus files. **Record speed numbers here**: ms per page,
   time to first page, time for a jump to page N, and heap.
3. Display: virtualized pages, clipping, transform zoom, jump and search.
4. Footnotes (fixpoint, split notes, separator) and EachPage numbering.
5. Columned sections and mixed geometry.
6. Tables: rows as page starts, repeated headers, row-range rendering.
7. Page fields, then headers and footers (item 6), and the page-index sidecar.

---

## 5. Open questions

- **Q1. Per-page path speed.** The cost of one page at a time with the footnote fixpoint
  (2 columns, about 1.5 pages of blocks, up to 4 passes) was not measured. Hebrew books with
  notes on every page will use this path most of the time. Prototype it first; if it is above
  about 5 ms per page, look at re-using one box and changing only its height.
- **Q2. Anchor quality.** How often is `lastRenderedPageBreak` present and accurate in the
  corpus? (Word writes it only for documents it laid out. Fast saves or other tools may not
  update it [MEM].) The semantics were not checked in [MS-OI29500] / ISO 29500 §17.3.3.13.
- **Q3. Convergence speed.** How many pages after an anchor until our breaks match the background
  pass? This decides how visible a correction is after a far jump.
- **Q4. Chromium vs LO on keep chains.** `break-after: avoid` inside multicol, a keep chain longer
  than a page, and a `break-inside: avoid` block taller than a column were not tested. Compare
  with LO's rule (flowfrm.cxx:124-147) and patch the differences in JS.
- **Q5. Space before at the top of a page.** What do Word and LO do (compat settings), and does
  Chromium's margin truncation at unforced breaks match? Verify against [MS-OI29500] and LO.
- **Q6. Header growing into the body.** Is Word's rule exactly body top = max(top margin, header
  distance + header height)? This is [MEM]; verify against LO hffrm.cxx and against Word.
- **Q7. .doc saved layout.** Do Pgd / Bkd (or other .doc structures) give usable page anchors?
  Check [MS-DOC].
- **Q8. Continuous section with a different page size** (same orientation): does Word start a new
  page? LO only compares orientation (PropertyMap.cxx:1679-1697).
- **Q9. ODF footnotes in columned sections:** per column, page end, or section end
  (`text:notes-configuration`, section `collect` properties)?
- **Q10. Unequal column widths:** approximate them, or measure each column in its own box and
  balance by hand?
- **Q11. Footnote label width:** can a per-page restarted label (1 vs 10) change a break? It is
  ignored for now.
- **Q12. Clipping vs selection and copy:** are duplicated paragraphs a problem for text
  selection, copy, find-in-page and screen readers in WebView2? Test with Hebrew.
- **Q13. Page-relative floats and frames:** they take space out of the body and the text wraps
  around them. Does multicol handle a float placed by JS at a page position, or do these pages
  need their own measurement?
- **Q14. RTL page sides:** odd/even pages in RTL documents, Hebrew page-number formats
  (`hebrew1`/`hebrew2`), and their effect on mirrored margins.
- **Q15. Fidelity to Word's metrics:** Word uses GDI integer-pixel font metrics (Oxi). How far do
  our breaks drift from Word's on the corpus? Measure with the anchor oracle (§2.5) before
  deciding whether that matters.
- **Q16. Fonts:** the measurer and the display must wait for `document.fonts.ready` and for the
  fonts the blocks use, or the first passes will measure with fallback fonts. Is a font-load
  event needed to invalidate the page index?

- **Q17. The .odt body minimum:** does LO apply 20% or 5% to .odt? An .odt's settings.xml can
  carry `TabOverSpacing`, which switches it. Check the xmloff settings import.
- **Q18. The whole-document background pass** (§2.5) needs approval against the "windowed,
  always" rule.

---

## 6. Facts used here that came from memory (not verified)

- Word's header/footer body-shrinking rule (Q6) and space-before suppression at the top of a page
  (Q5).
- Word not updating `lastRenderedPageBreak` in some saves (Q2).
- The estimate of pages per block for the 87 MB sample (§2.3).
- Vivliostyle's license and architecture (§1).
- That LO ends an alternating footnote layout with the smaller set (§2.7).

Every other fact cites LibreOffice source, Chromium source, Paged.js / fragmentainers source, an
issue, or an experiment in [experiments/](experiments/).
