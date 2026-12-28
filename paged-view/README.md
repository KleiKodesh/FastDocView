# FastDocView paged view

A paged view for FastDocView documents (.docx, .doc, .odt, .rtf): framework-free TypeScript that the app wraps. The design
is [docs/paged-view/PAGED-VIEW-DESIGN.md](../docs/paged-view/PAGED-VIEW-DESIGN.md), and the library data it reads is
[docs/paged-view/PAGINATION-CONTRACT.md](../docs/paged-view/PAGINATION-CONTRACT.md).

**Windowed, like the flow view.** Only the pages of the rows the host's scroller shows are in the DOM. Blocks come
through a bounded cache, a window at a time, over the same block API (`RenderBlocksForDisplay`). The document is laid out
whole in the background, page after page from the start, but only positions are kept: the page index holds page starts
(block, text offset), never content, and nothing holds the whole document's text. So the pages are the same wherever the
reader goes, and the page count is exact once the layout ends. The part not laid out yet is a gap of estimated pages (sized
from the index's per-block weights): it counts in the page total and the progress, not in the rows; a jump past the laid-out
pages waits for the layout. After an edit the pages after it stay, renumbered, and the layout goes on from the edit until its
pages meet them: a jump to a block there shows it at once, on a page whose cut can still change; a jump to a page number
waits until that number is exact.

| File | What it does |
|---|---|
| `src/pagedDocumentSource.ts` | What the view needs from a document: the host implements it over its transport |
| `src/pagedBlockCache.ts` | Bounded LRU of rendered blocks, fetched in windows |
| `src/pagedGeometry.ts` | Section page setup (twips) to page and text area (CSS px) |
| `src/pagedFlow.ts` | Page starts; the flow builder and pagination CSS shared by the measurer and the displayed pages |
| `src/pagedMeasurer.ts` | Chromium multicol measurer: one column = one page, many pages per layout |
| `src/pagedLayout.ts` | The page index: runs of measured pages, then the estimated rest; one pass at a time; after an edit the pages after it stay and the runs join where starts meet |
| `src/pagedView.ts` | The viewer: page strip, transform zoom, reading positions, page fields filled; drawn into the rows of the host's scroller (`PagedViewport`) |
| `src/pagedRows.ts` | The rows the host's scroller shows (a page, a pair, a wrapped row): exact sizes, and which rows a rebuild changed |
| `src/pagedHeaders.ts` | Header / footer stories: fetched once, measured, the body they push down |
| `src/pagedNumbers.ts` | Page numbers in Word's formats (decimal, roman, letters, Hebrew) |
| `src/pagedEndnotes.ts` | Endnotes after the text, as blocks the paginator measures like text |
| `src/fontwork.ts` | Text effects (WordArt / Fontwork) laid out with the fonts at hand: `layoutFontwork(root)`, for the host's `decorate` |

A displayed page lays out the same blocks from the same start in a page-sized multicol box with its overflow clipped.
What is shown is therefore what was measured. `verifyMountedPages()` checks this.

**The host scrolls.** The view has no scroll box of its own: the host gives it a `PagedViewport` (its scroller: where it
is, jumps, the rows changed) and draws the rows it shows with `attachRow` / `detachRow`. The document is laid out whole,
page after page from the start, so pages never change once shown; the rows grow as the layout goes. The demo's viewport
(`demo/demoViewport.ts`) is a plain test rig; the app uses its WindowedScroller (`PagedViewHost.vue`).

## Run it

```bash
npm install
```

```bash
npm run typecheck
```

Start the C# dev server (FastDocView.DevServer, port 5188), then:

```bash
npm run dev
```

Open http://127.0.0.1:5190 and enter a file path (`samples/...` resolves against the repository root).

## Live check

```bash
node playwright/pagedViewCheck.mjs samples/dor-hamelaktim-shabbat.docx samples/dor-hamelaktim-shabbat.doc
```

The check starts the dev server (built Release) and the demo, then on each file: opens it, scrolls 30 screens, scrolls to
the middle of the laid-out pages, scrolls up, and zooms. It prints timings and verifies that every page in the DOM shows exactly its measured
lines and that the DOM stays small. It needs Playwright, which is pre-installed in the cloud rig.
