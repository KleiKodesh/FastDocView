# FastDocView paged view

A paged view for FastDocView documents (.docx, .doc, .odt, .rtf): framework-free TypeScript that the app wraps. The design
is [docs/paged-view/PAGED-VIEW-DESIGN.md](../docs/paged-view/PAGED-VIEW-DESIGN.md), and the library data it reads is
[docs/paged-view/PAGINATION-CONTRACT.md](../docs/paged-view/PAGINATION-CONTRACT.md).

**Windowed, like the flow view.** Only pages near the viewport are measured and only those are in the DOM. Blocks come
through a bounded cache, a window at a time, over the same block API (`RenderBlocksForDisplay`). Nothing reads or lays
out the whole document. The page index holds page starts (block, text offset), never content. Unmeasured parts of the
document are gaps of estimated pages, sized from the index's per-block weights. A far jump measures from a restart point
near the target: a forced page start (a section that starts a page) or a page break Word or LibreOffice saved. The run of
pages from there joins the pages before it where their page starts meet.

| File | What it does |
|---|---|
| `src/pagedDocumentSource.ts` | What the view needs from a document: the host implements it over its transport |
| `src/pagedBlockCache.ts` | Bounded LRU of rendered blocks, fetched in windows |
| `src/pagedGeometry.ts` | Section page setup (twips) to page and text area (CSS px) |
| `src/pagedFlow.ts` | Page starts; the flow builder and pagination CSS shared by the measurer and the displayed pages |
| `src/pagedMeasurer.ts` | Chromium multicol measurer: one column = one page, many pages per layout |
| `src/pagedLayout.ts` | The page index: measured runs and estimated gaps; one pass at a time; runs join where starts meet |
| `src/pagedView.ts` | The viewer: virtualized page strip, transform zoom, reading position kept across re-layouts, page fields filled |
| `src/pagedHeaders.ts` | Header / footer stories: fetched once, measured, the body they push down |
| `src/pagedNumbers.ts` | Page numbers in Word's formats (decimal, roman, letters, Hebrew) |
| `src/pagedEndnotes.ts` | Endnotes after the text, as blocks the paginator measures like text |

A displayed page lays out the same blocks from the same start in a page-sized multicol box with its overflow clipped.
What is shown is therefore what was measured. `verifyMountedPages()` checks this.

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

The check starts the dev server (built Release) and the demo, then on each file: opens it, scrolls 30 screens, jumps to
the middle, scrolls up, and zooms. It prints timings and verifies that every page in the DOM shows exactly its measured
lines and that the DOM stays small. It needs Playwright, which is pre-installed in the cloud rig.
