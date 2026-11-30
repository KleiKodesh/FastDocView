# Paged.js: what a windowed, multicol-based Word paginator can learn from it

Research date: 2026-11-30. Audience: a team building a paged view of docx/odt/rtf/doc in a Chromium WebView. They compute pages themselves with a hidden fixed-height multicol box (one column = one page), read breaks with `getClientRects`, and keep only blocks near the viewport in the DOM.

**Legend.** Claims cite the clone (`file:line`) or an issue URL. Anything marked **[unverified]** comes from memory or secondary sources and was not checked against code or an issue.

## 0. Sources, repo location, status

| Item | Finding |
|---|---|
| Canonical repo | **GitHub: https://github.com/pagedjs/pagedjs**. The project moved back from GitLab. Commits `b68f515` "remove link to gitlab and move toward github" and `30c046c` "remove gitlab" are dated 2026-01-05. `gitlab.coko.foundation` could not be reached from here (proxy returned 502). The May 2025 post says code, issues and the website moved to GitHub: https://pagedjs.org/posts/en/a-new-chapter-in-paged.js-life/ |
| Clone analysed | `pagedjs/pagedjs` @ **`bbdc7519b458c400ed1880d9d692c9bf0b394a45`** (2026-10-20, "fix asset on rollup"). Tag `v0.4.3` = `703297d` was used for comparison. |
| Also cloned | `pagedjs/fragmentainers` @ `171ad9d71fbf01dacbde712b3916eb89cb8520bd` (2026-09-28, v0.0.8, all 50 commits by Fred Chasen). This is the new LayoutNG-style fragmentation engine, the de-facto successor of the chunker. Also `pagedjs/paged-layout` @ `d5639e7` (2026-09-14), which is the old chunker extracted as `@pagedjs/paged-layout`. |
| License | **MIT**: `LICENSE.md` ("Copyright (c) 2018 Adam Hyde") and `package.json` `"license": "MIT"`. `fragmentainers` is also MIT (`package.json`, README). |
| Releases (npm registry) | `latest` = **0.4.3, published 2023-07-06**. `beta` = **0.5.0-beta.2, published 2024-10-04**. Nothing has been published since. `main` still says `0.5.0-beta.2`. |
| Commit activity on `main` | Thin: about 22 commits in 2025–2026, mostly JSDoc, docs and build fixes (julientaq) plus a few small community fixes, e.g. #361 (2026-10). The last substantive layout change was #196 (Nigel Cunningham, 2024-09, "Handle overflow from multiple tds independently"). |
| Maintainers and funding | The site says the project is maintained by Julien Taquet, Fred Chasen and Gijs de Heij. May 2025: "Coko is not financially supporting paged.js anymore". Fred Chasen has less time because he works full-time at Mozilla. NLnet NGI0 grants fund the modernization ([post](https://pagedjs.org/posts/en/a-new-chapter-in-paged.js-life/), [NLnet](https://nlnet.nl/project/PagedJS/)). The plan is "2.0" with CSSOM instead of css-tree, web components for pages, the chunker split into its own library, and reworked break tokens ([Sep 2025 post](https://pagedjs.org/posts/en/kickstarting-the-next-iteration-of-paged.js/)). |
| Org repos (GitHub) | `fragmentainers` ("Fragmentation layout for pagedjs", updated 2026-09-28), `paged-layout`, `paged-page` (web component), `pagedjs-cssom`, `css-transformer`, `pagedjs-viewer`, `test-runner` ([list](https://github.com/orgs/pagedjs/repositories)). |

Summary: the `main` codebase is in maintenance mode with known regressions (section 5). The live engineering is in `fragmentainers`, which is more relevant to this team than the classic chunker.

---

## 1. How the classic chunker finds a break

### 1.1 Page box is a multicol trick (the same idea this team uses)
- `src/chunker/page.js:59-63`: each page's `.pagedjs_page_content` gets `columnWidth = area width` and a huge `columnGap` (margins + bleeds + `--pagedjs-column-gap-offset: 1000px`, `src/polisher/base.js:49`). `column-fill: auto` (`base.js:385-390`) makes content that does not fit flow into a second column placed far to the right.
- Overflow therefore shows up as **horizontal** displacement. The tests are `left > bounds.right` (`layout.js:1047`, `1640-1650`) or, in v0.4.3, `left >= end || top >= vEnd` (`v0.4.3:layout.js:559`).
- Consequence: Chromium's own multicol fragmentation decides where a line moves to the next column. Paged.js only detects the first content that moved. Native **widows/orphans** therefore leak through the browser even though Paged.js has no JS code for them (section 1.6).
- Difference from this team's design: Paged.js uses **one multicol box per page** and re-measures after every append. This team uses one box with N columns. Their approach is strictly cheaper per page because one layout pass yields many breaks.

### 1.2 Layout loop (main, 0.5.0-beta.2)
- `Chunker.layout()` is an async generator (`chunker.js:517-604`). Per page it runs `handleBreaks` (left/right/recto/verso blank pages, `chunker.js:428-505`), then `addPage()`, then the `beforePageLayout` hooks, then `page.layout(content, breakToken)`, then the `afterPageLayout` and `finalizePage` hooks.
- `Page.layout` creates a new `Layout` per page (`page.js:147-170`). It returns `undefined` (stops) when the new break token equals the old one (`page.js:162`).
- `Layout.renderTo` (`layout.js:89-238`):
  1. `getStart` uses the break token's node (`layout.js:285-297`).
  2. `addOverflowToPage` re-inserts the DOM fragment that was **extracted** from the previous page (`layout.js:339-404`), then checks for overflow immediately (`layout.js:121`).
  3. It walks the source tree with the generator `walk()` (`dom.js:31`). Each node is **cloned** (shallow for containers, deep for "non-container" tags such as P, LI, TD and H1–H6; list at `dom.js:876-951`) and appended under a rebuilt ancestor chain (`append`, `layout.js:416-450`; `rebuildTree`, `dom.js:365`).
  4. **Overflow is checked only when a top-level source element finishes**, a forced break is queued, or the content runs out (`layout.js:176`: `if (forcedBreakQueue.length || !node || !node.parentElement)`). Every check awaits all `<img>` in the page (`layout.js:181-184`).
- In **v0.4.3** the check ran every `maxChars` characters (`MAX_CHARS_PER_BREAK = 1500`, `v0.4.3:layout.js:200`). `maxChars` was adapted to the running average characters per page over the last 4 pages (`chunker.js:609-626`). On `main`, `maxChars` is still computed (`layout.js:73`, `chunker.js:621`) but **never read**. This is a plausible contributor to the perf regression in #247 (my inference).

### 1.3 Finding the overflow (`findBreakToken` → `findOverflow`)
- `findBreakToken` (`layout.js:772-830`) calls `findOverflow` repeatedly until it returns nothing. It collects several overflow **Ranges**, merging overlapping ones, because table cells overflow independently (#196). It then runs `processOverflowResult` (`layout.js:661-760`).
- `findOverflow` (`layout.js:1414-1575`):
  - `hasOverflow` compares `getBoundingClientRect` and `scrollWidth/Height` against the bounds (`layout.js:844-858`).
  - `startOfNewOverflow` (`layout.js:1111-1220`) descends from the root. At each level `firstOverflowingChild` (`layout.js:985-1057`) loops over **all** children, calling `getBoundingClientRect` and `getComputedStyle` for each one, adds margin-bottom and parent padding/border, and returns the first child outside the bounds.
  - It then walks up the ancestors. If an ancestor has `data-original-break-inside="avoid"` (`avoidBreakInside`, `layout.js:496-512`) and its unconstrained height fits on a page, the whole ancestor moves. Unconstrained height is measured by temporarily setting `--pagedjs-pagebox-height: 5000px` (`layout.js:1059-1094`). If every following sibling is fully in overflow, the range end extends to the parent's last child (`layout.js:1530-1550`).
  - `tagAndCreateOverflowRange` (`layout.js:1231-1363`) handles `break-before/after: avoid` by moving the range start back over previous siblings (`layout.js:1264-1290`). It then sets `data-split-to` on ancestors and tags them `data-overflow-tagged`, `data-range-start-overflow` and `data-range-end-overflow`, which stops the next `findOverflow` iteration from finding the same overflow again.

### 1.4 Splitting a text node mid-paragraph
- `textBreak` (`layout.js:1618-1714`):
  - First it temporarily adds `data-split-to` to ancestors (`addTemporarySplit`, `layout.js:932`). This applies the CSS that removes margin/padding at a split (`base.js:594-597`), so the measurement matches the final rendering.
  - The `words()` generator (`dom.js:811-849`) creates **one `Range` per word** (split on non-`\S`/NBSP characters) and calls `getBoundingClientRect` on each one **linearly from the start of the text node**. At the first word with `left > end || top > vEnd - parentAdditions` it returns `word.startOffset`. If a word straddles the edge it walks **letter by letter** with `letters()` (`dom.js:851-874`).
  - There is **no binary search** and no `caretPositionFromPoint`. Cost is O(words) Range creations and layouts per split paragraph.
  - Whitespace-only prefixes return 0 (`layout.js:1708-1710`).
- `removeOverflow` → `Range.extractContents()` (`layout.js:1716-1722`). The extracted DocumentFragment is stored in the break token. `hyphenateAtBreak` (`layout.js:1725-1741`) appends `‑` if a word was cut between letters (`/\w/`-based, so it is ASCII-centric).

### 1.5 Break token representation and resume
- `BreakToken { node, overflow: Overflow[], finished, breakNeededAt[] }` (`src/chunker/breaktoken.js:14-27`). `Overflow { node, offset, overflowHeight, range, topLevel, ancestor, content }` (`src/chunker/overflow.js:18-24`).
  - `node` + `offset` is a **source** text node and character offset, mapped back from the rendered clone by `createOverflow` (`layout.js:514-630`, using `indexOfTextNode` and `textContent.indexOf`).
  - `content` is the actual **extracted DOM** of the rest of the page.
- Resume = `addOverflowToPage`: `rebuildTree(overflow.node)` clones the ancestor chain, then `addOverflowNodes` merges the extracted fragment by matching `data-ref` (`layout.js:309-404`). The source walk then continues from `breakToken.node`.
- Equality is **weak**. `Overflow.equals` compares only node/offset and treats offset 0 as absent (`overflow.js:34-52`). This is cited as a cause of silently dropped rows in [#351](https://github.com/pagedjs/pagedjs/issues/351).
- Identity: `ContentParser.addRefs` stamps a random UUID `data-ref` on **every element** (`parser.js:70-90`). `findElement` uses an `indexOfRefs` cache or falls back to `querySelector([data-ref=…])` (`dom.js:999-1025`).
- Split markers: `cloneNodeAncestor` sets `data-split-from=<ref>` on rebuilt ancestors (`dom.js:545`, `604`). `tagAndCreateOverflowRange` sets `data-split-to`. `Splits.afterPageLayout` links the previous page's element (`splits.js`) and handles `text-align: justify` on the last line before the split (`text-align-last: justify`, `base.js:668-670`). CSS removes `text-indent`, top margin/padding, `::first-letter` and `::before/::after` on continuations (`base.js:594-631`) and list markers on continued `li` (`base.js:629`).

### 1.6 break-inside / break-before / break-after / widows / orphans
- **break-before/after (forced)**: the CSS is removed and turned into attributes (`breaks.js:41-75`, `processBreaks` `breaks.js:89-133` sets `data-break-before`, `data-previous-break-after`, `data-page`). `shouldBreak` (`layout.js:259-279`) queues forced breaks. Left/right/recto/verso blank pages are added in `handleBreaks`, which carries a "TODO: Recto and Verso should reverse for rtl" (`chunker.js:431`).
- **break-before/after: avoid**: handled in JS by pulling previous siblings into the overflow (`layout.js:1264-1290`). This is effectively keep-with-next.
- **break-inside: avoid**: `Chunker.recordRulesToDisable/disableRules` (`chunker.js:174-233`) **removes `break-inside` (and overflow) from document CSS rules** and stamps `data-original-break-inside` on matching nodes. JS then honors it in `findOverflow` (`layout.js:1488-1520`). Only stylesheet rules are scanned, not inline styles.
- **widows/orphans: there is no JS implementation** (`grep` finds nothing in `src/`). There is a spec page `specs/widows-orphans/widows-orphans.html` (`widows: 3; orphans: 3`). They work only because the page content is a real multicol box and Chromium's column fragmentation applies widows/orphans before Paged.js reads where the text moved. (This mechanism is inferred from code and is consistent with the spec page.)
- Bugs: `break-inside: avoid` tables with `thead` hang the chunker after #196 ([#340](https://github.com/pagedjs/pagedjs/issues/340)). `break-inside: avoid-page` is not supported ([#295](https://github.com/pagedjs/pagedjs/issues/295)).

### 1.7 Tables
- Rows are split per cell. After #196 each overflowing `td` gets its own overflow range (`findBreakToken`). `rebuildTableRow` / `rebuildTree` clone the row structure and copy column widths (`copyWidth`, `dom.js:275`, `365-470`). `rowspanNeedsBreakAt` (`layout.js:1365-1405`) moves the break up to a row with a full cell count when rowspans are present. Note that the code actually queries `[colspan]`.
- **Repeating headers are NOT native on main.** `rebuildTree` clones the `THEAD` but deliberately makes it invisible (`visibility: collapse`, zero padding, `opacity: 0`, `dom.js:470-500`, comment "I've tried to make the THEAD invisible"). Users rely on a community "repeat table header" handler, which broke on 0.5 ([#236](https://github.com/pagedjs/pagedjs/issues/236); [#351](https://github.com/pagedjs/pagedjs/issues/351) item 6).
- Many open bugs in 0.5.0-beta.2: rows dropped or clipped ([#351](https://github.com/pagedjs/pagedjs/issues/351): 8 of 30 rows printed versus 30 of 30 on 0.4.3; [#263](https://github.com/pagedjs/pagedjs/issues/263), [#232](https://github.com/pagedjs/pagedjs/issues/232), [#251](https://github.com/pagedjs/pagedjs/issues/251), [#206](https://github.com/pagedjs/pagedjs/issues/206)) and images removed at the bottom of a page ([#279](https://github.com/pagedjs/pagedjs/issues/279)).

---

## 2. Footnotes (`float: footnote`)
File: `src/modules/paged-media/footnotes.js`.
- **Parse**: the `float: footnote` declaration is removed from CSS. The selector is recorded with `footnote-policy` (auto/line/block) and `footnote-display` (`footnotes.js:50-100`). `::footnote-call` and `::footnote-marker` are rewritten to `[data-footnote-call]::after` and `[data-footnote-marker]::marker` (`footnotes.js:102-172`). Each note element gets `data-note="footnote"` **and `data-break-before="avoid"`** (`footnotes.js:185-205`), so its call stays with the preceding text.
- **Placement during layout**: in the `renderNode` hook (`footnotes.js:228-255`), each note whose rect is still within the page column (`left < right`, `findVisibleFootnotes` `257-283`) is moved by `moveFootnote` (`405-463`) into `.pagedjs_footnote_inner_content`. An `<a data-footnote-call>` is inserted where the note was (`createFootnoteCall`, `465-492`).
- **Height negotiation**: the page content height is `calc(100% - var(--pagedjs-footnotes-height))` (`base.js:385-390`). `recalcFootnotesHeight` (`footnotes.js:285-403`) reads the note's `scrollHeight`, the call's line bottom (a Range around the call and its previous sibling) and the policy offset. It then does one of:
  - Note fits without pushing the call off the page: grow `--pagedjs-footnotes-height` (`363-368`).
  - Policy says otherwise: shrink to just above the call line and clamp the inner height (`369-380`).
  - No room even for the area: set height 0 and push the note to `needsLayout` for the **next page** (`347-356`).
  - Call is already off-page: remove the note so it travels with the overflow (`344-346`).

  Because the body area shrinks, the next `findOverflow` pushes body lines that no longer fit. This is a single **greedy pass** with no iteration to a fixed point.
- **Footnote that does not fit** (`afterPageLayout`, `footnotes.js:494-649`): the footnote area is itself turned into a multicol box (`columnWidth`, `503-507`) and a fresh `Layout.findOverflow` runs on it. If the overflow starts mid-note, the note is **split**: the content is extracted, the ancestor structure is cloned with text removed, and `data-split-from` is set so no second marker or counter increment happens (`530-592`). Otherwise the whole note is deferred. Deferred content goes to `needsLayout` and is placed at the top of the next page's footnote area in `beforePageLayout` (`667-685`). If the overflow happened on the last page, the page is cloned to make room (`chunker.clonePage`, `620-640`).
- **Call removed with overflow**: `afterOverflowRemoved` pulls the matching notes back off the page (`687-721`). `afterOverflowAdded` re-adds them on the next page (`723-752`).
- Status: users still report footnotes not working ([#320](https://github.com/pagedjs/pagedjs/issues/320), Feb 2026, no reply), plus multi-paragraph notes ([#68](https://github.com/pagedjs/pagedjs/issues/68)), counters ([#59](https://github.com/pagedjs/pagedjs/issues/59), [#280](https://github.com/pagedjs/pagedjs/issues/280)), footnotes in multicol ([#65](https://github.com/pagedjs/pagedjs/issues/65)) and infinite loops ([#4](https://github.com/pagedjs/pagedjs/issues/4)).
- `fragmentainers` handles this more cleanly. After content layout, handlers report a block-end reservation. If it changed, the page is **re-laid out**, up to `MAX_POST_LAYOUT_ITERATIONS = 3`. Footnotes are a "parallel flow" that keeps emitting pages until drained (`fragmentainers/docs/architecture.md` §3 "Post-layout adjustment").

## 3. Running headers/footers, margin boxes, counters, cross-refs
- **Margin boxes**: the page template hard-codes all 16 margin boxes as divs (`chunker.js:11-100`) laid out with CSS grid (`base.js:260-380`). `@page` margin rules become CSS on those divs (`atpage.js`, `addMarginaliaStyles/Content`).
- **`position: running()` / `element()`** (`src/modules/generated-content/running-headers.js`): running elements are hidden (`display:none`) in `afterParsed`. After each page layout, the first matching element on the page is cloned into the margin box. Only the `first` policy is supported (comment `style = "first"`). Pages without one keep the previous `running.first`, which is sequential state.
- **`string-set` / `string()`** (`src/modules/generated-content/string-sets.js`): `string()` becomes `var(--pagedjs-string-{first,last,start,first-except}-name)`. After each page, the code queries the page for matching elements and sets the custom properties on the page element. The value from the previous page is carried in `this.pageLastString`, so state is sequential. `start` is a heuristic (element top equals content top). `first-except` is an empty string (not implemented).
- **Page counter**: pure CSS. `.pagedjs_page { counter-increment: page var(--pagedjs-page-counter-increment) }` (`base.js:474-477`). `.pagedjs_pages { counter-reset: … page 0 pages var(--pagedjs-page-count) … }` (`counters.js:233-243`). `--pagedjs-page-count` is set **once, after all pages are rendered** (`chunker.js:298`). So `counter(page)` needs **every previous page in the DOM**, and `counter(pages)` is wrong until rendering finishes. This is incompatible with windowing.
- **`target-counter(attr(href), page)`** (`src/modules/generated-content/target-counters.js`): becomes `counter(target-counter-<uuid>)`. After **every** page, it runs `querySelectorAll` over the **whole `pagesArea`** for unresolved references. For each reference it walks **all pages** with `getComputedStyle` to sum resets and increments, then inserts a `counter-reset` rule. This is O(pages²) work and also mutates the stylesheet per reference (a full style recalc). Forward references resolve when the target page is laid out. Nothing re-runs if the resolved number's width changes the layout, so there is no true second pass. Related bugs: [#215](https://github.com/pagedjs/pagedjs/issues/215), [#256](https://github.com/pagedjs/pagedjs/issues/256), [#326](https://github.com/pagedjs/pagedjs/issues/326).

## 4. Named pages, page groups, mixed sizes
- `page: name` becomes `data-page` (`breaks.js:41-55`, `120-127`). During layout the page element gets `pagedjs_named_page`, `pagedjs_<name>_page` and `pagedjs_<name>_first_page` (`layout.js:160-170`; `atpage.js:1985-2005`). `@page name {}` rules become class selectors (`atpage.js:779-830`, `createPage` `837-872`). A named-page change forces a break (`needsPageBreak`, `dom.js:772`). Page groups are handled through the `_first_page` class. Specs: `specs/named-page/{named-page,page-group,nested,…}`.
- **Mixed sizes/orientation**: `createPage` emits per-named-page `--pagedjs-pagebox-width/height` (`addDimensions`, `atpage.js:960-…`), so the **screen preview** can mix sizes. Only `@page *` sets the print `size` (`atpage.js:224-271`), and **printing mixed orientation does not work**. The maintainer suggests a rotate-content workaround and calls it imperfect. Users moved to native Chrome 140+ ([#281](https://github.com/pagedjs/pagedjs/issues/281)).

## 5. Performance
- **Strictly sequential from page 1.** Each page needs the previous page's `BreakToken` with its extracted DOM. Hooks carry sequential state (string-sets, running elements, footnote `needsLayout`, CSS page counters). There is no random access. You can stop at N pages (`MAX_PAGES`, `chunker.js:8`) and render incrementally (async generator, `chunker.js:344-426`, optional `requestIdleCallback`), but you cannot start at page 500 without laying out pages 1–499. The old `Page.addListeners`/ResizeObserver reflow path (`page.js:246-369`) only re-detects overflow on one page and does not re-paginate downstream.
- **All pages stay in the DOM**, each with about 60 template elements (`chunker.js:11-100`) plus cloned content and many `data-*` attributes. Memory grows linearly. The page count drives CSS counters.
- **Measured numbers**:
  - [#247](https://github.com/pagedjs/pagedjs/issues/247), same document (open, no fix):

    | Version | Plain | Column flexbox |
    |---|---|---|
    | 0.4.3 | 100 ms | 145 ms |
    | 0.5.0-beta.1 | 405 ms | 713 ms |
    | 0.5.0-beta.2 | 1759 ms | 8797 ms |

    A maintainer suspects elements are laid out in full and then cut, which repeats work. Users call beta.2 "unusable for any moderately large pdf's".
  - [#340](https://github.com/pagedjs/pagedjs/issues/340): the parent of #196 renders in under 100 ms, while #196 and later hang.
  - **[unverified]** Community reports put 0.4.x at a few pages per second for book-like content, slowing on long documents. XWiki notes that Paged.js "is a bit slow… can enter some infinite loops" ([XWIKI-20359](https://jira.xwiki.org/browse/XWIKI-20359), seen only as a search snippet). I found no authoritative pages/sec benchmark.
- **Bottlenecks visible in the code**:
  1. Clone-append-measure per node, with an overflow check per top-level block (`layout.js:176`). v0.4.3 batched by about 1500 characters.
  2. `firstOverflowingChild` calls `getBoundingClientRect` and `getComputedStyle` on every child at each tree level (`layout.js:985-1057`). `getAncestorPaddingBorderAndMarginSums` calls `getComputedStyle` up the chain on every call (`layout.js:870-902`).
  3. Linear word-by-word Range rects in `textBreak` (`layout.js:1618`).
  4. `extractContents` / `rebuildTree` / `querySelector('[data-ref=…]')` per page.
  5. Hooks. `Hook.trigger` wraps every handler result in a Promise and uses `Promise.all` (`src/utils/hook.js`), awaited several times per page. `renderNode` is called per node (`layout.js:440-446`). About 34 `querySelectorAll`/`afterPageLayout` sites across the modules.
  6. `target-counters` is O(pages²) with stylesheet mutation.
  7. Temporarily setting `--pagedjs-pagebox-height: 5000px` to measure an unconstrained element causes a full relayout (`layout.js:1059-1069`).
  8. `await waitForImages` on every check (`layout.js:181`).
- **Fixes**: none merged for #247. `fragmentainers` is the real answer. It does one measurement layout per segment (segments are split at forced breaks and named-page changes), uses a `<content-measure>` element with only the active segment live, and runs arithmetic layout over measured line tops. It has **binary-search** helpers: `estimateBreakPoints` over cumulative heights (`fragmentainers/src/layout/layout-helpers.js:81-134`) and `offsetAtLine`, which binary-searches the text offset of a line start using `Range.getClientRects` (`fragmentainers/src/measurement/line-box.js:359-405`). It also has `reflow(fromIndex)`, which restarts from the stored break token of page `fromIndex-1` (`docs/architecture.md` §3).

## 6. RTL / bidi
- [#25](https://github.com/pagedjs/pagedjs/issues/25) (2020, open) and [#308](https://github.com/pagedjs/pagedjs/issues/308) (Nov 2025, labeled bug, open): with `direction: rtl` / `dir="rtl"` on `<body>`, **only one page renders**. The workaround is to keep the body LTR and wrap content in `<section dir="rtl">` (confirmed working in #308, Dec 2025), or to apply RTL after rendering (#25).
- Cause, visible in code: overflow detection assumes the overflow column is placed to the **right**. `textBreak` tests only `left > end` / `right > end` (`layout.js:1640-1655`). With an RTL multicol container the next column goes to the **left**, so nothing is ever detected as overflow. `getAncestorPaddingBorderAndMarginSums` has the comment "needs to be extended to handle right-to-left text… I'll get LTR going first" (`layout.js:862-868`). Recto/verso are not mirrored for RTL (`chunker.js:431`). Hyphenation uses `/\w/` (`layout.js:1733`).
- [#67](https://github.com/pagedjs/pagedjs/issues/67) "Incorrect Handling of Neutral Characters in Bidi Text" was closed in 2022 (details not read).
- Mixed-bidi mid-line splitting: word Ranges are in logical order, but rects are visual. In a line mixing RTL and LTR runs, "first word past the edge" in logical order can be wrong only if a line straddles the boundary. Block-direction checks (`top > vEnd`) are safe. **[inferred, not tested]**
- `fragmentainers` has no RTL/writing-mode code (`grep` for rtl/direction/writing-mode finds only flex-direction). Its line-based approach (line tops via `getClientRects`, binary search on logical offset → line index, which is monotonic even under bidi) is direction-agnostic in principle. **[inferred]**

## 7. Others (brief)
- **Floats/shape-outside across pages**: there is no float fragmentation. The `findOverflow` v0.4.3 path had a special case to skip floats (`v0.4.3:layout.js:560-575`). Floats that straddle a page are clipped or moved whole **[from code reading; no issue confirmed]**. `fragmentainers` has a `page-float.js` handler (`--float: top/bottom` with `--float-reference: page`), which is GCPM page floats, not Word-style anchored floats.
- **Chromium native**: Chromium 131+ renders `@page` margin boxes natively, which conflicts with Paged.js (a "ghost" duplicated footer) ([#248](https://github.com/pagedjs/pagedjs/issues/248)). Chrome 140+ prints mixed orientations natively ([#281](https://github.com/pagedjs/pagedjs/issues/281)). Neither helps an on-screen paged view.
- **Vivliostyle.js [unverified, from memory]**: a more complete CSS paged-media implementation (its own fragmentation layer over browser layout, page floats, better footnotes, vertical writing for CJK). Its core is **AGPL-3.0**, which is a licensing problem for embedding in a proprietary app. It is also sequential and whole-document.
- **Node/no-browser**: not possible. A maintainer says Paged.js "need[s] to have a browser" ([#299](https://github.com/pagedjs/pagedjs/issues/299)).

---

## 8. Verdict

**Do not use or adapt the Paged.js chunker. Take specific ideas only.** Look closely at `fragmentainers` (MIT, active, Chromium-LayoutNG-inspired), mostly as design reference and possibly as code to copy.

Why not:
- Sequential whole-document layout with all pages in the DOM is the opposite of a windowed design. Page numbers depend on CSS counters over all page DOM.
- The `main` branch has severe correctness and performance regressions: dropped table rows, hangs, and a 17–60× slowdown versus 0.4.3, all open.
- The last release was 0.4.3 (2023). RTL is broken at the root (the overflow-column direction assumption), and the team needs Hebrew/Arabic.
- Its input model is HTML+CSS Paged Media (GCPM). Word semantics (keep-with-next, keep-lines-together, widow control, section page sizes, header/footer per section with first/odd/even pages, footnote numbering restarts, fields like PAGE/NUMPAGES/PAGEREF) map imperfectly and are better driven from the document model directly.

### Ideas worth borrowing
1. **The multicol overflow trick is validated.** Paged.js uses exactly this (`page.js:59-63`), and it is why widows/orphans "just work". Keep using it, but apply it at the scale of many columns at once.
2. **Break token = (block id, char offset) plus a little state**, not extracted DOM. Use a sparse tree for nested containers (tables, cells, lists), as in `fragmentainers` `BlockBreakToken{consumedBlockSize, sequenceNumber, childBreakTokens}` / `InlineBreakToken{itemIndex, textOffset}` (`fragmentainers/docs/architecture.md` §5). Store one token per page boundary in an index. That gives random access: to show page *k*, lay out from token *k-1* only.
3. **`reflow(fromIndex)`** (fragmentainers): after an edit or font load, re-paginate from the page before the change and **stop once a new break token equals an old one** (convergence), keeping the rest of the index. Paged.js lacks the convergence stop, and its token equality is buggy (#351). Make equality exact: block id, offset, and container states.
4. **Measure once, break arithmetically.** Build cumulative block heights and binary-search the break (`estimateBreakPoints`). For a paragraph split, get line tops with one `Range.getClientRects()` and binary-search the character offset of the first line on the next page (`offsetAtLine`, `line-box.js:359-405`). Do this instead of Paged.js's per-word Range scan (`textBreak`).
5. **Reuse a single Range object** (`createMeasurer`, `line-box.js:359`) and do batched DOM writes then reads. That means one forced reflow per window, never interleaved style mutation and geometry reads. `fragmentainers` explicitly avoids mutating document stylesheets during layout ("a document sheet mutation forces a full layout", `architecture.md` §3).
6. **Two-pass break scoring** (PERFECT < VIOLATING_ORPHANS_WIDOWS < VIOLATING_BREAK_AVOID < LAST_RESORT; `fragmentainers/src/fragmentation/break-scoring.js`, `architecture.md` §6) for keep-with-next / keep-together chains. If the natural break violates *avoid*, fall back to the best earlier breakpoint recorded during the scan, but only if the kept block can fit on a page at all (Paged.js does this with its 5000px unconstrained-height measurement, `layout.js:1488-1520`). Word's "keep with next" chains can exceed a page, so cap them.
7. **Explicit orphans/widows clamping in JS** (`fragmentainers/src/algorithms/inline-content.js:321-345`) as a safety net when you split by line arithmetic rather than reading multicol output. If you read multicol output directly, set `widows/orphans` from Word's "widow control" (2 or 1) on the paragraph and let Blink do it.
8. **Footnote negotiation as an iterate-to-fixed-point loop**: lay out the body, compute the footnote reservation for the calls on this page, re-lay out if the reservation changed, cap at about 3 iterations, and carry over unfinished footnotes as a parallel flow (fragmentainers §3). The Paged.js policy ideas are worth reusing: the note must sit on the same page as its call line; if even the separator does not fit, push the call line; split long notes with continuation markers; suppress the marker and counter on continuations (`footnotes.js:285-403`, `494-649`).
9. **Split-fragment styling rules** (`base.js:594-631`): on continuation fragments drop first-line indent, space-before, `::first-letter`/drop caps and list numbers. On the fragment before the break drop space-after and bottom border/padding, and justify the last line (`text-align-last: justify` on a justified paragraph split mid-paragraph, `splits.js` `handleAlignment`). Word does the same, except "space before" at page top, which Word suppresses by default (compat options).
10. **Table splitting with repeated header rows**: clone the header rows onto each continuation and copy column widths from the first fragment (`copyWidth`, `dom.js:275-470`). Move a break up to a row where rowspans end (`rowspanNeedsBreakAt`, `layout.js:1365`). For per-cell splitting, treat cells as **parallel flows** and take the min/max of their breaks (fragmentainers `TableRowAlgorithm`). Make header repetition **visible** (Word's "repeat as header row"), unlike Paged.js main.
11. **Segmenting at forced breaks / section and page-size changes** (fragmentainers "measurer segments"): hard page breaks and section breaks are natural restart points. Pagination can be parallelized or invalidated per segment, and page sizes/orientation change per segment. This fits a windowed design well.
12. **Running headers and page counters as data, not CSS.** Compute page number, NUMPAGES, section-relative numbering and STYLEREF-like running text from the page index (token *k* → section, first/odd/even). Do not use CSS counters over page DOM. For PAGEREF/TOC, do a cheap second pass: render with placeholders of estimated width, then re-run only affected pages with `reflow(from)` if the digit count changed.
13. **Zero-progress guard**: if a page makes no progress, force at least one line or block (Paged.js `layout.js:210-213`; fragmentainers bails after 5 zero-progress pages). Without it, oversized images or rows loop forever.

### Pitfalls to avoid (seen in Paged.js)
- Checking overflow only after whole top-level blocks or after every node (perf), and per-word rect scanning. Use binary search and batch reads.
- Using extracted DOM as the continuation state. It makes tokens heavy, non-serializable and order-dependent, and it prevents windowing.
- Weak break-token equality (offset 0 treated as falsy, #351). Single-pass handling after the source ends (#351 item 5).
- **Assuming the overflow column is to the right.** In RTL multicol, columns progress right-to-left. Either force `direction: ltr` on the measuring multicol container and set `direction` on the content inside it (the #308 workaround), or detect column index by comparing rect x to the column origins in a direction-aware way. Also mirror recto/verso and gutters for RTL documents (`chunker.js:431`), and do not use `/\w/` for hyphenation decisions.
- Removing CSS rules from document stylesheets and mutating stylesheets during layout (`chunker.js:174-233`, `target-counters.js`). Each such mutation forces a full style recalc.
- A random UUID `data-ref` on every element plus `querySelector` lookups. Use stable model ids and a `Map`.
- Waiting on images at each check. Pre-size images from the docx extents (Word gives exact sizes), so measurement never waits.
- `line-height: normal` rounding differs between DPR 1 and 2 and between screen and print in Blink (fragmentainers README, "Emulate Print Pixel Ratio"). Pin explicit line heights from Word's paragraph spacing ("exact"/"at least"/multiple), or the computed page breaks drift.
- Not iterating footnote and body negotiation. Greedy passes produce empty or overfull pages.
- Floats/anchored objects: Paged.js has no answer here. Plan Word-style anchored shapes and wrap (square/tight/top-bottom) explicitly. CSS `shape-outside` and floats do not fragment across columns predictably.
