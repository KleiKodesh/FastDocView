# Chromium multicol as a page measurer: what we measured

Chromium is **158.0.8127.36**, run headless through Playwright on Linux. The font is DejaVu Sans, and the page text area is 624×864 px (6.5in×9in at 96dpi), 16px/1.15. All test scripts are in `experiments/` (screenshots not committed):
t1_features.js, t1b_features.js, t2_perf.js, t2b_perf.js, t2c_diff.js, t2d_limit.js, t3_rtl.js, t4_sections.js, t5_7.js, t7b.js, t6_hb.mjs, gen.js. 
Labels used below: [EXP] means measured here. [SRC] means read in the Chromium source. [UNVERIFIED] means neither.

## 1. Which properties work inside multicol (LayoutNG)
| Feature | Result |
|---|---|
| break-before/after: column | Works [EXP] |
| break-before: page | **Ignored** inside multicol, at the top level and in nested multicol (no paginated context) [EXP]. Use `column` for Word page breaks. |
| break-inside: avoid on p | Works: the whole paragraph moves to the next column [EXP] |
| orphans / widows | **Work** [EXP]. With widows:4 the split was 2+4 lines, with widows:1 it was 5+1, and the default (2) gave 4+2. orphans:4 pushed the whole paragraph to the next column. |
| plain div with fixed height | Gets sliced across columns. It is not monolithic. [EXP] |
| img | Monolithic, so it moves to the next column whole [EXP]. An image taller than the column is placed alone and overflows, and the next content starts in the next column [EXP]. |
| box-decoration-break: clone | Works: border and padding repeat on each fragment. Fragment heights were 100+100 with clone and 100+90 with slice [EXP]. |
| table rows | Tall rows split. A short row moves whole, because the cell content follows orphans/widows. `break-inside:avoid` on tr works. [EXP] |
| thead/tfoot repetition | **Only with `break-inside: avoid` on the thead/tfoot, and only if the section height is ≤ 1/4 of the fragmentainer** ([SRC] table_layout_algorithm.cc, which cites crbug.com/1352931). Without that, the header is not repeated [EXP]. With it, HEAD and FOOT repeat in every column [EXP], **but `th.getClientRects()` returns all 4 fragments at the first position (bug)**. Do not read rects of repeated headers. |
| floats | Fragment across the column boundary [EXP] |
| column-span: all | Works, but **it breaks the page model**. After a spanner, every following overflow column starts at the spanner's bottom y, not at y=0 [EXP t1, t4]. Unusable in the measurer. |
| nested multicol | **Fragments correctly** [EXP t4]. Details are in §4. |
| column-height + column-wrap: wrap (Multicol 2) | Supported (`CSS.supports`=true). Shipped in Chrome 145 ([blog](https://developer.chrome.com/blog/multicol-wrapping), [I2S](https://groups.google.com/a/chromium.org/g/blink-dev/c/BHb4yTJLWbc), [SRC] column_layout_algorithm.h `ShouldWrapColumns`). It stacks pages vertically. Page count and timing match the horizontal measurer. |

Pitfall [EXP t2c]: when a block breaks, its first fragment rect is stretched to the end of the column. A fragment's height is therefore not its line count. Continuation fragments do have exact heights.

## 2. Reading the breaks, and how fast it is
Column index in LTR is `round((r.left - container.left) / (colW+gap))`. In RTL it is `round((container.right - r.right) / (colW+gap))` [EXP]. For vertical column-wrap, use `floor((r.top-top)/H)`.

Layout cost, as the median of 5 warm runs. "Layout" is append plus forced layout (offsetHeight). [EXP t2b]
| text | blocks | pages | multicol ms (ms/page) | single tall box ms (ms/page) | read all block rects | JS greedy over tall box |
|---|---|---|---|---|---|---|
| en | 2500 | 355 | 347 (0.98) | 244 (0.69) | 5.8 ms | 12.8 ms |
| he | 2500 | 337 | 373 (1.11) | 310 (0.92) | 5.8 | 11.0 |
| he+en mix | 2500 | 345 | 463 (1.34) | 396 (1.15) | 5.5 | 10.3 |
| he nikud | 2500 | 355 | 583 (1.64) | 459 (1.29) | 4.7 | 6.9 |
| mix | 250 | 35 | 64 | 52 | 0.8 | 1.4 |
| mix (t2, 1 run) | 10000 | 1380 | 2104 | 1582 | 15 | 43 |

- Multicol costs **only about 15–40% more than plain layout**. Almost all of the time is text layout and shaping, not fragmentation.
- `getClientRects` costs about **2 µs per block**. Finding the character offset of each split (binary search with Range on the text node) took **10–13 ms for 215 splits**, about 50 µs per split.
- Column-count cost is linear: 13–15 µs per empty column for 100 to 20,000 columns [EXP]. **Hard cliff:** LayoutUnit saturates at 2^25 = 33,554,432 px. Columns past about 53,770 pages (624px wide) all pile up at x=33554432. For column-wrap the limit is about 38,800 pages (864px tall), and 54,000 pages with column-wrap hung for more than 2 minutes [EXP t2d]. Windowing avoids this anyway.
- Single tall box plus JS greedy fill: the reading cost is small, but it **did not reproduce Chromium's breaks**. It disagreed on 11 of 36 page starts for English and 5–14 for nikud. One cause: Range line rects are glyph boxes, about 1px above the line box, not line-box edges. The other: break-truncated margins and accumulated fractional positions. Matching orphans/widows, avoid, tables and floats in JS is extra work and extra risk. **Verdict: use multicol.** Chromium's breaks are the ground truth for what is displayed, and they cost almost the same.
- Estimated chunk cost: a 20-page window takes about **20–35 ms** to measure (from the per-page figures). Start each chunk at a known page boundary.
- `caretPositionFromPoint` returns nothing for columns that are off screen [UNVERIFIED]. Use the Range binary search instead.

## 3. RTL [EXP t3]
With the same text in containers of `direction: rtl` and `ltr`, the per-block fragment heights and the character offsets of the breaks (192; 108,250; 171) were **identical**. The container direction **changes only the column order**: in RTL the overflow columns go to negative x, to the left of the container. Each block's own `dir` controls its line layout. Mixed bidi and nikud gave no difference in where the breaks fall. Index columns by direction using the formulas above. scrollWidth is the same in both directions.

## 4. Single-column and 2-column sections on the same page [EXP t4]
- **Nested multicol inside the page column works and acts like Word.** A 2-column section with `column-fill: balance` that is shorter than the space left on the page balanced 8/7. A long section filled each page completely and balanced only the last part (5/5). Content after the section continued below it on the same page. A forced page break between sections works when `break-before: column` is put on the section wrapper, which is a child of the measurer.
- `break-before: page` / `column` *inside* the nested section only affects the inner column. It cannot force an outer page break. To do that, split the section into two wrappers.
- column-span: all cannot be used, because it shifts the following pages (§1).
- Measuring each section separately also works, but you have to manage the leftover height on the page yourself.
- **Recommendation:** use nested multicol with balance for continuous section breaks, and an outer `break-before: column` for next-page section breaks.

## 5. Footnotes
`CSS.supports` returns false for `float: footnote`, `footnote-display`, `footnote-policy`, `content: element()` and `position: running()` [EXP]. GCPM footnotes are not implemented. CSSWG is still discussing notes ([#12472](https://lists.w3.org/Archives/Public/public-css-archive/2025Jul/0313.html), [css-gcpm-4](https://drafts.csswg.org/css-gcpm-4/)). Web search mentioned crbug.com/445481941 and crbug.com/1480139 in this context, but I could not confirm what they cover [UNVERIFIED].

Suggested JS approach [not prototyped]:
1. Measure the page as normal.
2. Collect the footnote references whose rects fall in that column.
3. Measure the footnote bodies in a hidden box of page width.
4. Re-measure **that page only** in a one-page measurer of height `H - fnHeight - separator`.
5. If the reference moves off the page, remove its note and iterate. Word also splits long notes and continues them on the next page. Converge within 2–3 iterations.

Because the measurement is per chunk, the extra cost is confined to pages that have footnotes. You can also give a page's last block a `margin-bottom` of the footnote height inside a per-page multicol.

## 6. HarfBuzz directly? [EXP t6_hb.mjs, harfbuzzjs 1.6.4, Node 22]
Shaping whole paragraphs, about 1.04–1.75M chars: 190–270 ms for en/mix (3.9–5.7 Mchar/s) and about 600 ms for nikud. Word-by-word without a cache: 390–930 ms. With a word cache: 22–42 ms, but the synthetic vocabulary is tiny, so that figure is optimistic.

Chromium's **complete** layout of the same amount of text (shaping, UAX#14 breaking, bidi, justification, fragmentation) took 244–460 ms. Shaping alone in WASM is not faster than Chromium's whole pipeline, because Chromium already caches shape results per word. On top of shaping, we would still have to rebuild ICU line breaking, bidi, font fallback, hyphenation, justification, line-height and baseline rules, and margin collapsing. Any mismatch moves the breaks away from what is displayed. **Verdict: no.** It brings no speed gain and adds a real risk of mismatch. (HarfBuzzSharp on .NET: not measured. The same reasoning applies.)

## 7. Zoom [EXP t5_7, t7b]
- `getBoundingClientRect` / `getClientRects` return **transformed** coordinates under `transform: scale(1.5)`: 300×120 became 450×180, while offsetWidth/Height stay unscaled. **Measure in an untransformed box.**
- Changing transform on about 345 pages: 0–3 ms. Changing CSS `zoom`: **290–330 ms of relayout**.
- `zoom` at 0.75, 0.9, 1.1, 1.25, 1.5 and 2 gave identical line counts for all 300 paragraphs. Height differed by at most 0.07% (line-height rounding). It is safe for breaks in this test but costly, and it is not guaranteed for other fonts [UNVERIFIED]. With StandardizedBrowserZoom (stable) its rects are also scaled.
- Sharpness, measured as the share of mid-gray pixels: a static `scale(2)` re-rasters cleanly and matches a real 32px font size (0.367 vs 0.375). At 1.37 the transform and the matching font size were equal (0.475 / 0.479). **But with `will-change: transform`, going from scale 1 to 2 was blurry (0.701)**. Do not set will-change on the zoomed page container, or remove it after the zoom gesture ends.

## Source links
- https://chromium.googlesource.com/chromium/src/+/refs/heads/main/third_party/blink/renderer/core/layout/column_layout_algorithm.cc
- https://chromium.googlesource.com/chromium/src/+/refs/heads/main/third_party/blink/renderer/core/layout/column_layout_algorithm.h (ShouldWrapColumns)
- https://chromium.googlesource.com/chromium/src/+/refs/heads/main/third_party/blink/renderer/core/layout/table/table_layout_algorithm.cc (repeated headers: ≤1/4 fragmentainer and break-inside:avoid; crbug.com/1352931)
- https://chromium.googlesource.com/chromium/src/+/refs/heads/main/third_party/blink/renderer/core/layout/fragmentation_utils.cc
- Specs: https://www.w3.org/TR/css-break-3/ , https://www.w3.org/TR/css-multicol-1/ , https://drafts.csswg.org/css-multicol-2/ , https://www.w3.org/TR/css-tables-3/#repeated-headers
