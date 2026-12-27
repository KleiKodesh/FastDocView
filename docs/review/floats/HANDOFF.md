# Floating objects at a page's edge (step B2): state on 2026-12-27

Repo FastDocView, branch `golden-read`, tip 6da4d77f. **No code of the rule is written: no tracked file changed.** Only untracked file in the
tree: `paged-view/playwright/_shoot.mjs` (screenshot helper, not for a commit). Also untracked/ignored: symlink `paged-view/node_modules/playwright`.
Everything below comes from reading and from the logs. Nothing of the design was run.

Not in git, a new session has to make them again: small cases `/home/user/work/small/{0..3}.log` + `d0..d3/*.docx`, whole results
`/home/user/work/f147/*.log`. Same seeds again: `breakWordsCheck.mjs --floats --whole --seeds <n,..> --keep <folder>`.

## What was run (by the coordinator, Chromium 147.0.7727.15 only)
96 seeds from 101: FAIL 120 124 125 130 137 142 147 150 151 155 156 157 161 171 172 174 176 177 182 187 190 191 192 (as on GitHub).
Not run: Chromium 131, seeds from 501, the plain/known documents, pageEdges/keptPages/breakLine/pagedDrawing checks locally.
By eye beside LibreOffice 24.2 (120, 125, 172, 190): the faults are real, LibreOffice shows each word once. Real Word: not compared.

## Causes (all grouped by READING the code and the small cases; none proved by a measurement)
A. **An object of the page before reaches into this page.** The page draws its first block whole, pulled up by y0 (`pagedFlow.ts:400`); y0 comes
   from the block laid out whole (`pagedMeasurer.ts:766` probeTop), so an object higher than the lines above the start hangs into the page, and the
   text wraps around it other than measured. Mostly the line ends in a break right after the object.
   Seeds 124 125 137 171 187 192 (object shown twice); 120 142 172 (text wrapped otherwise, words lost at the foot); probably 161, 174
   (first paragraph is `{float}{page}` or `{float}{column}`), and the first page of 176.
B. **Objects in two-column sections are never looked at**: `pagedFloats.ts:40` keeps only floats whose `.paged-block` is a child of the container;
   in columns its parent is `.paged-columns`. Chromium moves the object on alone. The drawn page also finds the block of its end only as
   `:scope > .paged-block` (`pagedView.ts:2109`). Seeds 130 147 150 151 156 157 177 182 190 191 (125 is in a two-column document too, but cause A).
C. **No text after the object**: `textAfter` (`pagedFloats.ts:138`) gives null, or a break stands between and the text after is already in the next
   column, so `pagedFloats.ts:46` goes on without doing anything. Seeds 176 (last paragraph is only an object, W039 lost), probably 156 (with B).
D. **155: not explained.** `{float:200:40:W209}W210 {float:60:600}` under empty paragraphs and a note; W209 on no page. The large object is probably
   lifted (empty paragraphs do not count in `isShownAbove`, :173); why W209 is lost needs a look at the drawn page.
Most useful measurement: for 155, 161, 174, 182 the rectangles and columns of floats, anchor lines and page starts, in the measuring box and drawn page.

## LibreOffice, opened (core a418e2d, /home/user/libreoffice/core, sparse sw/source/core + sw/inc)
- `anchoredobjectposition.cxx:504 ImplAdjustVertRelPos`: an object below the area's foot is lifted to end there, never above the area's top. Area =
  page frame, or the page's body (compat 15, not wrap-through, relative to paragraph/line). Not the column.
- `environmentofanchoredobject.cxx:64 GetVertEnvironmentLayoutFrame`: without follow-text-flow the page frame; with it up to cell, fly, header,
  footer, footnote or page body. Never a column frame.
- `tocntntanchoredobjectposition.cxx:138 CalcPosition`: placed from the text frame that holds the anchor character; relative to paragraph, the
  paragraph's first frame if on the same page. Not fitting and not follow-text-flow: lifted, stays on the page. The function's end was NOT read.
- same file `:1205 CalcOverlap`: returns where overlap is allowed; else moves down below the earlier object of the same anchor frame. The test
  documents have `allowOverlap="0"`; ours does not do this (a difference to name or build).
- `flycnt.cxx:1487 RegisterAtCorrectPage`: one page only, that of its vertical orientation frame. `:352 MakeAll`: loop control when the anchor moves on.
- `txtfly.cxx:876 InitAnchoredObjList`: text wraps only around its own page's objects. `anchoredobject.cxx:727 FindAnchorCharFrame`.
- NOT opened: the follow frame code (`text/frmform.cxx`), on which the first idea below leans. Read it first.

## Design so far: ideas, not built, not tested
1. **A page that begins inside a paragraph with an object anchored before the start begins that paragraph again there**, as inline blocks do already
   (`hideTextBefore` / `hideNodesBefore`, `pagedFlow.ts:644`, `:661`, class `paged-cut-hidden`): everything up to the last letter before the start (with
   its blanks and points), or up to the last break before it, is hidden, its objects with it. Believed to be LibreOffice's follow frame (not read).
   This replaces the earlier idea of cutting the object at the page's top.
   - One function for buildFlow and for probeTop's clone; y0 still by the same formula from that clone (0 usually; one line where a `<br>` stands
     between, more where the page begins with a picture).
   - The boxes around the cut need no space, border, padding above and no first-line indent (a class such as `paged-goes-on`, also in PAGE_CLASSES
     so removePageDrawing takes it off).
   - Only where an object stands before the cut; other paragraphs keep y0 as today. Not for a cut in a table cell or inside an object's own text.
   - `this.probed` is kept per block: with this it depends on the start too. The clone in the box has its breaks not marked done; do not mark them in
     the box itself (that changes its layout).
   - `takeOut` (`pagedFloats.ts:189`) should then have nothing to do and go. Check for blocks that are not paragraphs.
2. **The anchor's own line instead of "the text after"**: the letter or `<br>` right after the object; after a blank, a break or at the end the line of
   the letter before it; else the paragraph's own first rectangle (the `<p>`, not the `.paged-block`: its space above may stand in the column before).
   A `.page-break` element cannot serve: `break-before` puts it in the column after.
3. **Object in a later column than its anchor**: lift if nothing is shown above, else the page ends before the line (as now).
   **In an earlier one** (its line went on without it) with something above: the page ends before the line too.
4. **Columns**: place = page and inner column (the wrapper's fragment, as `endPagesInColumns`, `pagedFlow.ts:772`; right to left counted from the right).
   Line to the next inner column with breakLine, the mover sized by the wrapper's column height; from the last one the page ends. Later pages: only
   report the cut. `lineOf` must also compare places, not tops alone. Open: balanced columns with a mover; `endPagesInColumns` again after a line moved;
   an object taller than a wrapper that starts low on the page (to a fresh page?); pagedView.ts:2109 must find the block inside `.paged-columns`.
   LibreOffice's limit is the page, not the column, and it wraps the column's text above: a difference to name.
Known gaps to name or solve: a picture object without text exactly at a start's offset (which page it is on cannot be read from the offset); a page
beginning at an inline picture right after such an object; objects in `.paged-paragraph` (inline blocks) and table cells stay out.
The .docx HTML puts paragraph-relative objects at the paragraph's start (`WordParagraphFloats.cs`, only partly read), so in 155 and 182 both stand first.

PAGED_LAYOUT_VERSION: page starts of such documents change. 47 is on golden-read, master has 46, so 47 can stay as long as it has not landed.

## Next step
1. Read `text/frmform.cxx` (follow frames), the end of CalcPosition, `placeOnPage` in pagedView.ts (objects in hidden text), WordParagraphFloats.cs.
2. Measure 155, 161, 174, 182. Then build 1 alone and run the seeds of A, then 2 + 3, then 4.
3. NOTES.md "The edges of a page": the "Open (2026-12-27)" paragraph goes, differences are named.
Acceptance: 96 seeds from 101 and 96 from 501 green in Chromium 147 and 131; plain and known documents of breakWordsCheck, pageEdgesCheck,
keptPagesCheck, breakLineCheck, pagedDrawingCheck green in both; typecheck. Never edit paged-view/src while a browser check of that tree runs.
