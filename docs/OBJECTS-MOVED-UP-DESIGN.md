> Saved, not started (2026-12-28): the user has stopped new work until they say so. No code exists. The coordinator's answers to a, d, g, h come when it starts.

ITEM 3, DESIGN ON PAPER: an object that does not fit under its line is moved up into its page. No code yet.

SOURCES
- LibreOffice (my checkout, a418e2d4; newer than the 24.2.7 that ran): anchoredobjectposition.cxx:504 ImplAdjustVertRelPos (the area is the PAGE frame; its bottom, then its top wins; with bCompat15 the text area),
  objectformattertxtfrm.cxx:116 DoFormatObj, :550 CheckMovedFwdCondition, layouter.cxx:322 InsertMovedFwdFrame, flowfrm.cxx:2630 and calcmove.cxx:1424 (FrameMovedFwdByObjPos keeps it from coming back).
- LibreOffice 24.2.7 and Word 16 run: 21 "full" documents, 20 "three", and today 21 new ones (scripts/make-object-cases.py moved_cases), 9 of them in mode 15 as well; Word through the open run. Page 595 x 798, text 50-748, object 80 x 450, foot 798.

WHAT BOTH DO (modes none, 12, 14; .doc .rtf .odt as .docx)
 1. The object ends at the PAPER's foot (top 348), whatever it covers there: over the page's notes too (moved-notes-30/36/40: 347-797, note lines at 696-741 not narrowed). Higher than the text area, not than the paper (740): the same, 57-797, its top in the
    margin (moved-high-5, -20). Higher than the paper: from the paper's head, cut at its foot.
 2. The lines beside it, from its new top on, get narrower. Lines above keep their width.
 3. Its paragraph may go down by that. Is the letter still on the page, all stays so. Is it not, the page ends before the PARAGRAPH (LO marks the text frame, not the line; moved-inside-7: Word takes the whole paragraph of ten lines, its words before the letter too), the lines
    above are wide again, and the object begins the next page with its paragraph. It is not tried a second time on the page before.
    The letter's own line decides: moved-inside-6, letter in line 5 of a paragraph that goes over the page: the object stays on page 1, the paragraph is cut as usual.
 4. Objects each by itself: two at one place lie over one another (moved-two-100), two beside one another narrow the lines by both (moved-two-140, moved-both-sides).
 5. In columns: the same within the column; its top may stand above where the section begins (moved-section: section from 440, top 348), and then the full-width lines above the section are narrowed too (moved-section-full, both programs).
 6. An object below an offset (60 pt, 100 high at line 40) is moved up to the foot as well.

WHERE THEY DIFFER, AND WHAT I PROPOSE
 a. A table under the moved object. LO: the table stays and the object covers its cells (moved-table-0, -100). Word: table beside it where it has room (0), else the paragraph goes to the next page (100). By your rule "LO's way, but where it takes content away,
    Word's": Word's. It is also what CSS gives: a table beside where there is room, else below; that pushes the paragraph off the page, and rule 3 follows.
 b. The threshold (38/40 lines Word, 41/42 LO; moved-kept: Word sends it on, LO keeps it). It comes from where words break beside it. We go by our own lines: no rule needed.
 c. Mode 15 in .docx: Word ends the page before it at once and keeps it in the text area; LO 24.2.7 moves it up; LO's newer source keeps it in the text area too. Today's way stays (it is Word's and new LO's). In mode 15 it is the LINE
    with the letter (and lines kept with it) that goes, not the paragraph (moved-inside-5/6/7-mode15, moved-kept-mode15): as we do now.
 d. A shape or text box of a .docx: LO leaves it, cut at the edge; Word moves it up as a picture. Cut = content taken away, so Word's: moved up.
 e. wrapTopAndBottom: left alone, as you said. In a cell: the row goes on as today; layoutInCell off: LO's (the row stays, a picture is moved up).
 f. Three left objects, no room for the third: LO puts it right of both, over the margin while on the paper; else under the first. Your question, is it still on the page: in noroom it is (3 x 180 = 540 from 50: ends at 590 of 595).
 g. Mode 15, objects of one side: LO one over the other. That hides an object's content behind another, Word does the same: both agree, so it is copied; allowOverlap="0" only in Word (beside one another): Word's, as LO would cover.
 h. Objects in a footnote: LO never lets the note's text go round (but in a table), Word neither in older modes, round it in mode 15. The object then covers the note's words. Both programs agree for older modes, so copied there; mode 15: Word's (round), as nothing is
    covered. .odt: LO's. If you would rather never cover words, say so: then only the named difference stays as today.

HOW, IN OUR CODE
 - Reader: one more value in the object's style, `--moves-up:1` (.docx mode <= 14 / none, .doc, .rtf, .odt with text beside; not wrapTopAndBottom, not in a cell with layoutInCell). The page knows its own paper height and margins (PageGeometry). FORMAT_VERSION goes up.
 - fitFloats (one rule, measurer and drawn page alike), per object in document order, where today `isAbove` leads to breakLine:
     1. top = paper height - object's height, not above the paper's head; from the text area's top it may be negative.
     2. The object leaves the flow: in its place `template.paged-object-kept`; drawn on the page at (its left, top) by the way page-placed objects have already (placeOnPage). The measurer draws nothing.
     3. A stand-in float without content stands in the flow: first child of the last paragraph that begins at or above `top` (a table there: right before the table; in a section of columns whose top is lower than `top`: one stand-in above the section
        and one in the column, NOT TRIED in CSS yet), as wide as from the column's side to the object's far edge, high to the column's foot, with
        `shape-outside: inset(...)` so that only lines from `top` on are narrowed. Tried in 131 and 147 (item3-css.mjs). Several objects of one side in one stand-in: `shape-outside: polygon` of their union (NOT TRIED yet), which gives rule 4 (over one another, not pushed beside).
     4. settle. The letter's line still in this column: done.
     5. Else the stand-in goes, the object comes back, the page ends before the paragraph {block, offset 0}. The next page begins with it; nothing stands above it there, so it is not sent on again. No memory needed: the decision is made top to bottom, once a page, from
        the page's start alone. So a kept page and a fresh one agree, and it cannot loop.
 - Deleted in the same change: for these objects the lift to the text area's foot (`lift`) and the line-wise `breakLine` loop; both stay only for mode 15 and own-line objects, which use them by rule. The named difference "lies over lines of its own page" goes away.
 - The page's notes: the object lies over them, as in both programs.
 - removeFloatDrawing takes stand-ins out; offsets are unchanged (no text). Selection, copy, find: by the letters, as for page-placed objects now.

WORK
 - One object that moves up: one layout of the page more; one that must go on: two more. Only for the page it is on. Nothing for pages without such an object.
 - Kept heights: blocks above the object that would be narrowed may be boxes of kept height in a pass. They must be laid out: walking back from the object's block by the kept heights until its height is covered, so at most one page of blocks. Same walk in the edit
   path: an Enter above costs the page and that. Checked by counts at 1,000 and 50,000 paragraphs, as "an Enter costs the pages shown".
 - The page laid out twice (reported today) goes out first, so that this does not come on top.

TESTS
 - All 62 documents (and the 9 in mode 15) of both programs as data (objects' places, first word of page 2, table's left), run through besideCheck; named differences listed with their reason, one that is none any more fails.
 - Random documents: the generator gets `--moves-up` objects and notes; 96 + 96 in both browsers. The 931 documents beside master and LO's counts (tdf146984 must be 2 pages; at-char-image-copy 2).

NOT ASKED: an object moved up over a footer that has text (the notes case says it covers).
WHAT I NEED FROM YOU: a yes or no to a, d, g, h. Nothing else is open.

MEASURED ANSWERS (places in pt, first and last line of a page, red = the object's left, top, right, bottom; lo = LibreOffice 24.2.7, word = Word 16; 2: moved-inside, 3: the rest and mode 15)

```
== lo
moved-both-sides 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 130) red [(50, 498, 128, 797), (350, 398, 428, 797)] ['line 26@448x50', 'ANCHOR@508x130']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-high-0 2 pages
    p1 lines 46 (58, 'ANCHOR', 50)..(733, 'line 45', 50) red [(150, 50, 228, 789)] ['ANCHOR@58x50', 'line 26@448x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-high-20 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 58, 228, 797)] ['ANCHOR@358x50', 'line 26@448x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-high-5 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 58, 228, 797)] ['ANCHOR@133x50', 'line 26@448x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-kept 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 50', 50) red [(150, 348, 228, 797)] ['kept 0@688x50', 'ANCHOR@718x50']
    p2 lines 9 (58, 'line 51', 50)..(178, 'line 59', 50) red [] []
moved-notes-30 2 pages
    p1 lines 47 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [(150, 348, 228, 797)] ['line 26@448x50', 'ANCHOR@508x50', '1note 0 words @696x50']
    p2 lines 18 (58, 'line 42', 50)..(313, 'line 59', 50) red [] []
moved-notes-36 2 pages
    p1 lines 47 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [(150, 348, 228, 797)] ['line 26@448x50', 'ANCHOR@598x50', '1note 0 words @696x50']
    p2 lines 18 (58, 'line 42', 50)..(313, 'line 59', 50) red [] []
moved-notes-40 2 pages
    p1 lines 47 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [(150, 348, 228, 797)] ['line 26@448x50', 'ANCHOR@658x50', '1note 0 words @696x50']
    p2 lines 18 (58, 'line 42', 50)..(313, 'line 59', 50) red [] []
moved-section 3 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 46 line 6', 50) red [(70, 348, 148, 797)] ['ANCHOR line 55@553x150']
    p2 lines 12 (58, 'line 68', 50)..(223, 'line 79', 50) red [] []
    p3 lines 5 (58, 'line 90', 50)..(118, 'line 94', 50) red [] []
moved-table-0 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 130) red [(50, 348, 128, 797)] ['cell 0 two@418x56', 'cell 0 two@433x56', 'cell 0 two@448x56', 'cell 0 two@463x56', 'cell 0 two@478x56', 'ANCHOR@598x130']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-table-100 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 348, 228, 797)] ['cell 0 two@418x56', 'cell 0 two@433x56', 'cell 0 two@448x56', 'cell 0 two@463x56', 'cell 0 two@478x56', 'ANCHOR@598x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-table-400 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(450, 348, 528, 797)] ['cell 0 two@418x56', 'cell 0 two@433x56', 'cell 0 two@448x56', 'cell 0 two@463x56', 'cell 0 two@478x56', 'ANCHOR@598x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-two-100 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 348, 228, 797)] ['line 26@448x50', 'ANCHOR@508x50', 'SECOND@553x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-two-140 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 348, 268, 797)] ['line 26@448x50', 'ANCHOR@508x50', 'SECOND@553x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
== word
moved-both-sides 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 130) red [(50, 497, 128, 797), (350, 397, 428, 797)] ['line 26@448x50', 'ANCHOR@508x130']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-high-0 2 pages
    p1 lines 46 (58, 'ANCHOR', 50)..(733, 'line 45', 50) red [(150, 49, 228, 789)] ['ANCHOR@58x50', 'line 26@448x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-high-20 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 57, 228, 797)] ['ANCHOR@358x50', 'line 26@448x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-high-5 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 57, 228, 797)] ['ANCHOR@133x50', 'line 26@448x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-kept 2 pages
    p1 lines 41 (58, 'P0 some words ', 50)..(658, 'kept 1', 50) red [] ['kept 0@643x50']
    p2 lines 11 (58, 'ANCHOR', 50)..(208, 'line 59', 50) red [(150, 50, 228, 499)] ['ANCHOR@58x50']
moved-notes-30 2 pages
    p1 lines 45 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [(150, 347, 228, 797)] ['line 26@448x50', 'ANCHOR@508x50', 'note 0 words o@696x50']
    p2 lines 19 (58, 'line 41', 50)..(328, 'line 59', 50) red [] []
moved-notes-36 2 pages
    p1 lines 45 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [(150, 347, 228, 797)] ['line 26@448x50', 'ANCHOR@598x50', 'note 0 words o@696x50']
    p2 lines 19 (58, 'line 41', 50)..(328, 'line 59', 50) red [] []
moved-notes-40 2 pages
    p1 lines 45 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [(150, 347, 228, 797)] ['line 26@448x50', 'ANCHOR@658x50', 'note 0 words o@696x50']
    p2 lines 19 (58, 'line 41', 50)..(328, 'line 59', 50) red [] []
moved-section 3 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 46 line 6', 50) red [(70, 347, 148, 797)] ['ANCHOR line 55@553x150']
    p2 lines 12 (58, 'line 68', 50)..(223, 'line 79', 50) red [] []
    p3 lines 5 (58, 'line 90', 50)..(118, 'line 94', 50) red [] []
moved-table-0 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 130) red [(50, 347, 128, 797)] ['cell 0 two@418x131', 'cell 0 two@433x131', 'cell 0 two@448x131', 'cell 0 two@463x131', 'cell 0 two@478x131', 'ANCHOR@598x130']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-table-100 2 pages
    p1 lines 36 (58, 'line 0', 50)..(583, 'line 35', 50) red [] ['cell 0 two@418x51', 'cell 0 two@433x51', 'cell 0 two@448x51', 'cell 0 two@463x51', 'cell 0 two@478x51']
    p2 lines 24 (58, 'ANCHOR', 50)..(403, 'line 59', 50) red [(150, 50, 228, 499)] ['ANCHOR@58x50']
moved-table-400 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(450, 347, 528, 797)] ['cell 0 two@418x51', 'cell 0 two@433x51', 'cell 0 two@448x51', 'cell 0 two@463x51', 'cell 0 two@478x51', 'ANCHOR@598x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-two-100 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 347, 228, 797)] ['line 26@448x50', 'ANCHOR@508x50', 'SECOND@553x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-two-140 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 347, 268, 797)] ['line 26@448x50', 'ANCHOR@508x50', 'SECOND@553x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
== lo2
moved-inside-2 1 pages
    p1 lines 32 (58, 'P0 some words ', 50)..(523, 'line 59', 50) red [(150, 200, 228, 649)] ['BEGINS some wo@208x50']
moved-inside-5 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 57', 50) red [(150, 348, 228, 797)] ['BEGINS some wo@448x50']
    p2 lines 2 (58, 'line 58', 50)..(73, 'line 59', 50) red [] []
moved-inside-6 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 51', 50) red [(150, 348, 228, 797)] ['BEGINS some wo@538x50']
    p2 lines 8 (58, 'line 52', 50)..(163, 'line 59', 50) red [] []
moved-inside-7 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line up to its', 50) red [(150, 348, 228, 797)] ['BEGINS some wo@628x50']
    p2 lines 13 (58, 'more words tha', 50)..(238, 'line 59', 50) red [] []
== word2
moved-inside-2 1 pages
    p1 lines 33 (58, 'P0 some words ', 50)..(538, 'line 59', 50) red [(150, 200, 228, 649)] ['BEGINS some wo@208x50']
moved-inside-5 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 54', 50) red [(150, 347, 228, 797)] ['BEGINS some wo@478x50']
    p2 lines 5 (58, 'line 55', 50)..(118, 'line 59', 50) red [] []
moved-inside-6 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'words that fil', 50) red [(150, 347, 228, 797)] ['BEGINS some wo@583x50']
    p2 lines 12 (58, 'up to its end ', 50)..(223, 'line 59', 50) red [] []
moved-inside-7 2 pages
    p1 lines 35 (58, 'P0 some words ', 50)..(568, 'the line up to', 50) red [] []
    p2 lines 23 (58, 'BEGINS some wo', 50)..(388, 'line 59', 50) red [(150, 50, 228, 499)] ['BEGINS some wo@58x50']
== lo3
moved-inside-2-mode15 1 pages
    p1 lines 32 (58, 'P0 some words ', 50)..(523, 'line 59', 50) red [(150, 200, 228, 649)] ['BEGINS some wo@208x50']
moved-inside-5-mode15 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 57', 50) red [(150, 348, 228, 797)] ['BEGINS some wo@448x50']
    p2 lines 2 (58, 'line 58', 50)..(73, 'line 59', 50) red [] []
moved-inside-6-mode15 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 51', 50) red [(150, 348, 228, 797)] ['BEGINS some wo@538x50']
    p2 lines 8 (58, 'line 52', 50)..(163, 'line 59', 50) red [] []
moved-inside-7-mode15 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line up to its', 50) red [(150, 348, 228, 797)] ['BEGINS some wo@628x50']
    p2 lines 13 (58, 'more words tha', 50)..(238, 'line 59', 50) red [] []
moved-kept-mode15 2 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 50', 50) red [(150, 348, 228, 797)] ['kept 0@688x50', 'ANCHOR@718x50']
    p2 lines 9 (58, 'line 51', 50)..(178, 'line 59', 50) red [] []
moved-notes-40-mode15 2 pages
    p1 lines 47 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [(150, 348, 228, 797)] ['line 26@448x50', 'ANCHOR@658x50', '1note 0 words @696x50']
    p2 lines 18 (58, 'line 42', 50)..(313, 'line 59', 50) red [] []
moved-rows-100 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'ANCHOR', 50) red [(150, 348, 228, 797)] ['ANCHOR@733x50']
    p2 lines 23 (58, 'line 37', 50)..(388, 'line 59', 50) red [] []
moved-rows-400 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'ANCHOR', 50) red [(450, 348, 528, 797)] ['ANCHOR@733x50']
    p2 lines 23 (58, 'line 37', 50)..(388, 'line 59', 50) red [] []
moved-section-full 3 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 45 line 6', 50) red [(70, 348, 148, 797)] ['ANCHOR line 54@568x150']
    p2 lines 14 (58, 'line 66', 50)..(253, 'line 79', 50) red [] []
    p3 lines 5 (58, 'line 90', 50)..(118, 'line 94', 50) red [] []
moved-table-0-mode15 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 130) red [(50, 348, 128, 797)] ['cell 0 two@418x56', 'cell 0 two@433x56', 'cell 0 two@448x56', 'cell 0 two@463x56', 'cell 0 two@478x56', 'ANCHOR@598x130']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-table-100-mode15 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(150, 348, 228, 797)] ['cell 0 two@418x56', 'cell 0 two@433x56', 'cell 0 two@448x56', 'cell 0 two@463x56', 'cell 0 two@478x56', 'ANCHOR@598x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
moved-table-400-mode15 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'line 45', 50) red [(450, 348, 528, 797)] ['cell 0 two@418x56', 'cell 0 two@433x56', 'cell 0 two@448x56', 'cell 0 two@463x56', 'cell 0 two@478x56', 'ANCHOR@598x50']
    p2 lines 14 (58, 'line 46', 50)..(253, 'line 59', 50) red [] []
== word3
moved-inside-2-mode15 1 pages
    p1 lines 33 (58, 'P0 some words ', 50)..(538, 'line 59', 50) red [(150, 200, 228, 649)] ['BEGINS some wo@208x50']
moved-inside-5-mode15 2 pages
    p1 lines 29 (58, 'P0 some words ', 50)..(478, 'line up to its', 50) red [] ['BEGINS some wo@433x50']
    p2 lines 18 (58, 'fill the line ', 50)..(313, 'line 59', 50) red [(150, 50, 228, 499)] ['go on ANCHOR a@73x50']
moved-inside-6-mode15 2 pages
    p1 lines 34 (58, 'P0 some words ', 50)..(553, 'line up to its', 50) red [] ['BEGINS some wo@508x50']
    p2 lines 18 (58, 'fill the line ', 50)..(313, 'line 59', 50) red [(150, 50, 228, 499)] ['go on ANCHOR a@73x50']
moved-inside-7-mode15 2 pages
    p1 lines 39 (58, 'P0 some words ', 50)..(628, 'line up to its', 50) red [] ['BEGINS some wo@583x50']
    p2 lines 18 (58, 'fill the line ', 50)..(313, 'line 59', 50) red [(150, 50, 228, 499)] ['go on ANCHOR a@73x50']
moved-kept-mode15 2 pages
    p1 lines 39 (58, 'P0 some words ', 50)..(628, 'line 3', 50) red [] []
    p2 lines 13 (58, 'kept 0', 50)..(238, 'line 59', 50) red [(150, 80, 228, 529)] ['kept 0@58x50', 'ANCHOR@88x50']
moved-notes-40-mode15 2 pages
    p1 lines 44 (58, 'line 0', 50)..(741, 'note 3 words o', 50) red [] ['line 26@448x50', 'note 0 words o@696x50']
    p2 lines 20 (58, 'ANCHOR', 50)..(343, 'line 59', 50) red [(150, 50, 228, 499)] ['ANCHOR@58x50']
moved-rows-100 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'and go on', 51) red [] []
    p2 lines 27 (58, 'line 29', 50)..(448, 'line 59', 50) red [(150, 95, 228, 544)] ['ANCHOR@103x50']
moved-rows-400 2 pages
    p1 lines 46 (58, 'line 0', 50)..(733, 'and go on', 51) red [] []
    p2 lines 27 (58, 'line 29', 50)..(448, 'line 59', 50) red [(450, 95, 528, 544)] ['ANCHOR@103x50']
moved-section-full 3 pages
    p1 lines 46 (58, 'P0 some words ', 50)..(733, 'line 44 line 6', 50) red [(70, 347, 148, 797)] ['ANCHOR line 53@583x150']
    p2 lines 16 (58, 'line 64', 50)..(283, 'line 79', 50) red [] []
    p3 lines 5 (58, 'line 90', 50)..(118, 'line 94', 50) red [] []
moved-table-0-mode15 2 pages
    p1 lines 36 (58, 'line 0', 50)..(583, 'line 35', 50) red [] ['cell 0 two@418x51', 'cell 0 two@433x51', 'cell 0 two@448x51', 'cell 0 two@463x51', 'cell 0 two@478x51']
    p2 lines 24 (58, 'ANCHOR', 130)..(403, 'line 59', 130) red [(50, 50, 128, 499)] ['ANCHOR@58x130']
moved-table-100-mode15 2 pages
    p1 lines 36 (58, 'line 0', 50)..(583, 'line 35', 50) red [] ['cell 0 two@418x51', 'cell 0 two@433x51', 'cell 0 two@448x51', 'cell 0 two@463x51', 'cell 0 two@478x51']
    p2 lines 24 (58, 'ANCHOR', 50)..(403, 'line 59', 50) red [(150, 50, 228, 499)] ['ANCHOR@58x50']
moved-table-400-mode15 2 pages
    p1 lines 36 (58, 'line 0', 50)..(583, 'line 35', 50) red [] ['cell 0 two@418x51', 'cell 0 two@433x51', 'cell 0 two@448x51', 'cell 0 two@463x51', 'cell 0 two@478x51']
    p2 lines 24 (58, 'ANCHOR', 50)..(403, 'line 59', 50) red [(450, 50, 528, 499)] ['ANCHOR@58x50']
```
