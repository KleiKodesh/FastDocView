# Text beside objects (Pages view): handoff, 2026-12-31

Branch `wip/text-beside`. The code's state is commit 93a71a57; its message says what was run and what was not. Paused by the user on 2026-12-29;
nothing ran since. Not ready to land. Delete this folder before landing (what lasts goes to NOTES.md, "Text beside an object goes over paragraphs").

Scope when it was paused: bring this piece to its landing with the reviewer's findings, and bugs in it. Not begun, and not to be begun without the
user: older Word modes (design only, branch `wip/objects-moved-up`, 10897f65), cell margins and side borders, the size of EMF / WMF drawings in .doc.

## Columns with objects: the one decision

The rule (LibreOffice wsfrm.cxx `SwLayoutFrame::FormatWidthCols`, `lcl_IsFlyHeightClipped`; sectfrm.cxx `SwSectionFrame::ToMaximize`): a section that goes on past the page
is filled to the page's room. On the page it ends on it has the least height that holds its text and clips no object, up to the page's room; where that is
not enough it is filled. LibreOffice does it in one loop on the real frames.

Ours is `fitColumns` in pagedFloats.ts, run by the measurer and by the drawn page, but WHICH sections end on the page is decided twice:
- the measurer lays every section out filled and asks `endOfColumns(wrapper) === 0`; after balancing it asks again, as those after it may have moved up
  (`ending`), and `endsOn` gives the pages the other sections end on, which get a flow of their own (`ownCut`);
- the drawn page takes it from `next`, the next page's start: a section whose last block is before it.
And each then searches the height by itself (at most `GROWS` = 4 steps, then filled). They agree only as long as both layouts come out the same. Every
fault in columns so far was such a disagreement: layout left over from the filled pass (mended: styles are read before the layout is given back in
`fitFloats`), `endsOn` read before balancing (mended).

My proposal, not built and not tried: the measurer decides, and hands the page the answer: per page the sections that end on it and the height each got (none: filled).
The page sets that height and searches nothing. It has to be kept with the page's start, so look at what the saved layout holds
(`PAGED_LAYOUT_VERSION`, the codec version) and at a section edited while its page is on screen. The coordinator wanted one computation; if this proves
large, its other way was: sections of columns with objects keep master's behaviour, and the one-column gain lands first. The user has not been asked.

## Indents beside an object

`indentFromObjects`: see its comment. Things found out the hard way:
- CSS lets no float stand higher than an earlier one. So the spacer stands before the first object that is lower than the paragraph, and its
  `shape-outside` holds the lines of the paragraph alone; one spacer for each stretch between such objects.
- A new spacer starts as long as the object and is cut the next round. Growing with the paragraph took a round for each line (13 to 18 rounds).
- In balanced columns an indent can send its paragraph to where it needs none, and back, for ever: once taken out and needed again it stays (`left`).
- A list number has no width of its own (width 24, margin -24): it stood in a line without room beside an object as wide as the column. Hence
  `.paged-text-below`.
- Known gaps: an indent beside the second piece of an object cut by the page; the lines under the shorter of two objects at one side; with two objects
  side by side LibreOffice counts the indent from the first, we from the last.
- NOTES.md difference B is out of date: it is now as in LibreOffice. Real Word (scripts/word-indent-beside-object-probe.ps1; words of 6 pt in each line, object
  60 pt high): modes 14 and 15 give an indented paragraph's lines the same room as a plain one's beside the object. The hanging line has the same room too in 15,
  18 pt less in 14; a list's first line has 18 pt less in 15 and 36 less in 14.

## Open

1. Chromium 131 on this code (last seen: the named cases green just before the last three source changes).
2. `OWN_WORDS` in keptPagesCheck.mjs is 1e9, a placeholder: 291 words counted in both browsers before the last speed change. Count, then set.
3. Speed: hard documents 2000 columns 387 -> about 700 ms, 2004 columns-low 352 -> 600, 2003 plain-low 167 -> 350 (one machine, 147). Not explained beyond the rounds above.
4. The reviewer's documents not looked at again: its d1 (147: a word on two pages; the first word has a space before the page break, the first object is a shape
   560x931, margin 40px 8px 6px 0), 2118 and 2210 columns, 2201 columns-note. Its generator: tools/rev2.
5. NOTES.md: difference B; `SwTextFly::ForEach` finds one object a call and the line asks again after it (not "every object that meets the line"); columns
   grow for drawn shapes too, LibreOffice's for fly frames only.
6. FastDocView master was 31ea924e on 2026-12-29 (C# and NOTES, no layout code, as told by the coordinator): merge it.
7. Then the reviewer reads (tabs.ts too), and before landing, in Chromium 147 and 131: the short checks; keptPagesCheck whole, also --scale 1.25 and 0.9; 96 documents from seed 101 and 96
   from 501; the 931 documents beside master (layoutBeside.mjs); both .NET frameworks with --header-edit, --frames, --headers-docx; typecheck. The golden and page-checks
   workflows are the coordinator's to start. The new kinds of the generator (`plain-low`, `columns-low`, `columns3-low-note`) are news to the session of the page ends.

"--fidelity 24" failures were there before (d9142183).

## tools/

My scripts as they were, for one machine: they expect to lie in /home/user/work, this repository in /home/user/fastdocview, and worktrees beside them
(`moved-up`: the commit under a long test, so that the main tree can be edited; `mast`: master; `dev`: 23851eaa). env.sh has the browsers: chrome-headless-shell
147.0.7727.15 and 131.0.6778.204 (Chrome for Testing). Two browsers at once ran 16 GB out of memory. Never edit paged-view/src of a tree while its check runs.

- cases.sh: the named hard documents, both browsers. low.sh, hard.sh, kpall.sh: the random ones, one tree, the whole check.
- trace9b.sh <tree> <147|131> '<case or seed:kind>': the measured flow and each drawn page with its words' places; DUMP=from,to adds the boxes of those blocks, PPP the pages a pass.
  Also prints any console.log in src that begins with "PA".
- timeit.sh: ms for nine hard documents. enter.sh: blocks laid out by Enter with 0, 1, 10, 50 objects.
- short.sh, last.sh, land2.sh, units.sh, r96b.sh, tabs2.sh: rows of checks. fl.sh, bin/: the 96 + 96 documents. gold3.sh, gold131.sh: page starts of the corpus.
- fz.sh, fuzz.sh, one.sh, high.sh, tall.sh, twice.sh, five/, cover.sh: random edits and single faults found earlier. Some patch the check by its text and may need adapting.
- rev2.sh, rev2/: the reviewer's generator.
