# Row spans: how it was checked, and what is in no other note (2026-12-31)

State, results and next step: the body of commit 9c8f1a75; design and sources: NOTES.md "Each cell goes on from its own place". The work passes to another machine.
On 2026-12-31 they were run again from here, on another machine (Linux in the cloud).

## Set up
- `export ROWSPANS_WORK=<scratch folder>`. `FDV` = the tree under test (default: this one). It needs `paged-view/node_modules`, both submodules, and `dotnet build FastDocView.DevServer -c Release`.
- `ln -s $(npm root -g)/playwright paged-view/node_modules/` in each tree: Playwright is not in package.json, and `tc.sh`, `rev.sh` link this folder.
- `DOTNET_ROOT` = the folder that holds `shared/` (apt's SDK: /usr/lib/dotnet). With another one the DevServer does not start and a check dies with "open failed: 500".
- Browsers in `$ROWSPANS_WORK/c147` and `c131`, each with `chrome-headless-shell-linux64/` (Chrome for Testing 147.0.7727.15, the golden's, and 131.0.6778.204). `NODE_PATH=$(npm root -g)` for `shot.cjs`.
- Test a frozen worktree, not the one being edited: vite reloads the page when a source changes and the check dies ("Node.js v22" as its last line).
- Build the DevServer of each tree from its own sources. A linked `bin` of another tree hid the exact-height rows from the first runs.
- On 4 processors run one heavy job at a time.

## Run
| what | how | told |
| --- | --- | --- |
| 931 documents beside the code before | `OTHER=<built worktree of a61fac03> scripts/row-spans/corpus.sh` | `lb-147.txt`, `lb-131.txt`: DIFF, LETTERS, WORSE and a sum. 16 minutes |
| 368 random documents | `matrix.sh` (about an hour) | `matrix.out`: `grep -v "exit 0"`; one line a document: words lost, twice |
| one of them | `STILL=0 tc.sh 131 heights 20` (STILL=0: with its 14 edits), `NEST=1 tc.sh 131 columns 8` (tables in cells; only here, by `tc.py`, not in the committed check) | also `tco/*.txt`: TRACEW where a wrong word stands page by page, TRACES every page's start |
| the same on master | the same with `SRC=<master tree>/paged-view/src` | |
| two columns, 160 documents | `COLS=1 LIMIT=560 KINDS=keep,heightkeephead,keepcanthead,keepall FROM=3010 TO=3035 N=12 rev.sh 147 7238 a`, then `KINDS=keep,heightkeephead,head,plain FROM=3000 TO=3007`, then `KINDS=keep,heightkeephead,keepall FROM=1 TO=8 MODE=edits`; also with 131 | `documents n wrong n` (104, 32 and 24 documents) |
| two columns, cells over rows with set heights | the same with `KINDS=spanheightkeephead PAINTED=1`, seeds 4000-4599 | without `PAINTED` 131 has words "twice" that are only told on the earlier page |
| is a word painted there | `DP=<the earlier page> ... rev.sh`, then `node painted.cjs 131 <its log in rev/>`: colours the words and counts the pixels | 0 pixels: the check's fault, not the page's |
| page starts by the length of a pass | `PASSES=1,2,3,5,8,30 tc.sh 147 heights 11` | `the same` / `OTHER from page n`; heights 11 differs, master too: a paragraph with a footnote at a page's end |
| words by the page's picture | `PAINTED=1` with any `KINDS` of `rev.sh` | finds also what the browser tells on a page and paints on none; some 5 s a document |
| header rows in LibreOffice | `header-rows-lo.py` in an empty folder | how many of 80 words are shown |
| the 84 cases | `LIMIT=900 rev.sh 147 7121 t`, also with 131 (`rev-cases.txt`, the reviewer's) | `cases 84 wrong 0` |
| every page check, then the 84 | `round.sh`; keptPages whole does not end in 45 minutes in 131: run it with `--only` in parts | PASS / FAIL a line, logs in `logs/` |
| page starts beside Word | `playwright/wordPagesCheck.mjs` is on `origin/wip/header-heights` (a1463deb), not here; `worse.py <before> <after>` compares two of its outputs | 159: 489 same, 182 pinned, 163 different (165 before the exact-height rows) |
| counts of an edit | put `counts-block.txt` into `keptPagesCheck.mjs` before "a table all of whose rows keep, in a section", run `SETS='[["rows",2000],["every",1000],["tall",60]]' ... --only COUNTS` | passes, rectangles read, ms |
| look into a page | `trace-source.sh <block>`, `SRC=$ROWSPANS_WORK/srcT PAGE=<n> tc.sh ...`, `node shot.cjs 131 <block> <row>` | `dump.html`, `dump.png` |

## Known, not written elsewhere
- A fault that comes and goes is one of passes: a pass takes as many pages as its time allows, so one page is found now within a longer pass, now as a pass's first. Both must say the same. Run such a seed four times at once; log `starts` at the end of `measure`.
- headerHeightsCheck's "every page" (one long pass for each start) finds what the normal way hides: Chromium 131 told the row beside header rows higher than the page.
- The last mend (`line` in `measure`) uses the path of a row handed on: the page before hides the row and the pass ends there. Look first at tables that end within a pixel of a page's foot.
- Moved starts of the 931, looked into: ProblemExtracting.doc (exact height, `data-cant-split`), forcepoint50-rows-1.doc (page 108 begins in block 95, whose rest is lower now). LibreOffice's own page numbers do not help there: 15 and 66 pages, ours 24 and 129.
- 131, tables in cells 20: words of blocks 31 and 48 (page 71 on) are on no page; 24: not looked into. fdo74605 (line 616): not looked into.
- Open from the floats work (`wip/text-beside`): the random documents "beside objects, among tables" in 131, `keptPagesCheck --only "^beside objects, among" --rounds 1 --seed n`, 1, 2, 4, 10, 11, 14, 17, 19, 20, and with `--scale 1.25` 1, 5, 6, 13, 14, 17, 19, were red on b205dafd; layout version 55 is that work's. Once merged, the "known" mark of seed 11 in keptPagesCheck goes.
- The 23 small commits this work was made of are not pushed: the tree of the last one was the tip's but for NOTES.md.

## On hold until the user says so
- Tables laid out page by page: `wip/page-rows-2` (92adeffe). It is also where the work that grows with the table in two columns is to be mended.
- The Layout tab. Read only, nothing written: no `wip/layout-tab-3` was pushed, in no repository. The old FastDocView `wip/layout-tab-2` (e5e869d7) is two pieces: A, the commands (DocxSectionEditor.cs, journal and undo steps, probes; TS sectionsChanged, repaper, isOldPaper, weightPerPageOf; in the app PageSetupGroup.vue,
  ColumnsDialog.vue, pagedSectionChanges.ts, fastDocViewMovedPlace.ts, page-layout-scenario.mjs), and B, a second paginator. Proposal: take A alone onto today's master. A trial merge had conflicts in 30 files here and 15 in the app.
  Not checked: whether master still needs the mend of "seed 28" (`moved()` in the old planBlocksChanged), and which journal numbers are free (the app's docs/notebook-designs/RULINGS.md says 55 / 56, the handoff 71 / 72).
- `long-pictures.sh <browser> <first> <last>`: random tables of 100 to 220 rows with pictures in their cells: own rows beside the whole table, and words on no page or on two. Seed 13 (Chromium 159, 2027-01-01): 55 words on two pages, with the whole table too; the page after a 435 px picture beside a small floated one begins 384 px above that row.
