# Handoff: Pages view, each block laid out about once per page (PR #2)

Read this first, and again after any context summary.

## Task (from the user)

Make the Pages view lay out each block about once per page. Page breaks must come out in good places (user, 2026-12-13: they don't have to match the golden file to the dot; minor differences are fine, a bad layout is not). Report before and after per corpus file: measurements per page, full layout time, time to first page. PR #2 on KleiKodesh/FastDocView: **never merge it.**

## Rules (the user's; local notes a cloud session cannot see)

- **Branches:**
  - FastDocView: push only to branch `claude/sharp-hamilton-kuptih`.
  - KleiKodeshProject: the user's task said to work on that same branch name there too. That overrides the root CLAUDE.md's "cloud sessions push only to master" rule for this task only.
- **Commits:**
  - Author KleiKodesh. No Co-Authored-By line. No model names in commits or the PR.
  - Before each commit, run a QA subagent on the staged diff, and fix what it finds.
  - Every commit body ends with one of these:
    - `User-facing: new|improved|fixed - <Area>: <one plain sentence>` plus `User-facing-he: <the same sentence in Hebrew>`. Area is a name from KleiKodeshProject `.github/scripts/release-glossary.txt` (here `Open file` = `פתח קובץ`).
    - `User-facing: none` for internal work.
- **Claims (VITAL):** claim only what YOU checked or measured in this session; say "not checked" otherwise. NOTES.md,
  docs, comments, this handoff, subagent reports and memory are unverified until checked (see CLAUDE.md, "Verified
  claims only").
- **Long runs:** only in GitHub Actions. Print the key numbers into the log.
- **No hacks:**
  - No timers or threading tricks; fix root causes.
  - Compact typed arrays, no per-page objects.
  - No new caches (disk or in-memory layout stores) without asking.
  - Windowed all the way down.
- **Text in logs and tests:**
  - Never print document text (Hebrew) in logs: numbers only.
  - Never put a Divine Name in test or sample text.
  - English only in code, comments and commits.
- **Never get stuck:** if a step can't be done (a run fails or times out), say so in one line, then fix it or re-run it and go on.
- **Replies:** the user reads this session's replies at claude.ai/code (it can't message the local session). Keep replies short, answer first.
- **Shabbat:** no work from Friday candle lighting in Jerusalem (`TZ=Asia/Jerusalem date`) until Shabbat ends.

## State (2026-12-14, moved from the cloud session to the user's PC)

- **Fixes since 12-13, in their own commits:**
  - a8cc8d3: an empty paragraph is one line and moves to the next page whole (LibreOffice porrst.cxx:422-426, widorp.cxx:242-278); PAGED_LAYOUT_VERSION 25.
  - 5dade67 + 0c66e95: a page that starts inside a table cut by the page before, on the page where that table ends, starts a new pass when the flow's piece of the table is not as tall as the drawn page (`cutsTable`, pagedMeasurer.ts splitStart, pagedLayout.ts measurePass and noteBoundedPass); PAGED_LAYOUT_VERSION 26. This fixes lines shown twice in bug57031.docx on Windows.
  - `BASE_FIXES` holds all 5 fixes, applied with `cherry-pick -X ours`.
- **Golden file** (a78fdd1): recorded from the HEAD side of run 49230372079, not from base. The base (8a11ba7 + fixes) has no noteBoundedPass, so it lays out 5 files differently (corpus lines 78, 175, 550, 636, 804). On those files head's 6-page passes equal its 3-page verify. Status counts: 794 complete, 49 error, 6 timeout.
- **Known, not fixed (user agreed):** fdo78420.docx (line 627). The last page starts at block 210 with 6-page passes and at 211 with 3-page passes. Block 210 is a 32 px empty line; 25.9 px of it fits at the foot of page 24. Only one blank line moves; 25 pages either way. (Corrected 2026-12-24: 210 is LibreOffice's page only while the line itself, 12 pt, fits at the page's foot; its space after need not fit. With less room the line moves whole, 211.) Not checked: whether the 6-page pass also draws part of it on page 24.
- **Check run 49265342325** (push of a78fdd1): running at 14:34 on 12-14. Expected: head passes; verify differs only on line 627.
- **KleiKodeshProject**, branch of the same name: pin at a78fdd1.

## Next

1. Read run 49265342325: head 849/849, verify only 627. Re-run failed jobs if a runner was lost.
2. Update the PR #2 description and its two per-file comments (7666539421, 7666540218) with that run's numbers. Add a8cc8d3, the cut-table fix, the golden taken from head (and why), and fdo78420 under "Found, not fixed".
3. Ask the user about the clean push to master. Never merge PR #2 or push to master without that.

## Older state (2026-12-13)


- **FastDocView branch:** has 2 fixes to the old layout in their own commits.
  - 0e60118: a page starting inside an empty paragraph; PAGED_LAYOUT_VERSION 23.
  - c847044: a break before the page's start inside its block made the page repeat without end; PAGED_LAYOUT_VERSION 24.
  - The golden workflow applies both to the base (master's layout 8a11ba7) via `BASE_FIXES`.
- **Golden file:** test-data/paged-golden/page-starts.txt is removed until it is recorded again.
- **CI run 49075818673** (workflow `paged-layout-golden.yml`, push of c6436c5): 24 shards × base / head / verify. The verify side uses 3-page passes and `--verify-y0`.
- **Earlier full run 49032216647** (before c847044):
  - Head matched base on 849 of 849 files.
  - Measurements per page 3.466 → 1.551 over 793 completed files; median 1.0; 606 files at or under 1.1.
  - The verify side differed on 7 files, all minor except ofz21385-1.doc (fixed by c847044). See NOTES.md, last sections.
- **KleiKodeshProject**, branch of the same name: the app side (SettledBlockCount). Its FastDocView pin is at dc6a638 and must move to the final head.

## Older next steps (done)

1. When run 49075818673 ends, take the base side's `GOLDEN` lines. Find each job's side from the jobs API job name (`corpus (base, N)`), never from log text. Write test-data/paged-golden/page-starts.txt: `file<TAB>status<TAB>starts`, one line per file, ordered by corpus line. Commit and push. That push starts a new run in which the head side checks against the file (`--check`): it must pass.
2. Compare the head side's page breaks with base: block, offset, blanks and repeatsHeader per page. For timeouts, compare the pages both sides reached. Report any file that differs.
3. The verify side may differ a little. Report any file where a page start repeats or a page is badly underfilled, and fix the cause.
4. Update the PR #2 description and its two per-file comments (before → after).
5. Move the KitveiHakodesh/FastDocView pin on the KleiKodeshProject branch to the final FastDocView head, and push.
6. Ask the user whether to watch the PR.

**If a run fails:**
- A runner was lost, or a job was cancelled: re-run the failed jobs (`gh run rerun <id> --failed`).
- A real failure: read the job log, fix the cause, push. The push starts the workflow again with the defaults (base 8a11ba7, full corpus, warm-up each).
- A job running more than 200 minutes is stuck: cancel the run, find the file in the job log, fix, push.
