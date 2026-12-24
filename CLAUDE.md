# FastDocView

Standalone library, own **public** repo (github.com/KleiKodesh/FastDocView), submodule of the app
at `KitveiHakodesh\FastDocView`. **Goal: instant preview of .doc/.docx** (and odt/rtf/txt/mhtml):
any window of paragraphs to HTML in milliseconds, any file size. **Speed beats formatting coverage** (preview only; editing follows the docx-fidelity canon below).

Read first: [REFERENCES.md](REFERENCES.md) (authoritative sources, in order),
[NOTES.md](NOTES.md) (design, measurements, limits), [LEARNINGS.md](LEARNINGS.md) (append only).
Naming: full words, siblings share a prefix, one concept one name, no `utils`.

## Verified claims only (VITAL, user 2026-12-13)

Never state anything about the code, the data, Chromium, Word or LibreOffice that you did not verify yourself, in this
session. Text you READ is not verification: NOTES.md, docs, code comments, commit messages, an earlier session's handoff,
a subagent's report and your own memory are all unverified until you check them (read the code path, run it, measure it,
or test it in a browser / Word). Before every claim ask: "did I check this, here, now?" If not: check it first, or say
plainly "not checked" and how it could be checked. Never pass on a claim from a note as fact.

## Editing: docx fidelity with MS Word, both ways (CANON, user 2026-12-20)

Every FastDocView / notebook (booknotes) editing feature: what we write shows the same in MS Word (standard OOXML per ECMA-376 and
[MS-OI29500], schema order kept, every part / attribute / child not edited copied unchanged (inside an edited part, elements we did not edit kept as written), Word opens it without
repair), and what Word writes we read, show and keep on save everything Word wrote, including the parts we do not show or support. Per feature in CI: schema check, read-back of the saved
values, tests on Word-saved samples, and Word's own check in real MS Word (it runs in GitHub Actions without a license, driven by COM: docx-package-save.yml). LibreOffice read-back is not proof of Word fidelity: where they differ, Word wins.
Full rule: the app's KitveiHakodesh/docs/NOTEBOOK-EDITOR-BRIEF.md, dogma 10.

## The paradigm - never break it (VITAL)

Data is loaded **WINDOWED, always**. Only blocks near the viewport are read, parsed, rendered and
sent; never the whole document - not on first open, not for small files. One streaming index pass
records everything needed to jump anywhere; the index call returns counts, never content.

- .docx: zran deflate checkpoints (own inflater) over document.xml and notes parts; per-block
  offsets, kinds, styles, list labels, headings, note refs. Notes read on demand.
- .doc: piece table gives random access; FKP formatting on demand.
- Never hold whole-document text/XML in memory - bounded caches only.
- Whole-document facts (numbering, note numbers, SEQ, open fields) are computed at index time.
- Ideas from other projects only in index-time or per-block form; no whole-document DOM passes.

## Scope and direction

- Only what prints is in scope. Comments / tracked-changes markup: "won't do (not printed)" in
  docs/UNSUPPORTED-FEATURES.md.
- Targets: net48 (VSTO), native AOT, WASM. Core is `Stream` in, pure managed: no P/Invoke,
  reflection or `System.Drawing`.
  One exception (user, 2026-12-25): `Html/WindowsFontFamilies.cs` calls Windows' DirectWrite to find a font's file, only on Windows.
- `WordIndexPolicy`: small files one in-memory pass, big ones a sidecar (default 8 MB text;
  change only with a measurement).
- Block API (`index` + `html` + `notes`) mirrors `seforimApi.getLinesPaged`. Notes follow Word's
  continuous view: inline refs, bodies in a notes pane/tooltip.
- **Book view is NEVER FastDocView**: separate feature folder, route, stores, names; only shared
  components are borrowed.

## Layout

- `SeekableDeflate\`, `TextEncodingDetection\` - own repos, submodules (`git submodule update --init`).
- `…/Docx`, `…/DocBinary`, `…/Odt`, `…/Rtf`, `…/Markup` (txt + MHTML) - one reader per format.
- `…/Html`, `…/DocxHtml` - formatting models, CSS, block/table/note to HTML.
- `samples/` - two real test files (.doc 40 MB, .docx 87 MB). `test-data/` - ~5,000 third-party stress docs.
- `FastDocView.Tests` - console harness, must print ALL PASSED (`--help`-style modes: `--real`,
  `--audit`, `--corpus <list>`, per-format modes).
- `FastDocView.DevServer` (port 5188) + `vue-demo` (Vite 5189) - the live rig running the app's
  real `FastDocViewPage` with only the transport swapped. `FastDocView.Viewer` - obsolete.

## Verifying

- Live only, never screenshots: `npm run dev` in `vue-demo`, Playwright `playwright/appCheck.mjs <file>`;
  read DOM, console and `window.__fastDocViewTest.state()`.
- Core reader/renderer changes: full harness + `--corpus ../test-data` (0 crashes; broken files
  fail with a clear error). Small changes: one targeted check. Long runs in GitHub Actions.
- Speed claims need numbers (open/reopen ms, text-shown ms, window ms, heap).
- Synthetic fixtures carry a version suffix; bump it when the generator changes.

## Rules

- **Never get in Word's way**: every open goes through `WordDocumentFileStream` (`OpenShared`),
  never `File.OpenRead`. No handle held between windows; a save is detected
  (`WordDocumentSourceChangedException`) and the host reopens. `WordCoexistenceTest` must pass.
- **Verify format facts in a source from REFERENCES.md, never memory** ([MS-OI29500] first for
  Word .docx behaviour); say which facts came from memory.
- **Check LibreOffice's source for every format feature** (.docx import:
  `sw/source/writerfilter/dmapper/`), cite file:line in the commit; if LO lacks it, Word is the reference.
- Every format feature: a harness check + NOTES.md update + SUPPORTED/UNSUPPORTED-FEATURES.md in
  the same commit.
- **No hacks**: never cap input to hide a bug (deep nesting = explicit stack, not truncation).
  Limits only when the format/Word defines them (cite it). **No threading to hide slowness.**
  One exception (user, 2026-12-25): `WindowsFontFamilies.Begin` starts DirectWrite beside the first open.
- A failed build stops the commit; check exit status of both targets (net48 + net10).
- Long runs report progress, stay light (below-normal priority, one file at a time).
- Rigs run from `..\KleiKodeshProject-work\...`, `MSBUILDDISABLENODEREUSE=1`; after every agent run
  `scripts\stop-agent-rigs.ps1`. Kill by PID, never port 5173 or the user's Word.
- Automation shows nothing on screen: Word COM `DisplayAlerts=0`, `Visible=false`, `SaveAs2` with
  path + format, `Close(0)`/`Quit(0)` in `finally`, no chart insertion via Excel. LibreOffice:
  `SAL_DISABLE_PRINTERLIST=1`, `SAL_DISABLE_DEFAULTPRINTER=1`,
  `--headless --invisible --norestore --nologo`, private `-env:UserInstallation`.
- Commits: small, as you go; QA subagent on the staged diff first; master, no branches;
  author KleiKodesh, no Co-Authored-By; push freely to this repo.

## GitHub issues (user, 2026-12-10)

"Take care of issue #N" = fix, test (targeted repro check passes), commit + push, then close the issue
with a Hebrew comment: what was fixed, link to the fix commit, and a request to tell us if it is
fixed in the next version.
Session title: the issue's own title (in its language), never "issue #N" or "Fix #N".
