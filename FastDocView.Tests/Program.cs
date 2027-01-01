// FastDocView test harness.
//
//   dotnet run -c Release                          deflate round trip (8 MB) + synthetic docx (50k blocks) + real files passed/found
//   dotnet run -c Release -- --blocks 500000       bigger synthetic document
//   dotnet run -c Release -- --deflate-mb 64       bigger deflate round trip
//   dotnet run -c Release -- --real <path>...      real .docx/.doc files to smoke-test (repeatable)
//   dotnet run -c Release -- --skip-synthetic      only real files
//   dotnet run -c Release -- --page-width [--real <path>...]   page text width per section (synthetic + the given files)
//   dotnet run -c Release -- --huge 1000000        instant reload + flat heap on a ~350 MB body
//   dotnet run -c Release -- --section-prescan <docx or folder...>  a one-section body's prescanned section == the full index's
//   dotnet run -c Release -- --incremental-open [N]  first open with the index built on demand (synthetic N blocks, default 1M, + --real .docx files)
//   dotnet run -c Release -- --notes-streaming 20000   notes read on demand from a 100 MB+ footnotes part
//   dotnet run -c Release -- --audit <path>...     formatting constructs the renderers do not handle
//   dotnet run -c Release -- --odt-incremental [N] first open of a synthetic .odt and .fodt with the index built on demand (N blocks, default 200000)
//   dotnet run -c Release -- --streaming-incremental [N]  on-demand first open of synthetic .rtf / .txt / MHTML (N blocks, default 300000) + cancelled opens
//   dotnet run -c Release -- --odt [N]             synthetic .odt/.fodt (N repeating blocks, default 20000); with LibreOffice installed,
//                                                  every --real .docx is also converted to .odt (TestOutput) and smoke-tested + audited
//   dotnet run -c Release -- --text [N] / --mhtml [N]   synthetic .txt (every encoding / line ending) and MHTML (qp + base64), N filler blocks; --mhtml also runs the .html checks
//   dotnet run -c Release -- --torat-emet <folder> [--torat-emet-sample N | --torat-emet-stats]   Torat Emet books: sample (fixed seed, 300) or statistics pass
//   dotnet run -c Release -- --text-corpus <list> [--text-largest 200 --text-random 300]   .txt corpus sample: encoding mix, 0 crashes
//   dotnet run -c Release -- --mime-scan <word-list>   Word files that start with 'MIME' (web archives): count, open + render each
//   dotnet run -c Release -- --profile-markup <path>...  cold / reopen / window ms of .txt / .mht files
//   dotnet run -c Release -- --rtf [N]             synthetic .rtf (N repeating blocks, default 20000); with --corpus, the RTF files of the list
//                                                  are audited (unhandled control words) and opened + rendered; --rtf-audit <path>... audits files
//   dotnet run -c Release -- --cold-bench [--runs N] <path>...   cold first paint per file (fresh process per run, empty sidecar cache)
//   dotnet run -c Release -- --skip-synthetic --corpus ../test-data --corpus-sample 300   quick pass: fixed-seed sample + the fixed-case regressions
//   dotnet run -c Release -- --skip-synthetic --corpus <list.txt>   the same over a whole file list, aggregated + open/render crash check
using FastDocView.Tests;

int blocks = 50_000, deflateMegabytes = 8, hugeBlocks = 0, notesStreamingBlocks = 0;
bool searchOnly = false;
var searchPaths = new List<string>();
bool skipSynthetic = false, incrementalOpen = false, fidelityOnly = false, pageWidthOnly = false;
int incrementalBlocks = 1_000_000;
var realPaths = new List<string>();
var auditPaths = new List<string>();
var profilePaths = new List<string>();
var odtFirstOpenPaths = new List<string>();
var indexProfilePaths = new List<string>();
string? corpusList = null;
string? listLabelsFallback = null;
int corpusMax = int.MaxValue;
int corpusSample = 0;
int odtIncrementalBlocks = 0;
int streamingIncrementalBlocks = 0;
int odtBlocks = 0, rtfBlocks = 0, textBlocks = 0, mhtmlBlocks = 0, textLargest = 200, textRandom = 300;
string? textCorpus = null, mimeScan = null;
string? toratEmetFolder = null; int toratEmetSample = 300; bool toratEmetFull = false;
var markupProfilePaths = new List<string>();
var rtfAuditPaths = new List<string>();
var rtfProfilePaths = new List<string>();
string? goldenDirectory = null;
var compactReportPaths = new List<string>();
var goldenPaths = new List<string>();
var rereadPaths = new List<string>();
var readCountPaths = new List<string>();
var rtfSearchGoldenPaths = new List<string>();
var docReadPaths = new List<string>();
var docSearchGoldenPaths = new List<string>();
// every splice and index swap checked against the piece tree's own block bounds (O(log n) each; a Debug build always checks)
FastDocView.Docx.DocxWindowedDocument.VerifiesTreeBoundsForTest = true;

for (int i = 0; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--blocks": blocks = int.Parse(args[++i]); break;
        case "--huge": hugeBlocks = int.Parse(args[++i]); break;                       // e.g. 1000000 → ~350 MB document.xml
        case "--notes-streaming": notesStreamingBlocks = int.Parse(args[++i]); break;  // e.g. 20000 → 1000 footnotes, ~113 MB footnotes.xml
        case "--deflate-mb": deflateMegabytes = int.Parse(args[++i]); break;
        case "--skip-synthetic": skipSynthetic = true; break;
        case "--search-open": SearchOpenTest.Compare(SearchOpenTest.FilesOf(args[++i])); return TestReport.FailureCount == 0 ? 0 : 1;   // <list|folder>: eager vs lazy open, search first - identical observations
        case "--search-open-dump": SearchOpenTest.Dump(SearchOpenTest.FilesOf(args[i + 1]), args[i + 2]); return 0;   // <list|folder> <out>: observations hashed per file (before / after across versions)
        case "--search-open-time": SearchOpenTest.Time(SearchOpenTest.FilesOf(args[++i])); return 0;   // <list|folder>: open-only / open + search ms per format
        case "--quick-search": QuickSearchTest.Compare(QuickSearchTest.FilesOf(args.Skip(i + 1).TakeWhile(a => !a.StartsWith("--")))); Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)"); return TestReport.FailureCount == 0 ? 0 : 1;   // <lists|folders|files>: no-index first hit vs open + Search + SearchNotes - identical
        case "--cold-warm": QuickSearchTest.ColdWarm(QuickSearchTest.FilesOf(args.Skip(i + 1).TakeWhile(a => !a.StartsWith("--")))); return TestReport.FailureCount == 0 ? 0 : 1;   // <lists|folders|files>: today's path cold (index built on demand) vs warm (sidecar) - identical
        case "--quick-search-time": QuickSearchTest.Time(QuickSearchTest.FilesOf(args.Skip(i + 1).TakeWhile(a => !a.StartsWith("--")))); return 0;   // <lists|folders|files>: quick vs today's path ms, sequential + parallel
        case "--search": searchOnly = true; while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) searchPaths.Add(args[++i]); break;   // in-document search checks (+ timings on the given files)
        case "--table-probe": return DocxTableEditTest.WriteProbeEdits(args[i + 1], args[i + 2]);   // <folder> <pattern>: our edits of Word's files (scripts/word-table-probe.ps1)
        case "--table-edit": DocxTableEditTest.Run(); skipSynthetic = true; break;   // tables only (seconds)
        case "--range-delete": { var deleteArgs = new List<int>(); while (i + 1 < args.Length && int.TryParse(args[i + 1], out int value)) { deleteArgs.Add(value); i++; } DocxRangeDeleteTest.Run(deleteArgs.Count > 0 ? deleteArgs[0] : 400, deleteArgs.Count > 1 ? deleteArgs[1] : 20261224); } skipSynthetic = true; break;   // a delete over many paragraphs, its undo and redo (seconds): [edits] [seed]
        case "--caret-places": DocxCaretPlacesTest.Run(); skipSynthetic = true; break;   // edits beside pictures, symbols, note marks and controls (seconds)
        case "--link-edit": DocxLinkEditTest.Run(); skipSynthetic = true; break;   // editing text inside links only (seconds)
        case "--find-replace": DocxFindReplaceTest.Run(); skipSynthetic = true; break;   // find and replace only (seconds)
        case "--find-expression": DocxExpressionFindTest.Run(); skipSynthetic = true; break;   // the part of it for expressions
        case "--replace-line-ends": DocxExpressionFindTest.RunLineEndChecks(); skipSynthetic = true; break;   // the part of that over paragraphs' ends (seconds)
        case "--replaced-run":
        {
            // the index after a Replace All that joins and splits paragraphs (seconds); [documents [seed]]
            var runArgs = new List<int>();
            while (i + 1 < args.Length && int.TryParse(args[i + 1], out int value)) { runArgs.Add(value); i++; }
            DocxReplacedRunTest.Run(runArgs.Count > 0 ? runArgs[0] : 24, runArgs.Count > 1 ? runArgs[1] : 1);
            skipSynthetic = true;
            break;
        }
        case "--field-counters": DocxFieldCountersTest.Run(); skipSynthetic = true; break;   // counted fields (SEQ, AUTONUM, LISTNUM) through edits (seconds)
        case "--note-edit": DocxNoteEditTest.Run(); skipSynthetic = true; break;   // footnote editing only (seconds)
        case "--built-in-styles": DocxBuiltInStylesTest.Run(); skipSynthetic = true; break;   // Word's built-in styles made with their first use
        case "--field-typing": DocxFieldTypingTest.Run(); skipSynthetic = true; break;   // editing body paragraphs that hold fields only (seconds)
        case "--swap-crash": DocxSwapCrashTest.Run(); skipSynthetic = true; break;   // the program ending inside a save's swap without File.Replace (seconds)
        case "--swap-crash-child": DocxSwapCrashTest.RunChild(args[i + 1], args[i + 2], args[i + 3]); return 1;   // ends itself inside the swap (child of --swap-crash)
        case "--paragraph-marks": DocxParagraphMarkTest.Run(); skipSynthetic = true; break;   // marks and properties at format, Enter, join
        case "--editing": DocxEmptiedRunsTest.Run(); DocxFieldCountersTest.Run(); DocxSectionMarkNumberTest.Run(); DocxParagraphMarkTest.Run(); DocxBuiltInStylesTest.Run(); DocxRangeDeleteTest.Run(); DocxCaretPlacesTest.Run(); DocxPackageSaveTest.Run(); DocxRunEditTest.Run(); DocxEditJournalTest.RunKeepOriginal(); DocxEditJournalTest.Run(); DocxParagraphEditTest.Run(); DocxFormatEditTest.Run(); DocxPartStepsTest.Run(); DocxHeaderFooterEditTest.Run(); DocxLinkEditTest.Run(); DocxParagraphFormatEditTest.Run(); DocxTableEditTest.Run(); DocxFindReplaceTest.Run(); DocxNoteEditTest.Run(); DocxFieldTypingTest.Run(); DocxIndexAfterSaveTest.Run(); DocxOverwriteTest.Run(); DocxUndoAcrossSaveTest.Run(); DocxUndoRangeTest.Run(); DocxHiddenBesideTest.Run(); skipSynthetic = true; break;   // editing: package save (replaced document.xml, raw copy of the rest, safe swap) + run edits, undo / redo, save, reopen + edit journal (seconds)
        case "--font-lookup-first": FontLookupTest.RunFirst(); skipSynthetic = true; break;   // the first look-up of a process, alone (Windows)
        case "--font-lookup": FontLookupTest.Run(); skipSynthetic = true; break;   // what finding a font file costs, first thing in a process (seconds; Windows)
        case "--edit-journal": DocxEditJournalTest.Run(); skipSynthetic = true; break;   // edits brought back after a crash (seconds)
        case "--keep-original": DocxEditJournalTest.RunKeepOriginal(); skipSynthetic = true; break;   // the original copied while the disk waits, beside edits, saves and closes (seconds)
        case "--part-steps-child": DocxPartStepsTest.RunChild(args[i + 1], args[i + 2], args[i + 3], long.Parse(args[i + 4])); return 1;   // ends itself in the middle of a step (child of --part-steps)
        case "--part-steps": DocxPartStepsTest.Run(); skipSynthetic = true; break;   // undo steps over several places and parts (seconds)
        case "--header-edit": DocxHeaderFooterEditTest.Run(); skipSynthetic = true; break;   // headers and footers edited: text, undo, crash, save (seconds)
        case "--undo-across-save": DocxUndoAcrossSaveTest.Run(); skipSynthetic = true; break;   // undo / redo past saves of a big document (seconds)
        case "--piece-tree": { var pieceTreeArgs = new List<int>(); while (i + 1 < args.Length && int.TryParse(args[i + 1], out int value)) { pieceTreeArgs.Add(value); i++; } DocxPieceTreeRandomEditTest.RunLiveBodyInserts(); DocxPieceTreeRandomEditTest.RunFailureThenAppend(); DocxPieceTreeRandomEditTest.RunFreedBuffers(); DocxPieceTreeRandomEditTest.RunRunBuilder(); DocxPieceTreeRandomEditTest.RunChunkedBlockStarts(); DocxBlockRecordTreeRandomEditTest.Run(pieceTreeArgs.Count > 0 ? pieceTreeArgs[0] : 5000, pieceTreeArgs.Count > 1 ? pieceTreeArgs[1] : 20261213); DocxPieceTreeRandomEditTest.Run(pieceTreeArgs.Count > 0 ? pieceTreeArgs[0] : 5000, pieceTreeArgs.Count > 1 ? pieceTreeArgs[1] : 20261213, pieceTreeArgs.Count > 2 ? pieceTreeArgs[2] : 400); } skipSynthetic = true; break;   // [edits] [seed] [large-insert-every]: piece tree vs a byte-array model: random inserts / deletes, metadata and invariants after each (seconds)
        case "--list-edits": { var listArgs = new List<int>(); while (i + 1 < args.Length && int.TryParse(args[i + 1], out int value)) { listArgs.Add(value); i++; } DocxListEditStressTest.Run(listArgs.Count > 0 ? listArgs[0] : 8000, listArgs.Count > 1 ? listArgs[1] : 300, listArgs.Count > 2 ? listArgs[2] : 20261213); } skipSynthetic = true; break;   // [paragraphs] [edits] [seed]: list / note numbering through local edits, a fresh scan after each
        case "--cell-lists": DocxCellListsTest.Run(); skipSynthetic = true; break;   // list items in table cells and content controls: counted, labelled, edited (seconds)
        case "--cell-selection": DocxCellSelectionTest.Run(); skipSynthetic = true; break;   // cells selected in a table: which, emptied, typed in, formatted, copied, undone (seconds)
        case "--named-ids": DocxNamedIdsTest.Run(); skipSynthetic = true; break;   // lists and styles named without a definition: no new one takes the id (seconds)
        case "--section-mark-number": DocxSectionMarkNumberTest.Run(); skipSynthetic = true; break;   // a list paragraph that ends a section, empty or not, numbered as Word does (seconds)
        case "--list-function": DocxListFunctionTest.Run(paragraphs: i + 1 < args.Length && int.TryParse(args[i + 1], out int numberedItems) ? numberedItems : 50000); skipSynthetic = true; break;   // the law of the list functions, and the numbers far after an edit (args: items)
        case "--replace-expression-time": DocxExpressionFindTest.RunTimes(args[i + 1], args[(i + 2)..]); i = args.Length; skipSynthetic = true; break;   // find and Replace All by expressions, timed on a big document
        case "--typing-time": DocxExpressionFindTest.RunTypingTimes(args[++i]); skipSynthetic = true; break;   // letters and Enters in a big document, timed
        case "--replace-direction-time": DocxTextDirectionTest.RunReplaceTimes(); skipSynthetic = true; break;   // Replace All over text of two directions, timed
        case "--replace-each-time": DocxFindReplaceTest.RunReplaceEachTime(args[i + 1], args[i + 2]); i += 2; skipSynthetic = true; break;   // many changes at known places, timed on a big document
        case "--sidecar-edits": DocxSidecarEditTest.Run(i + 1 < args.Length && int.TryParse(args[i + 1], out int sidecarParagraphs) ? sidecarParagraphs : 90000, i + 2 < args.Length && int.TryParse(args[i + 2], out int sidecarEdits) ? sidecarEdits : 400, i + 3 < args.Length && int.TryParse(args[i + 3], out int sidecarSeed) ? sidecarSeed : 5); skipSynthetic = true; break;   // a body over 8 MB (sidecar): random typing / Enter / join / undo / redo against a model, save, reopen
        case "--typing-cost": DocxTypingCostTest.Run(i + 1 < args.Length && int.TryParse(args[i + 1], out int typedIn) ? typedIn : 50000); skipSynthetic = true; break;   // what a key reads and makes, in 1,000 and in 50,000 paragraphs (args: paragraphs)
        case "--paragraph-end": DocxParagraphEndTest.Run(); skipSynthetic = true; break;   // new text at a paragraph's end, by what stands last in it (seconds)
        case "--told-edits": DocxToldEditTest.Run(i + 1 < args.Length && int.TryParse(args[i + 1], out int toldItems) ? toldItems : 50000); skipSynthetic = true; break;   // what an edit tells, against a cache that keeps every other block; one Enter in 1,000 and in 50,000 items (args: items)
        case "--contextual-spacing": ContextualSpacingTest.Run(); ContextualSpacingCostTest.RunEdges(); ContextualSpacingCostTest.RunWhileBuilding(); ContextualSpacingCostTest.RunBesideControl(); ContextualSpacingCostTest.RunWindowTime(); LineSpacingTest.Run(); skipSynthetic = true; break;   // contextual spacing and the space limits (seconds)
        case "--whole-words": WordWholeWordsTest.Run(); skipSynthetic = true; break;   // words beside an object: the marked paragraphs, edits, cost (seconds)
        case "--object-places": ObjectPlacesTest.Run(); skipSynthetic = true; break;   // objects the text runs through, .rtf and .odt: their place and layer (seconds)
        case "--hidden-paragraphs": HiddenParagraphsTest.Run(); skipSynthetic = true; break;   // a paragraph whose text, or mark, is hidden: in the body, a cell, a header
        case "--frames": ParagraphFramesTest.Run(); skipSynthetic = true; break;   // framed paragraphs in headers and footers: their boxes (seconds)
        case "--hidden-beside": DocxHiddenBesideTest.Run(); skipSynthetic = true; break;   // the same about a hidden paragraph: hidden, shown, and its neighbours changed across it (seconds)
        case "--undo-range": DocxUndoRangeTest.Run(); skipSynthetic = true; break;   // the blocks an undo / redo tells it changed, against every block drawn before and after (seconds)
        case "--edit-stress": DocxEditStressTest.Run(i + 1 < args.Length && int.TryParse(args[i + 1], out int stressParagraphs) ? stressParagraphs : 50000); skipSynthetic = true; break;   // editing cost on a big held body: typing, Enter, join, undo / redo, paste, select-all bold / delete, save, journal (seconds)
        case "--edit-stress-file": DocxEditStressTest.RunFile(args[++i]); skipSynthetic = true; break;   // a real .docx as the app opens it: typing / undo / Enter / save times
        case "--edit-fidelity": WordEditFidelity.Run(args[i + 1], args[i + 2], i + 3 < args.Length ? args[i + 3] : null); return TestReport.FailureCount == 0 ? 0 : 1;   // <cases folder> <out> [case regex]: the audit's edits by the service (docs/EDIT-FIDELITY.md)
        case "--edit-fidelity-compare": WordEditFidelity.Compare(args[i + 1], args[i + 2], args.Skip(i + 3).FirstOrDefault(arg => arg != "--record"), args.Contains("--record")); return TestReport.FailureCount == 0 ? 0 : 1;   // the same folders after scripts/word-edit-fidelity.ps1: Word's edits against ours; --record: the "open" ones' differences written down
        case "--edit-fidelity-trip": WordEditFidelity.Trip(args[i + 1], args[i + 2], i + 3 < args.Length ? args[i + 3] : null); return TestReport.FailureCount == 0 ? 0 : 1;   // the same folders after Word's step: Word edited the service's files again, now the service does
        case "--edit-fidelity-trip-compare": WordEditFidelity.CompareTrips(args[i + 1], args[i + 2], i + 3 < args.Length ? args[i + 3] : null); return TestReport.FailureCount == 0 ? 0 : 1;   // after Word's step "trips": the document edited in turns against Word alone
        case "--edit-fidelity-print": WordEditFidelity.Print(args[i + 1]); return 0;
        case "--paragraph-format": DocxParagraphFormatEditTest.Run(); skipSynthetic = true; break;   // only Home > Paragraph's edits (seconds)
        case "--word-conflict": DocxOverwriteTest.RunWithWord(args[++i]); skipSynthetic = true; break;   // edit, wait while real Word saves the file (GitHub Actions), then keep this version
        case "--index-cache": WordDocumentIndexCacheTest.Run(); skipSynthetic = true; break;   // sidecar cache LRU: eviction, caps, stale / orphan cleanup, concurrency (seconds)
        case "--connector-route": OdtConnectorRouteTest.Run(); OdtConnectedShapesTest.Run(); skipSynthetic = true; break;   // only the connector routing checks (seconds)
        case "--malformed-xml": MalformedXmlRecoveryTest.Run(); skipSynthetic = true; break;   // only the malformed .docx part checks (seconds)
        case "--mhtml-pictures": WebArchivePicturesTest.Run(); skipSynthetic = true; break;   // web archive pictures (seconds)
        case "--cold-lazy": ColdOpenLazyPartsTest.Run(); skipSynthetic = true; break;   // lazy styles / names / relationships of the cold first open against the whole parse (seconds)
        case "--word-xml": WordXmlFormatsTest.Run(); EmbeddedFontsAndNoteSeparatorsTest.Run(); Word2003WindowedTest.Run([]); skipSynthetic = true; break;
        case "--cold-open": return ColdOpenBenchmark.RunChild(args[i + 1], args[i + 2]);   // one cold first open (child of --cold-bench)
        case "--cold-bench":                                                           // cold first paint per file, a fresh process per run
        {
            int runs = 3;
            var files = new List<string>();
            while (i + 1 < args.Length)
            {
                if (args[i + 1] == "--runs") { runs = int.Parse(args[i + 2]); i += 2; }
                else files.Add(args[++i]);
            }
            ColdOpenBenchmark.RunParent(files, runs); return 0;
        }
        case "--word2003-big":                                                         // timed first paint of big Word 2003 XML (and .docx) files
        {
            var big = new List<string>();
            while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) big.Add(args[++i]);
            Word2003WindowedTest.Run(big); skipSynthetic = true; break;
        }
        case "--odt-start-values": OdtIndexAndRenderTest.RunStartValueLimits(); skipSynthetic = true; break;   // .odt / .fodt start values past 16 bits (seconds)
        case "--odt-malformed": OdtMalformedRecoveryTest.Run(); skipSynthetic = true; break;   // only the malformed .odt / .fodt checks (seconds)   // only the Flat OPC / Word 2003 XML checks (seconds)
        case "--paged-docx": { var paged = new List<string>(); while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) paged.Add(args[++i]); DocxPagedViewDataTest.Run(paged); skipSynthetic = true; break; }   // .docx paged-view data: sections, saved page breaks, pagination attributes (+ given .docx files: counts, cold index ms)
        case "--headers-docx": { var stories = new List<string>(); while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) stories.Add(args[++i]); DocxHeadersFootersTest.Run(stories); skipSynthetic = true; break; }   // .docx headers / footers: story ids per section (linked to previous), page fields, header pictures (+ given .docx files: ids, first story size and ms)
        case "--paged-odt": OdtPagedViewDataTest.Run(); skipSynthetic = true; break;   // only the paged view data of .odt / .fodt: sections, saved page starts, pagination attributes (seconds)
        case "--headers-odt": if (i + 1 < args.Length && !args[i + 1].StartsWith("--")) OdtHeadersFootersTest.RunCorpus(args[++i]); else OdtHeadersFootersTest.Run(); skipSynthetic = true; break;   // .odt / .fodt headers / footers, page number formats, page field placeholders (seconds); [list|folder]: their stories over a corpus
        case "--auto-space": AutoSpaceTest.Run(); skipSynthetic = true; break;
        case "--merged-rows": MergedRowsTest.Run(); skipSynthetic = true; break;
        case "--tables": WordTablesFidelityTest.Run(); skipSynthetic = true; break;   // only the table checks (seconds)
        case "--note-numbering": NoteNumberingFidelityTest.Run(); skipSynthetic = true; break;   // only the note numbering checks (seconds)
        case "--picture-crop": PictureCropFidelityTest.Run(); skipSynthetic = true; break;   // only the picture crop checks (seconds)
        case "--picture-effects": PictureEffectsFidelityTest.Run(); skipSynthetic = true; break;   // only the picture effect / web archive shape checks (seconds)
        case "--math": OfficeMathFidelityTest.Run(); skipSynthetic = true; break;   // only the equation checks (seconds)   // only the Word field checks (seconds)
        case "--charts": OdtChartsFidelityTest.Run(); BinaryChartsFidelityTest.Run(); BinaryChartsFidelityTest.RunLineChart(); BinaryChartsFidelityTest.RunTrendNames(); BinaryChartsFidelityTest.RunTrendNamesEnglish(); BinaryChartsFidelityTest.RunTrendLabelDefaults(); BinaryChartsFidelityTest.RunCrossingsAndRows(); BinaryChartsFidelityTest.RunSeriesAxes(); BinaryChartsFidelityTest.RunScenePlacement(); BinaryChartsFidelityTest.RunObjectPreviews(); skipSynthetic = true; break;   // only the chart checks (seconds); writes TestOutput/charts-*.html
        case "--chart-html": BinaryChartsFidelityTest.WriteHtml(args[i + 1], args[i + 2]); return 0;   // a document's blocks as HTML (chart layout comparisons)
        case "--properties": { var files = new List<string>(); while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) files.Add(args[++i]); DocumentPropertiesTest.Run(files, 50); skipSynthetic = true; break; }   // document properties: Word-saved trio + given files + 50 test-data files
        case "--fields": WordFieldsFidelityTest.Run(); WordFieldsOtherFormatsTest.Run(); OdtFieldsFidelityTest.Run(); EquationLayoutFidelityTest.Run(); skipSynthetic = true; break;   // only the Word field checks (seconds)
        case "--raised-styles": RaisedStylesTest.Run(); skipSynthetic = true; break;   // superscript, subscript and position by a paragraph style (seconds)
        case "--empty-runs": EmptyRunsTest.Run(); DocxEmptiedRunsTest.Run(); skipSynthetic = true; break;   // runs without text have no element (seconds)
        case "--outline-levels": OwnOutlineLevelTest.Run(); skipSynthetic = true; break;   // headings by the paragraph's own outline level (seconds)
        case "--tab-stops": TabStopsFidelityTest.Run(); skipSynthetic = true; break;
        case "--drop-caps": DropCapsAndHyphenationFidelityTest.Run(); skipSynthetic = true; break;
        case "--borders-cells": BordersAndCellDirectionFidelityTest.Run(); skipSynthetic = true; break;
        case "--paged-rtf": RtfPagedViewDataTest.Run(); skipSynthetic = true; break;   // only the RTF paged-view data checks: sections, pagination attributes, column breaks (seconds)
        case "--headers-rtf": RtfHeadersFootersTest.Run(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data")); skipSynthetic = true; break;   // RTF headers / footers: stories, section ids, \facingp, page number format, page placeholders + every test-data RTF with one (seconds)
        case "--list-bullets": ListBulletsFidelityTest.Run(); skipSynthetic = true; break;   // only the list bullet / label checks
        case "--ruby": RubyAndBulletFontFidelityTest.Run(); skipSynthetic = true; break;   // only the ruby / ODT bullet font-name checks (seconds)
        case "--body-script-sample": BodyScriptFidelityTest.DumpSample(args[i + 1], int.Parse(args[i + 2]), int.Parse(args[i + 3])); return 0;
        case "--body-script": BodyScriptFidelityTest.Run(); skipSynthetic = true; break;
        case "--east-asian-font": EastAsianFontFidelityTest.Run(); skipSynthetic = true; break;   // East Asian font slot per character (Word 16 PDF)   // Latin / complex-script set per run (Word 16 PDF)
        case "--list-formats": ListNumberFormatsFidelityTest.Run(); skipSynthetic = true; break;   // only the list number-format / bullet checks against Word
        case "--textbox-notes": TextBoxNotesTest.Run(); return TestReport.FailureCount == 0 ? 0 : 1;      // notes in text boxes / shapes only (seconds)
        case "--relative-size": RelativeSizeFidelityTest.Run(); return TestReport.FailureCount == 0 ? 0 : 1;   // only the objects sized in percent (seconds)
        case "--floating": FloatingShapesFidelityTest.Run(); skipSynthetic = true; break;   // only the .doc / RTF floating text boxes, groups and shapes (seconds)
        case "--shapes-3d": Shapes3DFidelityTest.Run(); skipSynthetic = true; break;   // only the 3-D shape checks (seconds)
        case "--smartart": SmartArtLayoutFidelityTest.Run(); skipSynthetic = true; break;   // only SmartArt laid out without its drawing part (seconds)   // only the 3-D shape checks (seconds)
        case "--word6": Word6DocumentsTest.Run(); Word6DocumentsTest.RunWord2(); Word6DocumentsTest.RunAsian(); OldWordFormattingTest.Run(); return TestReport.FailureCount == 0 ? 0 : 1;   // only the Word 6.0 / 95 checks
        case "--index-text-corpus": IndexWithTextTest.RunCorpus(args[++i]); Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)"); return TestReport.FailureCount == 0 ? 0 : 1;   // <list|folder>: IndexWithText vs the two-pass path per file - same entries or the same clear error, no crash (CI: harness.yml)
        case "--index-text": { var indexed = new List<string>(); while (i + 1 < args.Length && (!args[i + 1].StartsWith("--") || args[i + 1] == "--no-synthetic")) indexed.Add(args[++i]); IndexWithTextTest.Run((indexed.Remove("--no-synthetic") ? [] : IndexWithTextTest.SyntheticFiles()).Concat(indexed.Where(File.Exists))); Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)"); return TestReport.FailureCount == 0 ? 0 : 1; }   // [--no-synthetic] [files]: IndexWithText vs the two-pass index + text: same entries, one read (byte counts), ms / live heap (synthetic big files + the given ones)
        case "--notes-speed": { var speed = new List<string>(); while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) speed.Add(args[++i]); NotesRenderSpeedTest.Run(speed.Where(File.Exists)); return TestReport.FailureCount == 0 ? 0 : 1; }   // notes-only render ms + output hash (synthetic many-notes files + the given ones)
        case "--torat-interleave": ToratEmetInterleaveTest.Run(i + 1 < args.Length && !args[i + 1].StartsWith("--", StringComparison.Ordinal) ? args[i + 1] : null); return TestReport.FailureCount == 0 ? 0 : 1;   // Torat Emet interleave files: synthetic + real sample (optional Books folder)
        case "--torat-rules": ToratEmetDisplayRulesTest.Run(); return TestReport.FailureCount == 0 ? 0 : 1;   // Torat Emet CosmeticsType display rules: drawn, search, GetText, contents
        case "--torat-brackets": ToratEmetBracketRunsTest.Run(); return TestReport.FailureCount == 0 ? 0 : 1;   // Torat Emet bracket runs: drawn, search, GetText, contents
        case "--torat-unit": ToratEmetTest.Run(); ToratEmetPathRuleTest.Run(); ToratEmetBracketRunsTest.Run(); ToratEmetDisplayRulesTest.Run(); ToratEmetInterleaveTest.Run(null); return TestReport.FailureCount == 0 ? 0 : 1;   // every synthetic Torat Emet test (minutes)
        case "--line-height": LineHeightTest.Run(); skipSynthetic = true; break;   // auto line spacing from the text faces' hhea line (seconds)
        case "--fidelity": fidelityOnly = true; break;                               // only the small Word-fidelity checks (seconds)
        case "--headers-doc": DocBinaryHeadersFootersTest.Run(i + 1 < args.Length && !args[i + 1].StartsWith("--") ? args[i + 1] : null); Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)"); return TestReport.FailureCount == 0 ? 0 : 1;   // [folder]: .doc header / footer stories per section, page number format, stories rendered (+ samples/*.doc timing); a folder: dump each .doc's headers instead
        case "--paged-doc": DocBinaryPagedViewDataTest.Run(i + 1 < args.Length && !args[i + 1].StartsWith("--") ? args[i + 1] : null); Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)"); return TestReport.FailureCount == 0 ? 0 : 1;   // [folder]: .doc paged-view data (sections, pagination attributes, breaks, samples/*.doc timing); a folder: dump each .doc of it first
        case "--page-width": pageWidthOnly = true; break;                               // only the page-text-width checks (+ --real files)                                  // only the small Word-fidelity checks (seconds)
        case "--first-window-held": { var held = new List<string>(); while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) held.Add(args[++i]); DocxIncrementalOpenTest.RunFirstWindowHeld(held.Where(File.Exists)); Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)"); return TestReport.FailureCount == 0 ? 0 : 1; }   // <docx...>: a first open's first window comes from the open's own scan (nothing inflated twice)
        case "--section-prescan": { var files = new List<string>(); while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) files.Add(args[++i]); SectionPrescanTest.Run(files.SelectMany(f => Directory.Exists(f) ? Directory.EnumerateFiles(f, "*.docx", SearchOption.AllDirectories) : File.Exists(f) ? [f] : [])); Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)"); return TestReport.FailureCount == 0 ? 0 : 1; }   // <docx or folder...>: a one-section body's prescanned section == the index's
        case "--incremental-open":                                                     // optional block count, default 1000000
            incrementalOpen = true;
            if (i + 1 < args.Length && int.TryParse(args[i + 1], out int parsed)) { incrementalBlocks = parsed; i++; }
            break;
        case "--real": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) realPaths.Add(args[++i]); break;
        case "--audit": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) auditPaths.Add(args[++i]); break;
        case "--odt-first-open": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) odtFirstOpenPaths.Add(args[++i]); break;
        case "--profile-open": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) profilePaths.Add(args[++i]); break;
        case "--profile-index": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) indexProfilePaths.Add(args[++i]); break;
        case "--corpus": corpusList = args[++i]; break;            // a text file with one Word file path per line
        case "--odt-incremental":                                                      // optional block count, default 200000
            odtIncrementalBlocks = 200_000;
            if (i + 1 < args.Length && int.TryParse(args[i + 1], out int odtIncrementalCount)) { odtIncrementalBlocks = odtIncrementalCount; i++; }
            break;
        case "--streaming-incremental":                                                // optional block count, default 300000
            streamingIncrementalBlocks = 300_000;
            if (i + 1 < args.Length && int.TryParse(args[i + 1], out int streamingCount)) { streamingIncrementalBlocks = streamingCount; i++; }
            break;
        case "--odt":
            odtBlocks = 20_000;
            if (i + 1 < args.Length && int.TryParse(args[i + 1], out int odtCount)) { odtBlocks = odtCount; i++; }
            break;
        case "--text":
            textBlocks = 20_000;
            if (i + 1 < args.Length && int.TryParse(args[i + 1], out int textCount)) { textBlocks = textCount; i++; }
            break;
        case "--mhtml":
            mhtmlBlocks = 20_000;
            if (i + 1 < args.Length && int.TryParse(args[i + 1], out int mhtmlCount)) { mhtmlBlocks = mhtmlCount; i++; }
            break;
        case "--torat-emet": toratEmetFolder = args[++i]; skipSynthetic = true; break;
        case "--torat-emet-sample": toratEmetSample = int.Parse(args[++i]); break;
        case "--torat-emet-stats": toratEmetFull = true; break;
        case "--text-corpus": textCorpus = args[++i]; break;
        case "--text-largest": textLargest = int.Parse(args[++i]); break;
        case "--text-random": textRandom = int.Parse(args[++i]); break;
        case "--mime-scan": mimeScan = args[++i]; break;
        case "--profile-markup": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) markupProfilePaths.Add(args[++i]); break;
        case "--rtf":
            rtfBlocks = 20_000;
            if (i + 1 < args.Length && int.TryParse(args[i + 1], out int rtfCount)) { rtfBlocks = rtfCount; i++; }
            break;
        case "--rtf-profile": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) rtfProfilePaths.Add(args[++i]); break;
        case "--rtf-audit": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) rtfAuditPaths.Add(args[++i]); break;
        case "--odt-drawing": OdtDrawingFidelityTest.Run(); return TestReport.FailureCount == 0 ? 0 : 1;
        case "--odt-shape-text": OdtShapeTextFidelityTest.Run(); return TestReport.FailureCount == 0 ? 0 : 1;
        case "--dump-html":                                                            // <file>: every block's HTML, one per line (inspection)
        {
            string dumpPath = args[++i];
            Console.OutputEncoding = new System.Text.UTF8Encoding(false);
            using FastDocView.IWordWindowedDocument dumped = FastDocView.WordWindowedDocumentOpener.Open(dumpPath, new FastDocView.WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache") });
            foreach (var block in dumped.RenderBlocks(0, dumped.BlockCount)) Console.WriteLine(block.Html);
            return TestReport.FailureCount == 0 ? 0 : 1;
        }
        case "--golden": goldenDirectory = args[++i]; while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) goldenPaths.Add(args[++i]); break;   // <out-dir> <files...>: observable-output dump per file (index-change proof)
        case "--doc-search-golden": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) docSearchGoldenPaths.Add(args[++i]); break;   // .doc one-pass search = the old block-range path, on these files only
        case "--coexistence-probe": WordCoexistenceTest.Probe(args[++i], int.Parse(args[++i])); return TestReport.FailureCount == 0 ? 0 : 1;   // <file> <rounds>: save-by-replace refusals with / without our document open, and who held the file
        case "--read-counts": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) readCountPaths.Add(args[++i]); break;   // .rtf / .odt / .fodt: file opens, bytes read, stats per window, notes page, search
        case "--rtf-search-golden": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) rtfSearchGoldenPaths.Add(args[++i]); break;   // .rtf one-pass search = the old per-block reparse
        case "--reread": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) rereadPaths.Add(args[++i]); break;   // re-shown windows / notes: checkpoint resumes, bytes inflated
        case "--doc-reads": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) docReadPaths.Add(args[++i]); break;   // .doc reopen / full-search bytes read, read calls, ms
        case "--compact-report": while (i + 1 < args.Length && !args[i + 1].StartsWith("--")) compactReportPaths.Add(args[++i]); break;   // sidecar size breakdown + reopen / window / random-block timings
        case "--corpus-max": corpusMax = int.Parse(args[++i]); break;
        case "--corpus-sample": corpusSample = int.Parse(args[++i]); break;   // a fixed-seed random sample of N corpus files (quick regression pass)
        case "--word-compare-page": WordComparisonPage.Run(args[++i], args[++i], args[++i]); return TestReport.FailureCount == 0 ? 0 : 1;   // <document> <word.json> <out.html>: blocks matching Word's sampled paragraphs
        case "--list-labels-fallback": listLabelsFallback = args[++i]; break;   // a path list to scan for a .doc with lists when the --real ones have none
    }
}

if (goldenDirectory is not null) { GoldenDumpTest.Run(goldenDirectory, goldenPaths.Where(File.Exists)); skipSynthetic = true; }
if (docSearchGoldenPaths.Count > 0) { DocBinarySearchOnePassTest.CompareFiles(docSearchGoldenPaths.Where(File.Exists)); skipSynthetic = true; }
if (readCountPaths.Count > 0) { FileReadCountTest.Run(readCountPaths.Where(File.Exists)); skipSynthetic = true; }
if (rtfSearchGoldenPaths.Count > 0) { RtfSearchOnePassTest.Run(rtfSearchGoldenPaths.Where(File.Exists)); skipSynthetic = true; }
if (rereadPaths.Count > 0) { RereadCostTest.Run(rereadPaths.Where(File.Exists)); skipSynthetic = true; }
if (docReadPaths.Count > 0) { DocBinaryReadCountTest.Run(docReadPaths.Where(File.Exists)); skipSynthetic = true; }
if (compactReportPaths.Count > 0) { CompactIndexReport.Run(compactReportPaths.Where(File.Exists)); skipSynthetic = true; }
if (searchOnly) { DocumentSearchTest.Run(searchPaths); DocumentTextTest.Run(); ProvisionalSearchTest.Run(); ToratEmetBracketRunsTest.Run(); ToratEmetDisplayRulesTest.Run(); skipSynthetic = true; }
if (fidelityOnly) { MergedRowsTest.Run(); LineHeightTest.Run(); ColdOpenLazyPartsTest.Run(); CompactIndexTest.RunEliasFano(); DocxFidelityTest.Run(); DocxThemeAndUnderlineTest.Run(); DocBinaryBidiTest.Run(); Word6DocumentsTest.Run(); Word6DocumentsTest.RunWord2(); Word6DocumentsTest.RunAsian(); OldWordFormattingTest.Run(); DocBinaryListLayoutTest.Run(); ListLabelFormatsTest.Run(); PagePlacementFidelityTest.Run(); LineSpacingTest.Run(); LinksAllFormatsTest.Run(); DocBinaryLinksTest.Run(); LibraryAppLinksTest.Run(); WordFieldsFidelityTest.Run(); WordFieldsOtherFormatsTest.Run(); OdtFieldsFidelityTest.Run(); EquationLayoutFidelityTest.Run(); FormattingMarksFidelityTest.Run(); DocBinaryFloatingPicturesTest.Run(); OdtShapesFidelityTest.Run(); RelativeSizeFidelityTest.Run(); OdtChartsFidelityTest.Run(); BinaryChartsFidelityTest.Run(); BinaryChartsFidelityTest.RunLineChart(); BinaryChartsFidelityTest.RunTrendNames(); BinaryChartsFidelityTest.RunTrendNamesEnglish(); BinaryChartsFidelityTest.RunTrendLabelDefaults(); BinaryChartsFidelityTest.RunCrossingsAndRows(); BinaryChartsFidelityTest.RunSeriesAxes(); BinaryChartsFidelityTest.RunScenePlacement(); BinaryChartsFidelityTest.RunObjectPreviews(); OdtDrawingFidelityTest.Run(); RtfShapesFidelityTest.Run(); WrapSidesAndContourFidelityTest.Run(); WordOfficeArtGeometryTest.Run(); DocBinaryShapesFidelityTest.Run(); FloatingShapesFidelityTest.Run(); OdtFirstOpenTiming.RunSynthetic(); OdtConnectorRouteTest.Run(); OdtConnectedShapesTest.Run(); OdtMeasureCaptionTest.Run(); OdtExtrusionTest.Run(); OdtShapeTextFidelityTest.Run(); TextEffectsFidelityTest.Run(); DropCapsAndHyphenationFidelityTest.Run(); TabStopsFidelityTest.Run(); BordersAndCellDirectionFidelityTest.Run(); ListNumberFormatsFidelityTest.Run(); ListBulletsFidelityTest.Run(); RubyAndBulletFontFidelityTest.Run(); BodyScriptFidelityTest.Run(); EastAsianFontFidelityTest.Run(); WebArchiveSheetAndOdtScriptTest.Run(); WebArchiveSelectorsFidelityTest.Run(); WordTablesFidelityTest.Run(); AutoSpaceTest.Run(); NoteNumberingFidelityTest.Run(); WebArchivePicturesTest.Run(); OfficeMathFidelityTest.Run(); PictureCropFidelityTest.Run(); PictureEffectsFidelityTest.Run(); Shapes3DFidelityTest.Run(); SmartArtLayoutFidelityTest.Run(); ProvisionalSearchTest.Run(); skipSynthetic = true; }
if (pageWidthOnly) { PageWidthTest.Run(realPaths); skipSynthetic = true; realPaths.Clear(); }
if (!skipSynthetic)
{
    DocxNumberingAndPolicyTest.Run();
    WordDocumentIndexCacheTest.Run();
    DocxThemeAndUnderlineTest.Run();
    DocxFidelityTest.Run();
    TextEffectsFidelityTest.Run();
    DropCapsAndHyphenationFidelityTest.Run();
    TabStopsFidelityTest.Run();
    BordersAndCellDirectionFidelityTest.Run();
    DocumentSearchTest.Run([]);
    DocumentTextTest.Run();
    PageWidthTest.Run([]);
    DocxPagedViewDataTest.Run([]);
    DocBinaryBidiTest.Run();
    Word6DocumentsTest.Run();
    Word6DocumentsTest.RunWord2();
    Word6DocumentsTest.RunAsian();
    OldWordFormattingTest.Run();
    DocBinaryListLayoutTest.Run();
    ListLabelFormatsTest.Run();
    LineSpacingTest.Run();
    ContextualSpacingTest.Run();
    WordWholeWordsTest.Run();
    MalformedXmlRecoveryTest.Run();
    WordXmlFormatsTest.Run();
    DocumentPropertiesTest.Run([], 0);
    EmbeddedFontsAndNoteSeparatorsTest.Run();
    OdtMalformedRecoveryTest.Run();
    CompactIndexTest.RunEliasFano();
    DocxIndexAndRenderTest.Run(blocks);
}
if (hugeBlocks > 0) HugeDocumentMemoryTest.Run(hugeBlocks);
if (incrementalOpen)
    DocxIncrementalOpenTest.Run(incrementalBlocks, realPaths.Where(path => File.Exists(path) && path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)));
if (odtIncrementalBlocks > 0) OdtIncrementalOpenTest.Run(odtIncrementalBlocks);
if (streamingIncrementalBlocks > 0) StreamingFormatsIncrementalOpenTest.Run(streamingIncrementalBlocks);
if (notesStreamingBlocks > 0) DocxNotesStreamingTest.Run(notesStreamingBlocks, noteFillerCharacters: 60_000);
if (realPaths.Count > 0) RealDocumentSmokeTest.Run(realPaths.Where(File.Exists));
if (realPaths.Count > 0) CompactIndexTest.RunRecovery(realPaths.Where(path => File.Exists(path) && path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)));
if (realPaths.Count > 0) CompactDocIndexTest.Run(realPaths.Where(path => File.Exists(path) && path.EndsWith(".doc", StringComparison.OrdinalIgnoreCase)));
if (fidelityOnly || realPaths.Count > 0) NotesWindowTest.Run(realPaths.Where(File.Exists));
if (fidelityOnly || realPaths.Count > 0) TextBoxNotesTest.Run();
if (realPaths.Count > 0) WordCoexistenceTest.Run(realPaths.Where(File.Exists));
if (realPaths.Any(path => path.EndsWith(".doc", StringComparison.OrdinalIgnoreCase)))
    DocBinaryListLabelsTest.Run(realPaths.Where(path => File.Exists(path) && path.EndsWith(".doc", StringComparison.OrdinalIgnoreCase)), listLabelsFallback ?? corpusList);
if (auditPaths.Count > 0) WordFormattingAudit.Run(auditPaths.Where(File.Exists));
if (odtFirstOpenPaths.Count > 0) OdtFirstOpenTiming.Run(odtFirstOpenPaths.Where(File.Exists));
if (profilePaths.Count > 0) OpenTimingProfile.Run(profilePaths.Where(File.Exists));
if (indexProfilePaths.Count > 0) IndexPassProfile.Run(indexProfilePaths.Where(File.Exists));
if (corpusList is not null && rtfBlocks == 0) WordFormattingAudit.RunCorpus(corpusList, corpusMax, corpusSample);
if (corpusList is not null && Directory.Exists(corpusList) && File.Exists(Path.Combine(corpusList, "apache-poi", "MultipleBodyBug.docx")))
{
    CorpusRegressionTest.Run(corpusList);
    CorpusRegressionTest.RunOpenFailureClasses(corpusList);
    CorpusRegressionTest.RunMalformedBlock(corpusList);
}
if (rtfBlocks > 0) RtfIndexAndRenderTest.Run(rtfBlocks);
foreach (string path in rtfProfilePaths.Where(File.Exists)) RtfIndexAndRenderTest.Profile(path);
if (rtfAuditPaths.Count > 0) RtfFormattingAudit.Run(rtfAuditPaths.Where(File.Exists));
if (rtfBlocks > 0 && corpusList is not null) RtfFormattingAudit.RunCorpus(corpusList, corpusMax);
if (odtBlocks > 0)
{
    OdtIndexAndRenderTest.Run(odtBlocks);
    List<string> converted = LibreOfficeConversion.ConvertToOdt(realPaths.Where(path => File.Exists(path) && path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)));
    if (converted.Count > 0)
    {
        RealDocumentSmokeTest.Run(converted);
        OdtFormattingAudit.Run(converted);
    }
}

if (textBlocks > 0) { MarkupIndexAndRenderTest.RunEdgeCases(); MarkupIndexAndRenderTest.RunDoubleByteSplit(); MarkupIndexAndRenderTest.RunText(textBlocks); ToratEmetTest.Run(); ToratEmetPathRuleTest.Run(); PlainTextNormaliseTest.Run(); }
if (mhtmlBlocks > 0) { MarkupIndexAndRenderTest.RunNestedMultipart(); WebArchiveSheetAndOdtScriptTest.Run(); WebArchiveSelectorsFidelityTest.Run(); MarkupIndexAndRenderTest.RunMhtml(mhtmlBlocks); }
if (markupProfilePaths.Count > 0)
{
    TestReport.Step("Markup open timings");
    foreach (string path in markupProfilePaths.Where(File.Exists)) MarkupIndexAndRenderTest.Profile(path);
}
if (toratEmetFolder is not null) ToratEmetTest.RunReal(toratEmetFolder, toratEmetSample, toratEmetFull);
if (textCorpus is not null) MarkupCorpusTest.RunText(textCorpus, textLargest, textRandom);
if (mimeScan is not null) MarkupCorpusTest.RunMimeScan(mimeScan);

// every journal replayed in these runs applied all its records (a record that did not apply drops the rest of the journal)
TestReport.Check(FastDocView.Docx.DocxWindowedDocument.ReplayRecordsNotAppliedForTest == 0,
                 $"every journal replay applied all its records ({FastDocView.Docx.DocxWindowedDocument.ReplayRecordsNotAppliedForTest} stopped at a record)");
Console.WriteLine();
Console.WriteLine(TestReport.FailureCount == 0 ? "ALL PASSED" : $"{TestReport.FailureCount} FAILURE(S)");
return TestReport.FailureCount == 0 ? 0 : 1;
