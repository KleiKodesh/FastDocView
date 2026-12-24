using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// An undo and a redo tell the blocks they changed (<see cref="DocxBlocksChange"/>), as an edit's own are told: every block outside
/// the told range must draw exactly as before, compared one by one over the whole document.
/// </summary>
public static class DocxUndoRangeTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Undo and redo tell the blocks they changed");
        RunExact();
        RunComposed();
        RunRandom(20261223, 500);
        RunRandom(7, 500);
    }

    /// <summary>
    /// What telling costs: a letter, an Enter and an Enter in a list in the middle of 50,000 paragraphs, untold (as before) and told with the lists,
    /// taken in turns in one process, each undone (not timed). The host's part and the journal's disk are not in it.
    /// </summary>
    public static void RunCost()
    {
        TestReport.Step("What telling an edit's blocks and lists costs, 50,000 paragraphs");
        const int rounds = 200;
        foreach (bool big in new[] { false, true })
        {
            string path = WriteDocument($"undo-range-cost-{big}-v1.docx", 50000);
            using DocxWindowedDocument document = Opened(path, big, Fresh("undo-range-cost-journals"), null);
            foreach ((string name, int block, Func<DocxParagraphEdit> edit) in new (string, int, Func<DocxParagraphEdit>)[]
            {
                ("one letter", 25000 + 40 - 25000 % 60, () => new DocxParagraphReplaceText(3, 0, "x")),
                ("Enter", 25000 + 40 - 25000 % 60, () => new DocxParagraphSplit(0, 3)),
                ("Enter in a list", 25000 + 43 - 25000 % 60, () => new DocxParagraphSplit(0, 3)),
            })
            {
                var untold = new List<double>();
                var told = new List<double>();
                int listed = 0;
                for (int round = -20; round < 2 * rounds; round++)
                {
                    bool tells = (round & 1) == 0;
                    DocxWindowedDocument.EditsAreUntoldForTest = !tells;
                    long began = System.Diagnostics.Stopwatch.GetTimestamp();
                    DocxToldChanges? changes = tells ? new DocxToldChanges(document) : null;
                    DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit());
                    if (changes is not null && outcome.Change is { } change)
                    {
                        changes.Add(new DocxUndoneChange([change], []));
                        listed = changes.Take().Lists.Sum(lists => lists?.Sum(one => one.Lengths.Length) ?? -1);
                    }
                    double milliseconds = (System.Diagnostics.Stopwatch.GetTimestamp() - began) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
                    if (round >= 0) (tells ? told : untold).Add(milliseconds);
                    document.Undo();
                }
                DocxWindowedDocument.EditsAreUntoldForTest = false;
                static string Of(List<double> times)
                {
                    times.Sort();
                    return FormattableString.Invariant($"median {times[times.Count / 2]:0.000} ms, 95th {times[times.Count * 95 / 100]:0.000}, longest {times[times.Count - 1]:0.000}");
                }
                Console.WriteLine($"   COST {(big ? "over the file" : "held")}, {name}: before {Of(untold)}; told {Of(told)}; {listed} blocks listed");
                TestReport.Check(listed is > 0 and <= 4, $"{name} ({(big ? "over the file" : "held")}): only the changed blocks are listed ({listed})");
            }
        }
    }

    /// <summary>Known steps: the range is the edit's own, nothing wider.</summary>
    private static void RunExact()
    {
        foreach (bool big in new[] { false, true })
        {
            string where = big ? "over the file" : "held";
            string path = WriteDocument($"undo-range-exact-{big}-v3.docx", 400);
            using DocxWindowedDocument document = Opened(path, big, Fresh("undo-range-exact-journals"), null);
            void Told(string what, int block, DocxParagraphEdit edit, DocxBlocksChange undone, DocxBlocksChange redone)
            {
                DocxEditOutcome made = document.ApplyParagraphEdit(block, edit);
                TestReport.Check(made.Change is { } edited && Same(edited, redone), $"{what} ({where}): the edit itself told {made.Change}");
                if (!made.Changed) { TestReport.Check(false, $"{what} ({where}): nothing changed"); return; }
                document.Undo(out DocxUndoneChange? undo);
                document.Redo(out DocxUndoneChange? redo);
                document.Undo();
                TestReport.Check(undo is { Blocks: [var u], Parts: [] } && Same(u, undone) && redo is { Blocks: [var r], Parts: [] } && Same(r, redone),
                                 $"{what} ({where}): undo {string.Join(" ", undo?.Blocks ?? [])}, redo {string.Join(" ", redo?.Blocks ?? [])}");
            }
            static bool Same(DocxBlocksChange one, DocxBlocksChange other) =>
                one with { ChangedBlocks = null, Renumbered = null } == other with { Renumbered = null } && (one.Renumbered ?? []).SequenceEqual(other.Renumbered ?? []);
            DocxBlocksChange One(int block, int[]? renumbered = null) => new(block, block, block) { Renumbered = renumbered };
            // the later items of the list (two of each ten blocks, but a section's last one), and the later notes
            int[] Later(int block, int from, int to, int moved) => Enumerable.Range(block + 1, 399 - block).Where(i => i % 10 >= from && i % 10 <= to && i is not (133 or 266)).GroupBy(i => i / 10)
                .SelectMany(ten => new[] { ten.First() + moved, ten.Last() + moved }).ToArray();
            Told("typing in a paragraph", Plain, new DocxParagraphReplaceText(0, 0, "x"), One(Plain), One(Plain));
            Told("typing in a list item", Item, new DocxParagraphReplaceText(0, 0, "x"), One(Item), One(Item));
            Told("bold in a list item", Item, new DocxParagraphFormatRange(0, Item, 4, new DocxRunFormat(Bold: true)), One(Item), One(Item));
            Told("Enter", Plain, new DocxParagraphSplit(0, 2), new(Plain, Plain + 1, Plain), new(Plain, Plain, Plain + 1));
            Told("Enter in a list item", Item, new DocxParagraphSplit(0, 2), new(Item, Item + 1, Item) { Renumbered = Later(Item, 3, 4, 0) }, new(Item, Item, Item + 1) { Renumbered = Later(Item, 3, 4, 1) });
            Told("a join", Plain, new DocxParagraphJoinNext(), new(Plain, Plain, Plain + 1), new(Plain, Plain + 1, Plain));
            Told("lines pasted over paragraphs", 20, new DocxParagraphReplaceRange(1, 22, 1, ["a", "b", "c", "d", "e"]), new(20, 25, 23), new(20, 23, 25));      // the last one takes the first one's style, so the one after it too
            Told("a style on two paragraphs", 20, new DocxParagraphSetStyle(21, "heading 1"), new(19, 22, 22), new(19, 22, 22));      // the ones beside them too: borders, spacing
            Told("a list made", 20, new DocxParagraphSetFormat(21, new DocxParagraphFormat { List = "number:decimal:%1." }), new(19, 22, 22), new(19, 22, 22));
            Told("a footnote", Plain, new DocxParagraphInsertNote(1), One(Plain, Later(Plain, 5, 5, 0)), One(Plain, Later(Plain, 5, 5, 0)));
            Told("a table", Plain, new DocxInsertTable(3, 2, 2), new(Plain, Plain + 2, Plain), new(Plain, Plain, Plain + 2));
            Told("a note's text", Note, new DocxParagraphSetNoteText(0, ["other text"]), One(Note), One(Note));
            Told("typing in a section's last paragraph", SectionEnd, new DocxParagraphReplaceText(0, 0, "x"), One(SectionEnd), One(SectionEnd));
            Told("bold there", SectionEnd, new DocxParagraphFormatRange(0, SectionEnd, 4, new DocxRunFormat(Bold: true)), One(SectionEnd), One(SectionEnd));
            DocxBlocksChange Beside(int block) => new(block - 1, block + 1, block + 1);
            Told("typing in the second of two paragraphs in one border", Bordered, new DocxParagraphReplaceText(0, 0, "x"), One(Bordered), One(Bordered));
            Told("centred", Bordered, new DocxParagraphSetFormat(Bordered, new DocxParagraphFormat { Alignment = "center" }), One(Bordered), One(Bordered));
            Told("its border taken off", Bordered, new DocxParagraphSetFormat(Bordered, new DocxParagraphFormat { Borders = "none" }), Beside(Bordered), Beside(Bordered));
            Told("its spacing", Bordered, new DocxParagraphSetFormat(Bordered, new DocxParagraphFormat { SpaceAfter = 240 }), Beside(Bordered), Beside(Bordered));
            Told("a drop cap's text, drawn in the paragraph after it", DropCap, new DocxParagraphReplaceText(0, 0, "x"), new(DropCap, DropCap + 1, DropCap + 1), new(DropCap, DropCap + 1, DropCap + 1));
            Told("Replace All in a drop cap", DropCap, new DocxParagraphReplacePlain(0, DropCap, 1, new DocxPlainFind("D", false, false), 1, "E"), new(DropCap, DropCap + 1, DropCap + 1), new(DropCap, DropCap + 1, DropCap + 1));
            int last = document.BlockCount - 1;
            Told("the note properties: every section's", 0, new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", "upperRoman", 1, WordDocumentNoteRestart.Continuous),
                 new(0, last, last) { IsWhole = true }, new(0, last, last) { IsWhole = true });
        }
    }

    /// <summary>Several steps as one report: together where they touch or keep the count, apart where they do not.</summary>
    private static void RunComposed()
    {
        static string Of(params DocxBlocksChange[] steps)
        {
            var changes = new List<DocxBlocksChange>();
            foreach (DocxBlocksChange step in steps) DocxBlocksChange.Add(changes, step);
            return string.Join(" ", changes.Select(c => $"{c.First}-{c.OldLast}>{c.NewLast}{(c.Renumbered is { } later ? $"({string.Join(",", later)})" : "")}{(c.RenumbersFrom is { } from ? "+" + from : "")}{(c.ChangedBlocks is { } blocks ? $"[{string.Join(",", blocks)}]" : "")}"));
        }
        TestReport.Check(Of(new(5, 5, 5), new(90, 91, 91), new(6, 6, 6)) == "5-91>91[5,6,90,91]", "steps in place: one change, only their blocks");
        TestReport.Check(Of(new(5, 6, 5), new(5, 5, 6)) == "5-6>6", "an Enter undone and made again: its two blocks");
        TestReport.Check(Of(new(5, 6, 5), new(4, 5, 4)) == "4-6>4", "two Enters one after the other: three blocks are one");
        TestReport.Check(Of(new(5, 5, 9), new(7, 20, 8)) == "5-16>8", "one over the other's end: up to where the second reached, by the first numbering");
        TestReport.Check(Of(new(5, 5, 5) { RenumbersFrom = 6 }, new(90, 90, 90) { RenumbersFrom = 91 }) == "5-90>90+6[5,5,90,90]", "two footnotes: the numbers from the first one on");
        TestReport.Check(Of(new(5, 5, 5) { RenumbersFrom = 6 }, new(4, 5, 4)) == "4-5>4+5", "the numbers from there on follow the blocks");
        TestReport.Check(Of(new(5, 5, 6) { Renumbered = [9, 9, 20, 22] }, new(6, 6, 7) { Renumbered = [10, 10] }) == "5-5>7(10,10,21,23)", "two Enters in a list: the later items moved with the second");
        TestReport.Check(Of(new(5, 5, 5) { Renumbered = [20, 22] }, new(4, 21, 5)) == "4-21>5(6,6)", "items in a later range are told by it");
        TestReport.Check(Of(new(5, 6, 5), new(200, 201, 200)) == "5-6>5 200-201>200", "far from each other: told apart, in order");
    }

    private const int Plain = 40, Item = 43, Note = 45, DropCap = 49, Bordered = 51, SectionEnd = 133;

    /// <summary>
    /// Random edits of every kind, undone and redone one or several steps at once, over saves (the document held or over its file): the
    /// blocks outside the told ranges draw as before, moved by what was told.
    /// </summary>
    private static void RunRandom(int seed, int steps)
    {
        string path = WriteDocument($"undo-range-random-{seed}-v3.docx", 160);
        string journals = Fresh("undo-range-random-journals");
        var random = new Random(seed);
        bool big = true;
        int undos = 0, wide = 0, saves = 0, carried = 0, needlesslyWide = 0, needlesslyWhole = 0;
        var wholeNames = new SortedDictionary<string, int>();
        var kinds = new SortedDictionary<string, int>();
        string? wrong = null;
        DocxWindowedDocument document = Opened(path, big, journals, null);
        HeldLists held = new(document);
        int wholeReads = 0;
        try
        {
            for (int i = 0; i < steps && wrong is null; i++)
            {
                int choice = random.Next(10);
                if (choice < 5)
                {
                    int block = random.Next(document.BlockCount), end = Math.Min(document.BlockCount - 1, block + random.Next(5));
                    DocxParagraphEdit edit = RandomEdit(random, block, end, i);
                    string[] drawn = Drawn(document);
                    DocxEditOutcome outcome = default;
                    var toldEdit = new DocxToldChanges(document);
                    try { if ((outcome = document.ApplyParagraphEdit(block, edit)).Changed) kinds[edit.GetType().Name] = kinds.TryGetValue(edit.GetType().Name, out int n) ? n + 1 : 1; }
                    catch (Exception exception) when (exception is DocxEditRefusedException or ArgumentException or DocxPlaceOutsideParagraphException) { }      // that edit does not fit that block
                    // the edit itself tells what an undo of it would
                    string[] made = Drawn(document);
                    if (outcome.Change is { } toldRange ? Difference(Followed(drawn, [toldRange]), made) is not null : outcome.Changed || !made.SequenceEqual(drawn))
                        wrong = $"step {i}, {edit} at {block}: the edit told {outcome.Change}, changed {outcome.Changed}: {(outcome.Change is { } one ? Difference(Followed(drawn, [one]), made) : "not told")}";
                    if (outcome.Change is { } listed) toldEdit.Add(new DocxUndoneChange([listed], []));
                    wrong ??= held.Follow(document, toldEdit, ref wholeReads) is { } off ? $"step {i}, {edit} at {block}: {off}" : null;
                    continue;
                }
                if (choice == 9 && document.HasEdits)
                {
                    document.SaveEdits();
                    DocxEditHistory? history = document.TakeEditHistory();
                    document.Dispose();
                    document = Opened(path, big = random.Next(3) > 0, journals, history);
                    saves++;
                    // the same body: what is held goes on, unless no history was carried
                    if (history is not null)
                    {
                        carried++;
                        wrong ??= held.Version != document.ListsVersion ? $"step {i}: the lists' version did not go over the save ({held.Version}, {document.ListsVersion})" : held.Wrong(document) is { } stale ? $"step {i}, after a save: {stale}" : null;
                    }
                    else held = new(document);
                    continue;
                }
                bool undo = choice < 8;
                int count = random.Next(3) == 0 ? 1 + random.Next(5) : 1;
                if (undo ? !document.CanUndo : !document.CanRedo) continue;
                if (!document.EstimatedTextLengths().SequenceEqual(Enumerable.Range(0, document.BlockCount).Select(document.EstimatedTextLength)))
                { wrong = $"step {i}: the text lengths asked for together are not those asked for one by one"; break; }
                string names = string.Join(", ", (undo ? document.EditSteps(count).Undo : document.EditSteps(count).Redo).Select(step => step.Kind));
                string[] before = Drawn(document);
                var told = new DocxToldChanges(document);
                for (int step = 0; step < count; step++)
                {
                    int? done = undo ? document.Undo(out DocxUndoneChange? change) : document.Redo(out change);
                    if (done is null != change is null) wrong = "a step made tells no change, or none made tells one";
                    if (change is null) break;
                    told.Add(change);
                }
                List<DocxBlocksChange> changes = [.. told.Changes?.Blocks ?? []];
                string[] after = Drawn(document);
                undos++;
                string?[] expected = Followed(before, changes);
                // told whole, and only a few blocks draw otherwise
                if (changes.Any(change => change.IsWhole) && before.Length == after.Length && before.Zip(after).Count(pair => pair.First != pair.Second) is var differing and <= 3)
                {
                    needlesslyWhole++;
                    wholeNames[names] = wholeNames.TryGetValue(names, out int n) ? n + 1 : 1;
                }
                if (changes.Any(change => change.IsWhole || change.RenumbersFrom is not null || change.Renumbered is not null))
                {
                    wide++;
                    if (Followed(before, changes.Select(change => change with { RenumbersFrom = null, Renumbered = null, IsWhole = false }).ToList()) is var narrow
                        && !changes.Any(change => change.IsWhole) && narrow.Length == after.Length && narrow.Zip(after).All(pair => pair.First is null || pair.First == pair.Second)) needlesslyWide++;
                }
                wrong ??= Difference(expected, after) ?? held.Follow(document, told, ref wholeReads);
                if (wrong is not null) wrong = $"step {i}, {(undo ? "undo" : "redo")} of {names}: {wrong}; told {string.Join(" ", changes)}";
            }
        }
        finally { document.Dispose(); }
        Console.WriteLine($"   seed {seed}: {undos} undos / redos, {wide} told as reaching past their range ({needlesslyWide} where nothing did), {needlesslyWhole} told whole where three blocks at most changed ({string.Join(", ", wholeNames.Select(name => $"{name.Key} {name.Value}"))}), {carried} of {saves} saves carried the history; the lists read whole {wholeReads} times; edits {string.Join(", ", kinds.Select(kind => $"{kind.Key} {kind.Value}"))}");
        // told whole only where a style others are in or a section's note settings were undone too
        TestReport.Check(wholeNames.Keys.All(names => names.Split(new[] { ", " }, StringSplitOptions.None).Any(name => name is "Note" or "Other")), $"no other step is told whole for a few blocks (seed {seed})");
        TestReport.Check(wrong is null && undos > steps / 6 && carried > 5, $"every block outside the told ranges draws as before (seed {seed}) {wrong}");
    }

    /// <summary>What a host holds of the whole document, patched by what each edit tells.</summary>
    private sealed class HeldLists
    {
        public int Version { get; private set; }
        private List<int> _lengths = [];
        private List<WordDocumentHeading> _headings = [];
        private List<(WordDocumentNoteKind Kind, int Block)> _notes = [];
        private List<(int Block, bool IsAtStart)> _pages = [];

        public HeldLists(DocxWindowedDocument document) => Read(document);

        private void Read(DocxWindowedDocument document)
        {
            Version = document.ListsVersion;
            _lengths = document.EstimatedTextLengths().ToList();
            _headings = document.Headings.ToList();
            _notes = document.NoteReferences.Select(note => (note.Kind, note.BlockIndex)).ToList();
            _pages = document.PageAnchors.Select(page => (page.BlockIndex, page.IsAtBlockStart)).ToList();
        }

        /// <summary>The changes put in (the lists read whole when they do not tell enough); what is wrong then, or null.</summary>
        public string? Follow(DocxWindowedDocument document, DocxToldChanges told, ref int wholeReads)
        {
            (DocxUndoneChange? changes, DocxBlockLists[]?[] lists, int version) = told.Take();
            if (told.From != Version) return $"told from version {told.From}, held {Version}";
            if (changes is null) return version == Version ? Wrong(document) : "a new version, and nothing told";
            if (version == Version) return Wrong(document);      // a note's text, a style's name: no list has them
            if (lists.Length != changes.Blocks.Length) return $"{lists.Length} lists of {changes.Blocks.Length} changes";
            if (lists.Any(one => one is null)) { wholeReads++; Read(document); return null; }
            for (int k = 0; k < lists.Length; k++)
            {
                DocxBlocksChange change = changes.Blocks[k];
                int added = change.NewLast - change.OldLast;
                bool Goes(int block) => change.ChangedBlocks is { } pairs ? Enumerable.Range(0, pairs.Length / 2).Any(p => block >= pairs[2 * p] && block <= pairs[2 * p + 1]) : block >= change.First && block <= change.OldLast;
                int Moved(int block) => block > change.OldLast ? block + added : block;
                if (change.ChangedBlocks is null) { _lengths.RemoveRange(change.First, change.OldLast - change.First + 1); _lengths.InsertRange(change.First, lists[k]![0].Lengths); }
                else foreach (DocxBlockLists part in lists[k]!) for (int i = 0; i < part.Lengths.Length; i++) _lengths[part.First + i] = part.Lengths[i];
                _headings = _headings.Where(heading => !Goes(heading.BlockIndex)).Select(heading => heading with { BlockIndex = Moved(heading.BlockIndex) }).Concat(lists[k]!.SelectMany(part => part.Headings)).OrderBy(heading => heading.BlockIndex).ToList();
                _notes = _notes.Where(note => !Goes(note.Block)).Select(note => (note.Kind, Moved(note.Block))).Concat(lists[k]!.SelectMany(part => part.Notes).Select(note => (note.Kind, note.BlockIndex))).OrderBy(note => note.Item2).ToList();
                _pages = _pages.Where(page => !Goes(page.Block)).Select(page => (Moved(page.Block), page.IsAtStart)).Concat(lists[k]!.SelectMany(part => part.PageBreaks).Select(page => (page.BlockIndex, page.IsAtBlockStart))).OrderBy(page => page.Item1).ToList();
            }
            Version = version;
            return Wrong(document);
        }

        /// <summary>Which held list is not the document's. A length is an estimate where a block was not read, so only their number is compared.</summary>
        public string? Wrong(DocxWindowedDocument document) =>
            _lengths.Count != document.BlockCount ? $"{_lengths.Count} lengths held of {document.BlockCount} blocks"
            : !_headings.SequenceEqual(document.Headings) ? $"the headings held are not the document's: {string.Join(",", _headings.Except(document.Headings).Take(3))} for {string.Join(",", document.Headings.Except(_headings).Take(3))}"
            : !_notes.SequenceEqual(document.NoteReferences.Select(note => (note.Kind, note.BlockIndex))) ? "the notes held are not the document's"
            : !_pages.SequenceEqual(document.PageAnchors.Select(page => (page.BlockIndex, page.IsAtBlockStart))) ? "the page breaks held are not the document's" : null;
    }

    /// <summary>The drawing as a page follows it: the told blocks unknown (null), the blocks after them moved.</summary>
    private static string?[] Followed(string?[] before, List<DocxBlocksChange> changes)
    {
        var blocks = before.ToList();
        foreach (DocxBlocksChange change in changes)
        {
            if (change.First < 0 || change.OldLast < change.First || change.NewLast < change.First || change.OldLast >= blocks.Count) return [$"the range {change} is not in the document's {blocks.Count} blocks"];
            if (change.ChangedBlocks is { } pairs)
                for (int k = 0; k < pairs.Length; k += 2) for (int block = pairs[k]; block <= pairs[k + 1]; block++) blocks[block] = null;
            else
            {
                blocks.RemoveRange(change.First, change.OldLast - change.First + 1);
                blocks.InsertRange(change.First, new string?[change.NewLast - change.First + 1]);
            }
            if (change.Renumbered is { } later) for (int k = 0; k < later.Length; k += 2) for (int block = later[k]; block <= later[k + 1]; block++) blocks[block] = null;
            if (change.RenumbersFrom is { } from) for (int block = from; block < blocks.Count; block++) blocks[block] = null;
        }
        return blocks.ToArray();
    }

    private static string? Difference(string?[] expected, string[] actual)
    {
        if (expected.Length != actual.Length) return $"{actual.Length} blocks, {expected.Length} by what was told ({expected.FirstOrDefault(one => one is not null)})";
        for (int block = 0; block < actual.Length; block++)
            if (expected[block] is { } known && known != actual[block]) return $"block {block} of {actual.Length} changed untold: {known} -> {actual[block]}";
        return null;
    }

    private static string[] Drawn(DocxWindowedDocument document) =>
        document.RenderBlocks(0, document.BlockCount).Select(block => block.Html + string.Concat(block.Notes.Select(note => "|" + note.Html))).ToArray();

    private static DocxParagraphEdit RandomEdit(Random random, int block, int end, int step) => random.Next(26) switch
    {
        0 or 1 => new DocxParagraphReplaceText(0, 0, $"typed {step} "),
        2 or 3 => new DocxParagraphSplit(0, random.Next(4)),
        4 => new DocxParagraphJoinNext(),
        5 or 6 => new DocxParagraphReplaceRange(1, end, 1, Enumerable.Range(0, 1 + random.Next(6)).Select(line => $"line {step}.{line}").ToArray()),
        7 => new DocxParagraphFormatRange(0, end, 3, new DocxRunFormat(Bold: random.Next(2) == 0)),
        8 => new DocxParagraphSetStyle(end, random.Next(2) == 0 ? "heading 1" : null),
        9 or 10 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { List = random.Next(3) == 0 ? "none" : "number:decimal:%1." }),
        11 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { IndentSteps = 1 }),
        12 or 13 => new DocxParagraphInsertNote(1, random.Next(3) == 0 ? WordDocumentNoteKind.Endnote : WordDocumentNoteKind.Footnote),
        14 => new DocxParagraphDeleteNote(0),
        15 => new DocxParagraphSetNoteText(0, [$"note text {step}"]),
        16 => new DocxInsertTable(1, 2, 2),
        17 => new DocxTableEdit(0, 0, random.Next(2) == 0 ? DocxTableCommand.DeleteTable : DocxTableCommand.InsertRowBelow),
        18 => new DocxParagraphSort(end),
        19 => new DocxParagraphReplacePlain(0, Math.Max(block, end), 3, new DocxPlainFind("paragraph", false, false), 9, "word"),
        20 => new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", random.Next(2) == 0 ? "upperRoman" : "decimal", 1 + random.Next(3), WordDocumentNoteRestart.Continuous),
        21 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { Borders = random.Next(2) == 0 ? "none" : "top+,bottom+,left+,right+" }),
        22 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { SpaceAfter = 20 * random.Next(20) }),
        23 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { Alignment = random.Next(2) == 0 ? "center" : "right" }),
        24 => new DocxParagraphSetStyle(end, "List Paragraph"),
        _ => new DocxParagraphUpdateStyle(end, "heading 1", 0, 2, null, new DocxRunFormat(Italic: random.Next(2) == 0)),
    };

    private static DocxWindowedDocument Opened(string path, bool big, string journals, DocxEditHistory? history)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "package-save", "undo-range-index") });
        if (history is not null) document.AdoptEditHistory(history);
        document.ScanAhead(int.MaxValue);
        document.AttachJournal(journals);
        return document;
    }

    private static string Fresh(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save", name);
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        return folder;
    }

    /// <summary>Paragraphs with lists, footnotes, headings, counted fields, tables and three sections among them, by a pattern of ten.</summary>
    private static string WriteDocument(string name, int paragraphs)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + text);
        }
        const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.", relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        string[] parts = ["styles", "numbering", "footnotes", "endnotes"];
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
              + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/>" + string.Concat(parts.Select(part => $"<Override PartName=\"/word/{part}.xml\" ContentType=\"{types}{part}+xml\"/>")) + "</Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + string.Concat(parts.Select((part, i) => $"<Relationship Id=\"rId{i + 1}\" Type=\"{relations}{part}\" Target=\"{part}.xml\"/>")) + "</Relationships>");
        Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"ListParagraph\"><w:name w:val=\"List Paragraph\"/><w:pPr><w:spacing w:before=\"200\" w:after=\"200\"/><w:contextualSpacing/></w:pPr></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style></w:styles>");
        Entry("word/numbering.xml", $"<w:numbering {W}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%2)\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
        var body = new System.Text.StringBuilder($"<w:document {W}><w:body>");
        var notes = new System.Text.StringBuilder($"<w:footnotes {W}><w:footnote w:type=\"separator\" w:id=\"-1\"><w:p/></w:footnote>");
        for (int i = 0, id = 1; i < paragraphs; i++)
        {
            string text = $"<w:r><w:t>paragraph {i} of the text</w:t></w:r>";
            string section = i == paragraphs / 3 || i == paragraphs * 2 / 3 ? "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr>" : "";
            body.Append(section.Length > 0 ? $"<w:p><w:pPr>{section}</w:pPr>{text}</w:p>" : (i % 10) switch
            {
                // drawn by what is beside them: a deleted mark, a drop cap, one border round two, automatic and contextual spacing
                _ when i % 60 == 29 => $"<w:p><w:pPr><w:rPr><w:del w:id=\"{900 + i}\" w:author=\"a\"/></w:rPr></w:pPr>{text}</w:p>",
                _ when i % 60 == 49 => $"<w:p><w:pPr><w:framePr w:dropCap=\"drop\" w:lines=\"3\" w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"text\"/></w:pPr><w:r><w:t>D</w:t></w:r></w:p>",
                0 or 1 when i % 20 is 10 or 11 => $"<w:p><w:pPr><w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/></w:pBdr></w:pPr>{text}</w:p>",
                6 when i % 20 == 16 => $"<w:p><w:pPr><w:spacing w:before=\"100\" w:beforeAutospacing=\"1\" w:after=\"100\" w:afterAutospacing=\"1\"/></w:pPr>{text}</w:p>",
                9 or 0 when i % 20 is 19 or 0 && i != 40 => $"<w:p><w:pPr><w:pStyle w:val=\"ListParagraph\"/></w:pPr>{text}</w:p>",
                6 => $"<w:p><w:r><w:lastRenderedPageBreak/><w:t>paragraph {i} of the text</w:t></w:r></w:p>",
                2 => $"<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>{text}</w:p>",
                3 or 4 => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{i % 10 - 3}\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>{text}</w:p>",
                5 => $"<w:p>{text}<w:r><w:footnoteReference w:id=\"{id}\"/></w:r></w:p>",
                7 when i % 20 == 7 => $"<w:p><w:r><w:t>Figure </w:t></w:r><w:fldSimple w:instr=\" SEQ Figure \"><w:r><w:t>{i}</w:t></w:r></w:fldSimple></w:p>",
                8 when i % 30 == 8 => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:p>{text}</w:p></w:tc><w:tc><w:p>{text}</w:p></w:tc></w:tr></w:tbl>",
                _ => $"<w:p>{text}</w:p>",
            });
            if (section.Length == 0 && i % 10 == 5) notes.Append($"<w:footnote w:id=\"{id++}\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> note of paragraph {i}</w:t></w:r></w:p></w:footnote>");
        }
        Entry("word/document.xml", body.Append("<w:p><w:r><w:t>the end</w:t></w:r></w:p><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:body></w:document>").ToString());
        Entry("word/footnotes.xml", notes.Append("</w:footnotes>").ToString());
        Entry("word/endnotes.xml", $"<w:endnotes {W}><w:endnote w:type=\"separator\" w:id=\"-1\"><w:p/></w:endnote></w:endnotes>");
        return path;
    }
}
