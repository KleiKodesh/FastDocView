using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;
using FastDocView.DocxHtml;

namespace FastDocView.Tests;

/// <summary>
/// List numbers from what each stretch of paragraphs does to its lists (<see cref="DocxListFunction"/>, <see cref="DocxListSpans"/>): the law itself against
/// <see cref="DocxListCounter"/>, the order of the spans under random changes, what a change costs with thousands of start overrides, and a document: the numbers
/// far after an edit right at once, with two stretches of the body read at most, on 10,000 and on 50,000 items; REF \w, \r and STYLEREF of a numbered paragraph.
/// </summary>
internal static class DocxListFunctionTest
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    public static void Run(int runs = 20000, int paragraphs = 50000, int seed = 20261225)
    {
        RunLaw(runs, seed);
        RunSpans(Math.Max(200, runs / 10), seed);
        RunRows(1500, seed);
        RunManyOverrides();
        RunReferences();
        RunTypingAtSpanEnds();
        RunFarNumbers(paragraphs);
    }

    /// <summary>
    /// Three lists and one that is a link to another's (w:numStyleLink), starts and w:lvlRestart (absent, 0, N) at random; nums that share a list, with start
    /// overrides on several levels, one of them with a level of its own; a num without a list and one nobody defines.
    /// </summary>
    internal static DocxNumberingDefinitions Definitions(Random random)
    {
        XElement Value(string name, int value) => new(W + name, new XAttribute(W + "val", value));
        XElement Level(int level) => new(W + "lvl", new XAttribute(W + "ilvl", level), random.Next(4) == 0 ? null : Value("start", random.Next(0, 5)),
            new XElement(W + "numFmt", new XAttribute(W + "val", "decimal")), random.Next(3) switch { 0 => null, 1 => Value("lvlRestart", 0), _ => Value("lvlRestart", random.Next(1, 10)) },
            new XElement(W + "lvlText", new XAttribute(W + "val", string.Concat(Enumerable.Range(1, level + 1).Select(l => "%" + l + ".")))));
        XElement List(int id, int levels) => new(W + "abstractNum", new XAttribute(W + "abstractNumId", id), Enumerable.Range(0, levels).Select(Level));
        XElement Num(int id, int list, params int[] overridden) => new(W + "num", new XAttribute(W + "numId", id), Value("abstractNumId", list),
            overridden.Select(level => new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", level), Value("startOverride", random.Next(0, 40)), random.Next(3) == 0 ? Level(level) : null)));
        var part = new XDocument(new XElement(W + "numbering", List(0, 9), List(1, 9), List(2, 3),
            new XElement(W + "abstractNum", new XAttribute(W + "abstractNumId", 3), new XElement(W + "numStyleLink", new XAttribute(W + "val", "Linked"))),
            Num(1, 0), Num(2, 0, 0), Num(3, 0, 0, 1, 2), Num(4, 1), Num(5, 1, 1), Num(6, 2, 0), Num(7, 3), Num(8, 3, 0, 3)));
        return new DocxNumberingDefinitions(part, style => style == "Linked" ? 4 : -1);
    }

    /// <summary>A list paragraph's num and level, now and then one that is no list or names a level there is not.</summary>
    internal static (int NumId, int Level) Place(Random random) =>
        (random.Next(30) == 0 ? random.Next(2) == 0 ? 0 : 77 : random.Next(1, 9), random.Next(30) == 0 ? random.Next(2) == 0 ? -1 : 11 : random.Next(3) > 0 ? random.Next(0, 3) : random.Next(0, 9));

    internal static byte[] RunOf(DocxNumberingDefinitions lists, IEnumerable<(int NumId, int Level)> items)
    {
        var run = new DocxListRun.Builder(lists);
        foreach ((int numId, int level) in items) run.Count(numId, level);
        return run.ToRun();
    }

    /// <summary>The counters of every list and the overrides used, as <see cref="DocxListCounter"/> alone counts the items.</summary>
    private sealed class Counted
    {
        public readonly Dictionary<int, int[]> Counters = [];
        public readonly HashSet<(int, int)> Used = [];
        private readonly DocxNumberingDefinitions _lists;
        private readonly DocxListCounter _counter;

        public Counted(DocxNumberingDefinitions lists, IEnumerable<(int NumId, int Level)> items)
        {
            _lists = lists;
            _counter = new DocxListCounter(lists);
            Count(items);
        }

        public void Count(IEnumerable<(int NumId, int Level)> items)
        {
            foreach ((int numId, int level) in items)
            {
                if (_counter.Count(numId, level) is not { } counters) continue;
                Counters[_lists.AbstractIdOf(numId)!.Value] = (int[])counters.Clone();
                int inRange = Math.Max(0, Math.Min(8, level));
                if (_lists.StartOverrideOf(numId, inRange) is not null) Used.Add((numId, inRange));
            }
        }
    }

    private static string Text(int[]? counters) => counters is null ? "none" : string.Join(",", counters);

    /// <summary>What differs between <paramref name="start"/> and what counting <paramref name="items"/> leaves (null: nothing).</summary>
    internal static string? DifferenceAt(DocxNumberingDefinitions lists, IEnumerable<(int NumId, int Level)> items, IDocxListStart start)
    {
        var counted = new Counted(lists, items);
        for (int list = 0; list <= 3; list++)
            if (Text(start.CountersOf(list)) is var found && Text(counted.Counters.GetValueOrDefault(list)) is var expected && found != expected) return $"list {list} at {found}, counted {expected}";
        for (int numId = 1; numId <= 8; numId++)
            for (int level = 0; level < 9; level++)
                if (start.IsUsed(numId, level) != counted.Used.Contains((numId, level))) return $"override {numId}/{level} used: {start.IsUsed(numId, level)}";
        return null;
    }

    private static void RunLaw(int runs, int seed)
    {
        TestReport.Step($"List numbers: the law of the list functions, {runs} random runs (seed {seed})");
        var random = new Random(seed);
        int asCuts = 0, asCounted = 0, checkedLists = 0, unseen = 0, usedBefore = 0;
        string? first = null;
        for (int i = 0; i < runs; i++)
        {
            DocxNumberingDefinitions lists = Definitions(random);
            (int, int)[] Items(int most) => Enumerable.Range(0, random.Next(most)).Select(_ => Place(random)).ToArray();
            (int NumId, int Level)[] before = Items(20), run = Items(40);
            byte[] whole = RunOf(lists, run);

            // any cuts, put together in any grouping, are the whole run's function
            var parts = new List<byte[]>();
            for (int at = 0; at < run.Length;) { int count = random.Next(0, run.Length - at + 1); parts.Add(RunOf(lists, run.Skip(at).Take(count))); at += count; }
            if (parts.Count == 0) parts.Add(DocxListRun.Empty);
            while (parts.Count > 1) { int at = random.Next(parts.Count - 1); parts[at] = DocxListRun.Compose(parts[at], parts[at + 1]); parts.RemoveAt(at + 1); }
            if (!parts[0].AsSpan().SequenceEqual(whole)) { asCuts++; first ??= $"run {i}: the cuts together are not the whole ({string.Join(" ", run)})"; }

            // and from any state it leaves what counting its paragraphs one by one leaves
            var counted = new Counted(lists, before);
            var state = counted.Counters.ToDictionary(pair => pair.Key, pair => (int[])pair.Value.Clone());
            var used = new HashSet<(int, int)>(counted.Used);
            counted.Count(run);
            foreach (DocxListFunction list in DocxListRun.Read(parts[0]))
            {
                checkedLists++;
                if (!state.TryGetValue(list.ListId, out int[]? counters)) { counters = (int[])list.Starts.Clone(); unseen++; }
                usedBefore += list.Overrides.Count(o => used.Contains((o.NumId, o.Level)));
                list.Resolve((numId, level) => used.Contains((numId, level))).ApplyTo(counters);
                state[list.ListId] = counters;
            }
            string found = string.Join(" ", state.OrderBy(s => s.Key).Select(s => $"{s.Key}:{Text(s.Value)}")), expected = string.Join(" ", counted.Counters.OrderBy(s => s.Key).Select(s => $"{s.Key}:{Text(s.Value)}"));
            if (found != expected) { asCounted++; first ??= $"run {i}: {found}, counted {expected} ({string.Join(" ", before)} then {string.Join(" ", run)})"; }
        }
        TestReport.Check(asCuts == 0, $"any cuts of a run, put together in any grouping, are the function of the whole run ({asCuts} of {runs} differ) {first}");
        TestReport.Check(asCounted == 0 && unseen > 0 && usedBefore > 0,
                         $"from any state it leaves the counters that counting paragraph by paragraph leaves ({asCounted} differ; {checkedLists} lists, {unseen} not used before, {usedBefore} overrides used before)");
    }

    private static void RunSpans(int edits, int seed)
    {
        var random = new Random(seed);
        DocxNumberingDefinitions lists = Definitions(random);
        var spans = new DocxListSpans();
        var model = new List<(DocxListSpans.Span Span, (int, int)[] Items)>();
        var takenOut = new List<(DocxListSpans.Span Span, (int, int)[] Items)>();
        string? problem = null;
        (int, int)[] Items() => Enumerable.Range(0, random.Next(12)).Select(_ => Place(random)).ToArray();
        for (int edit = 0; edit < edits && problem is null; edit++)
        {
            int at = random.Next(model.Count + 1), kind = random.Next(10);
            DocxListSpans.Span? previous = at > 0 ? model[at - 1].Span : null;
            if (kind < 4 || model.Count < 3) { (int, int)[] items = Items(); model.Insert(at, (spans.Add(previous, RunOf(lists, items)), items)); }
            else if (kind < 6 && at < model.Count) { spans.Remove(model[at].Span); takenOut.Add(model[at]); model.RemoveAt(at); }
            else if (kind < 7 && takenOut.Count > 0) { model.Insert(at, takenOut[takenOut.Count - 1]); takenOut.RemoveAt(takenOut.Count - 1); spans.PutBack(model[at].Span, previous); }
            else if (at < model.Count)
            {
                model[at] = (model[at].Span, Items());
                spans.SetUnread(model[at].Span);
                if (at + 1 < model.Count && !ReferenceEquals(spans.FirstUnreadBefore(model[at + 1].Span), model[at].Span)) problem = "a changed span is not the one to read";
                spans.SetRun(model[at].Span, RunOf(lists, model[at].Items));
            }
            if (model.Count == 0) continue;
            int ask = random.Next(model.Count);
            problem ??= DifferenceAt(lists, model.Take(ask).SelectMany(m => m.Items), spans.StartOf(model[ask].Span)) ?? (edit % 20 == 0 ? spans.Check() : null);
            if (problem is not null) problem = $"edit {edit}: {problem}";
        }
        // more spans at one place than its gap holds: the orders are dealt again
        DocxListSpans.Span first = spans.Add(null, RunOf(lists, [(3, 0)]));
        for (int i = 0; i < 100; i++) spans.Add(first, RunOf(lists, [(1, i % 3)]));
        problem ??= spans.Check() ?? DifferenceAt(lists, new[] { (3, 0) }.Concat(Enumerable.Range(0, 100).Reverse().Select(i => (1, i % 3))), spans.StartOf(model[0].Span));
        TestReport.Check(problem is null, $"spans put in, taken out, put back and read again, {edits} times: the counters before any span and the overrides used there as counting finds them {problem}");
    }

    /// <summary>
    /// Every item a num of its own with a start override, as Word leaves after many copies. An edit in one span looks at the overrides of that span (what
    /// 256 KB of paragraphs hold) and of no other: the same for 5,000 nums and for 50,000.
    /// </summary>
    /// <summary>The rows of a table, changed at random: what stands joined in the tree is what the rows make one after the other.</summary>
    private static void RunRows(int edits, int seed)
    {
        var random = new Random(seed);
        string? wrong = null;
        for (int table = 0; table < 6 && wrong is null; table++)
        {
            DocxNumberingDefinitions lists = Definitions(random);
            int plain = random.Next(1, 5);
            byte[]? Any() => random.Next(plain) > 0 ? null : RunOf(lists, Enumerable.Range(0, 1 + random.Next(3)).Select(_ => Place(random)).ToArray()) is { Length: > 0 } run ? run : null;
            var rows = new List<byte[]?>();
            var items = new DocxTableRowItems();
            for (int edit = 0; edit < edits && wrong is null; edit++)
            {
                int first = random.Next(rows.Count + 1), count = Math.Min(rows.Count - first, random.Next(4) == 0 ? random.Next(200) : random.Next(3));
                byte[]?[] put = Enumerable.Range(0, random.Next(2) == 0 ? count : random.Next(6) == 0 ? random.Next(300) : random.Next(3)).Select(_ => Any()).ToArray();
                items.Replace(first, count, put);
                rows.RemoveRange(first, count);
                rows.InsertRange(first, put);
                List<byte[]?> now = items.RowsForTest(out bool isSummed);
                int row = random.Next(rows.Count + 1), next = rows.FindIndex(row, one => one is not null);
                byte[] before = rows.Take(row).Aggregate(DocxListRun.Empty, (all, one) => one is null ? all : DocxListRun.Compose(all, one));
                if (!isSummed || now.Count != rows.Count || !now.Zip(rows, (a, b) => a is null ? b is null : b is not null && a.SequenceEqual(b)).All(same => same)) wrong = $"table {table}, edit {edit}: the rows";
                else if (!items.RunBefore(row).SequenceEqual(before) || items.NextWithItem(row) != next) wrong = $"table {table}, edit {edit}: what stands before row {row}";
            }
        }
        TestReport.Check(wrong is null, $"{6 * edits} changes of a table's rows: what they do to their lists, joined {wrong}");
    }

    private static void RunManyOverrides()
    {
        const int perSpan = 1250;       // 256 KB of items of some 200 bytes
        var looked = new List<(int Nums, long Overrides, long Composed, double Ms, long SpreadOverrides)>();
        foreach (int nums in new[] { 5_000, 50_000 })
        {
            XElement Value(string name, int value) => new(W + name, new XAttribute(W + "val", value));
            var lists = new DocxNumberingDefinitions(new XDocument(new XElement(W + "numbering",
                new XElement(W + "abstractNum", new XAttribute(W + "abstractNumId", 0), new XElement(W + "lvl", new XAttribute(W + "ilvl", 0), Value("start", 1), new XElement(W + "lvlText", new XAttribute(W + "val", "%1.")))),
                Enumerable.Range(1, nums).Select(id => new XElement(W + "num", new XAttribute(W + "numId", id), Value("abstractNumId", 0),
                    new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", 0), Value("startOverride", 1 + id % 7)))))));
            (int, int)[] Items(int span) => Enumerable.Range(1 + span * perSpan, perSpan).Select(id => (id, 0)).ToArray();
            var spans = new DocxListSpans();
            var made = new List<DocxListSpans.Span>();
            for (int i = 0; i < nums / perSpan; i++) made.Add(spans.Add(i == 0 ? null : made[i - 1], RunOf(lists, Items(i))));
            // Enter: the item at the middle of the second span twice
            (int, int)[] edited = Items(1);
            edited = [.. edited.Take(600), edited[600], .. edited.Skip(600)];
            long overrides = DocxListSpans.OverridesForTest, composed = DocxListSpans.ComposedForTest;
            var watch = Stopwatch.StartNew();
            spans.SetRun(made[1], RunOf(lists, edited));
            int after = spans.StartOf(made[made.Count - 1]).CountersOf(0)![0];
            double ms = watch.Elapsed.TotalMilliseconds;
            overrides = DocxListSpans.OverridesForTest - overrides;
            composed = DocxListSpans.ComposedForTest - composed;
            int expected = new Counted(lists, Enumerable.Range(0, made.Count - 1).SelectMany(i => i == 1 ? edited : Items(i))).Counters[0][0];
            // and in a span that uses one of them
            DocxListSpans.Span plain = spans.Add(made[0], RunOf(lists, [(1, 0)]));
            long spread = DocxListSpans.OverridesForTest;
            spans.SetRun(plain, RunOf(lists, [(1, 0), (1, 0)]));
            spread = DocxListSpans.OverridesForTest - spread;
            TestReport.Check(after == expected, $"{nums} nums, each with a start override: the counter before the last span {after} (counted {expected})");
            looked.Add((nums, overrides, composed, ms, spread));
        }
        TestReport.Check(looked[0].Overrides == looked[1].Overrides && looked[1].Overrides <= 3 * perSpan && looked[1].Composed <= 64 && looked.All(l => l.SpreadOverrides <= 4),
                         "an Enter looks at the overrides its own span uses, whatever the document defines: "
                         + string.Join("; ", looked.Select(l => $"{l.Nums} nums: {l.Overrides} overrides looked at, {l.Composed} compositions, {l.Ms:F2} ms; in a span using one num {l.SpreadOverrides}")));
    }

    private const string List = "<w:abstractNum w:abstractNumId=\"1\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1)\"/></w:lvl>"
        + "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%2)\"/></w:lvl></w:abstractNum>"
        + "<w:abstractNum w:abstractNumId=\"2\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>"
        + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"1\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"2\"/></w:num>";
    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Far\"><w:name w:val=\"Far\"/></w:style>";

    private static string Field(string code) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string Drawn(DocxWindowedDocument document, int block) => Regex.Replace(document.RenderBlocks(block, 1)[0].Html, "<[^>]*>", "").Trim();

    private static string Label(DocxWindowedDocument document, int block) =>
        Regex.Match(document.RenderBlocks(block, 1)[0].Html, "<span class=\"list-marker\"[^>]*>(.*?)</span>", RegexOptions.Singleline) is { Success: true } marker
            ? Regex.Replace(marker.Groups[1].Value, "<[^>]*>|\\s", "") : "-";

    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    /// <summary>A number asked for by a field, far from where the item stands and far after the edit that moved it.</summary>
    private static void RunReferences()
    {
        const string between = "<w:r><w:t xml:space=\"preserve\"> | </w:t></w:r>";
        // \r gives the levels in which the item differs from the list's last item before the field (Word 16, scripts/word-cell-refs-probe.ps1; WordFieldEvaluator.ParagraphNumber): all of them where there is none,
        // and a second \r stands in an item of the list
        var body = new StringBuilder("<w:p>" + Field("REF far \\w") + between + Field("REF far \\r") + "</w:p>");
        body.Append("<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" + between + Field("REF far \\r") + "</w:p>");
        const int items = 4000;
        for (int i = 1; i < items; i++) body.Append(DocxListEditStressTest.ListItem(1, 0, $"item {i} with some ordinary words to fill the line, and some more of them"));
        body.Append("<w:p><w:pPr><w:pStyle w:val=\"Far\"/><w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"far\"/><w:r><w:t>far</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>");
        body.Append("<w:p>" + Field("STYLEREF Far \\w") + "</w:p>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("list-number-references.docx", Styles, body.ToString(), List), InMemory);
        document.ScanAhead(int.MaxValue);
        string Shown() => $"{Drawn(document, 0)}; {Drawn(document, 1).Split('|')[1].Trim()}; {Drawn(document, document.BlockCount - 2)}";
        string before = Shown();
        document.ApplyParagraphEdit(5, new DocxParagraphSplit(0, 0));
        string entered = Shown();
        document.Undo();
        string undone = Shown();
        document.Redo();
        string redone = Shown();
        string Expected(int number) => $"{number})a) | {number})a); {number})a); {number})a)";
        TestReport.Check(document.CurrentIndex.AnchorCount >= 3 && before == Expected(items) && entered == Expected(items + 1) && undone == before && redone == entered,
                         $"REF \\w, \\r (outside the list, in it) and STYLEREF \\w of an item {document.CurrentIndex.AnchorCount - 1} spans on: {before} / Enter: {entered} / undo: {undone} / redo: {redone}");
    }

    /// <summary>
    /// Typing in the last block of a span: its new length is its own, not cut where the span ended before. The scroll weights
    /// (<see cref="DocxRandomAccessIndex.TextLengthGroupTotals"/>) and the numbers are a fresh scan's.
    /// </summary>
    private static void RunTypingAtSpanEnds()
    {
        var body = new StringBuilder();
        for (int i = 0; i < 5000; i++) body.Append(DocxListEditStressTest.ListItem(1, 0, $"item {i} with some ordinary words to fill the line, and some more of them"));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("typing-at-span-ends.docx", Styles, body.ToString(), List), InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));      // the live body made
        int spans = document.CurrentIndex.AnchorCount;
        string wrong = "";
        for (int span = 1; span < spans; span++)
        {
            int last = document.CurrentIndex.AnchorAt(span).FirstBlock - 1;
            void Step(string what, DocxParagraphEdit? edit)
            {
                if (edit is null) document.Undo(); else document.ApplyParagraphEdit(last, edit);
                if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong += $" block {last}, {what}: {problem};";
            }
            Step("500 letters put in", new DocxParagraphReplaceText(3, 0, new string('w', 500)));
            Step("400 taken out", new DocxParagraphReplaceText(3, 400, ""));
            Step("undo", null);
        }
        TestReport.Check(spans >= 3 && wrong == "", $"typing in the last block of each of {spans - 1} spans: lengths and numbers as a fresh scan{wrong}");
    }

    /// <summary>
    /// One list over the body and a second one far down. Each edit at the top, then a window drawn at the far end at once: the right number, and no more of
    /// the body read than the window's span and the ones the edit changed - on 10,000 items and on <paramref name="paragraphs"/>.
    /// </summary>
    private static void RunFarNumbers(int paragraphs)
    {
        TestReport.Step($"List numbers far after an edit: 10,000 and {paragraphs:N0} items");
        var steps = new Dictionary<int, List<(string What, long Fed, int Spans, long Composed, double Ms)>>();
        foreach (int count in new[] { 10_000, paragraphs })
        {
            var body = new StringBuilder();
            for (int i = 0; i < count; i++) body.Append(DocxListEditStressTest.ListItem(1, 0, $"Item {i % 1000:000} with some ordinary text to fill the line"));
            for (int i = 0; i < 3; i++) body.Append(DocxListEditStressTest.ListItem(2, 0, "of the other list"));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"far-numbers-{count}.docx", Styles, body.ToString(), List), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));      // the live body made
            document.RenderBlocks(0, 40);
            var made = steps[count] = [];
            string wrong = "";
            void Step(string what, Action edit, int items)
            {
                long fed = DocxCompactBlockTable.FedBytesForTest, composed = DocxListSpans.ComposedForTest;
                int spans = DocxCompactBlockTable.ListSpansReadForTest, rescans = DocxWindowedDocument.WholeRescansForTest;
                var watch = Stopwatch.StartNew();
                edit();
                document.RenderBlocks(0, 40);
                int last = document.BlockCount - 5;       // the last item: after it three of the other list and the body's own end
                document.RenderBlocks(last, 4);
                made.Add((what, DocxCompactBlockTable.FedBytesForTest - fed, DocxCompactBlockTable.ListSpansReadForTest - spans, DocxListSpans.ComposedForTest - composed, watch.Elapsed.TotalMilliseconds));
                string found = $"{Label(document, last)} {Label(document, last + 1)} {Label(document, last + 3)}";
                if (found != $"{items}) 1. 3.") wrong += $" {what}: {found}, expected {items}) 1. 3.;";
                if (DocxWindowedDocument.WholeRescansForTest != rescans) wrong += $" {what}: {DocxWindowedDocument.WholeRescansForTest - rescans} scans of the whole body;";
            }
            string item = DocxListEditStressTest.ListItem(1, 0, "put in");
            Step("Enter", () => document.ApplyParagraphEdit(3, new DocxParagraphSplit(0, 0)), count + 1);
            Step("typing far on, that block's XML read", () => { document.ApplyParagraphEdit(document.BlockCount - 200, new DocxParagraphReplaceText(0, 0, "x")); document.BlockXmlForTest(document.BlockCount - 200); }, count + 1);
            Step("its undo", () => document.Undo(), count + 1);
            Step("Enter again", () => document.ApplyParagraphEdit(4, new DocxParagraphSplit(0, 0)), count + 2);
            Step("undo", () => document.Undo(), count + 1);
            Step("redo", () => document.Redo(), count + 2);
            Step("join", () => document.ApplyParagraphEdit(3, new DocxParagraphJoinNext()), count + 1);
            Step("off the list", () => document.SpliceBlocksForTest(5, 5, "<w:p><w:r><w:t>plain</w:t></w:r></w:p>"), count);
            Step("typing", () => document.ApplyParagraphEdit(8, new DocxParagraphReplaceText(0, 0, "t")), count);
            Step("3,000 taken out", () => document.ApplyParagraphEdit(10, new DocxParagraphReplaceRange(0, 3010, 0, [""])), count - 3000);
            Step("their undo", () => document.Undo(), count);
            Step("their redo", () => document.Redo(), count - 3000);
            // more than a span, and less than half of the smaller body: from half on, the whole body is scanned (IsWorthLocal)
            Step("2,000 put in", () => document.SpliceBlocksForTest(20, 20, string.Concat(Enumerable.Repeat(item, 2001))), count - 1000);
            bool fresh = document.LiveIndexMatchesFreshScan(out string problem);
            TestReport.Check(wrong == "" && fresh,
                             $"{count:N0} items: the last item's number and the list after it right at once after every edit, as a fresh scan{wrong} {problem}");
            Console.WriteLine($"   {count:N0} items, {document.CurrentIndex.AnchorCount} spans: {string.Join("; ", made.Select(s => $"{s.What} {s.Fed / 1024:N0} KB read, {s.Spans} spans for the lists, {s.Composed} compositions, {s.Ms:F1} ms"))}");
        }
        // the window at the top, the one at the end, the block typed in far on (up to a whole span each), and the two spans an edit may change; a span is cut
        // at the first block past its size
        const long most = 5 * (DocxRandomAccessIndex.AnchorSpanBytes + (64 << 10));
        foreach ((int count, var made) in steps)
            TestReport.Check(made.All(s => s.Spans <= 2 && s.Fed <= most), $"{count:N0} items: no edit has more than two spans read again for the lists, nor more than {most / 1024:N0} KB of the body in all "
                             + $"(most {made.Max(s => s.Spans)} spans, {made.Max(s => s.Fed) / 1024:N0} KB)");
        TestReport.Check(steps[paragraphs].Zip(steps[10_000], (big, small) => big.Spans == small.Spans && big.Composed <= small.Composed + 60).All(same => same),
                         "the spans read again for an edit are the same in both, the compositions grow with the logarithm");
    }
}
