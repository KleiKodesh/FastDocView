using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// The rows of a .doc or .rtf table that a cell merged down ties are one block and one table (<see cref="FastDocView.Html.WordMergedRows"/>), every other row a block of its own: test-data/merged-rows/merged-rows-v1.rtf
/// and Word 16's own .doc of it, against what Word joins (scripts/word-merged-rows-probe.ps1); and a long .rtf of them, where the blocks, notes, bookmarks and matches are the same however the file is read.
/// </summary>
public static class MergedRowsTest
{
    public static void Run()
    {
        TestReport.Step("Rows tied by a cell merged down");
        foreach (string name in (string[])["merged-rows-v1.rtf", "merged-rows-word-v1.doc"]) Cases(name);
        Long();
    }

    private static WordIndexPolicy Policy(bool isOnDemand) => new()
    {
        CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-merged-rows" + (isOnDemand ? "-demand" : "")), ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = isOnDemand,
    };

    private static void Cases(string name)
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "merged-rows", name));
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, Policy(false));
        string[] blocks = document.RenderBlocks(0, document.BlockCount).Select(block => block.Html).ToArray();
        // a block's rows: each cell as columns x rows and its text, "-" an empty place
        string Shape(string html) => string.Join(" / ", Regex.Matches(html, "<tr.*?</tr>", RegexOptions.Singleline).Cast<Match>().Select(row => string.Join(" ", Regex.Matches(row.Value, "<td([^>]*)>(.*?)</td>", RegexOptions.Singleline).Cast<Match>().Select(cell =>
        {
            string Span(string of) => Regex.Match(cell.Groups[1].Value, of + "=\"(\\d+)\"").Groups[1].Value is { Length: > 0 } many ? many : "1";
            string text = Regex.Replace(Regex.Replace(cell.Groups[2].Value, "<sup.*?</sup>", ""), "<[^>]*>", "");
            return (cell.Groups[1].Value.Contains("grid-gap") ? "-" : text) + (Span("colspan") + Span("rowspan") is var spans && spans == "11" ? "" : $"[{Span("colspan")}x{Span("rowspan")}]");
        }))));
        string After(string title) => string.Join(" | ", blocks.SkipWhile(block => !block.Contains(">" + title + "<")).Skip(1).TakeWhile(block => block.Contains("<table")).Select(Shape));
        foreach ((string title, string wanted) in ((string, string)[])
                 [("case-plain", "pa1[1x3] pb1 / pb2 / pb3 | pa4 pb4"), ("case-edges", "ea1[1x3] eb1[2x1] ec1 / eb2 ec2[2x1] / eb3[4x1]"), ("case-orphan", "oa1 ob1 | oa2 ob2 | oa3 ob3"),
                  ("case-narrow", "na1 nb1 | na2 nx2 nb2"), ("case-blocked", "ba1 bb1 | ba2 bx2 bb2"), ("case-two", "ta1[1x2] tb1 tc1 / tb2[1x2] tc2 / ta3 tc3"),
                  ("case-again", "ga1[1x2] gb1 / gb2 | ga3[1x2] gb3 / gb4"), ("case-in", "ia1 ib1 |  ib2"), ("case-rtl", "ra1[1x2] rb1 / rb2"), ("case-found", "fa1[1x2] fb1 / fb2 | fa3 fb3")])
            TestReport.Check(After(title) == wanted, $"{name}, {title}: {After(title)}" + (After(title) == wanted ? "" : $"; wanted {wanted}"));
        string exact = blocks.First(block => block.Contains("cut1"));
        TestReport.Check(Regex.IsMatch(exact, "rowspan=\"2\"[^>]*><div style=\"max-height:40pt;overflow:hidden\">"), $"{name}: a cell merged over two exact rows of 20 pt is cut at 40 pt, as Word draws it");
        string edges = blocks.First(block => block.Contains("ea1"));
        TestReport.Check(string.Join(" ", Regex.Matches(edges, "<col style=\"width:([\\d.]+)pt").Cast<Match>().Select(column => column.Groups[1].Value)) == "100 50 50 100 50" && edges.Contains("width:350pt"),
                         $"{name}: rows with other edges stand on the columns of them all: {Regex.Match(edges, "^<table[^>]*>").Value}");
        int found = Array.FindIndex(blocks, block => block.Contains(">fa1<"));
        TestReport.Check(document.FindBookmark("here") == found, $"{name}: a bookmark in a row that goes on is in the block of the first ({document.FindBookmark("here")}, {found})");
        TestReport.Check(document.RenderBlocks(found, 1)[0].Notes is [{ } note] && note.Html.Contains("the note"), $"{name}: and so is a note");
    }

    /// <summary>Two million characters of groups of 1 to 40 rows, plain rows and paragraphs, with a note, a bookmark and a word in every third row.</summary>
    private static void Long()
    {
        var rtf = new StringBuilder(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}" + "\n");
        var random = new Random(7);
        int groups = 0, rows = 0, wantedBlocks = 0;
        while (rtf.Length < 2_000_000)
        {
            if (groups % 4 == 0) { rtf.Append(@"\pard\plain between ").Append(groups).Append(@"\par").Append('\n'); wantedBlocks++; }
            int count = random.Next(3) == 0 ? 1 : random.Next(2, 40);
            for (int r = 0; r < count; r++, rows++)
            {
                rtf.Append(@"\trowd\trgaph108").Append(count == 1 ? "" : r == 0 ? @"\clvmgf" : @"\clvmrg").Append(@"\cellx2000\cellx6000\pard\plain\intbl ").Append(r == 0 ? "head" + groups : "").Append(@"\cell ");
                if (rows % 3 == 0) rtf.Append(@"{\*\bkmkstart b").Append(rows).Append(@"}{\*\bkmkend b").Append(rows).Append(@"}needle{\super\chftn{\footnote\pard\plain{\super\chftn} note").Append(rows).Append("}}");
                rtf.Append(" row").Append(rows).Append(' ').Append('x', random.Next(200)).Append(@"\cell\row").Append('\n');
            }
            wantedBlocks++;
            groups++;
        }
        rtf.Append(@"\pard\plain end\par}");
        wantedBlocks++;
        string path = Path.Combine(TestReport.OutputDirectory, "merged-rows-long-v1.rtf");
        File.WriteAllText(path, rtf.ToString(), Encoding.ASCII);
        Forget(path);

        using IWordWindowedDocument whole = WordWindowedDocumentOpener.Open(path, Policy(false));
        WordDocumentBlockHtml[] blocks = whole.RenderBlocks(0, whole.BlockCount).ToArray();
        TestReport.Check(whole.BlockCount == wantedBlocks, $"a long .rtf: {groups} tables of {rows} rows are {whole.BlockCount} blocks (wanted {wantedBlocks})");
        int[] Needles(IEnumerable<WordDocumentBlockHtml> of) => of.Select(block => Regex.Matches(block.Html, "needle").Count).ToArray();
        int[] needles = Needles(blocks);
        TestReport.Check(blocks.All(block => block.Notes.Count == needles[block.BlockIndex]) && blocks.Sum(block => block.Notes.Count) == (rows + 2) / 3, $"every note comes with the block of its row ({blocks.Sum(block => block.Notes.Count)})");
        TestReport.Check(blocks.Where(block => needles[block.BlockIndex] > 0).All(block => Regex.Matches(block.Html, "id=\"bookmark-b(\\d+)\"").Cast<Match>().All(mark => whole.FindBookmark("b" + mark.Groups[1].Value) == block.BlockIndex)), "every bookmark is in the block of its row");
        Counted(whole, needles, "the finished index");

        // the same, met while the index is still being made, a few blocks at a time
        using (IWordWindowedDocument growing = WordWindowedDocumentOpener.Open(path, Policy(true)))
        {
            bool isSame = true;
            int seen = 0, steps = 0;
            while (seen < wantedBlocks && isSame && steps++ < 5000)
            {
                if (growing.KnownBlockCount <= seen) growing.ScanAhead(1 + steps % 7);
                int known = growing.KnownBlockCount;
                isSame = growing.RenderBlocks(seen, Math.Min(60, known - seen)).All(block => block.Html == blocks[block.BlockIndex].Html && block.Notes.Select(note => note.Html).SequenceEqual(blocks[block.BlockIndex].Notes.Select(note => note.Html)));
                seen = Math.Min(known, seen + 60);
            }
            TestReport.Check(isSame && seen == wantedBlocks, $"the blocks known while the index is being made are the final ones (to block {seen}, {steps} steps)");
        }
        Forget(path);
        using (IWordWindowedDocument searched = WordWindowedDocumentOpener.Open(path, Policy(true))) Counted(searched, needles, "an index being made");

        Forget(path);
        var texts = new Dictionary<int, string>();
        var notes = new Dictionary<int, string>();
        using (WordDocumentIndexing.IndexWithText(path, Policy(true), batch =>
               {
                   foreach (WordDocumentIndexTextEntry entry in batch.Entries)
                       if (entry.Kind == WordDocumentIndexTextKind.Block) texts[entry.Index] = texts.TryGetValue(entry.Index, out string? sofar) ? sofar + "\n" + entry.Text : entry.Text;
                       else if (entry.Kind == WordDocumentIndexTextKind.Note) notes[entry.Index] = entry.Text;
               })) { }
        string Words(string text) => Regex.Replace(text, "\\s+", " ").Trim();
        int[] differ = blocks.Where(block => Words(texts.TryGetValue(block.BlockIndex, out string? text) ? text : "") != Words(Regex.Replace(Regex.Replace(block.Html, "<sup.*?</sup>", " "), "<[^>]*>", " "))).Select(block => block.BlockIndex).ToArray();
        TestReport.Check(differ.Length == 0 && notes.Count == (rows + 2) / 3, $"the text read with the index is each block's own ({differ.Length} other, first {differ.FirstOrDefault()}; {notes.Count} notes)");
        using (IWordWindowedDocument again = WordWindowedDocumentOpener.Open(path, Policy(true)))
            TestReport.Check(again.IsIndexComplete && again.BlockCount == wantedBlocks && Needles(again.RenderBlocks(0, again.BlockCount)).SequenceEqual(needles), "the index made while the text is read is the same");
    }

    private static void Forget(string path)
    {
        foreach (bool isOnDemand in (bool[])[false, true]) if (File.Exists(Policy(isOnDemand).IndexPathFor(path))) File.Delete(Policy(isOnDemand).IndexPathFor(path));
    }

    private static void Counted(IWordWindowedDocument document, int[] needles, string of)
    {
        foreach (int step in (int[])[1, 7, 500])
        {
            var counts = new int[needles.Length];
            for (int from = 0; ;)
            {
                WordDocumentSearchBatch batch = document.Search("needle", WordDocumentSearchOptions.Default, from, step);
                for (int i = 0; i < batch.HitBlocks.Length; i++) counts[batch.HitBlocks[i]] += batch.HitCounts[i];
                if (batch.ReachedEnd || batch.NextBlock <= from) break;
                from = batch.NextBlock;
            }
            TestReport.Check(counts.SequenceEqual(needles), $"a search over {of}, {step} blocks at a time, finds each word once in its block ({counts.Sum()} of {needles.Sum()})");
        }
    }
}
