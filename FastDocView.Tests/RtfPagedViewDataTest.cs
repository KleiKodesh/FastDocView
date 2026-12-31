using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Rtf;

namespace FastDocView.Tests;

/// <summary>
/// The paged view's RTF data (docs/paged-view/PAGINATION-CONTRACT.md): every section field (page size, columns, break type, direction,
/// title page, header / footer distance, page number restart), the pagination attributes on paragraphs and rows, the column-break
/// marker and widow control's RTF default (off without \widowctrl) - read in memory, from a cold sidecar index, from the cached
/// sidecar and from a partial (first-open) index. In-code fixtures; bump the suffix when they change.
/// </summary>
public static class RtfPagedViewDataTest
{
    private const string FixtureVersion = "v1";

    // Sections: S0 restarts page numbers at 5 with a title page and its own header / footer distances; S1 is continuous with two
    // columns, 360 twips apart, a line between; S2 starts on an odd page, landscape (the turned size given), right to left; S3 on an
    // even page; S4 in the next column. The defaults of S1-S4 come back after \sectd (header / footer 720, columns 1, \sbkpage).
    private const string SectionsRtf = """
        {\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440
        \sectd\pgnrestart\pgnstarts5\titlepg\headery500\footery600 \pard alpha\par bravo\sect
        \sectd\sbknone\cols2\colsx360\linebetcol \pard charlie\par delta\column echo\sect
        \sectd\sbkodd\lndscpsxn\pgwsxn15840\pghsxn12240\rtlsect \pard foxtrot\sect
        \sectd\sbkeven \pard golf\sect
        \sectd\sbkcol\cols2 \pard hotel\par}
        """;

    // A continuous section with the same layout as the one before merges into it; \pgnrestart without \pgnstarts restarts at 1; the
    // document's \nocolbal reaches every section.
    private const string MergedRtf = """
        {\rtf1\ansi\deff0\nocolbal{\fonttbl{\f0 Times New Roman;}}\sectd \pard one\par two\sect\sectd\sbknone \pard three\sect\sectd\pgnrestart \pard four\par}
        """;

    // Paragraph and row attributes; no \widowctrl, so widow control is off unless a paragraph sets \widctlpar.
    private const string AttributesRtf = """
        {\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}{\stylesheet{\s0 Normal;}{\s1\keepn\keep\pagebb Keeper;}}
        \pard\plain plainpara\par
        \pard\plain\keepn\keep\widctlpar keptpara\par
        \pard\plain\s1 styleonlypara\par
        \pard\plain\s1\keepn\keep\pagebb\widctlpar wordstylepara\par
        \pard\plain\pagebb breakpara\par
        \pard\plain\keepn carryfirst\par carrysecond\par
        \pard\plain pagebefore\page pageafter\par
        \pard\plain columnbefore\column columnafter\par
        \trowd\trkeep\trhdr\cellx2000\cellx4000\pard\plain\intbl\keepn\keep headcell\cell other\cell\row
        \trowd\cellx2000\pard\plain\intbl bodycell\cell\row
        \pard\plain lastpara\par}
        """;

    private const string WidowControlRtf = """
        {\rtf1\ansi\deff0\widowctrl{\fonttbl{\f0 Times New Roman;}}\pard\plain defaulton\par\pard\plain\nowidctlpar turnedoff\par\pard\plain\widctlpar turnedon\par}
        """;

    public static void Run()
    {
        TestReport.Step("RTF paged-view data: sections, pagination attributes, column breaks, widow control");
        string directory = Path.Combine(TestReport.OutputDirectory, "rtf-paged-view-" + FixtureVersion);
        Directory.CreateDirectory(directory);

        CheckSections("in memory", OpenInMemory(SectionsRtf));
        foreach ((string what, RtfWindowedDocument document) in ColdAndCached(directory, "sections.rtf", SectionsRtf))
            using (document) CheckSections(what, document);
        CheckPartialSections();
        SettledSections(directory);

        using (RtfWindowedDocument merged = OpenInMemory(MergedRtf))
        {
            IReadOnlyList<WordDocumentSection> sections = merged.Sections;
            // a continuous section stays a section of its own (Word starts it on a new page when its page holds footnote
            // references from before it - NOTES.md 2026-12-02), so the paged view sees the break
            TestReport.Check(sections.Count == 3 && sections[0].FirstBlockIndex == 0 && sections[1].FirstBlockIndex == 2 && sections[1].Start == WordDocumentSectionStart.Continuous
                             && sections[2].FirstBlockIndex == 3 && sections[2].PageNumberStart == 1
                             && sections[0].PageNumberStart == -1 && sections.All(section => section.IsColumnBalanceOff),
                             $"a continuous section with the same layout stays apart; \\pgnrestart without \\pgnstarts restarts at 1; \\nocolbal in every section ({Describe(sections)})");
        }

        string[]? coldHtml = null;
        foreach ((string what, RtfWindowedDocument document) in ColdAndCached(directory, "attributes.rtf", AttributesRtf))
            using (document)
            {
                string[] html = document.RenderBlocks(0, int.MaxValue).Select(block => block.Html).ToArray();
                CheckAttributes(what, html);
                if (coldHtml is null) coldHtml = html;
                else TestReport.Check(html.SequenceEqual(coldHtml), $"{what}: the same HTML as the cold index");
            }
        using (RtfWindowedDocument document = OpenInMemory(AttributesRtf))
            CheckAttributes("in memory", document.RenderBlocks(0, int.MaxValue).Select(block => block.Html).ToArray());

        using (RtfWindowedDocument document = OpenInMemory(WidowControlRtf))
        {
            string[] html = document.RenderBlocks(0, int.MaxValue).Select(block => block.Html).ToArray();
            TestReport.Check(!Block(html, "defaulton").Contains("data-widow-control") && Block(html, "turnedoff").Contains("data-widow-control=\"0\"")
                             && !Block(html, "turnedon").Contains("data-widow-control"),
                             "\\widowctrl: widow control on by default, \\nowidctlpar turns it off for its paragraph");
        }
    }

    private static void CheckSections(string what, RtfWindowedDocument document)
    {
        IReadOnlyList<WordDocumentSection> sections = document.Sections;
        TestReport.Check(document.BlockCount == 7, $"{what}: 7 blocks (a \\column stays inside its paragraph) - {document.BlockCount}");
        TestReport.Check(sections.Select(section => section.FirstBlockIndex).SequenceEqual([0, 2, 4, 5, 6]), $"{what}: five sections, none merged ({Describe(sections)})");
        if (sections.Count != 5) return;
        WordDocumentSection first = sections[0], columns = sections[1], landscape = sections[2], even = sections[3], nextColumn = sections[4];
        TestReport.Check(first.Start == WordDocumentSectionStart.NextPage && first.PageWidthTwips == 12240 && first.PageHeightTwips == 15840 && first.ColumnCount == 1
                         && first.ColumnSpacingTwips == 720 && !first.HasColumnSeparator && !first.IsRightToLeft && first.HasTitlePage && first.PageNumberStart == 5
                         && first.HeaderDistanceTwips == 500 && first.FooterDistanceTwips == 600 && first.TextWidthTwips == 9360 && !first.IsColumnBalanceOff,
                         $"{what}: \\paperh, \\titlepg, \\headery / \\footery, \\pgnrestart + \\pgnstarts, \\sbkpage by default ({first})");
        TestReport.Check(columns.Start == WordDocumentSectionStart.Continuous && columns.ColumnCount == 2 && columns.ColumnSpacingTwips == 360 && columns.HasColumnSeparator
                         && !columns.HasTitlePage && columns.PageNumberStart == -1 && columns.HeaderDistanceTwips == 720 && columns.FooterDistanceTwips == 720,
                         $"{what}: \\sbknone, \\cols, \\colsx, \\linebetcol; \\sectd resets title page, page numbers and the 720 header / footer defaults ({columns})");
        TestReport.Check(landscape.Start == WordDocumentSectionStart.OddPage && landscape.PageWidthTwips == 15840 && landscape.PageHeightTwips == 12240
                         && landscape.IsRightToLeft && landscape.ColumnCount == 1 && landscape.ColumnSpacingTwips == 720 && landscape.TextWidthTwips == 12960,
                         $"{what}: \\sbkodd, \\pgwsxn / \\pghsxn as given (\\lndscpsxn does not turn them), \\rtlsect ({landscape})");
        TestReport.Check(even.Start == WordDocumentSectionStart.EvenPage && !even.IsRightToLeft && even.PageWidthTwips == 12240 && even.PageHeightTwips == 15840,
                         $"{what}: \\sbkeven; \\sectd brings back the document's \\paperw / \\paperh and left-to-right ({even})");
        TestReport.Check(nextColumn.Start == WordDocumentSectionStart.NextColumn && nextColumn.ColumnCount == 2, $"{what}: \\sbkcol ({nextColumn})");
        string html = document.RenderBlocks(3, 1)[0].Html;
        TestReport.Check(html.Contains("delta<span class=\"column-break\"></span>echo"), $"{what}: \\column -> span.column-break ({html})");
    }

    /// <summary>The first open's partial index: the open section is closed at the last known block with the values in effect there.</summary>
    /// <summary>While the index is made on demand, a block below SettledBlockCount has the section the finished index gives it: 400 sections of 1 to 40 paragraphs, of every break, size and header.</summary>
    private static void SettledSections(string directory)
    {
        var random = new Random(5);
        var rtf = new StringBuilder(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}" + "\n");
        for (int section = 0; section < 400; section++)
        {
            rtf.Append(@"\sectd").Append(new[] { @"\sbkpage", @"\sbknone", @"\sbkeven", @"\sbkodd", "" }[random.Next(5)]).Append(random.Next(3) == 0 ? @"\pgwsxn15840\pghsxn12240" : "").Append(random.Next(4) == 0 ? @"\cols2" : "");
            if (random.Next(3) == 0) rtf.Append(@"{\header\pard h").Append(section).Append(@"\par}");
            for (int i = random.Next(1, 40); i > 0; i--) rtf.Append(@"\pard\plain s").Append(section).Append(' ').Append('x', random.Next(300)).Append(i > 1 ? @"\par" : section % 2 == 0 ? @"\par\sect" : @"\sect").Append('\n');
        }
        rtf.Append('}');
        string path = Path.Combine(directory, "settled-sections.rtf"), cache = Path.Combine(directory, "index-settled-sections");
        File.WriteAllText(path, rtf.ToString(), Encoding.ASCII);
        if (Directory.Exists(cache)) Directory.Delete(cache, true);
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache, IndexesOnDemand = true });
        var sectioned = (RtfWindowedDocument)document;
        static WordDocumentSection At(IReadOnlyList<WordDocumentSection> sections, int block) => sections.Last(section => section.FirstBlockIndex <= block);
        var seen = new List<(int Block, WordDocumentSection Section)>();
        int steps = 0, behind = 0;
        while (!document.IsIndexComplete)
        {
            document.ScanAhead(37);
            // as the paged view asks: how far first, the sections after it
            int settled = sectioned.SettledBlockCount;
            IReadOnlyList<WordDocumentSection> sections = sectioned.Sections;
            for (int block = Math.Max(0, settled - 60); block < settled; block++) seen.Add((block, At(sections, block)));
            if (settled < document.KnownBlockCount) behind++;
            steps++;
        }
        IReadOnlyList<WordDocumentSection> final = sectioned.Sections;
        (int Block, WordDocumentSection Section)[] different = seen.Where(one => !one.Section.Equals(At(final, one.Block))).ToArray();
        TestReport.Check(steps > 50 && behind > 10 && different.Length == 0,
                         $"blocks below the settled count have their final section while the index grows ({steps} steps, {behind} of them past the sections known, {seen.Count} blocks, {different.Length} different{(different.Length > 0 ? $": {different[0]}, finally {At(final, different[0].Block)}" : "")})");
        TestReport.Check(sectioned.SettledBlockCount == document.KnownBlockCount, "every block is settled once the index is complete");
    }

    private static void CheckPartialSections()
    {
        byte[] bytes = Encoding.ASCII.GetBytes(SectionsRtf);
        RtfRandomAccessIndexBuilder builder = RtfRandomAccessIndexBuilder.Incremental(new MemoryStream(bytes), bytes.Length, 0);
        builder.AdvanceUntilKnown(3);
        IReadOnlyList<WordDocumentSection> partial = builder.CreatePartialIndex().Sections();
        TestReport.Check(builder.KnownBlockCount < 7 && partial.Count == 2 && partial[0].HasTitlePage && partial[1].FirstBlockIndex == 2
                         && partial[1].Start == WordDocumentSectionStart.Continuous && partial[1].ColumnCount == 2,
                         $"partial index: the open section carries its layout so far ({builder.KnownBlockCount} blocks known, {Describe(partial)})");
        IReadOnlyList<WordDocumentSection> complete = builder.Complete().Sections();
        TestReport.Check(complete.Count == 5 && complete[1] == partial[1], "partial index: the open section's values are the final ones");
    }

    private static void CheckAttributes(string what, string[] html)
    {
        TestReport.Check(OpenTag(html, "plainpara") == "<p data-widow-control=\"0\">",
                         $"{what}: no \\widowctrl and no \\widctlpar: data-widow-control=\"0\" only ({OpenTag(html, "plainpara")})");
        string kept = OpenTag(html, "keptpara");
        TestReport.Check(kept.Contains(" data-keep-next") && kept.Contains(" data-keep-lines") && !kept.Contains("data-widow-control") && !kept.Contains("data-page-break-before"),
                         $"{what}: \\keepn \\keep \\widctlpar -> data-keep-next data-keep-lines, widow control on ({kept})");
        string styleOnly = OpenTag(html, "styleonlypara");
        TestReport.Check(!styleOnly.Contains("data-keep") && !styleOnly.Contains("data-page-break-before"),
                         $"{what}: a style's \\keepn / \\keep / \\pagebb are not read from the style sheet (RTF writes them with the paragraph) ({styleOnly})");
        string wordStyle = OpenTag(html, "wordstylepara");
        TestReport.Check(wordStyle.Contains(" data-keep-next") && wordStyle.Contains(" data-keep-lines") && wordStyle.Contains(" data-page-break-before"),
                         $"{what}: a styled paragraph as Word writes it (\\s1 then the style's properties) carries them ({wordStyle})");
        string breakBlock = Block(html, "breakpara");
        TestReport.Check(OpenTag(html, "breakpara").Contains(" data-page-break-before") && !breakBlock.Contains("page-break\""),
                         $"{what}: \\pagebb -> data-page-break-before on the paragraph, no span.page-break ({breakBlock})");
        TestReport.Check(OpenTag(html, "carrysecond").Contains(" data-keep-next"), $"{what}: \\keepn carries over \\par until \\pard");
        TestReport.Check(Block(html, "pagebefore").Contains("pagebefore<span class=\"page-break\"></span>pageafter"), $"{what}: \\page -> span.page-break");
        TestReport.Check(Block(html, "columnbefore").Contains("columnbefore<span class=\"column-break\"></span>columnafter"), $"{what}: \\column -> span.column-break");
        string headerRow = Block(html, "headcell"), bodyRow = Block(html, "bodycell");
        TestReport.Check(Regex.IsMatch(headerRow, "<tr[^>]* data-cant-split[^>]* data-header-row") && !Regex.IsMatch(bodyRow, "<tr[^>]*data-(cant-split|header-row)"),
                         $"{what}: \\trkeep / \\trhdr -> data-cant-split / data-header-row on the row, reset by \\trowd ({headerRow} | {bodyRow})");
        TestReport.Check(!headerRow.Contains("data-keep") && !headerRow.Contains("data-widow-control"), $"{what}: paragraphs inside a cell carry no paragraph pagination attributes");
    }

    private static RtfWindowedDocument OpenInMemory(string rtf)
    {
        byte[] bytes = Encoding.ASCII.GetBytes(rtf);
        return RtfWindowedDocument.OpenFromStream(new MemoryStream(bytes), "paged.rtf", new WordIndexDecision("paged.rtf", WordIndexMode.InMemory, false, bytes.Length, 0, "test"), null, 0, 0);
    }

    /// <summary>The fixture opened with a sidecar index built cold, then reopened from that cached index.</summary>
    private static IEnumerable<(string what, RtfWindowedDocument document)> ColdAndCached(string directory, string name, string rtf)
    {
        string path = Path.Combine(directory, name);
        File.WriteAllText(path, rtf, Encoding.ASCII);
        var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(directory, "index-cache"), ForcedMode = WordIndexMode.Sidecar };
        string indexPath = policy.IndexPathFor(path);
        if (File.Exists(indexPath)) File.Delete(indexPath);
        var cold = (RtfWindowedDocument)WordWindowedDocumentOpener.Open(path, policy);
        cold.RenderBlocks(0, int.MaxValue);                  // the index completes
        yield return ("cold " + name, cold);
        var cached = (RtfWindowedDocument)WordWindowedDocumentOpener.Open(path, policy);
        TestReport.Check(cached.Decision.HasCachedIndex, $"{name}: reopened from the cached index");
        yield return ("cached " + name, cached);
    }

    private static string Block(string[] html, string marker) => html.FirstOrDefault(block => block.Contains(marker)) ?? "";

    /// <summary>The open tag of the paragraph holding <paramref name="marker"/>, its style attribute dropped.</summary>
    private static string OpenTag(string[] html, string marker)
    {
        string block = Block(html, marker);
        int at = block.IndexOf(marker, StringComparison.Ordinal);
        int open = at < 0 ? -1 : block.LastIndexOf("<p", at, StringComparison.Ordinal);
        if (open < 0) return "";
        string tag = block.Substring(open, block.IndexOf('>', open) - open + 1);
        return Regex.Replace(Regex.Replace(tag, " (style|dir|lang|data-tabs)=\"[^\"]*\"", ""), " class=\"[^\"]*\"", "");
    }

    private static string Describe(IReadOnlyList<WordDocumentSection> sections)
        => string.Join(" | ", sections.Select(section => $"{section.FirstBlockIndex}:{section.Start} {section.PageWidthTwips}x{section.PageHeightTwips} cols {section.ColumnCount}"));
}
