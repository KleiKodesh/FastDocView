using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Rtf;

namespace FastDocView.Tests;

/// <summary>
/// RTF headers and footers for the paged view (docs/paged-view/PAGINATION-CONTRACT.md §4-§5): the {\header*} / {\footer*} groups as
/// stories, each section's six ids (\header for both odd and even pages, \headerl / \headerr with \facingp, \headerf with \titlepg,
/// slots a section leaves out linked to the previous section's), \facingp, the section page number format (\pgnucrm \pgnlcrm
/// \pgnucltr \pgnlcltr \pgndec, reset by \sectd), PAGE / NUMPAGES fields and \chpgn as page placeholders - in memory, from a cold
/// sidecar index, from the cached sidecar and from a partial (first-open) index; a story render reads only its group's bytes; and
/// every test-data RTF with a header / footer group (opened, every story rendered). In-code fixtures; bump the suffix when they change.
/// </summary>
public static class RtfHeadersFootersTest
{
    private const string FixtureVersion = "v1";

    private const string HeaderOnlyRtf = """
        {\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}\paperw12240\margl1440\margr1440
        \sectd{\header\pard\plain\qc headtext\par}\pard\plain bodyone\par bodytwo\par}
        """;

    // \facingp: left (even) and right (odd) headers and footers
    private const string FacingRtf = """
        {\rtf1\ansi\deff0\facingp{\fonttbl{\f0 Times New Roman;}}
        \sectd{\headerl\pard\plain lefthead\par}{\headerr\pard\plain righthead\par}{\footerl\pard\plain leftfoot\par}{\footerr\pard\plain rightfoot\par}
        \pard\plain body\par}
        """;

    // \titlepg with a first-page header beside the all-pages one
    private const string TitlePageRtf = """
        {\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}
        \sectd\titlepg{\header\pard\plain mainhead\par}{\headerf\pard\plain firsthead\par}{\footerf\pard\plain firstfoot\par}
        \pard\plain body\par}
        """;

    // two sections: the second gives only its own \footer; its header is the first section's (linked to previous)
    private const string TwoSectionsRtf = """
        {\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}
        \sectd{\header\pard\plain sectionzerohead\par}{\footer\pard\plain sectionzerofoot\par}\pard\plain alpha\par bravo\sect
        \sectd\sbknone{\footer\pard\plain sectiononefoot\par}\pard\plain charlie\par}
        """;

    // page fields: PAGE and NUMPAGES (saved results replaced), \chpgn in the footer and in the body, a table row in the header
    private const string FieldsRtf = """
        {\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}
        \sectd{\header\trowd\cellx3000\cellx6000\pard\plain\intbl leftcell\cell rightcell\cell\row\pard\plain afterrow\par}
        {\footer\pard\plain\qr Page {\field{\*\fldinst { PAGE \\* roman }}{\fldrslt {7}}} of {\field{\*\fldinst NUMPAGES}{\fldrslt 99}} sym \chpgn\par}
        \pard\plain body \chpgn here\par}
        """;

    // page number formats per section; \sectd resets to decimal
    private const string FormatsRtf = """
        {\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}
        \sectd\pgnucrm \pard\plain s0\sect
        \sectd\pgnlcrm \pard\plain s1\sect
        \sectd\pgnucltr \pard\plain s2\sect
        \sectd\pgnlcltr \pard\plain s3\sect
        \sectd \pard\plain s4\sect
        \sectd\pgnlcrm\pgndec \pard\plain s5\par}
        """;

    public static void Run(string? testDataDirectory = null)
    {
        TestReport.Step("RTF headers / footers: stories, section ids, \\facingp, page number format, page placeholders");
        string directory = Path.Combine(TestReport.OutputDirectory, "rtf-headers-footers-" + FixtureVersion);
        Directory.CreateDirectory(directory);

        foreach ((string name, string rtf, Action<string, RtfWindowedDocument> check) in new (string, string, Action<string, RtfWindowedDocument>)[]
                 {
                     ("header-only.rtf", HeaderOnlyRtf, CheckHeaderOnly), ("facing.rtf", FacingRtf, CheckFacing), ("title-page.rtf", TitlePageRtf, CheckTitlePage),
                     ("two-sections.rtf", TwoSectionsRtf, CheckTwoSections), ("fields.rtf", FieldsRtf, CheckFields), ("formats.rtf", FormatsRtf, CheckFormats),
                 })
        {
            string[]? memory;
            using (RtfWindowedDocument document = OpenInMemory(name, rtf, out _))
            {
                check("in memory " + name, document);
                memory = Stories(document);
            }
            foreach ((string what, RtfWindowedDocument document) in ColdAndCached(directory, name, rtf))
                using (document)
                {
                    check(what, document);
                    TestReport.Check(Stories(document).SequenceEqual(memory), $"{what}: the same stories and section ids as in memory");
                }
        }
        CheckPartial();
        CheckReadsOnlyTheStory();
        if (testDataDirectory is not null && Directory.Exists(testDataDirectory)) ScanTestData(testDataDirectory);
    }

    private static void CheckHeaderOnly(string what, RtfWindowedDocument document)
    {
        IReadOnlyList<WordDocumentSection> sections = document.Sections;
        WordDocumentHeaderFooterSet set = sections[0].Headers;
        TestReport.Check(sections.Count == 1 && set.HeaderDefault == 1 && set.HeaderEven == 1 && set.HeaderFirst == 0
                         && set.FooterDefault == 0 && set.FooterFirst == 0 && set.FooterEven == 0 && !document.HasEvenAndOddHeaders,
                         $"{what}: \\header is the default and the even header; no footer; no \\facingp ({set})");
        string html = document.RenderHeaderFooter(1)?.Html ?? "";
        TestReport.Check(html.Contains("headtext") && html.Contains("text-align:center") && !html.Contains("body"), $"{what}: the header renders alone, formatted ({html})");
        string body = string.Concat(document.RenderBlocks(0, int.MaxValue).Select(block => block.Html));
        TestReport.Check(document.BlockCount == 2 && !body.Contains("headtext"), $"{what}: the body has 2 blocks and no header text ({document.BlockCount})");
        TestReport.Check(document.RenderHeaderFooter(0) is null && document.RenderHeaderFooter(2) is null, $"{what}: unknown ids give null");
    }

    private static void CheckFacing(string what, RtfWindowedDocument document)
    {
        WordDocumentHeaderFooterSet set = document.Sections[0].Headers;
        string Text(int id) => Regex.Replace(document.RenderHeaderFooter(id)?.Html ?? "", "<[^>]+>", "");
        TestReport.Check(document.HasEvenAndOddHeaders && Text(set.HeaderDefault) == "righthead" && Text(set.HeaderEven) == "lefthead" && set.HeaderFirst == 0
                         && Text(set.FooterDefault) == "rightfoot" && Text(set.FooterEven) == "leftfoot" && set.FooterFirst == 0,
                         $"{what}: \\facingp; \\headerr / \\footerr on odd (default) pages, \\headerl / \\footerl on even ({set})");
    }

    private static void CheckTitlePage(string what, RtfWindowedDocument document)
    {
        WordDocumentSection section = document.Sections[0];
        WordDocumentHeaderFooterSet set = section.Headers;
        string Text(int id) => Regex.Replace(document.RenderHeaderFooter(id)?.Html ?? "", "<[^>]+>", "");
        TestReport.Check(section.HasTitlePage && Text(set.HeaderFirst) == "firsthead" && Text(set.HeaderDefault) == "mainhead" && Text(set.HeaderEven) == "mainhead"
                         && Text(set.FooterFirst) == "firstfoot" && set.FooterDefault == 0,
                         $"{what}: \\titlepg + \\headerf / \\footerf as the first page's ({set})");
    }

    private static void CheckTwoSections(string what, RtfWindowedDocument document)
    {
        IReadOnlyList<WordDocumentSection> sections = document.Sections;
        string Text(int id) => Regex.Replace(document.RenderHeaderFooter(id)?.Html ?? "", "<[^>]+>", "");
        TestReport.Check(sections.Count == 2 && sections[1].FirstBlockIndex == 2, $"{what}: different footers keep the continuous sections apart ({sections.Count})");
        if (sections.Count != 2) return;
        WordDocumentHeaderFooterSet zero = sections[0].Headers, one = sections[1].Headers;
        TestReport.Check(Text(zero.HeaderDefault) == "sectionzerohead" && Text(zero.FooterDefault) == "sectionzerofoot"
                         && one.HeaderDefault == zero.HeaderDefault && one.HeaderEven == zero.HeaderEven && Text(one.FooterDefault) == "sectiononefoot"
                         && one.FooterEven == one.FooterDefault && one.FooterDefault != zero.FooterDefault,
                         $"{what}: the second section's own \\footer; its header linked to the first's ({zero} | {one})");
    }

    private static void CheckFields(string what, RtfWindowedDocument document)
    {
        WordDocumentHeaderFooterSet set = document.Sections[0].Headers;
        string header = document.RenderHeaderFooter(set.HeaderDefault)?.Html ?? "", footer = document.RenderHeaderFooter(set.FooterDefault)?.Html ?? "";
        TestReport.Check(header.Contains("<table") && header.Contains("leftcell") && header.Contains("rightcell") && header.Contains("afterrow"),
                         $"{what}: a table row and a paragraph in the header ({header})");
        TestReport.Check(Regex.IsMatch(footer, "data-field=\"PAGE\"[^>]*data-format=\"roman\"") && footer.Contains("data-field=\"NUMPAGES\"")
                         && Regex.Matches(footer, "data-field=\"PAGE\"").Count == 2 && !footer.Contains("99") && !footer.Contains(">7<"),
                         $"{what}: PAGE (with its \\* format), NUMPAGES and \\chpgn as page placeholders, the saved results dropped ({footer})");
        string body = document.RenderBlocks(0, 1)[0].Html;
        TestReport.Check(body.Contains("data-field=\"PAGE\""), $"{what}: \\chpgn in the body is a PAGE placeholder too ({body})");
    }

    private static void CheckFormats(string what, RtfWindowedDocument document)
    {
        string?[] formats = document.Sections.Select(section => section.PageNumberFormat).ToArray();
        TestReport.Check(formats.SequenceEqual(["upperRoman", "lowerRoman", "upperLetter", "lowerLetter", null, null]),
                         $"{what}: \\pgnucrm \\pgnlcrm \\pgnucltr \\pgnlcltr, \\sectd and \\pgndec back to decimal ({string.Join(",", formats.Select(f => f ?? "null"))})");
        TestReport.Check(document.Sections.All(section => section.Headers.IsEmpty), $"{what}: no header / footer");
    }

    /// <summary>The first open's partial index: the open section has the stories found so far.</summary>
    private static void CheckPartial()
    {
        byte[] bytes = Encoding.ASCII.GetBytes(TwoSectionsRtf);
        RtfRandomAccessIndexBuilder builder = RtfRandomAccessIndexBuilder.Incremental(new MemoryStream(bytes), bytes.Length, 0);
        builder.AdvanceUntilKnown(1);
        IReadOnlyList<WordDocumentSection> partial = builder.CreatePartialIndex().Sections();
        TestReport.Check(builder.KnownBlockCount < 3 && partial.Count == 1 && partial[0].Headers.HeaderDefault == 1 && partial[0].Headers.FooterDefault == 2,
                         $"partial index: the open section's stories so far ({builder.KnownBlockCount} blocks, {partial[0].Headers})");
        IReadOnlyList<WordDocumentSection> complete = builder.Complete().Sections();
        TestReport.Check(complete.Count == 2 && complete[0].Headers == partial[0].Headers, "partial index: the same ids as the complete index");
    }

    /// <summary>Windowed: a story render reads its own group's bytes, not the body (a big body after it).</summary>
    private static void CheckReadsOnlyTheStory()
    {
        var rtf = new StringBuilder(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}}\sectd{\footer\pard\plain smallfooter\par}");
        for (int i = 0; i < 20000; i++) rtf.Append(@"\pard\plain body paragraph number ").Append(i).Append(@" with some text to read\par").Append('\n');
        rtf.Append('}');
        byte[] bytes = Encoding.ASCII.GetBytes(rtf.ToString());
        var file = new DocBinaryReadCountTest.CountingStream(new MemoryStream(bytes));
        using RtfWindowedDocument document = RtfWindowedDocument.OpenFromStream(file, "big.rtf", new WordIndexDecision("big.rtf", WordIndexMode.InMemory, false, bytes.Length, 0, "test"), null, 0, 0);
        int id = document.Sections[0].Headers.FooterDefault;
        file.ResetCounts();
        string html = document.RenderHeaderFooter(id)?.Html ?? "";
        long read = file.BytesRead;
        file.ResetCounts();
        document.RenderHeaderFooter(id);
        TestReport.Check(html.Contains("smallfooter") && read < 200 && file.BytesRead == 0,
                         $"a story render reads only its group ({read:N0} of {bytes.Length:N0} bytes), then comes from the cache ({file.BytesRead} bytes)");
    }

    /// <summary>Every test-data RTF holding a header / footer group: opened, every section's stories rendered, nothing thrown.</summary>
    private static void ScanTestData(string testDataDirectory)
    {
        int files = 0, withStories = 0, stories = 0, failures = 0;
        foreach (string path in Directory.EnumerateFiles(testDataDirectory, "*.rtf", SearchOption.AllDirectories).OrderBy(p => p, StringComparer.Ordinal))
        {
            string text;
            try { text = File.ReadAllText(path, Encoding.Latin1); } catch (IOException) { continue; }
            if (!Regex.IsMatch(text, @"\{\\(header|footer)[lrf]?[\s\\{]")) continue;
            files++;
            try
            {
                using var document = (RtfWindowedDocument)WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                var ids = document.Sections.SelectMany(section => new[] { section.Headers.HeaderDefault, section.Headers.HeaderFirst, section.Headers.HeaderEven,
                                                                           section.Headers.FooterDefault, section.Headers.FooterFirst, section.Headers.FooterEven })
                                  .Where(id => id > 0).Distinct().ToArray();
                if (ids.Length > 0) withStories++;
                else Console.WriteLine($"   no section stories: {Path.GetRelativePath(testDataDirectory, path)} ({document.BlockCount} blocks)");
                foreach (int id in ids)
                {
                    if (document.RenderHeaderFooter(id) is null) { failures++; Console.WriteLine($"   {path}: story {id} did not render"); }
                    stories++;
                }
            }
            catch (Exception exception) when (exception is InvalidDataException or NotSupportedException)
            {
                // a broken file fails with a clear error, as the corpus run expects
            }
            catch (Exception exception)
            {
                failures++;
                Console.WriteLine($"   {path}: {exception.GetType().Name}: {exception.Message}");
            }
        }
        Console.WriteLine($"   test-data: {files} RTF files with header / footer groups, {withStories} with section stories, {stories} stories rendered");
        TestReport.Check(failures == 0 && withStories * 10 >= files * 8, $"test-data RTF headers / footers: {failures} failures, {withStories} of {files} files give stories");
    }

    /// <summary>Each story's HTML, then each section's ids: what the in-memory, cold and cached opens must agree on.</summary>
    private static string[] Stories(RtfWindowedDocument document)
    {
        var lines = new List<string> { "facing=" + document.HasEvenAndOddHeaders };
        lines.AddRange(document.Sections.Select(section => section.Headers + " " + section.PageNumberFormat));
        for (int id = 1; document.RenderHeaderFooter(id) is { } story; id++) lines.Add(story.Html);
        return lines.ToArray();
    }

    private static RtfWindowedDocument OpenInMemory(string name, string rtf, out byte[] bytes)
    {
        bytes = Encoding.ASCII.GetBytes(rtf);
        return RtfWindowedDocument.OpenFromStream(new MemoryStream(bytes), name, new WordIndexDecision(name, WordIndexMode.InMemory, false, bytes.Length, 0, "test"), null, 0, 0);
    }

    /// <summary>The fixture opened with a sidecar index built cold (on demand, as a first open is), then reopened from that cached index.</summary>
    private static IEnumerable<(string what, RtfWindowedDocument document)> ColdAndCached(string directory, string name, string rtf)
    {
        string path = Path.Combine(directory, name);
        File.WriteAllText(path, rtf, Encoding.ASCII);
        var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(directory, "index-cache"), ForcedMode = WordIndexMode.Sidecar };
        string indexPath = policy.IndexPathFor(path);
        if (File.Exists(indexPath)) File.Delete(indexPath);
        var cold = (RtfWindowedDocument)WordWindowedDocumentOpener.Open(path, policy);
        cold.ScanAhead(int.MaxValue);                       // the index completes (and is saved)
        yield return ("cold " + name, cold);
        var cached = (RtfWindowedDocument)WordWindowedDocumentOpener.Open(path, policy);
        TestReport.Check(cached.Decision.HasCachedIndex, $"{name}: reopened from the cached index");
        yield return ("cached " + name, cached);
    }
}
