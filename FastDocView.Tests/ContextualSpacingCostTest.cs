using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FastDocView.Docx;
using FastDocView.Odt;
using FastDocView.Rtf;

namespace FastDocView.Tests;

/// <summary>What contextual spacing reads of the blocks beside a paragraph: only the edge of a content control, however much it holds.</summary>
public static class ContextualSpacingCostTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const int Beside = 20;

    /// <summary>Typing, Enter and undo above and below a content control of 10 and of 10,000 paragraphs, and drawing the paragraph: what each allocates.</summary>
    public static void RunBesideControl()
    {
        TestReport.Step("A paragraph beside a content control: the same work however much the control holds");
        bool verified = DocxWindowedDocument.VerifiesTreeBoundsForTest;
        DocxWindowedDocument.VerifiesTreeBoundsForTest = false;      // as in the app: the check reads all that is held of the body, twice
        try
        {
            Dictionary<string, (long Made, long Scanned)> small = Measure(10);
            foreach (int inside in new[] { 10_000, 100_000 })
            {
                Dictionary<string, (long Made, long Scanned)> large = Measure(inside);
                foreach ((string what, (long bytes, long scanned)) in small)
                {
                    TestReport.Check(large[what].Made < bytes * 1.5 + 40_000, $"{what}: {bytes:N0} bytes allocated beside 10 paragraphs, {large[what].Made:N0} beside {inside:N0}");
                    // (a scan reads 64 KB at a time: two such reads are the most a key makes where the control goes on)
                    TestReport.Check(large[what].Scanned <= scanned + (2 << 16), $"{what}: {scanned:N0} bytes scanned beside 10 paragraphs, {large[what].Scanned:N0} beside {inside:N0}");
                }
            }
        }
        finally { DocxWindowedDocument.VerifiesTreeBoundsForTest = verified; }
    }

    private static Dictionary<string, (long Made, long Scanned)> Measure(int inside)
    {
        string path = Write($"beside-control-{inside}.docx", body =>
        {
            for (int i = 0; i < 2 * Beside; i++)
            {
                if (i == Beside) body.Append("<w:sdt><w:sdtPr/><w:sdtContent>").Append(string.Concat(Enumerable.Range(0, inside).Select(Listed))).Append("</w:sdtContent></w:sdt>");
                body.Append(Listed(i));
            }
        });
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        var allocated = new Dictionary<string, (long, long)>();
        foreach ((string where, int block) in new[] { ("above", Beside - 1), ("below", Beside + 1) })
        {
            void Count(string what, Action act)
            {
                long least = long.MaxValue, scanned = long.MaxValue;
                for (int i = 0; i < 5; i++)
                {
                    long before = GC.GetAllocatedBytesForCurrentThread(), scannedBefore = DocxCompactBlockTable.FedBytesForTest;
                    act();
                    long one = GC.GetAllocatedBytesForCurrentThread() - before;
                    if (i > 1) (least, scanned) = (Math.Min(least, one), Math.Min(scanned, DocxCompactBlockTable.FedBytesForTest - scannedBefore));          // the first ones hold what is made once
                    if (what != "draw") document.Undo();
                }
                allocated[$"{what} {where}"] = (least, scanned);
            }
            Count("draw", () => document.RenderBlocks(block, 1));
            Count("typing", () => { document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "x")); document.RenderBlocks(block, 1); });
            Count("Enter", () => { document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 2)); document.RenderBlocks(block, 1); });
            Count("undo of Enter", () => { document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 2)); document.Undo(); document.Redo(); });
        }
        return allocated;
    }

    /// <summary>A window of 100 list paragraphs with the setting: the time to draw it (a local number; printed, not checked).</summary>
    public static void RunWindowTime()
    {
        foreach (string setting in new[] { "", "<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>" })
        {
            string path = Write($"contextual-window-{setting.Length}.docx", body => { for (int i = 0; i < 400; i++) body.Append(Listed(i)); }, setting);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            var times = new List<double>();
            long bytes = 0;
            for (int i = 0; i < 600; i++)
            {
                long before = GC.GetAllocatedBytesForCurrentThread(), from = Stopwatch.GetTimestamp();
                document.RenderBlocks(100, 100);
                times.Add(Stopwatch.GetElapsedTime(from).TotalMilliseconds);
                bytes = GC.GetAllocatedBytesForCurrentThread() - before;
            }
            times = times.Skip(200).Order().ToList();
            Console.WriteLine($"   100 list paragraphs with contextual spacing{(setting.Length > 0 ? ", spaces added up" : "")}: {times[times.Count / 2]:0.000} ms (median of 400), {bytes:N0} bytes allocated");
        }
    }

    /// <summary>
    /// The first open's scan runs while small windows are drawn: a block that is not told provisional draws as it does over the finished index. The document has continuous
    /// and new-page sections, bookmarks and content controls between paragraphs of one style.
    /// </summary>
    public static void RunWhileBuilding()
    {
        TestReport.Step("Contextual spacing while the index is built");
        foreach (string setting in new[] { "", "<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>" })
        {
            string path = Write($"contextual-building-{setting.Length}.docx", body =>
            {
                for (int i = 0; i < 12_000; i++)
                {
                    string section = i % 11 != 10 ? "" : $"<w:sectPr><w:type w:val=\"{(i % 3 == 0 ? "nextPage" : "continuous")}\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr>";
                    string paragraph = $"<w:p><w:pPr><w:pStyle w:val=\"ListParagraph\"/>{(i % 7 == 6 ? "<w:contextualSpacing w:val=\"0\"/>" : "")}{section}</w:pPr><w:r><w:t>paragraph {i}</w:t></w:r></w:p>";
                    if (i % 5 == 4) body.Append($"<w:bookmarkStart w:id=\"{i}\" w:name=\"b{i}\"/><w:bookmarkEnd w:id=\"{i}\"/>");
                    body.Append(i % 13 == 12 && section.Length == 0 ? $"<w:sdt><w:sdtPr/><w:sdtContent>{paragraph}</w:sdtContent></w:sdt>" : paragraph);
                }
            }, setting);
            CompareWhileBuilt($".docx{(setting.Length > 0 ? ", spaces added up" : "")}", path, (file, policy) => DocxWindowedDocument.Open(file, policy));
        }
        // the neighbours' styles of an .rtf and .odt come from their spans' rescans; the last block known goes by one not known yet
        static string Words(int i) => $"paragraph {i} " + new string('x', i * 7 % 90);
        string rtf = Path.Combine(TestReport.OutputDirectory, "contextual-building.rtf"), odt = Path.Combine(TestReport.OutputDirectory, "contextual-building.fodt");
        var text = new StringBuilder(@"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\stylesheet{\s0 Normal;}{\s1\sb200\sa200\contextualspace List;}}");
        for (int i = 0; i < 12_000; i++) text.Append(@"\pard\plain\s").Append(i % 5 == 4 ? 0 : 1).Append(@"\sb200\sa200").Append(i % 7 == 6 ? "" : @"\contextualspace").Append(' ').Append(Words(i)).Append(i % 11 == 10 ? i % 3 == 0 ? @"\sect\sectd" : @"\sect\sectd\sbknone" : @"\par").Append('\n');
        File.WriteAllText(rtf, text.Append('}').ToString());
        CompareWhileBuilt(".rtf", rtf, (file, policy) => RtfWindowedDocument.Open(file, policy));
        text.Clear().Append("<?xml version=\"1.0\"?><office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:styles>"
                            + string.Concat(new[] { ("List", true), ("Other", false) }.Select(one => $"<style:style style:name=\"{one.Item1}\" style:family=\"paragraph\"><style:paragraph-properties fo:margin-top=\"10pt\" fo:margin-bottom=\"10pt\" style:contextual-spacing=\"{(one.Item2 ? "true" : "false")}\" fo:border=\"1pt solid #000000\"/></style:style>"))
                            + "</office:styles><office:body><office:text>");
        for (int i = 0; i < 12_000; i++)
            text.Append(i % 11 == 0 ? "<text:section text:name=\"s\">" : "").Append("<text:p text:style-name=\"").Append(i % 5 == 4 ? "Other" : "List").Append("\">").Append(Words(i)).Append("</text:p>").Append(i % 11 == 5 || (i == 11_999 && i % 11 < 5) ? "</text:section>" : "").Append('\n');
        File.WriteAllText(odt, text.Append("</office:text></office:body></office:document>").ToString());
        CompareWhileBuilt(".odt", odt, (file, policy) => OdtWindowedDocument.Open(file, isFlat: true, policy));
    }

    /// <summary>Blocks drawn in small windows while the index is built are those of the finished index, or say that they are not settled.</summary>
    private static void CompareWhileBuilt(string name, string path, Func<string, WordIndexPolicy, IWordWindowedDocument> open)
    {
        WordIndexPolicy Policy(string cache) => new() { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "contextual-spacing", cache + Guid.NewGuid().ToString("N")) };
        using IWordWindowedDocument whole = open(path, Policy("whole"));
        whole.ScanAhead(int.MaxValue);
        string[] final = whole.RenderBlocks(0, whole.BlockCount).Select(block => block.Html).ToArray();
        foreach (int window in new[] { 1, 7, 40 })
        {
            using IWordWindowedDocument building = open(path, Policy("building"));
            int first = 0, provisional = 0, unlike = 0, windows = 0;
            string? wrong = null;
            for (; !building.IsIndexComplete && first < final.Length; first += window, windows++)
                foreach (WordDocumentBlockHtml block in building.RenderBlocks(first, window))
                {
                    if (building.IsIndexComplete) break;
                    if (block.IsProvisional) provisional++;
                    if (block.Html == final[block.BlockIndex]) continue;
                    unlike++;
                    if (!block.IsProvisional) wrong ??= $"block {block.BlockIndex}: {block.Html} not {final[block.BlockIndex]}";
                }
            TestReport.Check(wrong is null && windows > 10 && provisional < first / 20, $"{name}, windows of {window}: {first} blocks drawn before the index was complete, {provisional} told provisional, {unlike} of them drawn otherwise {wrong}");
        }
    }

    /// <summary>The edge paragraph found from the bytes, against the one the parsed control has there; and no more read than the edge.</summary>
    public static void RunEdges()
    {
        TestReport.Step("A content control's edge paragraph");
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var random = new Random(5);
        string Paragraph(int depth) => random.Next(7) switch
        {
            0 => "<w:p/>",
            1 => "<w:p w:rsidR=\"a&gt;b>\"/>",
            2 => $"<w:p><w:r><w:t>{new string('x', random.Next(9000))}</w:t></w:r></w:p>",
            3 => $"<w:p>\n <w:pPr><w:pStyle w:val=\"S{random.Next(9)}\"/><w:pPrChange w:id=\"1\"><w:pPr><w:pStyle w:val=\"Old\"/></w:pPr></w:pPrChange></w:pPr></w:p>",
            4 => $"<w:p><w:pPr/><w:r><w:t>a</w:t></w:r></w:p>",
            5 when depth < 2 => $"<w:p><w:pPr><w:pStyle w:val=\"S{random.Next(9)}\"/></w:pPr><w:r><w:pict><w:txbxContent>{Paragraph(depth + 1)}{Paragraph(depth + 1)}</w:txbxContent></w:pict></w:r></w:p>",
            _ => $"<w:p w:x='1'><w:pPr><w:pStyle w:val=\"S{random.Next(9)}\"/><w:contextualSpacing/></w:pPr><w:proofErr/><w:r><w:t>text</w:t></w:r></w:p>",
        };
        string Control(int depth) => "<w:sdt><w:sdtPr><w:alias w:val=\"p\"/></w:sdtPr><w:sdtContent>" + string.Concat(Enumerable.Range(0, random.Next(4)).Select(_ => random.Next(8) switch
        {
            0 when depth < 3 => Control(depth + 1),
            1 => $"<w:tbl><w:tblPr/><w:tr><w:tc>{Paragraph(0)}</w:tc></w:tr></w:tbl>",
            2 => "<w:bookmarkStart w:id=\"1\" w:name=\"n\"/>",
            _ => Paragraph(0),
        })) + "</w:sdtContent></w:sdt>";
        string? wrong = null;
        int found = 0, tables = 0;
        for (int i = 0; i < 4000 && wrong is null; i++)
        {
            string xml = Control(0);
            byte[] bytes = Encoding.UTF8.GetBytes(xml);
            XElement[] blocks = XElement.Parse($"<r {W}>{xml}</r>").Elements().Single().Descendants().Where(one => (one.Name == w + "p" || one.Name == w + "tbl")
                                    && one.Ancestors().All(outer => outer.Name == "r" || outer.Name == w + "sdt" || outer.Name == w + "sdtContent")).ToArray();
            foreach (bool ofLast in new[] { false, true })
            {
                XElement? expected = ofLast ? blocks.LastOrDefault() : blocks.FirstOrDefault();
                byte[]? edge = DocxContentControlEdge.Read((from, count) => bytes.AsSpan((int)from, count).ToArray(), bytes.Length, ofLast);
                if (expected is null || expected.Name == w + "tbl") { tables++; if (edge is not null) wrong = $"no paragraph at the edge of {xml}"; continue; }
                XElement? properties = expected.Element(w + "pPr"), read = edge is null ? null : XElement.Parse($"<r {W}>{Encoding.UTF8.GetString(edge)}</r>").Elements().Single();
                if (read is null || !XNode.DeepEquals(properties, read.Element(w + "pPr"))) wrong = $"{(ofLast ? "last" : "first")} of {xml}: {read}";
                found++;
            }
        }
        TestReport.Check(wrong is null && found > 3000 && tables > 1000, $"{found} edges as the parsed control has them, {tables} without a paragraph {wrong}");
    }

    private static string Listed(int i) => $"<w:p><w:pPr><w:pStyle w:val=\"ListParagraph\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>item {i} of the list</w:t></w:r></w:p>";

    internal static string Write(string name, Action<StringBuilder> fill, string settings = "")
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "contextual-spacing");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text) { using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false)); writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + text); }
        const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.", relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        string[] parts = ["styles", "numbering", "settings"];
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
              + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/>" + string.Concat(parts.Select(part => $"<Override PartName=\"/word/{part}.xml\" ContentType=\"{types}{part}+xml\"/>")) + "</Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + string.Concat(parts.Select((part, i) => $"<Relationship Id=\"rId{i + 1}\" Type=\"{relations}{part}\" Target=\"{part}.xml\"/>")) + "</Relationships>");
        Entry("word/settings.xml", $"<w:settings {W}>{settings}</w:settings>");
        Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"ListParagraph\"><w:name w:val=\"List Paragraph\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:spacing w:before=\"200\" w:after=\"200\"/><w:contextualSpacing/></w:pPr></w:style></w:styles>");
        Entry("word/numbering.xml", $"<w:numbering {W}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
        var body = new StringBuilder($"<w:document {W}><w:body>");
        fill(body);
        Entry("word/document.xml", body.Append("<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:body></w:document>").ToString());
        return path;
    }
}
