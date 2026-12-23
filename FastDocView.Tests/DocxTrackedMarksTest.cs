using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// What an edit does to the tracked changes already in a document (w:ins, w:del, w:moveFrom / w:moveTo, a paragraph mark's, a row's, a cell's,
/// w:rPrChange, w:pPrChange, ...): every Word-saved sample that holds some, every paragraph and table of it, each kind of edit. A mark is its
/// element, its place (the element around it), id, author and date.
/// </summary>
public static class DocxTrackedMarksTest
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly HashSet<string> MarkNames = new(StringComparer.Ordinal)
    {
        "ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange", "tblPrChange", "tblGridChange", "tblPrExChange", "trPrChange", "tcPrChange", "sectPrChange",
        "cellIns", "cellDel", "cellMerge", "numberingChange", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
    };

    private sealed record Edit(string Name, Func<DocxWindowedDocument, int, IEnumerable<DocxParagraphEdit>> Of);

    private static bool IsParagraph(DocxWindowedDocument document, int block) =>
        block < document.BlockCount && (document.BlockXml(block).StartsWith("<w:p>", StringComparison.Ordinal) || document.BlockXml(block).StartsWith("<w:p ", StringComparison.Ordinal));

    private static int Length(DocxWindowedDocument document, int block) => document.ParagraphText(block, keepsCodes: true).Length;

    private static readonly Edit[] Edits =
    [
        new("type", (document, block) => Places(document, block).Select(at => (DocxParagraphEdit)new DocxParagraphReplaceText(at, 0, "X"))),
        new("enter", (document, block) => IsParagraph(document, block) ? Places(document, block).Select(at => (DocxParagraphEdit)new DocxParagraphReplaceRange(at, block, at, ["", ""])) : []),
        new("paste lines", (document, block) => Places(document, block).Select(at => (DocxParagraphEdit)new DocxParagraphReplaceRange(at, block, at, ["p1", "p2", "p3"]))),
        new("bold all of it", (document, block) => [new DocxParagraphFormatRange(0, block, Length(document, block), new DocxRunFormat(Bold: true))]),
        new("align", (document, block) => [new DocxParagraphSetFormat(block, new DocxParagraphFormat { Alignment = "center" })]),
        new("style", (document, block) => [new DocxParagraphSetStyle(block, "Normal")]),
        new("clear", (document, block) => [new DocxParagraphFormatRange(0, block, Length(document, block), new DocxRunFormat(Clear: true), ResetParagraphs: true)]),
        new("delete a character", (document, block) => Length(document, block) > 0 ? [new DocxParagraphReplaceText(Length(document, block) / 2, 1, "")] : []),
        new("delete its text", (document, block) => Length(document, block) > 0 ? [new DocxParagraphReplaceText(0, Length(document, block), "")] : []),
        new("join with the next", (document, block) => IsParagraph(document, block) && IsParagraph(document, block + 1) ? [new DocxParagraphJoinNext()] : []),
        new("delete into the next", (document, block) => IsParagraph(document, block) && IsParagraph(document, block + 1)
            ? [new DocxParagraphReplaceRange(Length(document, block) / 2, block + 1, Length(document, block + 1) / 2, [""])] : []),
        new("table: row below", (document, block) => IsParagraph(document, block) ? [] : [new DocxTableEdit(0, 0, DocxTableCommand.InsertRowBelow)]),
        new("table: column after", (document, block) => IsParagraph(document, block) ? [] : [new DocxTableEdit(0, 0, DocxTableCommand.InsertColumnsAfter)]),
        new("table: delete row", (document, block) => IsParagraph(document, block) ? [] : [new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows)]),
    ];

    private static IEnumerable<int> Places(DocxWindowedDocument document, int block)
    {
        int length = Length(document, block);
        return new[] { 0, length / 2, length }.Distinct();
    }

    /// <summary>--tracked-marks [folder]: the table of what each edit loses, repeats or refuses, by the kind of mark.</summary>
    public static void Report(string folder)
    {
        TestReport.Step("Tracked changes already in a document, edit by edit");
        var rows = new SortedDictionary<string, (int Count, string Example)>(StringComparer.Ordinal);
        void Add(string row, string example) => rows[row] = rows.TryGetValue(row, out var had) ? (had.Count + 1, had.Example) : (1, example);
        int files = 0, edits = 0;
        foreach (string file in Directory.EnumerateFiles(folder, "*.docx", SearchOption.AllDirectories).OrderBy(f => f, StringComparer.Ordinal))
        {
            if (!HoldsMarks(file)) continue;
            files++;
            try
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(file, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                for (int block = 0; block < document.BlockCount; block++)
                {
                    // only where a mark is, or in the paragraph before it
                    if (!HasMark(document, block) && !(block + 1 < document.BlockCount && HasMark(document, block + 1))) continue;
                    foreach (Edit kind in Edits)
                    {
                        List<DocxParagraphEdit> made;
                        try { made = kind.Of(document, block).ToList(); }
                        catch (DocxEditRefusedException exception) { Add($"{kind.Name}: refused, {exception.Message}", $"{Path.GetFileName(file)} block {block}"); continue; }
                        foreach (DocxParagraphEdit edit in made)
                        {
                            string before = Around(document, block);
                            string where = $"{Path.GetFileName(file)} block {block} {edit}";
                            int count = document.BlockCount;
                            try { if (!document.ApplyParagraphEdit(block, edit).Changed) continue; }
                            catch (DocxEditRefusedException exception) { Add($"{kind.Name}: refused, {exception.Message}", where); continue; }
                            catch (Exception exception) { Add($"{kind.Name}: FAILED, {exception.GetType().Name} {exception.Message}", where); continue; }
                            edits++;
                            foreach (string problem in Compare(before, Around(document, block, document.BlockCount - count))) Add($"{kind.Name}: {problem}", where);
                            document.Undo();
                            if (Around(document, block) != before) Add($"{kind.Name}: undo leaves another text", where);
                        }
                    }
                }
            }
            catch (Exception exception) { Add($"FILE: {exception.GetType().Name} {exception.Message}", Path.GetFileName(file)); }
        }
        Console.WriteLine($"   {files} files with tracked changes, {edits} edits");
        foreach (var row in rows) Console.WriteLine($"   {row.Value.Count,6}  {row.Key}   [{row.Value.Example}]");
    }

    private static bool HoldsMarks(string file)
    {
        try
        {
            using var zip = System.IO.Compression.ZipFile.OpenRead(file);
            if (zip.GetEntry("word/document.xml") is not { } entry || entry.Length > 600_000) return false;
            using var reader = new StreamReader(entry.Open());
            return HasMark(reader.ReadToEnd());
        }
        catch { return false; }
    }

    private static bool HasMark(DocxWindowedDocument document, int block) => HasMark(document.BlockXml(block));

    private static bool HasMark(string xml) => MarkNames.Any(name => xml.Contains("<w:" + name + " ", StringComparison.Ordinal));

    /// <summary>The XML of the block and its neighbours (<paramref name="more"/>: the blocks an edit added).</summary>
    private static string Around(DocxWindowedDocument document, int block, int more = 0)
    {
        int first = Math.Max(0, block - 1), end = Math.Min(document.BlockCount, block + 3 + more);
        return string.Concat(Enumerable.Range(first, Math.Max(0, end - first)).Select(document.BlockXml));
    }

    private static XElement Parse(string xml)
    {
        // every prefix the samples use, declared: only names matter here
        string prefixes = string.Concat(System.Text.RegularExpressions.Regex.Matches(xml, @"[<\s/]([A-Za-z0-9]+):").Select(match => match.Groups[1].Value).Distinct()
            .Where(prefix => prefix is not ("xml" or "xmlns" or "http" or "https")).Select(prefix => $" xmlns:{prefix}=\"{(prefix == "w" ? W.NamespaceName : "urn:" + prefix)}\""));
        return XElement.Parse($"<body{prefixes}>{xml}</body>", LoadOptions.PreserveWhitespace);
    }

    private static string KindOf(XElement mark)
    {
        string parent = mark.Parent?.Name.LocalName ?? "";
        string place = parent switch { "rPr" when mark.Parent!.Parent?.Name.LocalName == "pPr" => " of a paragraph mark", "trPr" => " of a row", _ => "" };
        return mark.Name.LocalName + place;
    }

    private static List<(string Kind, string Key)> MarksOf(XElement body) =>
        body.Descendants().Where(e => e.Name.Namespace == W && MarkNames.Contains(e.Name.LocalName))
            .Select(e => (KindOf(e), $"{KindOf(e)}|{(string?)e.Attribute(W + "id")}|{(string?)e.Attribute(W + "author")}|{(string?)e.Attribute(W + "date")}")).ToList();

    private static IEnumerable<string> Compare(string before, string after)
    {
        XElement was = Parse(before), now = Parse(after);
        List<(string Kind, string Key)> had = MarksOf(was), has = MarksOf(now);
        foreach (var group in had.GroupBy(mark => mark.Key))
        {
            int left = has.Count(mark => mark.Key == group.Key);
            if (left < group.Count()) yield return $"{group.First().Kind} lost";
            if (left > group.Count()) yield return $"{group.First().Kind} repeated";
        }
        static string Deleted(XElement body) => string.Concat(body.Descendants(W + "delText").Select(t => t.Value));
        static int TextInDeletions(XElement body) => body.Descendants(W + "del").SelectMany(e => e.Descendants(W + "t")).Count();
        if (TextInDeletions(now) > TextInDeletions(was)) yield return "w:t inside w:del";
        if (Deleted(was) != Deleted(now)) yield return "deleted text changed";
    }
}
