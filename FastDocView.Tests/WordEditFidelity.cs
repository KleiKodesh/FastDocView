using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The docx fidelity audit (docs/EDIT-FIDELITY.md): each case of test-data/word-edit-fidelity/cases.json is one edit made twice from
/// the same file - by the service (<see cref="Run"/>) and by real Word through COM (scripts/word-edit-fidelity.ps1, docx-package-save.yml).
/// Word then opens ours and saves both, and <see cref="Compare"/> compares what Word wrote: every part, every paragraph, every property.
/// <see cref="Run"/> also checks on its own that a save changed nothing it had no business with.
/// </summary>
public static class WordEditFidelity
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>A place: the text around it with '|' where it is (unique in the document), and paragraphs further down.</summary>
    private static (int Block, int Offset) Place(DocxWindowedDocument document, string marker, int down)
    {
        int bar = marker.IndexOf('|');
        string text = marker.Remove(bar, 1);
        for (int block = 0; block < document.BlockCount; block++)
        {
            string held;
            try { held = document.ParagraphText(block, keepsCodes: true); }
            catch (DocxEditRefusedException) { continue; }
            int at = held.IndexOf(text, StringComparison.Ordinal);
            if (at < 0) continue;
            if (down == 0) return (block, at + bar);
            for (; down > 0; down--)
            {
                at = held.IndexOfAny([DocxTableText.ParagraphMark, DocxTableText.CellMark], at) + 1;      // a table's paragraphs one by one, as Word's
                if (at > 0) continue;
                do block++; while (!Regex.IsMatch(document.BlockXml(block), @"^\s*<w:(p|tbl)[\s/>]"));
                held = document.ParagraphText(block, keepsCodes: true);
            }
            return (block, at);
        }
        throw new InvalidOperationException($"\"{marker}\" is not in the document.");
    }

    /// <summary>The page's documentEnd (useFastDocViewEditor.ts): the end of the last block that has a text.</summary>
    private static (int Block, int Offset) DocumentEnd(DocxWindowedDocument document)
    {
        for (int block = document.BlockCount - 1; block >= 0; block--)
            try { return (block, document.ParagraphText(block, keepsCodes: true).Length); }
            catch (DocxEditRefusedException) { }
        return (0, 0);
    }

    private static DocxRunFormat RunFormat(JsonElement json)
    {
        bool? Bool(string name) => json.TryGetProperty(name, out JsonElement value) ? value.GetBoolean() : null;
        string? Text(string name) => json.TryGetProperty(name, out JsonElement value) ? value.GetString() : null;
        int? Number(string name) => json.TryGetProperty(name, out JsonElement value) ? value.GetInt32() : null;
        return new DocxRunFormat(Bool("bold"), Bool("italic"), Bool("underline"), Text("color"), Text("highlight"), Number("size"), Bool("clear") ?? false)
        { Strike = Bool("strike"), VertAlign = Text("vert"), FontName = Text("font"), ChangeCase = Text("case"), GrowSteps = Number("grow") };
    }

    private static DocxParagraphFormat ParagraphFormat(JsonElement json)
    {
        string? Text(string name) => json.TryGetProperty(name, out JsonElement value) ? value.GetString() : null;
        int? Number(string name) => json.TryGetProperty(name, out JsonElement value) ? value.GetInt32() : null;
        return new DocxParagraphFormat
        {
            Alignment = Text("align"), RightToLeft = json.TryGetProperty("rtl", out JsonElement rtl) ? rtl.GetBoolean() : null,
            IndentStart = Number("start"), IndentEnd = Number("end"), FirstLine = Number("first"), IndentSteps = Number("steps") ?? 0,
            SpaceBefore = Number("before"), SpaceAfter = Number("after"), Line = Number("line"), LineRule = Text("rule"),
            Shading = Text("shading"), Borders = Text("borders"), List = Text("list"),
        };
    }

    /// <summary>A plain text's lines as the page sends them (fastDocViewPasteText.ts pastedTextLines): its last line end makes no line.</summary>
    private static string[] PastedLines(JsonElement op)
    {
        string[] lines = op.GetProperty("lines").EnumerateArray().Select(line => line.GetString()!).ToArray();
        return lines.Length > 1 && lines[lines.Length - 1].Length == 0 ? lines.Take(lines.Length - 1).ToArray() : lines;
    }

    /// <summary>The table of the copy's HTML, as the page reads it (fastDocViewPasteHtml.ts tableOf, fastDocViewPasteTables.ts): no merged cells, headings and unstyled paragraphs only.</summary>
    private static DocxPastedTable CopiedTable(string html)
    {
        XElement table = XElement.Parse("<copy>" + html.Replace("&nbsp;", " ") + "</copy>").Descendants("table").First();
        static string? Look(XElement one) => (string?)one.Attribute("data-word-properties");
        return new DocxPastedTable([.. table.Descendants("tr").Select(row => new DocxPastedRow([.. row.Elements("td").Select(cell => new DocxPastedCell(
            [.. cell.Elements().Select(paragraph => new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun(paragraph.Value, new DocxRunFormat(Clear: true))], paragraph.Name.LocalName is ['h', var level] ? "heading " + level : "Normal")))]) { Properties = Look(cell) })])
            { Properties = Look(row) })])
        {
            Properties = Look(table), Widths = [.. ((string)table.Attribute("data-word-grid")!).Split(' ').Select(int.Parse)],
            Styles = (string?)table.Attribute("data-word-styles") is { } styles ? Regex.Split(styles, "(?=<w:style )").Where(style => style.Length > 0).ToArray() : null,
        };
    }

    private static void Apply(DocxWindowedDocument document, JsonElement op, bool entersByReplace = false)
    {
        string Text(string name) => op.GetProperty(name).GetString()!;
        (int block, int offset) = op.TryGetProperty("at", out JsonElement at)
            ? Place(document, at.GetString()!, op.TryGetProperty("down", out JsonElement down) ? down.GetInt32() : 0) : (0, 0);
        (int endBlock, int endOffset) = op.TryGetProperty("to", out JsonElement to) ? Place(document, to.GetString()!, op.TryGetProperty("toDown", out JsonElement toDown) ? toDown.GetInt32() : 0) : (block, offset);
        bool toEnd = op.TryGetProperty("all", out _) || op.TryGetProperty("toEnd", out _);
        if (toEnd) (endBlock, endOffset) = DocumentEnd(document);
        int NoteOrdinal() => Regex.Matches(document.BlockXml(block).Substring(0, document.BlockXml(block).IndexOf(Text("at").Split('|')[0], StringComparison.Ordinal)), "noteReference ").Count;
        switch (Text("op"))
        {
            case "type":
                document.ApplyParagraphEdit(block, endBlock == block
                    ? new DocxParagraphReplaceText(offset, endOffset - offset, Text("text")) { Format = op.TryGetProperty("format", out JsonElement look) ? RunFormat(look) : null, PlacesBefore = Text("at").StartsWith("|", StringComparison.Ordinal) ? int.MaxValue : null }
                    : new DocxParagraphReplaceRange(offset, endBlock, endOffset, [Text("text")]));
                break;
            case "delete":
                document.ApplyParagraphEdit(block, endBlock == block
                    ? new DocxParagraphReplaceText(offset, endOffset - offset, "")
                    : new DocxParagraphReplaceRange(offset, endBlock, endOffset, [""]));
                break;
            case "deleteCells": document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(offset, endBlock, endOffset, [""]) { OfSelection = true }); break;
            case "copyTo":      // cells or a whole table copied ("cut": and emptied), pasted at `into` (up to `intoEnd`): the clipboard's own HTML, read as the page reads it
                DocxPastedTable copied = CopiedTable(document.SelectionHtml(block, offset, endBlock, endOffset));
                if (op.TryGetProperty("cut", out _))      // (every cell cut: the table, as the service does, FastDocViewOpenDocuments.Editing.cs)
                    document.ApplyParagraphEdit(block, block == endBlock && document.IsWholeTable(block, offset, endOffset) ? new DocxTableEdit(offset, endOffset, DocxTableCommand.DeleteTable)
                        : new DocxParagraphReplaceRange(offset, endBlock, endOffset, [""]) { OfSelection = true });
                (int place, int placeOffset) = Place(document, Text("into"), 0);
                (int placeEnd, int placeEndOffset) = op.TryGetProperty("intoEnd", out JsonElement intoEnd) ? Place(document, intoEnd.GetString()!, 0) : (place, placeOffset);
                document.ApplyParagraphEdit(place, place == placeEnd && document.BlockXml(place).StartsWith("<w:tbl", StringComparison.Ordinal)
                    ? new DocxPasteTable(placeOffset, placeEnd, placeEndOffset, copied) { OfSelection = true }
                    : new DocxPasteBlocks(placeOffset, placeEnd, placeEndOffset, [new DocxPastedBlock(null, copied)]) { OfSelection = true });
                break;
            case "enter":      // as the page sends it (useFastDocViewEditor.ts): "split", in a table a "replace"; the replace, which closing and pasting send, must do the same
                if (op.TryGetProperty("format", out JsonElement chosen)) document.ApplyParagraphEdit(block, new DocxParagraphEnter(offset, RunFormat(chosen)));
                else if (entersByReplace || document.BlockXml(block).StartsWith("<w:tbl", StringComparison.Ordinal))
                    document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(offset, block, offset, ["", ""]));
                else
                {
                    (int run, int within) = DocxParagraphEditor.RunAt(document.BlockXml(block), offset);
                    document.ApplyParagraphEdit(block, new DocxParagraphSplit(run, within));
                }
                break;
            case "join": document.ApplyParagraphEdit(block, new DocxParagraphJoinNext()); break;
            case "paste": document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(offset, endBlock, endOffset, PastedLines(op))); break;
            case "format": document.ApplyParagraphEdit(block, new DocxParagraphFormatRange(offset, endBlock, endOffset, RunFormat(op.GetProperty("format")), ToDocumentEnd: toEnd)); break;
            case "clearAll": document.ApplyParagraphEdit(block, new DocxParagraphFormatRange(offset, endBlock, endOffset, new DocxRunFormat(Clear: true), ResetParagraphs: true, ToDocumentEnd: toEnd)); break;
            case "paragraph": document.ApplyParagraphEdit(block, new DocxParagraphSetFormat(endBlock, ParagraphFormat(op.GetProperty("paragraph")), offset, toEnd ? int.MaxValue : endOffset)); break;
            case "style": document.ApplyParagraphEdit(block, new DocxParagraphSetStyle(endBlock, Text("style"), Offset: offset, EndOffset: toEnd ? int.MaxValue : endOffset)); break;
            case "createStyle": document.ApplyParagraphEdit(block, new DocxParagraphCreateStyle(endBlock, Text("style"), offset, toEnd ? int.MaxValue : endOffset)); break;
            case "sort": document.ApplyParagraphEdit(block, new DocxParagraphSort(endBlock)); break;
            case "table": document.ApplyParagraphEdit(block, new DocxInsertTable(offset, op.GetProperty("rows").GetInt32(), op.GetProperty("columns").GetInt32())); break;
            case "splitCell": document.ApplyParagraphEdit(block, new DocxSplitCell(offset, endOffset, op.GetProperty("rows").GetInt32(), op.GetProperty("columns").GetInt32())); break;
            case "tableEdit": document.ApplyParagraphEdit(block, new DocxTableEdit(offset, endOffset, Enum.Parse<DocxTableCommand>(Text("command")))); break;
            case "replaceAll":
                document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxPlainFind(Text("find"), true, false), new DocxReplaceText(Text("text"), false, false)));
                break;
            case "replaceOne":
                string found = document.ParagraphText(block);
                int match = found.IndexOf(Text("find"), offset, StringComparison.Ordinal);
                document.ApplyParagraphEdit(block, new DocxParagraphReplaceEach(block, [new DocxTextChange(block, match, block, match + Text("find").Length, Text("text"))]));
                break;
            case "renameStyle": document.ApplyParagraphEdit(0, new DocxRenameStyle(Text("id"), Text("text"))); break;
            case "deleteStyle": document.ApplyParagraphEdit(0, new DocxDeleteStyle(Text("id"))); break;
            case "noteType":      // in the first note of `at`'s paragraph, before the words `before` (none: its end)
                string heldText = document.NoteForEditing(block, 0).Paragraphs[0]!;
                int typedAt = op.TryGetProperty("before", out _) ? heldText.IndexOf(Text("before"), StringComparison.Ordinal) : heldText.Length;
                document.ApplyParagraphEdit(block, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(typedAt, 0, typedAt + (op.TryGetProperty("over", out JsonElement typedOver) ? typedOver.GetInt32() : 0),
                    op.GetProperty("lines").EnumerateArray().Select(line => line.GetString()!).ToArray()))]));
                break;
            case "note":
                var kind = Text("kind") == "endnote" ? WordDocumentNoteKind.Endnote : WordDocumentNoteKind.Footnote;
                DocxEditOutcome made = document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(offset, kind));
                document.ApplyParagraphEdit(block, new DocxParagraphEditNote(made.NoteOrdinal, [new DocxNoteStep(0, new DocxParagraphReplaceRange(1, 0, 1, [Text("text")]))]));      // typed where the page puts the caret, the note's end (useFastDocViewNoteField.ts endOfNote): after the space its mark is followed by
                break;
            case "noteFormat":      // the note of `at`'s paragraph, from the words `first` (none: its start) to the words `last`
                string noteText = document.NoteForEditing(block, 0).Paragraphs[0]!;
                int from = op.TryGetProperty("first", out _) ? noteText.IndexOf(Text("first"), StringComparison.Ordinal) : 0, until = noteText.IndexOf(Text("last"), StringComparison.Ordinal) + Text("last").Length;
                DocxParagraphEdit noteEdit = op.TryGetProperty("align", out JsonElement align) ? new DocxParagraphSetFormat(0, new DocxParagraphFormat { Alignment = align.GetString() }, from, until)
                    : op.TryGetProperty("clearAll", out _) ? new DocxParagraphFormatRange(from, 0, until, new DocxRunFormat(Clear: true), ResetParagraphs: true)
                    : new DocxParagraphFormatRange(from, 0, until, new DocxRunFormat(Bold: true));
                document.ApplyParagraphEdit(block, new DocxParagraphEditNote(0, [new DocxNoteStep(0, noteEdit)]));
                break;
            case "deleteNote": document.ApplyParagraphEdit(block, new DocxParagraphDeleteNote(NoteOrdinal())); break;
            default: throw new InvalidOperationException("Unknown op " + Text("op"));
        }
    }

    /// <summary>
    /// Every case's edits made by the service on a copy of its source (&lt;out&gt;/&lt;source&gt;/&lt;case&gt;.ours.docx), and what a save may
    /// not touch checked: the parts the edit does not concern byte for byte, the blocks it does not concern in document.xml.
    /// </summary>
    public static void Run(string folder, string output, string? only = null)
    {
        TestReport.Step("Edit fidelity: the service's edits on " + folder);
        using JsonDocument cases = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "cases.json")));
        foreach (string variant in new[] { "", "-word" })
            foreach (JsonElement testCase in cases.RootElement.EnumerateArray())
            {
                string name = testCase.GetProperty("name").GetString()!;
                if (only is not null && !Regex.IsMatch(name, only)) continue;
                string source = Path.Combine(folder, testCase.GetProperty("source").GetString() + "-v1" + variant + ".docx");
                if (!File.Exists(source)) continue;
                string made = Path.Combine(output, "case" + variant, name + ".ours.docx");
                Directory.CreateDirectory(Path.GetDirectoryName(made)!);
                File.Copy(source, made, overwrite: true);
                try
                {
                    using (DocxWindowedDocument document = DocxWindowedDocument.Open(made, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
                    {
                        document.ScanAhead(int.MaxValue);
                        foreach (JsonElement op in testCase.GetProperty("ops").EnumerateArray()) Apply(document, op);
                        if (testCase.TryGetProperty("undo", out _)) while (document.CanUndo) document.Undo();
                        if (document.HasEdits || testCase.TryGetProperty("undo", out _)) document.SaveEdits();
                    }
                    List<string> problems = Untouched(source, made, testCase);
                    TestReport.Check(problems.Count == 0, $"{name}{variant}: nothing changed but the edit{(problems.Count == 0 ? "" : ": " + string.Join("; ", problems))}");
                    if (testCase.GetProperty("ops").GetRawText().Contains("\"op\": \"enter\"")) CheckEnterByReplace(source, made, testCase, name + variant);
                }
                catch (Exception exception) { TestReport.Check(false, $"{name}{variant}: {exception.GetType().Name}: {exception.Message}"); }
            }
    }

    /// <summary>The page's Enter is a split; the same line break sent as a replace (typed while closing in a table, a paste) leaves the same document.</summary>
    private static void CheckEnterByReplace(string source, string made, JsonElement testCase, string name)
    {
        string other = made.Replace(".ours.docx", ".replace.docx");
        File.Copy(source, other, overwrite: true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(other, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            foreach (JsonElement op in testCase.GetProperty("ops").EnumerateArray()) Apply(document, op, entersByReplace: true);
            if (testCase.TryGetProperty("undo", out _)) while (document.CanUndo) document.Undo();
            if (document.HasEdits || testCase.TryGetProperty("undo", out _)) document.SaveEdits();
        }
        TestReport.Check(Parts(made)["word/document.xml"].AsSpan().SequenceEqual(Parts(other)["word/document.xml"]), $"{name}: Enter as a split and as a replace give one document");
        File.Delete(other);
    }

    private static Dictionary<string, byte[]> Parts(string path)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        return zip.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using Stream data = entry.Open();
            var held = new MemoryStream();
            data.CopyTo(held);
            return held.ToArray();
        });
    }

    /// <summary>The parts a case's edits may write besides document.xml.</summary>
    private static bool MayWrite(string part, JsonElement testCase)
    {
        string ops = testCase.GetProperty("ops").GetRawText();
        // a list's definition stays after its undo, used by nothing (as Word keeps those no paragraph uses any more)
        if (testCase.TryGetProperty("undo", out _)) return part is "word/numbering.xml" && ops.Contains("\"list\": ");
        if (part is "word/document.xml") return ops != "[]";
        bool notes = ops.Contains("\"note\"") || ops.Contains("noteFormat") || ops.Contains("noteType") || ops.Contains("deleteNote") || Regex.IsMatch(ops, "\"at\": \"noted "), lists = ops.Contains("\"list\": \"number") || ops.Contains("\"list\": \"bullet");
        bool table = ops.Contains("\"op\": \"table\"");
        return part switch
        {
            "word/footnotes.xml" or "word/endnotes.xml" => notes,
            "word/settings.xml" => notes,
            "word/numbering.xml" => lists,
            "word/styles.xml" => table || notes || lists || Regex.IsMatch(ops, "(create|rename|delete)Style"),
            "[Content_Types].xml" or "word/_rels/document.xml.rels" => notes || lists,
            _ => false,
        };
    }

    private static List<string> Untouched(string source, string made, JsonElement testCase)
    {
        var problems = new List<string>();
        Dictionary<string, byte[]> before = Parts(source), after = Parts(made);
        foreach ((string part, byte[] bytes) in before)
            if (!after.TryGetValue(part, out byte[]? now)) problems.Add(part + " is gone");
            else if (!bytes.AsSpan().SequenceEqual(now) && !MayWrite(part, testCase)) problems.Add(part + " changed");
        foreach (string part in after.Keys)
        {
            if (!before.ContainsKey(part) && !MayWrite(part, testCase)) problems.Add(part + " is new");
            if (part.EndsWith(".xml", StringComparison.Ordinal) || part.EndsWith(".rels", StringComparison.Ordinal))
                try { XDocument.Load(new MemoryStream(after[part])); }
                catch (System.Xml.XmlException exception) { problems.Add(part + " is not XML: " + exception.Message); }
        }
        return problems;
    }

    /// <summary>
    /// Word's own file of the edit (&lt;case&gt;.word.docx) against Word's file of ours (&lt;case&gt;.ours-word.docx): both written by Word, so only
    /// what the edits did differently differs. Ids and marks of the editing session (rsid, paraId, proofing, saved page breaks) are
    /// left out, runs of one look joined, numbering compared by the level each paragraph has. A difference a case names in "accept" (a regular expression over the line) is not one.
    /// </summary>
    /// <remarks>
    /// An "open" case is held to open-differences.json: the hash of its differences and the pages (Word's own edit / ours), then the differences to read; "A or B" where Word itself does not do the same in every run. Another
    /// difference, for the better or the worse, fails with its lines; <paramref name="record"/> writes the ones of this run instead.
    /// </remarks>
    public static void Compare(string folder, string output, string? only = null, bool record = false)
    {
        TestReport.Step("Edit fidelity: Word's file of the edit against Word's file of ours");
        using JsonDocument cases = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "cases.json")));
        int compared = 0, known = 0;
        string openFile = Path.Combine(folder, "open-differences.json");
        var held = new SortedDictionary<string, string[]>(File.Exists(openFile) ? JsonSerializer.Deserialize<Dictionary<string, string[]>>(File.ReadAllText(openFile))! : [], StringComparer.Ordinal);
        var openNow = new HashSet<string>(StringComparer.Ordinal);
        var isDifferent = new HashSet<string>(StringComparer.Ordinal);
        foreach (string variant in new[] { "", "-word" })
            foreach (JsonElement testCase in cases.RootElement.EnumerateArray())
            {
                string name = testCase.GetProperty("name").GetString()!;
                if (only is not null && !Regex.IsMatch(name, only)) continue;
                string words = Path.Combine(output, "case" + variant, name + ".word.docx"), ours = Path.Combine(output, "case" + variant, name + ".ours-word.docx");
                if (!File.Exists(words) || !File.Exists(ours)) { openNow.Add(name + variant); TestReport.Check(false, NotMade(output, variant, name) ?? $"{name}{variant}: Word wrote no file ({(File.Exists(words) ? "of ours" : "of its own edit")})"); continue; }
                string[] accept = testCase.TryGetProperty("accept", out JsonElement accepted) ? accepted.EnumerateArray().Select(e => e.GetString()!).ToArray() : [];
                List<string> differences = Differences(words, ours, without: Without(testCase)).Where(line => !accept.Any(pattern => Regex.IsMatch(line, pattern))).ToList();
                compared++;
                // "open": a known difference, with its reason; one that is gone must be taken off the list, so it is guarded from then on
                if (testCase.TryGetProperty("open", out JsonElement open))
                {
                    if (differences.Count > 0) isDifferent.Add(name);
                    // Word's own save of the source may not hold what makes the difference (a look its style gives already)
                    else if (variant.Length > 0 && isDifferent.Contains(name) && (record || !held.ContainsKey(name + variant))) { known++; continue; }
                    openNow.Add(name + variant);
                    string pages = Path.Combine(output, "case" + variant, name + ".pages.txt");
                    string found = $"{differences.Count} lines, {Hash(differences)}, pages {(File.Exists(pages) ? File.ReadAllText(pages).Trim() : "unknown")}";
                    if (differences.Count == 0) TestReport.Check(false, $"{name}{variant}: is as Word's own edit now: take its \"open\" off cases.json");
                    else if (record)
                    {
                        // the lines themselves, for the one who reads what is accepted; Word's variant of the source has mostly the same
                        bool isAsFirst = variant.Length > 0 && held.TryGetValue(name, out string[]? first) && first[0] == found;
                        held[name + variant] = isAsFirst ? [found] : [found, .. differences];
                    }
                    else if (held.TryGetValue(name + variant, out string[]? expected) && expected[0].Split(" or ").Contains(found))
                    {
                        known++;
                        Console.WriteLine($"   open  {name}{variant}: {open.GetString()}");
                        continue;
                    }
                    else TestReport.Check(false, $"{name}{variant}: differs from Word's own edit otherwise than known: {found}; open-differences.json: {expected?[0] ?? "nothing"}");
                }
                else TestReport.Check(differences.Count == 0, $"{name}{variant}: as Word's own edit");
                if (!record) foreach (string line in differences) Console.WriteLine("         " + line);
            }
        if (only is null)
            foreach (string gone in held.Keys.Where(key => !openNow.Contains(key)).ToList())
                if (record) held.Remove(gone); else TestReport.Check(false, $"{gone}: in open-differences.json, but not \"open\" in cases.json");
        if (record) File.WriteAllText(openFile, JsonSerializer.Serialize(held, new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }).Replace("\r\n", "\n") + "\n");
        TestReport.Check(compared > 0, $"{compared} cases compared, {known} of them known to differ");
    }

    /// <summary>Why there is no file of Word's to compare, when it is not the edit's doing: Word was stopped twice on the case, or the run ended before it; null: Word came to it.</summary>
    private static string? NotMade(string output, string variant, string name)
    {
        string of = Path.Combine(output, "case" + variant, name);
        return File.Exists(of + ".over.txt") ? $"{name}{variant}: not made: time over" : File.Exists(of + ".pages.txt") ? null : $"{name}{variant}: not made: the run ended before it";
    }

    /// <summary>
    /// The service's second turn: the documents it edited and Word then edited and saved (&lt;case&gt;.trip1.docx) opened, edited again and saved
    /// (&lt;case&gt;.trip2.docx); nothing but the document's text may change in what Word wrote.
    /// </summary>
    public static void Trip(string folder, string output, string? only)
    {
        TestReport.Step("Edit fidelity, back and forth: the service's edits on what Word saved after its first ones");
        using JsonDocument next = JsonDocument.Parse("{\"ops\": " + File.ReadAllText(Path.Combine(folder, "trip.json")) + "}");
        using JsonDocument cases = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "cases.json")));
        Dictionary<string, string> openTurns = cases.RootElement.EnumerateArray().Where(testCase => testCase.TryGetProperty("openTurns", out _))
            .ToDictionary(testCase => testCase.GetProperty("name").GetString()!, testCase => testCase.GetProperty("openTurns").GetString()!);
        int made = 0;
        foreach (string held in Directory.GetFiles(Path.Combine(output, "case-word"), "*.trip1.docx").OrderBy(path => path, StringComparer.Ordinal))
        {
            string name = Path.GetFileName(held).Replace(".trip1.docx", "");
            if (name.StartsWith("~$", StringComparison.Ordinal)) continue;      // Word's lock file of a document it did not close
            if (only is not null && !Regex.IsMatch(name, only)) continue;
            string edited = held.Replace(".trip1.docx", ".trip2.docx");
            File.Copy(held, edited, overwrite: true);
            try
            {
                using (DocxWindowedDocument document = DocxWindowedDocument.Open(edited, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
                {
                    document.ScanAhead(int.MaxValue);
                    foreach (JsonElement op in next.RootElement.GetProperty("ops").EnumerateArray()) Apply(document, op);
                    document.SaveEdits();
                }
                made++;
                if (openTurns.ContainsKey(name)) TestReport.Check(false, $"{name}: the second edit works now: take its \"openTurns\" off cases.json");
                List<string> problems = Untouched(held, edited, next.RootElement);
                TestReport.Check(problems.Count == 0, $"{name}: nothing Word wrote changed but the text{(problems.Count == 0 ? "" : ": " + string.Join("; ", problems))}");
            }
            catch (DocxEditRefusedException refused) when (openTurns.TryGetValue(name, out string? reason)) { File.Delete(edited); Console.WriteLine($"   open  {name}: {reason} ({refused.Message})"); }
            catch (Exception exception) { File.Delete(edited); TestReport.Check(false, $"{name}: the second edit failed: {exception.Message}"); }
        }
        TestReport.Check(made > 0, made + " documents edited in turns");
    }

    /// <summary>
    /// What the service wrote into Word's own file is as Word writes it: opened and saved by Word (&lt;case&gt;.ours-word.docx) it is the same, whatever the
    /// command does. And a document edited in turns (Word, the service, Word, the service, Word: &lt;case&gt;.trip.ours-word.docx) against the same edits all
    /// made by Word (&lt;case&gt;.trip.word.docx): the same parts, content and drawing. An "open" case differs from the first edit on: counted, not held to the second.
    /// </summary>
    public static void CompareTrips(string folder, string output, string? only)
    {
        TestReport.Step("Edit fidelity, back and forth: what the service wrote kept by Word; a document edited in turns against one edited by Word alone");
        using JsonDocument cases = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "cases.json")));
        int compared = 0, open = 0;
        void Held(string what, List<string> differences)
        {
            TestReport.Check(differences.Count == 0, what);
            foreach (string line in differences) Console.WriteLine("         " + line);
        }
        foreach (JsonElement testCase in cases.RootElement.EnumerateArray())
        {
            string name = testCase.GetProperty("name").GetString()!;
            if (only is not null && !Regex.IsMatch(name, only)) continue;
            string of = Path.Combine(output, "case-word", name), ours = of + ".ours.docx", saved = of + ".ours-word.docx", words = of + ".trip.word.docx", turns = of + ".trip.ours-word.docx";
            if (File.Exists(ours) && File.Exists(saved)) Held($"{name}: Word keeps what the service wrote as it is", Differences(ours, saved, "ours, service", "ours, Word", asSaved: true).Concat(PartDifferences(ours, saved, asSaved: true)).ToList());
            if (testCase.TryGetProperty("undo", out _) || testCase.TryGetProperty("openTurns", out _)) continue;
            if (!File.Exists(words) || !File.Exists(turns)) { TestReport.Check(false, NotMade(output, "-word", name) ?? $"{name}: no file of {(File.Exists(words) ? "the turns" : "Word alone")}"); continue; }
            compared++;
            if (testCase.TryGetProperty("open", out _)) { open++; continue; }
            string[] accept = testCase.TryGetProperty("accept", out JsonElement accepted) ? accepted.EnumerateArray().Select(e => e.GetString()!).ToArray() : [];
            List<string> differences = Differences(words, turns, without: Without(testCase)).Where(line => !accept.Any(pattern => Regex.IsMatch(line, pattern))).Concat(PartDifferences(words, turns)).ToList();
            if (accept.Length == 0) differences.AddRange(DrawingDifferences(words, turns));
            // a known difference of the turns alone, its lines named: another line is a failure as ever, and so is one of them that is not there any more
            if (testCase.TryGetProperty("turnsDiffer", out JsonElement turnsDiffer))
            {
                foreach (string pattern in turnsDiffer.GetProperty("lines").EnumerateArray().Select(line => line.GetString()!))
                    if (differences.RemoveAll(line => Regex.IsMatch(line, pattern)) == 0) differences.Add($"not there any more, take it off cases.json's \"turnsDiffer\": {pattern}");
                Console.WriteLine($"   open  {name}, in turns: {turnsDiffer.GetProperty("reason").GetString()}");
            }
            Held($"{name}: edited in turns, as edited by Word alone", differences);
        }
        TestReport.Check(compared > 0, $"{compared} documents compared, {open} of them open cases, not held");
    }

    /// <summary>Whether a part of the document names the relationship to a file of word/ (its r:embed, r:id, r:link).</summary>
    private static bool IsReferredTo(Dictionary<string, byte[]> parts, string file)
    {
        foreach ((string rels, byte[] bytes) in parts.Where(part => part.Key.StartsWith("word/_rels/", StringComparison.Ordinal)))
        {
            string owner = Encoding.UTF8.GetString(parts["word/" + Path.GetFileNameWithoutExtension(rels)]);
            foreach (XElement relation in XDocument.Load(new MemoryStream(bytes)).Root!.Elements())
                if ((string?)relation.Attribute("Target") is { } target && (target.StartsWith('/') ? target.Substring(1) : "word/" + target) == file && owner.Contains($"\"{(string?)relation.Attribute("Id")}\"", StringComparison.Ordinal)) return true;
        }
        return false;
    }

    /// <summary>What <see cref="Lines"/> leaves out: the parts by name, and a picture's, custom XML's and the theme's content.</summary>
    /// <param name="asSaved">What Word's save alone changes is no difference: a picture nothing refers to left out, a part of the notes' separators added.</param>
    private static IEnumerable<string> PartDifferences(string first, string second, bool asSaved = false)
    {
        Dictionary<string, byte[]> a = Parts(first), b = Parts(second);
        if (asSaved)
        {
            foreach (string part in a.Keys.Where(part => part.StartsWith("word/media/", StringComparison.Ordinal) && !b.ContainsKey(part) && !IsReferredTo(a, part)).ToList()) a.Remove(part);
            foreach (string kind in new[] { "footnote", "endnote" })
                if (!a.ContainsKey($"word/{kind}s.xml") && b.TryGetValue($"word/{kind}s.xml", out byte[]? notes) && XDocument.Load(new MemoryStream(notes)).Root!.Elements(W + kind).All(note => note.Attribute(W + "type") is not null))
                {
                    b.Remove($"word/{kind}s.xml");
                    b.Remove($"word/_rels/{kind}s.xml.rels");
                }
        }
        return a.Keys.Except(b.Keys).Select(part => part + " is lost").Concat(b.Keys.Except(a.Keys).Select(part => part + " is only in the second"))
            .Concat(a.Keys.Intersect(b.Keys).Where(part => (part.Contains("/media/") || part.Contains("theme") || part.StartsWith("customXml/", StringComparison.Ordinal)) && !a[part].AsSpan().SequenceEqual(b[part])).Select(part => part + " differs"));
    }

    /// <summary>
    /// What a drawing or a settings part may differ by though the documents are the same: all there is, each with its reason. Neighbouring runs of one look are drawn as one (Word joins and splits
    /// them as it likes); doNotIncludeSubdocsInStats is put into the settings by Word itself, on its own edit too (type-hebrew.word.docx), not on every save.
    /// </summary>
    private static readonly HashSet<string> WordsOwnSettings = ["doNotIncludeSubdocsInStats"];

    private static string Joined(string html)
    {
        for (string before = ""; before != html;) html = Regex.Replace(before = html, @"(<span style=""[^""]*"">)([^<]*)</span>\1", "$1$2");
        return html;
    }

    /// <summary>The blocks the service draws otherwise in the one file than in the other.</summary>
    private static IEnumerable<string> DrawingDifferences(string words, string turns)
    {
        static string[] Drawn(string path)
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            return document.RenderBlocks(0, document.BlockCount).Select(block => Joined(block.Html)).ToArray();
        }
        string[] a = Drawn(words), b = Drawn(turns);
        if (a.Length != b.Length) yield return $"{a.Length} blocks drawn of Word's, {b.Length} of the turns'";
        else for (int i = 0; i < a.Length; i++)
            if (a[i] != b[i]) { yield return $"block {i} drawn of Word's: {a[i]}"; yield return $"block {i} drawn of the turns': {b[i]}"; }
    }

    private static string Hash(List<string> lines)
    {
        using var sha = System.Security.Cryptography.SHA256.Create();
        return Convert.ToHexString(sha.ComputeHash(Encoding.UTF8.GetBytes(string.Join("\n", lines)))).Substring(0, 16);
    }

    /// <summary>A case's "without": what is taken out of both files' lines, by a regular expression; what else the line holds is compared.</summary>
    private static string[] Without(JsonElement testCase) => testCase.TryGetProperty("without", out JsonElement without) ? without.EnumerateArray().Select(e => e.GetString()!).ToArray() : [];

    /// <param name="asSaved">The first is not Word's: both are read as Word saves them (<see cref="AsSaved"/>).</param>
    private static List<string> Differences(string words, string ours, string first = "Word", string second = "ours", string[]? without = null, bool asSaved = false)
    {
        var differences = new List<string>();
        Dictionary<string, List<string>> a = Lines(words, asSaved), b = Lines(ours, asSaved);
        foreach (string pattern in without ?? [])
            foreach (List<string> lines in a.Values.Concat(b.Values))
                for (int i = 0; i < lines.Count; i++) lines[i] = Regex.Replace(lines[i], pattern, "").Replace("<pPr></pPr>", "");
        // the part of the notes' separators, which Word adds to a document that has notes of the other kind alone
        if (asSaved)
            foreach (string kind in new[] { "footnote", "endnote" })
                if (!a.ContainsKey($"word/{kind}s.xml") && b.TryGetValue($"word/{kind}s.xml", out List<string>? added) && !added.Any(line => line.Contains($"<{kind} id=", StringComparison.Ordinal)))
                {
                    b.Remove($"word/{kind}s.xml");
                    b["word/settings.xml"].RemoveAll(line => line.Contains($"<{kind}Pr>", StringComparison.Ordinal));
                }
        (a["lists"], b["lists"]) = (ListLines(words), ListLines(ours));
        a.Remove("word/numbering.xml");
        b.Remove("word/numbering.xml");
        foreach (string part in a.Keys.Union(b.Keys).OrderBy(part => part, StringComparer.Ordinal))
        {
            List<string> left = a.TryGetValue(part, out List<string>? l) ? l : [], right = b.TryGetValue(part, out List<string>? r) ? r : [];
            // the longest common subsequence: a paragraph more or less does not shift the rest
            var length = new int[left.Count + 1, right.Count + 1];
            for (int i = left.Count - 1; i >= 0; i--)
                for (int j = right.Count - 1; j >= 0; j--)
                    length[i, j] = left[i] == right[j] ? length[i + 1, j + 1] + 1 : Math.Max(length[i + 1, j], length[i, j + 1]);
            for (int i = 0, j = 0; i < left.Count || j < right.Count;)
            {
                if (i < left.Count && j < right.Count && left[i] == right[j]) { i++; j++; }
                else if (i < left.Count && (j == right.Count || length[i + 1, j] >= length[i, j + 1])) differences.Add($"{part} {first}: {left[i++]}");
                else differences.Add($"{part} {second}: {right[j++]}");
            }
        }
        return differences;
    }

    private static readonly HashSet<string> SessionElements = ["proofErr", "lastRenderedPageBreak", "rsids", "rsid", "zoom", "nsid", "tmpl", "noProof", "docId", "chartTrackingRefBased", "docVars", "proofState", "attachedTemplate"];

    /// <summary>The parts Word wrote as comparable lines: one per paragraph, table row property, style, list level, note, setting.</summary>
    private static Dictionary<string, List<string>> Lines(string path, bool asSaved = false)
    {
        var parts = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        var roots = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach ((string part, byte[] bytes) in Parts(path))
        {
            if (!part.StartsWith("word/", StringComparison.Ordinal) || !part.EndsWith(".xml", StringComparison.Ordinal) || part.Contains("theme") || part.Contains("webSettings") || part.Contains("fontTable")) continue;
            roots[part] = XDocument.Load(new MemoryStream(bytes)).Root!;
        }
        if (asSaved) AsSaved(roots);
        foreach ((string part, XElement root) in roots)
        {
            Clean(root);
            var lines = new List<string>();
            AddLines(root, lines, "");
            // the styles' order says nothing: a new one is put last here, among the others by Word
            if (part == "word/styles.xml") lines.Sort(StringComparer.Ordinal);
            parts[part] = lines;
        }
        return parts;
    }

    /// <summary>
    /// The lists as they show: each paragraph with a direct w:numPr and the level it has, in place of the definitions (Word over COM makes
    /// a one-level one, ours is the nine-level one its buttons make).
    /// </summary>
    private static List<string> ListLines(string path)
    {
        Dictionary<string, byte[]> parts = Parts(path);
        if (!parts.TryGetValue("word/numbering.xml", out byte[]? bytes)) return [];
        XElement numbering = XDocument.Load(new MemoryStream(bytes)).Root!;
        Clean(numbering);
        var lines = new List<string>();
        foreach (XElement paragraph in XDocument.Load(new MemoryStream(parts["word/document.xml"])).Descendants(W + "p"))
        {
            if (paragraph.Element(W + "pPr")?.Element(W + "numPr") is not { } own) continue;
            string number = (string?)own.Element(W + "numId")?.Attribute(W + "val") ?? "", level = (string?)own.Element(W + "ilvl")?.Attribute(W + "val") ?? "0";
            string? definition = (string?)numbering.Elements(W + "num").FirstOrDefault(num => (string?)num.Attribute(W + "numId") == number)?.Element(W + "abstractNumId")?.Attribute(W + "val");
            XElement? shown = numbering.Elements(W + "abstractNum").FirstOrDefault(made => (string?)made.Attribute(W + "abstractNumId") == definition)?.Elements(W + "lvl").FirstOrDefault(lvl => (string?)lvl.Attribute(W + "ilvl") == level);
            lines.Add(string.Concat(paragraph.Descendants(W + "t").Select(t => t.Value)) + ": " + (shown is null ? "no level" : Short(shown)));
        }
        return lines;
    }

    /// <summary>
    /// What Word writes otherwise at every save though it says the same (each seen in run 51739203831), put the same way:
    /// ids that only tie parts together - a style's is made of its name, a note's its number in the text; formatting that says what the styles give already is left out
    /// (LibreOffice keeps it on the text, so ours writes it: bold-off, style-*, chosen-*); a tracked change of a look that is no change is left out; a formula's neighbouring runs of one look are one.
    /// </summary>
    private static void AsSaved(Dictionary<string, XElement> roots)
    {
        static string? Val(XElement? element) => (string?)element?.Attribute(W + "val");
        List<XElement> styles = roots.TryGetValue("word/styles.xml", out XElement? sheet) ? sheet.Elements(W + "style").ToList() : [];
        var byId = styles.GroupBy(style => (string?)style.Attribute(W + "styleId") ?? "").ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
        string? defaultParagraph = (string?)styles.FirstOrDefault(style => (string?)style.Attribute(W + "type") == "paragraph" && (string?)style.Attribute(W + "default") is "1" or "true")?.Attribute(W + "styleId");

        // the look a style gives: its own, else the one's it is based on
        XElement? Given(string? id, XName property)
        {
            for (int depth = 0; id is not null && depth < 20 && byId.TryGetValue(id, out XElement? style); depth++, id = Val(style.Element(W + "basedOn")))
                if (style.Element(W + "rPr")?.Element(property) is { } found) return found;
            return null;
        }
        // with what then holds nothing; one written empty stays, and is a difference
        static void TakeOut(XElement element)
        {
            for (XElement? holder = element.Parent; holder is not null; element = holder, holder = holder.Parent)
            {
                element.Remove();
                if (holder.HasElements || holder.Name != W + "rPr" && holder.Name != W + "pPr") return;
            }
        }
        // a table style's looks for a part of the table (its first row): whether they reach the text is not worked out here, so direct formatting they may rule stays
        bool IsRuledByPart(string? id, XName property)
        {
            for (int depth = 0; id is not null && depth < 20 && byId.TryGetValue(id, out XElement? style); depth++, id = Val(style.Element(W + "basedOn")))
                if (style.Elements(W + "tblStylePr").Any(part => part.Element(W + "rPr")?.Element(property) is not null)) return true;
            return false;
        }
        static bool IsOn(XElement? toggle) => toggle is not null && Val(toggle) is not ("0" or "false" or "off");
        HashSet<string> toggles = ["b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish"];
        XElement? defaults = sheet?.Element(W + "docDefaults")?.Element(W + "rPrDefault")?.Element(W + "rPr");
        foreach (XElement look in roots.Values.SelectMany(root => root.Descendants(W + "rPr")).Where(look => look.Parent!.Name == W + "r" || look.Parent.Name == W + "pPr").ToList())
        {
            string? paragraph = Val(look.Ancestors(W + "p").FirstOrDefault()?.Element(W + "pPr")?.Element(W + "pStyle")) ?? defaultParagraph, character = Val(look.Element(W + "rStyle"));
            string? table = Val(look.Ancestors(W + "tbl").FirstOrDefault()?.Element(W + "tblPr")?.Element(W + "tblStyle"));
            foreach (XElement property in look.Elements().Where(e => e.Name.Namespace == W && e.Name.LocalName is not ("rStyle" or "lang" or "rtl" or "cs" or "rFonts" or "rPrChange" or "ins" or "del" or "moveFrom" or "moveTo")).ToList())
            {
                if (IsRuledByPart(table, property.Name)) continue;
                XElement? ofCharacter = Given(character, property.Name), ofParagraph = Given(paragraph, property.Name), ofTable = Given(table, property.Name), ofDefaults = defaults?.Element(property.Name);
                bool isGiven = toggles.Contains(property.Name.LocalName)
                    ? IsOn(property) == (IsOn(ofDefaults) || IsOn(ofCharacter) ^ IsOn(ofParagraph) ^ IsOn(ofTable))
                    : (ofCharacter ?? ofParagraph ?? ofTable ?? ofDefaults) is { } given ? XNode.DeepEquals(given, property) : property.Name.LocalName == "u" && Val(property) == "none";
                if (isGiven) TakeOut(property);
            }
        }
        foreach (XElement change in roots.Values.SelectMany(root => root.Descendants()).Where(e => e.Name == W + "rPrChange" || e.Name == W + "pPrChange").ToList())
        {
            XElement holder = change.Parent!;
            string[] now = holder.Elements().Where(e => e != change && !(e.Name == W + "rPr" && holder.Name == W + "pPr") && e.Name.LocalName is not ("ins" or "del" or "moveFrom" or "moveTo")).Select(Short).ToArray(),
                before = (change.Elements().FirstOrDefault()?.Elements() ?? []).Select(Short).ToArray();
            if (now.SequenceEqual(before)) TakeOut(change);
        }
        XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        foreach (XElement run in roots.Values.SelectMany(root => root.Descendants(m + "r")).ToList())
            if (run.PreviousNode is XElement last && last.Name == run.Name && last.Elements(m + "t").Count() == 1 && run.Elements(m + "t").Count() == 1
                && last.Elements().Where(e => e.Name != m + "t").Select(Short).SequenceEqual(run.Elements().Where(e => e.Name != m + "t").Select(Short)))
            {
                run.Element(m + "t")!.Value = last.Element(m + "t")!.Value + run.Element(m + "t")!.Value;
                last.Remove();
            }
        foreach (XElement element in roots.Values.SelectMany(root => root.Descendants()).ToList())
            if (element.Name.LocalName is "pStyle" or "rStyle" or "tblStyle" or "basedOn" or "next" or "link" && element.Name.Namespace == W && Val(element) is { } id && byId.TryGetValue(id, out XElement? named))
                element.SetAttributeValue(W + "val", Val(named.Element(W + "name")));
        foreach (XElement style in styles) style.SetAttributeValue(W + "styleId", Val(style.Element(W + "name")));
        foreach (string kind in new[] { "footnote", "endnote" })
        {
            if (!roots.TryGetValue($"word/{kind}s.xml", out XElement? notes) || !roots.TryGetValue("word/document.xml", out XElement? document)) continue;
            var numbers = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (XElement reference in document.Descendants(W + $"{kind}Reference"))
                if ((string?)reference.Attribute(W + "id") is { } id)
                {
                    if (!numbers.TryGetValue(id, out string? number)) numbers[id] = number = (numbers.Count + 1).ToString();
                    reference.SetAttributeValue(W + "id", number);
                }
            foreach (XElement separator in notes.Elements(W + kind).Where(note => note.Attribute(W + "type") is not null)) numbers[(string)separator.Attribute(W + "id")!] = (string)separator.Attribute(W + "type")!;
            foreach (XElement holder in roots.TryGetValue("word/settings.xml", out XElement? settings) ? new[] { notes, settings } : [notes])
                foreach (XElement note in holder.Descendants(W + kind))
                    if (numbers.TryGetValue((string?)note.Attribute(W + "id") ?? "", out string? number)) note.SetAttributeValue(W + "id", number);
            XElement[] inOrder = notes.Elements(W + kind).OrderBy(note => int.TryParse((string?)note.Attribute(W + "id"), out int number) ? number : 0).ToArray();
            foreach (XElement note in inOrder) note.Remove();
            notes.Add(inOrder);
        }
    }

    private static void Clean(XElement root)
    {
        foreach (XElement element in root.Descendants().ToList())
        {
            if (SessionElements.Contains(element.Name.LocalName) || WordsOwnSettings.Contains(element.Name.LocalName) || (element.Name.LocalName == "bookmarkStart" && (string?)element.Attribute(W + "name") == "_GoBack")) { element.Remove(); continue; }
            // the editing session's ids; an id that only ties a drawing's copies together
            foreach (XAttribute attribute in element.Attributes().ToList())
                if (attribute.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal) || attribute.Name.LocalName is "paraId" or "textId" or "anchorId" or "editId" or "durableId" or "restartNumberingAfterBreak" or "relativeHeight" or "tplc") attribute.Remove();
        }
        // ours names the East Asian font too; a Word without East Asian support does not take one (the runner's)
        foreach (XElement fonts in root.Descendants(W + "rFonts")) if ((string?)fonts.Attribute(W + "eastAsia") == (string?)fonts.Attribute(W + "ascii")) fonts.Attribute(W + "eastAsia")?.Remove();
        foreach (XElement revision in root.Descendants().Where(e => e.Name.LocalName is "ins" or "del" or "moveFrom" or "moveTo" || e.Name.LocalName.EndsWith("Change", StringComparison.Ordinal))) revision.Attribute(W + "id")?.Remove();
        foreach (XElement bookmark in root.Descendants().Where(e => e.Name.LocalName is "bookmarkStart" or "bookmarkEnd" or "permStart" or "permEnd").ToList()) bookmark.Attribute(W + "id")?.Remove();
        foreach (XElement run in root.Descendants(W + "rPr").Where(e => !e.HasElements).ToList()) run.Remove();
        foreach (XElement empty in root.Descendants(W + "p").Where(e => !e.IsEmpty && !e.Nodes().Any())) empty.RemoveNodes();      // <p></p> is <p />
        foreach (XElement paragraph in root.DescendantsAndSelf().Where(e => e.Elements(W + "r").Any()).ToList())
        {
            foreach (XElement run in paragraph.Elements(W + "r").Where(run => run.Elements().All(e => e.Name == W + "rPr")).ToList()) run.Remove();
            XElement? last = null;
            foreach (XElement run in paragraph.Elements(W + "r").ToList())
            {
                if (last is not null && last.NextNode == run && XNode.DeepEquals(last.Element(W + "rPr"), run.Element(W + "rPr")))
                {
                    last.Add(run.Elements().Where(e => e.Name != W + "rPr"));
                    run.Remove();
                }
                else last = run;
            }
            foreach (XElement run in paragraph.Elements(W + "r"))
            {
                XElement? text = null;
                foreach (XElement content in run.Elements().ToList())
                {
                    if (content.Name == W + "t") { content.Attributes().Remove(); if (text is not null && text.NextNode == content) { text.Value += content.Value; content.Remove(); } else text = content; }
                    else text = null;
                }
            }
        }
    }

    private static void AddLines(XElement element, List<string> lines, string indent)
    {
        bool isLine = element.Name.LocalName is "p" or "style" or "lvl" or "sectPr" or "tblPr" or "tblGrid" or "trPr" or "tcPr" or "latentStyles" or "docDefaults" or "compat"
                      || !element.HasElements || element.Name.LocalName is "footnotePr" or "endnotePr";
        if (isLine) { lines.Add(indent + Short(element)); return; }
        lines.Add(indent + "<" + element.Name.LocalName + string.Concat(element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName != "Ignorable").Select(a => $" {a.Name.LocalName}={a.Value}")) + ">");
        foreach (XElement child in element.Elements()) AddLines(child, lines, indent + " ");
    }

    private static string Short(XElement element)
    {
        string xml = Regex.Replace(element.ToString(SaveOptions.DisableFormatting), " xmlns(:\\w+)?=\"[^\"]*\"", "");
        return xml.Replace("w:", "");
    }

    /// <summary>For tests of the comparison itself and a look at a file: its comparable lines.</summary>
    public static void Print(string path)
    {
        foreach ((string part, List<string> lines) in Lines(path)) foreach (string line in lines) Console.WriteLine(part + " " + line);
    }
}
