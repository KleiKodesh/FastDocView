using System.IO.Compression;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Every reader over the two ends of a content control round blocks of the body (blocks with no text): the same random document with the controls and without them
/// gives the same answers, the block numbers apart. Paragraphs that look at their neighbours (borders, spacing between one style, lists, headings, notes, bookmarks,
/// counters, fields over paragraphs, sections, tables) stand on both sides of the ends; read while the index is made, after it, from the kept index, and after edits and a save.
/// </summary>
internal static class DocxBodyControlReadersTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        string folder = Directory.CreateTempSubdirectory("fdv-body-control-readers").FullName;
        try
        {
            int documents = 0, controls = 0;
            var wrong = new SortedDictionary<string, string>(StringComparer.Ordinal);
            for (int seed = 1; seed <= 300; seed++)
            {
                (string[] parts, int[] blocks) = Document(new Random(seed));
                controls += parts.Count(part => part == DocxBodyControlTest.Open);
                documents++;
                string plain = Write(folder, string.Concat(parts.Where(part => part != DocxBodyControlTest.Open && part != DocxBodyControlTest.Close))), held = Write(folder, string.Concat(parts));
                Compare(plain, held, blocks, folder, new Random(seed), (what, difference) => wrong.TryAdd(what, $"seed {seed}: {difference}"));
                File.Delete(plain);
                File.Delete(held);
            }
            TestReport.Check(wrong.Count == 0, $"{documents} documents, {controls} controls: every reader as without them");
            foreach ((string what, string difference) in wrong) TestReport.Check(false, $"{what}: {difference}");
            Told(folder);
        }
        finally { Directory.Delete(folder, recursive: true); }
    }

    /// <summary>
    /// Random edits of every kind on such documents, over the ends too, undone and made again, over saves: a page that draws again only the blocks it is told of
    /// shows the document as it is, and the index kept is a fresh scan's.
    /// </summary>
    private static void Told(string folder)
    {
        int made = 0, undos = 0, refused = 0;
        var kinds = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var wrong = new SortedDictionary<string, string>(StringComparer.Ordinal);
        for (int seed = 1; seed <= 60; seed++)
        {
            var random = new Random(seed);
            string file = Write(folder, string.Concat(Document(random).parts)), journals = file + "-journal";
            DocxWindowedDocument document = DocxUndoRangeTest.Opened(file, seed % 2 == 0, journals, null);
            bool isLive = false;
            try
            {
                for (int step = 0; step < 50; step++)
                {
                    WordDocumentBlockHtml[] before = DocxUndoRangeTest.Drawn(document);
                    string what = "";
                    IReadOnlyList<DocxBlocksChange> told = [];
                    int choice = random.Next(12);
                    if (choice == 0 && document.HasEdits)
                    {
                        document.SaveEdits();
                        DocxEditHistory? history = document.TakeEditHistory();
                        document.Dispose();
                        document = DocxUndoRangeTest.Opened(file, random.Next(2) == 0, journals, history);
                        what = "a save";
                        isLive = false;
                    }
                    else if (choice < 5 && (choice < 3 ? document.CanUndo : document.CanRedo))
                    {
                        what = (choice < 3 ? "undo of " : "redo of ") + (choice < 3 ? document.EditSteps(1).Undo : document.EditSteps(1).Redo)[0].Kind;
                        _ = choice < 3 ? document.Undo(out DocxUndoneChange? change) : document.Redo(out change);
                        told = change?.Blocks.ToArray() ?? [];
                        undos++;
                        isLive |= change is not null;
                    }
                    else
                    {
                        int block = random.Next(document.BlockCount), end = Math.Min(document.BlockCount - 1, block + random.Next(5));
                        DocxParagraphEdit edit = DocxUndoRangeTest.RandomEdit(document, random, block, end, step);
                        what = $"{edit.GetType().Name} at {block} to {end}";
                        try
                        {
                            DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
                            told = outcome.Told;
                            if (outcome.Changed) { made++; isLive = true; kinds[edit.GetType().Name] = kinds.GetValueOrDefault(edit.GetType().Name) + 1; }
                        }
                        catch (Exception exception) when (exception is DocxEditRefusedException or ArgumentException or DocxPlaceOutsideParagraphException) { refused++; }
                    }
                    // letters alone do not tell a field elsewhere that shows them (DocxBlocksChange.IsReadElsewhere)
                    bool isLetters = told.All(change => change.OldLast == change.NewLast && !change.IsReadElsewhere);
                    string? problem = DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(before, told).Select(block => isLetters && block?.ReadsOtherBlocks == true ? null : block).ToArray(), DocxUndoRangeTest.Drawn(document));
                    if (problem is null && isLive && !document.LiveIndexMatchesFreshScan(out string index)) problem = "index: " + index;
                    if (problem is null) continue;
                    wrong.TryAdd(what.Split(' ')[0], $"seed {seed}, step {step}, {what}: {problem}; told {string.Join(" ", told)}");
                    break;
                }
            }
            catch (Exception exception) { wrong.TryAdd(exception.GetType().Name, $"seed {seed}: {exception}"); }
            finally { document.Dispose(); }
        }
        TestReport.Check(wrong.Count == 0 && made > 800 && undos > 400, $"{made} edits ({string.Join(", ", kinds.Select(kind => $"{kind.Key} {kind.Value}"))}), {refused} refused, {undos} undone or made again: what is not told of draws as before");
        foreach (string problem in wrong.Values) TestReport.Check(false, problem);
    }

    /// <summary>The body in parts, and the number each block of the document without controls has in the one with them.</summary>
    private static (string[] parts, int[] blocks) Document(Random random)
    {
        var parts = new List<string>();
        int notes = 0, marks = 0, fields = 0;
        void Fill(int depth)
        {
            for (int left = random.Next(1, depth == 0 ? 14 : 6); left > 0; left--)
            {
                if (depth < 3 && random.Next(4) == 0)
                {
                    parts.Add(DocxBodyControlTest.Open);
                    Fill(depth + 1);
                    parts.Add(DocxBodyControlTest.Close);
                    continue;
                }
                string word = $"word{parts.Count}", text = $"<w:r><w:t xml:space=\"preserve\">{word} apple</w:t></w:r>";
                static string Paragraph(string properties, string content) => $"<w:p><w:pPr>{properties}</w:pPr>{content}</w:p>";
                parts.Add(random.Next(17) switch
                {
                    0 or 1 => Paragraph($"<w:pStyle w:val=\"Heading{random.Next(1, 3)}\"/>", text),
                    2 or 3 => Paragraph($"<w:numPr><w:ilvl w:val=\"{random.Next(2)}\"/><w:numId w:val=\"1\"/></w:numPr>", text),
                    4 or 5 => Paragraph("<w:pBdr><w:top w:val=\"single\" w:sz=\"8\"/><w:bottom w:val=\"single\" w:sz=\"8\"/><w:between w:val=\"single\" w:sz=\"8\"/></w:pBdr>", text),
                    6 => Paragraph("<w:pStyle w:val=\"Near\"/>", text),
                    7 => Paragraph("<w:spacing w:beforeAutospacing=\"1\" w:afterAutospacing=\"1\"/>", text),
                    8 when notes < 6 => Paragraph("", $"{text}<w:r><w:footnoteReference w:id=\"{++notes}\"/></w:r>{(random.Next(2) == 0 ? $"<w:r><w:endnoteReference w:id=\"{notes}\"/></w:r>" : "")}"),
                    9 => Paragraph("", $"<w:bookmarkStart w:id=\"{++marks}\" w:name=\"m{marks}\"/>{text}<w:bookmarkEnd w:id=\"{marks}\"/>"),
                    10 when marks > 0 => Paragraph("", $"{text}<w:fldSimple w:instr=\" {(random.Next(2) == 0 ? "REF" : "PAGEREF")} m{random.Next(1, marks + 1)} \"><w:r><w:t>x</w:t></w:r></w:fldSimple>"),
                    11 => Paragraph("", $"{text}<w:fldSimple w:instr=\" SEQ Fig \"><w:r><w:t>9</w:t></w:r></w:fldSimple>"),
                    12 => Paragraph("", $"{text}<w:fldSimple w:instr=\" STYLEREF &quot;heading 1&quot; \"><w:r><w:t>9</w:t></w:r></w:fldSimple>"),
                    13 => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{Paragraph("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", text)}</w:tc><w:tc><w:tcPr/>{Paragraph("", text)}</w:tc></w:tr></w:tbl>",
                    14 when depth == 0 || random.Next(2) == 0 => Paragraph("<w:sectPr><w:pgSz w:w=\"9000\" w:h=\"12000\"/></w:sectPr>", text),
                    15 when fields++ % 2 == 0 => Paragraph("", $"{text}<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC \\o </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>entry</w:t></w:r>"),
                    15 => Paragraph("", "<w:r><w:t>last</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" + text),
                    16 => "<w:p/>",
                    _ => Paragraph("", text),
                });
            }
        }
        while (!parts.Contains(DocxBodyControlTest.Open)) { parts.Clear(); notes = marks = fields = 0; Fill(0); }
        if (fields % 2 == 1) parts.Add("<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        parts.Add(DocxBodyControlTest.P("the end apple"));
        return (parts.ToArray(), Enumerable.Range(0, parts.Count).Where(i => parts[i] != DocxBodyControlTest.Open && parts[i] != DocxBodyControlTest.Close).ToArray());
    }

    private static string Write(string folder, string body)
    {
        string path = DocxBodyControlTest.Write(folder, body);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Update);
        void Add(string name, string xml) { using var writer = new StreamWriter(zip.CreateEntry(name).Open()); writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + xml); }
        const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        zip.GetEntry("[Content_Types].xml")!.Delete();
        string Part(string name) => $"<Override PartName=\"/word/{name}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.{(name == "document" ? "document.main" : name)}+xml\"/>";
        Add("[Content_Types].xml", $"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>{Part("document")}{Part("styles")}{Part("numbering")}{Part("footnotes")}{Part("endnotes")}</Types>");
        Add("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{string.Concat(new[] { "styles", "numbering", "footnotes", "endnotes" }.Select((name, i) => $"<Relationship Id=\"r{i}\" Type=\"{Relations}/{name}\" Target=\"{name}.xml\"/>"))}</Relationships>");
        Add("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + string.Concat(new[] { 1, 2 }.Select(level => $"<w:style w:type=\"paragraph\" w:styleId=\"Heading{level}\"><w:name w:val=\"heading {level}\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Near\"/><w:pPr><w:outlineLvl w:val=\"{level - 1}\"/></w:pPr></w:style>"))
            + "<w:style w:type=\"paragraph\" w:styleId=\"Near\"><w:name w:val=\"Near\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:contextualSpacing/><w:spacing w:before=\"200\" w:after=\"200\"/></w:pPr></w:style></w:styles>");
        Add("word/numbering.xml", $"<w:numbering {W}><w:abstractNum w:abstractNumId=\"0\">{string.Concat(new[] { 0, 1 }.Select(level => $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"{(level == 0 ? "%1." : "%1.%2.")}\"/></w:lvl>"))}</w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
        foreach (string kind in new[] { "footnote", "endnote" })
            Add($"word/{kind}s.xml", $"<w:{kind}s {W}>{string.Concat(Enumerable.Range(1, 6).Select(id => $"<w:{kind} w:id=\"{id}\"><w:p><w:r><w:{kind}Ref/></w:r><w:r><w:t xml:space=\"preserve\"> {kind} {id} apple</w:t></w:r></w:p></w:{kind}>"))}</w:{kind}s>");
        return path;
    }

    private static void Compare(string plainFile, string heldFile, int[] blocks, string folder, Random random, Action<string, string> differs)
    {
        void Same(string what, Func<string> plain, Func<string> held)
        {
            string Said(Func<string> read) { try { return read(); } catch (Exception exception) { return $"{exception.GetType().Name}: {exception.Message}"; } }
            string a = Said(plain), b = Said(held);
            if (a == b) return;
            int at = 0;
            while (at < a.Length && at < b.Length && a[at] == b[at]) at++;
            string Near(string text) => text.Substring(Math.Max(0, at - 60), Math.Min(200, text.Length - Math.Max(0, at - 60)));
            differs(what, $"without \"{Near(a)}\", with \"{Near(b)}\"");
        }
        int[] identity = Enumerable.Range(0, blocks.Length).ToArray();
        var kept = new WordIndexPolicy { SidecarThresholdBytes = 0, CacheDirectory = Path.Combine(folder, "kept") };
        // read from the file alone, no index
        foreach (string query in new[] { "apple", "word", "entry", "1" })
            Same($"quick search", () => Quick(plainFile, query, identity), () => Quick(heldFile, query, blocks));
        Same("text for an index", () => IndexText(plainFile, identity), () => IndexText(heldFile, blocks));
        Same("text of a file", () => WordDocumentText.GetTextWithNotes(plainFile), () => WordDocumentText.GetTextWithNotes(heldFile));
        // the first blocks before the index is made
        using (var plain = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(plainFile))
        using (var held = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(heldFile))
            Same("drawn before the index", () => Drawn(plain, identity), () => Drawn(held, blocks));
        // indexed, then from the kept index
        foreach (string pass in new[] { "", " (kept index)" })
        {
            using var plain = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(plainFile, kept);
            using var held = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(heldFile, kept);
            plain.ScanAhead(int.MaxValue);
            held.ScanAhead(int.MaxValue);
            Readers(plain, held, identity, blocks, pass, Same);
        }
        Directory.Delete(kept.CacheDirectory, recursive: true);
        // after edits that stay between two ends, and after the save
        (int[] now, int[] same) saved;
        using (var plain = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(plainFile))
        using (var held = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(heldFile))
        {
            plain.ScanAhead(int.MaxValue);
            held.ScanAhead(int.MaxValue);
            var map = blocks.ToList();
            for (int step = 0; step < 6; step++)
            {
                int at = random.Next(map.Count);
                if (!plain.BlockXml(at).StartsWith("<w:p", StringComparison.Ordinal)) continue;
                int length = Text(plain, at).Length, offset = random.Next(2) == 0 ? length : random.Next(length + 1), kind = random.Next(5);
                DocxParagraphEdit Edit(int block) => kind switch
                {
                    0 or 1 => new DocxParagraphReplaceRange(offset, block, offset, ["", ""]),
                    2 => new DocxParagraphReplaceRange(0, block, offset, ["typed"]),
                    3 => new DocxParagraphFormatRange(0, block, offset, new DocxRunFormat { Bold = true }),
                    _ => new DocxParagraphJoinNext(),
                };
                if (kind == 4 && (at + 1 >= map.Count || map[at + 1] != map[at] + 1)) continue;
                string Made(DocxWindowedDocument document, int block)
                {
                    try { return document.ApplyParagraphEdit(block, Edit(block)).Changed.ToString(); }
                    catch (DocxEditRefusedException refused) { return System.Text.RegularExpressions.Regex.Replace(refused.Message, "^Block \\d+", "Block"); }
                }
                int before = plain.BlockCount;
                string done = "";
                Same("an edit", () => done = Made(plain, at), () => Made(held, map[at]));
                int more = plain.BlockCount - before, first = map[at];
                if (more == 1) { map.Insert(at, first); for (int i = at + 1; i < map.Count; i++) map[i]++; }
                else if (more == -1) { map.RemoveAt(at + 1); for (int i = at + 1; i < map.Count; i++) map[i]--; }
            }
            int[] now = map.ToArray(), same = Enumerable.Range(0, now.Length).ToArray();
            Readers(plain, held, same, now, " (after edits)", Same);
            saved = (now, same);
            plain.SaveEdits();
            held.SaveEdits();
        }
        using (var plain = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(plainFile))
        using (var held = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(heldFile))
        {
            plain.ScanAhead(int.MaxValue);
            held.ScanAhead(int.MaxValue);
            Readers(plain, held, saved.same, saved.now, " (after the save)", Same);
        }
    }

    private static void Readers(DocxWindowedDocument plain, DocxWindowedDocument held, int[] identity, int[] blocks, string pass, Action<string, Func<string>, Func<string>> same)
    {
        void Of(string what, Func<DocxWindowedDocument, int[], string> read) => same(what + pass, () => read(plain, identity), () => read(held, blocks));
        static int Back(int[] map, int block) => Array.IndexOf(map, block);
        static string Each(int[] map, Func<int, string> read) => string.Join("\n", map.Select((block, i) => $"{i}: {read(block)}"));
        Of("drawn", Drawn);
        Of("notes drawn", (document, _) => string.Join("\n", document.RenderNotes(0, 100).Select(note => $"{note.Kind} {note.Number} {note.Label} {note.Html}")));
        Of("headings", (document, map) => string.Join("\n", document.Headings.Select(heading => $"{Back(map, heading.BlockIndex)} {heading.Level} {heading.Text}")));
        Of("note references", (document, map) => string.Join("\n", document.NoteReferences.Select(note => $"{Back(map, note.BlockIndex)} {note.Kind} {note.Number}")));
        Of("bookmarks", (document, map) => string.Join(" ", Enumerable.Range(1, 9).Select(i => document.FindBookmark("m" + i) is { } block ? Back(map, block) : -9)));
        // (a section that starts with an end of a control starts, without it, with the block after it)
        Of("sections", (document, map) => string.Join("\n", document.Sections.Select(section => $"{map.Count(block => block < section.FirstBlockIndex)} {section with { FirstBlockIndex = 0 }}")));
        Of("list numbers", (document, map) => Each(map, block => string.Join(" ", document.ListNumbers(block, 0, 100))));
        Of("looks", (document, map) => Each(map, block => { DocxParagraphLooks looks = document.ParagraphLooks(block); return $"{looks with { Borders = [] }} {string.Join(",", looks.Borders)}"; }));
        Of("text lengths", (document, map) => Each(map, block => document.EstimatedTextLength(block).ToString()));
        Of("paragraph texts", (document, map) => Each(map, block => Text(document, block)));
        foreach (string query in new[] { "apple", "entry", "1", "typed" })
        {
            static string Found(WordDocumentSearchBatch batch, int[] map) => $"{string.Join(" ", batch.HitBlocks.Select((block, i) => $"{Back(map, block)}*{batch.HitCounts[i]}"))} {batch.ReachedEnd}";
            Of("search", (document, map) => Found(document.Search(query, WordDocumentSearchOptions.Default, 0, 10_000), map));
            Of("search in notes", (document, _) => { WordDocumentSearchBatch batch = document.SearchNotes(query, WordDocumentSearchOptions.Default, 0, 10_000); return $"{string.Join(" ", batch.HitBlocks)} {batch.ReachedEnd}"; });
            Of("find in paragraphs", (document, map) => { DocxFindStep step = document.FindInParagraphs(0, 10_000, new DocxParagraphSearch(query)); return $"{string.Join(" ", step.HitBlocks.Select((block, i) => $"{Back(map, block)}*{step.HitCounts[i]}"))}"; });
        }
        Of("texts to find in", (document, map) => { DocxFindTexts read = document.FindTexts(0, 10_000); return string.Join("\n", map.Select(block => $"{read.Texts[block]} {read.Edges[block]} {(read.Marks[block] is { } marks ? string.Join(",", marks) : "")}")); });
        int last = blocks.Length - 1;
        for (int from = 0; from <= last; from += 1 + last / 4)
            for (int to = from; to <= last; to += 1 + last / 3)
            {
                int start = from, end = to;
                int Length(DocxWindowedDocument document, int[] map) => Text(document, map[end]).Length;
                Of("copied text", (document, map) => document.SelectionText(map[start], 0, map[end], Length(document, map)));
                Of("copied page", (document, map) => document.SelectionHtml(map[start], 0, map[end], Length(document, map)));
            }
        // an end itself, asked for by its number: no text, nothing drawn, nothing found, and no fault
        int[] ends = Enumerable.Range(0, held.BlockCount).Except(blocks).ToArray();
        same("an end's own answers" + pass, () => string.Join("\n", ends.Select(_ => "length 0, drawn '', numbers 0, search 0")),
            () => string.Join("\n", ends.Select(block => $"length {held.EstimatedTextLength(block)}, drawn '{held.RenderBlocks(block, 1)[0].Html}', numbers {held.ListNumbers(block, 0, 9).Count}, search {held.Search("w", WordDocumentSearchOptions.Default, block, 1).HitBlocks.Count(hit => hit == block)}")));
    }

    /// <summary>A paragraph's text; empty of one whose text is not told (half of a field).</summary>
    private static string Text(DocxWindowedDocument document, int block) { try { return document.ParagraphText(block); } catch (DocxEditRefusedException) { return ""; } }

    private static string Drawn(DocxWindowedDocument document, int[] map)
    {
        var drawn = document.RenderBlocks(0, 10_000).ToDictionary(block => block.BlockIndex);
        return string.Join("\n", map.Select((block, i) => drawn.TryGetValue(block, out WordDocumentBlockHtml? one)
            ? $"{i}: {one.Kind} {one.ListId} {one.ListLevels} {one.ReadsOtherBlocks} {one.ShowsCounter} {one.Html} {string.Join(" ", one.Notes.Select(note => note.Label + note.Html))}" : $"{i}: not drawn"));
    }

    private static string Quick(string file, string query, int[] map)
    {
        var hits = new StringBuilder();
        WordDocumentQuickSearch.AllHits(file, query, null, hit => hits.Append(hit with { BlockIndex = hit.BlockIndex < 0 ? -1 : Array.IndexOf(map, hit.BlockIndex) }).Append('\n'));
        return hits.ToString();
    }

    private static string IndexText(string file, int[] map)
    {
        var lines = new List<string>();
        using IWordWindowedDocument document = WordDocumentIndexing.IndexWithText(file, new WordIndexPolicy(), batch => lines.AddRange(batch.Entries.Select(entry =>
            $"{entry.Kind} {(entry.Kind == WordDocumentIndexTextKind.Block ? Array.IndexOf(map, entry.Index) : entry.Index)} {entry.Text}")));
        return string.Join("\n", lines);
    }
}
