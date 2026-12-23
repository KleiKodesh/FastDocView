using System.IO.Compression;
using FastDocView;

namespace FastDocView.Tests;

/// <summary>
/// Footnote and endnote numbers as Word prints them: test-data/word-notes/note-numbering-v1.docx (make-note-numbering-docx.py:
/// five sections with their own number format, start and restart) and the .doc / .rtf Word 16 saved from it; the reference is
/// Word's own PDF (note-numbering-v1-word.pdf). Section 4 restarts each page: Word prints 1, 1 (two pages); a flow view has no
/// pages and counts it like each section (1, 2) - see WordDocumentNoteNumberRule. Also an .fodt with
/// text:start-numbering-at="chapter" and no citation text (the fallback label).
/// </summary>
internal static class NoteNumberingFidelityTest
{
    // body order; Word's PDF: 1 2 b c 14 15 1 1 IX / i i iii D v
    private static readonly string[] Footnotes = ["1", "2", "b", "c", "14", "15", "1", "2", "IX"];
    private static readonly string[] Endnotes = ["i", "i", "iii", "D", "v"];

    public static void Run()
    {
        foreach (string extension in new[] { ".docx", ".doc", ".rtf" })
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-notes", "note-numbering-v1" + extension));
            if (!File.Exists(path)) { TestReport.Check(false, $"test-data/word-notes/note-numbering-v1{extension} present"); continue; }
            var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-note-numbering-" + extension.TrimStart('.')), ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true };
            try { Directory.Delete(policy.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
            for (int pass = 0; pass < 2; pass++)          // first open, then the reopen from the saved index
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
                while (!document.IsIndexComplete) document.ScanAhead(1000);
                IReadOnlyList<WordDocumentNoteHtml> notes = document.RenderNotes(0, document.NoteReferences.Count);
                string footnotes = string.Join(" ", notes.Where(note => note.Kind == WordDocumentNoteKind.Footnote).Select(note => note.Label));
                string endnotes = string.Join(" ", notes.Where(note => note.Kind == WordDocumentNoteKind.Endnote).Select(note => note.Label));
                string label = pass == 0 ? "first open" : "reopen";
                TestReport.Check(footnotes == string.Join(" ", Footnotes), $"{extension} ({label}): footnote numbers as Word prints them (got [{footnotes}])");
                TestReport.Check(endnotes == string.Join(" ", Endnotes), $"{extension} ({label}): endnote numbers as Word prints them (got [{endnotes}])");
                // the mark in the body text shows the same label
                string html = string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
                TestReport.Check(html.Contains(">14<") && html.Contains(">IX<") && html.Contains(">D<"), $"{extension} ({label}): body marks carry the section's numbers");
                // the paged view numbers section 4's footnotes per page itself: it asks the section's rule (.docx / .doc)
                if (extension != ".rtf")
                {
                    WordDocumentNoteNumberRule? rule = (document as IWordDocumentWithNoteNumbering)?.FootnoteRuleAt(document.Sections[3].FirstBlockIndex);
                    WordDocumentNoteNumberRule? first = (document as IWordDocumentWithNoteNumbering)?.FootnoteRuleAt(0);
                    TestReport.Check(rule?.Restart == WordDocumentNoteRestart.EachPage && first?.Restart != WordDocumentNoteRestart.EachPage,
                        $"{extension} ({label}): section 4's footnote rule restarts each page, section 1's does not (got {rule?.Restart} / {first?.Restart})");
                }
            }
        }
        RunWordNumbers();
        RunOdtChapterRestart();
        RunDocxFirstOpenBeforeSectionEnd();
        RunDocxRestartInContinuousSection();
    }

    // A continuous section with the same page layout but its own footnote rule (restart each page) is a section of its own
    // for the paged view, which numbers footnotes per page by the rule of a page's section
    // (test-data/paged-footnotes/restart-in-merged-section-v1.docx, make-restart-in-merged-section-fixture.py)
    private static void RunDocxRestartInContinuousSection()
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-footnotes", "restart-in-merged-section-v1.docx"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-footnotes/restart-in-merged-section-v1.docx present"); return; }
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        while (!document.IsIndexComplete) document.ScanAhead(1000);
        IReadOnlyList<WordDocumentSection> sections = document.Sections;
        WordDocumentNoteRestart? second = sections.Count == 2 ? (document as IWordDocumentWithNoteNumbering)?.FootnoteRuleAt(sections[1].FirstBlockIndex).Restart : null;
        TestReport.Check(sections.Count == 2 && sections[1].FirstBlockIndex == 4 && second == WordDocumentNoteRestart.EachPage,
            $".docx: a continuous section of the same layout with its own footnote rule stays a section (got {sections.Count} sections, second at {(sections.Count > 1 ? sections[1].FirstBlockIndex : -1)}, rule {second})");
    }

    /// <summary>The numbers in words of the fixtures, as Word's list has them.</summary>
    private static readonly string[] InWords = ["third", "fourth", "fifth"];

    /// <summary>Every note number of the "settings per section" fixtures against the list real Word gave (note-sections-word-numbers.txt).</summary>
    private static void RunWordNumbers()
    {
        string folder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-notes"));
        foreach (string[] row in File.ReadLines(Path.Combine(folder, "note-sections-word-numbers.txt")).Where(line => !line.StartsWith('#')).Select(line => line.Split('\t')))
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Path.Combine(folder, row[0] + ".docx"), new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            while (!document.IsIndexComplete) document.ScanAhead(1000);
            WordDocumentNoteKind kind = row[1] == "footnotes" ? WordDocumentNoteKind.Footnote : WordDocumentNoteKind.Endnote;
            string[] word = row[2].Split(" | "), ours = document.RenderNotes(0, document.NoteReferences.Count).Where(note => note.Kind == kind).Select(note => note.Label).ToArray();
            // two things Word's list leaves out of what it prints: the capital of a number in words (its PDF of the same run: "Third") and the
            // invisible joiner of Arabic letters (U+200C, which ours writes so that each letter keeps its own shape)
            ours = ours.Select((label, i) => label.Replace("\u200C", "") is { Length: > 0 } plain
                ? word.ElementAtOrDefault(i) is { Length: > 0 } listed && char.IsLower(listed[0]) && InWords.Contains(listed) ? char.ToLowerInvariant(plain[0]) + plain.Substring(1) : plain
                : label).ToArray();
            string differing = string.Join(", ", Enumerable.Range(0, Math.Max(word.Length, ours.Length))
                .Where(i => word.ElementAtOrDefault(i) != ours.ElementAtOrDefault(i))
                .Take(8).Select(i => $"{i + 1}: Word {word.ElementAtOrDefault(i) ?? "none"}, ours {ours.ElementAtOrDefault(i) ?? "none"}"));
            TestReport.Check(differing.Length == 0, $"{row[0]}: {word.Length} {row[1]} numbered as Word (differing: {differing})");
        }
    }

    private static void RunOdtChapterRestart()
    {
        const string Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0", Text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0", Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        string note(string id, string body) => $"<text:note text:id=\"{id}\" text:note-class=\"footnote\"><text:note-citation/><text:note-body><text:p>{body}</text:p></text:note-body></text:note>";
        string xml = $"""
            <?xml version="1.0" encoding="UTF-8"?>
            <office:document xmlns:office="{Office}" xmlns:text="{Text}" xmlns:style="{Style}" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
            <office:styles><text:notes-configuration text:note-class="footnote" style:num-format="a" text:start-value="1" text:start-numbering-at="chapter"/></office:styles>
            <office:body><office:text>
            <text:h text:outline-level="1">One</text:h><text:p>a{note("n1", "x")}</text:p><text:p>b{note("n2", "y")}</text:p>
            <text:h text:outline-level="2">One.one</text:h><text:p>c{note("n3", "z")}</text:p>
            <text:h text:outline-level="1">Two</text:h><text:p>d{note("n4", "w")}</text:p>
            </office:text></office:body></office:document>
            """;
        string path = Path.Combine(TestReport.OutputDirectory, "note-numbering-chapter-v1.fodt");
        File.WriteAllText(path, xml);
        var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-note-numbering-fodt") };
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
        while (!document.IsIndexComplete) document.ScanAhead(1000);
        string labels = string.Join(" ", document.RenderNotes(0, document.NoteReferences.Count).Select(note => note.Label));
        // start-value 1 is LibreOffice's 0-based offset (XMLFootnoteConfigurationImportContext.cxx:175-181): the first note is "b"
        TestReport.Check(labels == "b c d b", $".fodt: footnotes restart at each outline-level-1 heading (start-numbering-at=chapter) (got [{labels}])");
    }

    /// <summary>
    /// A .docx first open (100,000 filler paragraphs, so the body is not scanned in one go) whose index has not reached the section's w:sectPr yet (it sits at the section's end): the notes in
    /// the first window are drawn provisionally and show the section's numbers when fetched again after the index completes. A w:sectPr inside a table cell is
    /// not a section break and is ignored.
    /// </summary>
    private static void RunDocxFirstOpenBeforeSectionEnd()
    {
        const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        static string Reference(string kind, int id) => $"<w:r><w:{kind}Reference w:id=\"{id}\"/></w:r>";
        var body = new System.Text.StringBuilder();
        body.Append("<w:p><w:r><w:t>a</w:t></w:r>").Append(Reference("footnote", 1)).Append("</w:p>");
        body.Append("<w:p><w:r><w:t>b</w:t></w:r>").Append(Reference("footnote", 2)).Append("</w:p>");
        body.Append("<w:tbl><w:tr><w:tc><w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val=\"upperRoman\"/></w:footnotePr></w:sectPr></w:pPr></w:p></w:tc></w:tr></w:tbl>");
        for (int i = 0; i < 100_000; i++) body.Append("<w:p><w:r><w:t>filler ").Append(i).Append("</w:t></w:r></w:p>");
        body.Append("<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val=\"lowerLetter\"/><w:numStart w:val=\"5\"/><w:numRestart w:val=\"eachSect\"/></w:footnotePr></w:sectPr></w:pPr></w:p>");
        body.Append("<w:p><w:r><w:t>c</w:t></w:r>").Append(Reference("footnote", 3)).Append("</w:p>");
        body.Append("<w:sectPr><w:footnotePr><w:numFmt w:val=\"upperRoman\"/></w:footnotePr></w:sectPr>");
        string notes = "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"
                       + string.Concat(Enumerable.Range(1, 3).Select(id => $"<w:footnote w:id=\"{id}\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>n{id}</w:t></w:r></w:p></w:footnote>"));
        const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/></Types>",
            ["_rels/.rels"] = $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Rel}officeDocument\" Target=\"word/document.xml\"/></Relationships>",
            ["word/_rels/document.xml.rels"] = $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Rel}footnotes\" Target=\"footnotes.xml\"/></Relationships>",
            ["word/document.xml"] = $"<w:document {W}><w:body>{body}</w:body></w:document>",
            ["word/footnotes.xml"] = $"<w:footnotes {W}>{notes}</w:footnotes>",
        };
        string path = Path.Combine(TestReport.OutputDirectory, "note-numbering-first-open-v1.docx");
        File.Delete(path);
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
            foreach (var part in parts)
                using (var writer = new StreamWriter(zip.CreateEntry(part.Key).Open())) writer.Write(part.Value);
        string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-note-numbering-first-open");
        try { Directory.Delete(cache, true); } catch (DirectoryNotFoundException) { }
        var policy = new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true };
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
        bool wasPartial = !document.IsIndexComplete;
        IReadOnlyList<WordDocumentBlockHtml> firstWindow = document.RenderBlocks(0, 2);
        TestReport.Check(wasPartial, ".docx first open: the index is still building when the first window renders");
        TestReport.Check(firstWindow.All(block => block.IsProvisional),
                         ".docx first open: blocks whose notes' section is not indexed yet are drawn provisionally (fetched again when the index is final)");
        while (!document.IsIndexComplete) document.ScanAhead(1000);
        IReadOnlyList<WordDocumentBlockHtml> again = document.RenderBlocks(0, 2);
        string first = string.Join(" ", again.SelectMany(block => block.Notes).Select(note => note.Label));
        TestReport.Check(first == "e f" && !again.Any(block => block.IsProvisional) && again[0].Html.Contains(">e<"),
                         $".docx: fetched again once the index is final, the notes show their section's numbers (lowerLetter from 5) (got [{first}])");
        string all = string.Join(" ", document.RenderNotes(0, document.NoteReferences.Count).Select(note => note.Label));
        TestReport.Check(all == "e f III", $".docx: the same numbers once the index is complete; the last section continues (got [{all}])");
    }
}
