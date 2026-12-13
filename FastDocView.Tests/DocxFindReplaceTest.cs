using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Find / replace in an edited document (the notebook's find widget): match case, whole word, regex; find steps over
/// paragraphs only; Replace one and Replace All as one undo step each; a line end refused; the journal replays a
/// Replace All; the saved file holds it.
/// </summary>
public static class DocxFindReplaceTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx find / replace: options, find steps, Replace one / All, undo, journal, save");
        RunPatternChecks();
        RunDocumentChecks();
    }

    private static void RunPatternChecks()
    {
        int Count(DocxFindOptions options, string text) => DocxParagraphFind.Count(DocxParagraphFind.Pattern(options), text, options.WholeWord);
        TestReport.Check(Count(new("cat"), "Cat cat CAT") == 3 && Count(new("cat", MatchCase: true), "Cat cat CAT") == 1, "match case");
        TestReport.Check(Count(new("cat", WholeWord: true), "cat cats concat cat. (cat)") == 3, "whole word (VS Code's separators)");
        TestReport.Check(Count(new("ספר", WholeWord: true), "ספר ספרים הספר ספר.") == 2, "whole word in Hebrew");
        TestReport.Check(Count(new("ספר", WholeWord: true), "ספרֹ ספר_") == 0, "a point or underscore after the word is part of the word (not a separator)");
        TestReport.Check(Count(new(".a", IsRegex: true, WholeWord: true), "x.a") == 1, "a match starting with a separator is bounded there (isValidMatch)");
        TestReport.Check(Count(new("a.c"), "abc a.c") == 1 && Count(new("a.c", IsRegex: true), "abc a.c") == 2, "plain text is not a regex");
        TestReport.Check(Count(new("x*", IsRegex: true), "abc") == 4 && Count(new("^", IsRegex: true), "") == 1, "empty matches count, as VS Code's Searcher");
        var cases = new DocxFindOptions(@"(\w+) (\w+)", IsRegex: true);
        string q = $"<w:p {W}><w:r><w:t>one two</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphEditor.Text(DocxParagraphFind.Replace(q, DocxParagraphFind.Pattern(cases), cases, @"\u$2 \U$1 $$ $3").Xml) == "Two ONE $ $3",
                         "VS Code replace string: case operators, $$, a missing group");
        bool invalid = false;
        try { DocxParagraphFind.Pattern(new("(", IsRegex: true)); } catch (ArgumentException) { invalid = true; }
        TestReport.Check(invalid, "an invalid regex is refused with ArgumentException");
        string p = $"<w:p {W}><w:r><w:t>one </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>two one</w:t></w:r></w:p>";
        var find = new DocxFindOptions("one");
        (string all, int replaced) = DocxParagraphFind.Replace(p, DocxParagraphFind.Pattern(find), find, "1");
        TestReport.Check(replaced == 2 && DocxParagraphEditor.Text(all) == "1 two 1", "Replace All in one paragraph, across runs");
        (string second, int one) = DocxParagraphFind.Replace(p, DocxParagraphFind.Pattern(find), find, "1", occurrence: 1);
        TestReport.Check(one == 1 && DocxParagraphEditor.Text(second) == "one two 1" && second.Contains("<w:b/>"), "Replace one takes the run's formatting");
        var regex = new DocxFindOptions(@"(\w+) (\w+)", IsRegex: true);
        TestReport.Check(DocxParagraphEditor.Text(DocxParagraphFind.Replace(p, DocxParagraphFind.Pattern(regex), regex, "$2-$1").Xml) == "two-one one", "regex groups expanded");
        bool refused = false;
        try { DocxParagraphFind.Replace(p, DocxParagraphFind.Pattern(find), find, "a\nb"); } catch (DocxEditRefusedException) { refused = true; }
        TestReport.Check(refused, "a replacement with a line end is refused");
    }

    private static void RunDocumentChecks()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "find-replace");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "find-replace-v1.docx");
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 300; i++)
            body.Append(i == 150 ? "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>apple in a table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                                 : $"<w:p><w:r><w:t xml:space=\"preserve\">line {i} apple pie, apple</w:t></w:r></w:p>");
        WritePackage(path, body.ToString());
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        var find = new DocxFindOptions("apple", WholeWord: true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            DocxFindStep first = document.FindInParagraphs(0, 100, find);
            TestReport.Check(first.HitBlocks.Length == 100 && first.HitCounts.All(c => c == 2) && first.NextBlock == 100 && !first.ReachedEnd, "a find step: 100 blocks, 2 matches each");
            DocxFindStep rest = document.FindInParagraphs(100, 10000, find);
            TestReport.Check(rest.ReachedEnd && rest.NextBlock == -1 && !rest.HitBlocks.Contains(150) && rest.HitBlocks.Length == 199, "to the end; the table is not searched");
            DocxEditOutcome one = document.ApplyParagraphEdit(7, new DocxParagraphReplaceMatches(7, find, "pear", Occurrence: 1));
            TestReport.Check(one.Replaced == 1 && document.ParagraphText(7) == "line 7 apple pie, pear", "Replace one: the second match only");
            int count = document.BlockCount;
            DocxEditOutcome all = document.ApplyParagraphEdit(0, new DocxParagraphReplaceMatches(count - 2, find, "pear"));
            TestReport.Check(all.Replaced == 597 && document.ParagraphText(299) == "line 299 pear pie, pear" && document.BlockCount == count, "Replace All: every match, no block added");
            document.Undo();
            TestReport.Check(document.ParagraphText(299) == "line 299 apple pie, apple" && document.ParagraphText(7) == "line 7 apple pie, pear", "one undo takes all of Replace All back");
            document.Redo();
            TestReport.Check(document.FindInParagraphs(0, 10000, find).HitBlocks.Length == 0, "redo: nothing left to find");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.ParagraphText(42) == "line 42 pear pie, pear",
                             "the journal replays Replace All");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.ParagraphText(42) == "line 42 pear pie, pear" && document.FindInParagraphs(0, 10000, new DocxFindOptions("apple")).HitBlocks.Length == 0 && document.BlockXml(150).Contains("apple in a table"),
                             "saved: the file holds the replacements (the table's text untouched)");
        }
    }

    private static void WritePackage(string path, string body)
    {
        File.Delete(path);
        using System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
    }
}
