using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Find / replace in an edited document (the notebook's find widget): the in-document search's matching with real edit places,
/// find steps over paragraphs only; Replace one and Replace All as one undo step each; a line end refused; the journal replays a
/// Replace All without its query; the saved file holds it. The older find options (match case, whole word, regex): only their journal replay.
/// </summary>
public static class DocxFindReplaceTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx find / replace: matching, find steps, Replace one / All, undo, journal, save");
        RunSearchChecks();
        RunOlderJournalPatternChecks();
        RunDocumentChecks();
    }

    /// <summary>A query language for the checks: words parted by spaces, standing together in order = one match, else each word on its own.</summary>
    private sealed class TestWords(params string[] words) : IWordSearchSpanQuery
    {
        public int CountMatches(string paragraph) => MatchSpans(paragraph).Count > 0 ? 1 : 0;
        public IReadOnlyList<WordSearchSpan> MatchSpans(string paragraph)
        {
            if (!words.All(word => paragraph.Split(' ').Contains(word))) return [];
            var found = new List<WordSearchSpan>();
            for (int at = 0; at < paragraph.Length;)
            {
                string together = string.Join(" ", words);
                if (string.CompareOrdinal(paragraph, at, together, 0, together.Length) == 0) { found.Add(new(at, together.Length)); at += together.Length; continue; }
                int end = paragraph.IndexOf(' ', at) is var space && space < 0 ? paragraph.Length : space;
                if (words.Contains(paragraph.Substring(at, end - at))) found.Add(new(at, end - at, IsReplaceable: false));
                at = end + 1;
            }
            return found;
        }
    }

    private static void RunSearchChecks()
    {
        static string Spans(string query, string text, IWordSearchSpanQuery? language = null)
            => string.Join(" ", new DocxParagraphSearch(query, language).SpansInText(text).Select(s => $"{s.Start},{s.Length}{(s.IsReplaceable ? "" : "-")}"));
        static void Same(string got, string want, string what) => TestReport.Check(got == want, $"{what}: {got}");
        Same(Spans("cat", "Cat concat CAT"), "0,3 7,3 11,3", "a word is a substring, letter case folded");
        Same(Spans("a.c", "abc a.c"), "4,3", "signs are text");
        Same(Spans("aa", "aaaa a"), "0,2 2,2", "matches never overlap");
        Same(Spans("ספר", "סֵפֶר הסֵּפֶרֹ"), "0,5 7,7", "niqqud ignored, and part of the match it stands in (its last letter's too)");
        Same(Spans("סֵפֶר", "ספר"), "0,3", "niqqud typed in the query is ignored");
        Same(Spans("בית־ספר", "בית ספר בית־ספר"), "0,7 8,7", "a maqaf is a space");
        Same(Spans("רש\"י", "רש״י רש”י"), "0,4 5,4", "quote glyphs folded");
        Same(Spans("ab", "a\nb ab"), "4,2", "never across a line break");
        Same(Spans(" ", "a b"), "", "an empty query finds nothing");
        Same(Spans("a b", "a\tb"), "0,3", "a tab is a space");
        var words = new TestWords("אב", "גד");
        Same(Spans("אב גד", "אָב־גָּד הו אב", words), "0,8 12,2-", "a language's places map back over marks and maqaf; a word apart is found, not replaceable");
        Same(Spans("הארץ", "הארץ׃ הארץ׀"), "0,4 6,4", "a sof pasuq or paseq after the match is not part of it");
        Same(Spans("אב גד", "אב<גד> אב&גד", words), "0,5 7,5", "angle brackets and & are text for the language, offsets kept");
        Same(Spans("אב גד", "הו\nאב גד", words), "3,5", "a language reads each line of the paragraph on its own");

        string p = $"<w:p {W}><w:r><w:t>one </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>two one</w:t></w:r></w:p>";
        string all = DocxParagraphSearch.ReplacePlaces(p, [0, 3, 8, 3], "$1");
        TestReport.Check(DocxParagraphEditor.Text(all) == "$1 two $1" && all.Contains("<w:b/>"), "replace in one paragraph, across runs, the replacement literal");
        bool refused = false;
        try { DocxParagraphSearch.ReplacePlaces(p, [0, 3], "a\nb"); } catch (DocxEditRefusedException) { refused = true; }
        TestReport.Check(refused, "a replacement with a line end is refused");
    }

    private static void RunOlderJournalPatternChecks()
    {
        int Count(DocxFindOptions options, string text) => DocxParagraphFind.Matches(DocxParagraphFind.Pattern(options), text, options.WholeWord).Count;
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
        var find = new DocxParagraphSearch("apple");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            DocxFoundPlaces[] places = document.FindPlacesInParagraphs([7, 150, 9999], find);
            TestReport.Check(places[0].Text == "line 7 apple pie, apple" && places[0].Spans.SequenceEqual([new(7, 5), new(18, 5)]) && places[1].Spans.Count == 0 && places[2].Spans.Count == 0,
                             "the places in shown paragraphs, with their text; none in a table or past the end");
            DocxFindStep first = document.FindInParagraphs(0, 100, find);
            TestReport.Check(first.HitBlocks.Length == 100 && first.HitCounts.All(c => c == 2) && first.NextBlock == 100 && !first.ReachedEnd, "a find step: 100 blocks, 2 matches each");
            DocxFindStep rest = document.FindInParagraphs(100, 10000, find);
            TestReport.Check(rest.ReachedEnd && rest.NextBlock == -1 && !rest.HitBlocks.Contains(150) && rest.HitBlocks.Length == 199, "to the end; the table is not searched");
            DocxEditOutcome one = document.ApplyParagraphEdit(7, new DocxParagraphReplaceFound(7, find, "pear", Occurrence: 1));
            TestReport.Check(one.Replaced == 1 && document.ParagraphText(7) == "line 7 apple pie, pear", "Replace one: the second match only");
            int count = document.BlockCount;
            DocxEditOutcome all = document.ApplyParagraphEdit(0, new DocxParagraphReplaceFound(count - 2, find, "pear"));
            TestReport.Check(all.Replaced == 597 && document.ParagraphText(299) == "line 299 pear pie, pear" && document.BlockCount == count, "Replace All: every match, no block added");
            DocxEditOutcome apart = document.ApplyParagraphEdit(3, new DocxParagraphReplaceFound(3, new DocxParagraphSearch("pie, line", new TestWords("pie,", "line")), "x"));
            TestReport.Check(!apart.Changed && apart.Replaced == 0 && document.ParagraphText(3) == "line 3 pear pie, pear", "words apart are not replaced: no change, no undo step");
            document.Undo();
            TestReport.Check(document.ParagraphText(299) == "line 299 apple pie, apple" && document.ParagraphText(7) == "line 7 apple pie, pear", "one undo takes all of Replace All back");
            document.Redo();
            TestReport.Check(document.FindInParagraphs(0, 10000, find).HitBlocks.Length == 0, "redo: nothing left to find");
            // an older journal's record (its find options): written and replayed as it was made
            document.ApplyParagraphEdit(5, new DocxParagraphReplaceMatches(5, new DocxFindOptions(@"LINE (\d+)", IsRegex: true), "row $1"));
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.ParagraphText(42) == "line 42 pear pie, pear",
                             "the journal replays Replace All");
            TestReport.Check(document.ParagraphText(7) == "line 7 pear pie, pear" && document.ParagraphText(5) == "row 5 pear pie, pear", "and Replace one, and an older journal's regex replace");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.ParagraphText(42) == "line 42 pear pie, pear" && document.FindInParagraphs(0, 10000, find).HitBlocks.Length == 0 && document.BlockXml(150).Contains("apple in a table"),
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
