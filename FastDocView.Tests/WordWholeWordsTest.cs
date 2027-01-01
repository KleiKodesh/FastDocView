using System.Diagnostics;
using System.Text.RegularExpressions;
using FastDocView.Docx;
using FastDocView.Html;

namespace FastDocView.Tests;

/// <summary>
/// Words beside an object stay whole (<see cref="WordWholeWords"/>): which paragraphs are marked, the mark after edits against a fresh read, and its cost. That no marked
/// paragraph has a word wider than its line is checked in the browser (paged-view/playwright/wholeWordsCheck.mjs).
/// </summary>
public static class WordWholeWordsTest
{
    private const string Object = "<w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:w10=\"urn:schemas-microsoft-com:office:word\"><v:rect style=\"position:absolute;margin-left:0;margin-top:0;"
                                  + "width:60pt;height:40pt\"><w10:wrap type=\"square\"/></v:rect></w:pict></w:r>";

    public static void Run()
    {
        TestReport.Step("Words beside an object");
        RunSamples();
        RunRules();
        RunEdits();
        RunCost();
    }

    private static string? MarkOf(string html) => Regex.Match(html, @"^<\w+[^>]*? data-whole-words(=""small"")?[ >]") is { Success: true } mark ? mark.Groups[1].Success ? "small" : "column" : null;

    private static void RunSamples()
    {
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Path.Combine(TestReport.DataDirectory, "words-beside-objects", "words-beside-objects-v1.docx")))
        {
            string[] beside = document.RenderBlocks(0, document.BlockCount).Select(block => block.Html).Where(WordWholeWords.HasObject).ToArray();
            string[] tooLong = beside.Where(html => Regex.Replace(html, "<[^>]*>", "").Split(' ').Any(word => word.Length > 40)).ToArray();
            TestReport.Check(beside.Length == 192 && tooLong.Length == 36 && beside.All(html => MarkOf(html) == (tooLong.Contains(html) ? null : "small")),
                             $"words-beside-objects-v1.docx: {beside.Length} paragraphs beside an object, the {tooLong.Length} with a word longer than the line not marked");
        }
        foreach (string file in new[] { "floating-v1.docx", "floating-v1.doc", "floating-v1.rtf" })
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Path.Combine(TestReport.DataDirectory, "word-shapes", file));
            string[] all = document.RenderBlocks(0, document.BlockCount).Select(block => block.Html).ToArray();
            TestReport.Check(all.Count(WordWholeWords.HasObject) == 5 && all.All(html => html.Contains("data-whole-words") == WordWholeWords.HasObject(html)), $"{file}: its 5 paragraphs beside an object are marked, no other");
        }
    }

    private static void RunRules()
    {
        const string box = "<span class=\"text-box\" style=\"float:left;width:60pt\"><span>" + "inside inside" + "</span></span>";
        var run = new WordRunFormatting { FontSizeHalfPoints = 20 };                        // 10 pt, no face named: 12.5 pt a letter
        string Letters(int count) => new('m', count);
        (string What, string Html, double Width, string? Mark)[] cases =
        [
            ("words that fit a narrow window", $"<p>{box}one two</p>", 300, "small"),
            ("words that fit the column alone", $"<p>{box}{Letters(20)}</p>", 300, "column"),
            ("a word wider than the column", $"<p>{box}{Letters(25)}</p>", 300, null),
            ("no object", "<p>one two</p>", 300, null),
            ("one word over two runs", $"<p>{box}<span>{Letters(13)}</span><b>{Letters(13)}</b></p>", 300, null),
            ("a word goes on past the object in it", $"<p>{Letters(13)}{box}{Letters(13)}</p>", 300, null),
            ("a note's mark in the text", $"<p>{box}one<sup class=\"note-reference\" data-note-id=\"1\">1</sup></p>", 300, "small"),
            ("the caret's places, which draw nothing", $"<p>{box}one<fdv-place></fdv-place> <fdv-place kept></fdv-place>two</p>", 300, "small"),
            ("letters of 30 pt", $"<p>{box}<span style=\"font-size:30pt\">{Letters(9)}</span></p>", 300, null),
            ("letter spacing", $"<p>{box}<span style=\"letter-spacing:3pt\">{Letters(20)}</span></p>", 300, null),
            ("Hebrew points on Hebrew letters", $"<p>{box}{string.Concat(Enumerable.Repeat("\u05D1\u05B8", 20))}</p>", 300, "column"),
            ("Hebrew points on Latin letters, each drawn by itself", $"<p>{box}{string.Concat(Enumerable.Repeat("b\u05B8", 20))}</p>", 300, null),
            ("accents on Latin letters", $"<p>{box}{string.Concat(Enumerable.Repeat("b\u0301", 20))}</p>", 300, "column"),
            ("the paragraph's indents", $"<p style=\"margin-inline-start:30pt;text-indent:30pt;\">{box}{Letters(20)}</p>", 300, null),
            ("a space above and a line below take no width", $"<p style=\"margin-top:6pt;margin-bottom:10pt;border-bottom:1pt solid;padding:0pt 0pt 4pt\">{box}one</p>", 300, "small"),
            ("a margin on all sides", $"<p style=\"margin:4pt\">{box}one</p>", 300, null),
            ("a margin at the left", $"<p style=\"margin-left:4pt\">{box}one</p>", 300, null),
            ("one padding for all sides", $"<p style=\"padding:4pt\">{box}one</p>", 300, null),
            ("a left padding of its own", $"<p style=\"padding:0pt 0pt 0pt 60pt\">{box}{Letters(20)}</p>", 300, null),
            ("one border for all sides", $"<p style=\"border:1pt solid\">{box}one</p>", 300, null),
            ("a paragraph in a cell", $"<table><tr><td><p>{box}one</p></td></tr></table>", 300, null),
            ("scaled text", $"<p>{box}<span style=\"display:inline-block;transform:scaleX(2)\">one</span></p>", 300, null),
            ("the column's width not known", $"<p>{box}one</p>", 0, null),
            ("the second of two paragraphs in one block", $"<p>{box}{Letters(40)}</p><p>one</p>", 300, null),
        ];
        TestReport.Check(WordWholeWords.Mark($"<p>{box}{Letters(40)}</p><p>one</p>", 300, run).EndsWith("<p data-whole-words=\"small\">one</p>"), "a paragraph after the one with the object, in the same block: marked by its own words");
        foreach ((string what, string html, double width, string? mark) in cases)
        {
            string marked = WordWholeWords.Mark(html, width, run);
            TestReport.Check(MarkOf(marked) == mark && Regex.Replace(marked, @" data-whole-words(=""small"")?", "") == html, $"{what}: {mark ?? "no mark"}");
        }
    }

    /// <summary>The mark is made at each drawing, so an edit cannot leave an old one: after each of 400 random edits every block's mark is right for the text it has.</summary>
    private static void RunEdits()
    {
        string path = ContextualSpacingCostTest.Write("whole-words-edits.docx", body => { for (int i = 0; i < 6; i++) body.Append($"<w:p>{(i % 2 == 0 ? Object : "")}<w:r><w:t>one two</w:t></w:r></w:p>"); });
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string tooLong = new('m', 50);
        string? Mark() => MarkOf(document.RenderBlocks(0, 1)[0].Html);
        string? before = Mark();
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, tooLong));
        string? typed = Mark();
        document.Undo();
        string? undone = Mark();
        document.Redo();
        string? redone = Mark();
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(25, 0, " "));
        string? parted = Mark();
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(25, 1, ""));
        TestReport.Check(before == "small" && typed is null && undone == "small" && redone is null && parted is not null && Mark() is null,
                         $"a word typed too long, undo, redo, a space in it, the space out: {before}, {typed ?? "none"}, {undone}, {redone ?? "none"}, {parted}, {Mark() ?? "none"}");

        var random = new Random(20261228);
        int wrong = 0, marked = 0, seen = 0;
        for (int step = 0; step < 400; step++)
        {
            int block = random.Next(document.BlockCount - 1);                  // (the last is the section's properties)
            string text = document.ParagraphText(block);
            int at = random.Next(text.Length + 1);
            switch (random.Next(6))
            {
                case 0: document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(at, 0, new string('m', random.Next(1, 40)))); break;
                case 1: document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(at, 0, " ")); break;
                case 2 when document.BlockCount < 12: document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(at, block, at, ["", ""])); break;
                case 3 when block + 2 < document.BlockCount && document.BlockCount > 3: document.ApplyParagraphEdit(block, new DocxParagraphJoinNext()); break;
                case 4: document.Undo(); break;
                case 5: document.Redo(); break;
            }
            foreach (WordDocumentBlockHtml drawn in document.RenderBlocks(0, document.BlockCount - 1))
            {
                bool hasObject = WordWholeWords.HasObject(drawn.Html);
                int longest = document.ParagraphText(drawn.BlockIndex).Split(' ').Max(word => word.Length);
                string? mark = MarkOf(drawn.Html);
                seen++;
                if (mark is not null) marked++;
                // letters of at least 10 pt: 30 never fit 160 pt, 48 never the column of 451, 8 always both
                if (mark is not null && (!hasObject || longest >= 48 || mark == "small" && longest >= 30) || mark is null && hasObject && longest <= 8) wrong++;
            }
        }
        TestReport.Check(wrong == 0 && marked > 100, $"400 random edits, undos and redos: {seen} drawings, {marked} marked, {wrong} wrong");
    }

    private static void RunCost()
    {
        foreach (bool hasObjects in new[] { false, true })
        {
            string line = string.Concat(Enumerable.Repeat("letters ", 250));
            string path = ContextualSpacingCostTest.Write($"whole-words-cost-{hasObjects}.docx", body => { for (int i = 0; i < 100; i++) body.Append($"<w:p>{(hasObjects ? Object : "")}<w:r><w:t>{line}</w:t></w:r></w:p>"); });
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            var run = new WordRunFormatting { FontSizeHalfPoints = 20 };
            string[] plain = document.RenderBlocks(0, 100).Select(block => Regex.Replace(block.Html, @" data-whole-words(=""small"")?", "")).ToArray();
            double Median(Action action)
            {
                var times = new List<double>();
                for (int i = 0; i < 300; i++) { long from = Stopwatch.GetTimestamp(); action(); times.Add(Stopwatch.GetElapsedTime(from).TotalMilliseconds); }
                return times.Skip(100).Order().ElementAt(100);
            }
            double all = Median(() => document.RenderBlocks(0, 100)), mark = Median(() => { foreach (string html in plain) WordWholeWords.Mark(html, 450, run); });
            TestReport.Check(plain.Length == 100 && plain.All(html => WordWholeWords.HasObject(html) == hasObjects), $"100 paragraphs of 2,000 letters, {(hasObjects ? "an object in each" : "no object")}: drawn in {all:0.00} ms, {mark:0.000} ms of it the mark");
        }
    }
}
