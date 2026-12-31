using FastDocView.Docx;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// What an edit leaves of a run whose text it takes away, and the look of what is typed there: Word's answers (scripts/word-emptied-runs-probe.ps1, 16.0.17932).
/// Before the word 12 pt, the word 20, after it 14, the mark 11 or 30: the size of a letter tells where its look comes from.
/// </summary>
public static class DocxEmptiedRunsTest
{
    private static string Size(int points) => $"<w:rPr><w:sz w:val=\"{2 * points}\"/></w:rPr>";
    private static string R(string text, int points) => $"<w:r>{Size(points)}<w:t>{text}</w:t></w:r>";
    private static string P(string runs, int mark = 11) => $"<w:p><w:pPr>{Size(mark)}</w:pPr>{runs}</w:p>";
    private static readonly string Big = R("BIG", 20), Ab = R("ab", 12), Cd = R("cd", 14);
    private static readonly (string Where, string Xml, int At, string Left, int Typed)[] Places = [
        ("start", P(Big + Cd), 0, P(Cd), 14), ("middle", P(Ab + Big + Cd), 2, P(Ab + Cd), 12), ("end", P(Ab + Big), 2, P(Ab), 12), ("alone", P(Big), 0, P(""), 11), ("alone, mark 30", P(Big, 30), 0, P("", 30), 30)];

    /// <summary>The paragraphs as [mark]text(size)..., neighbours of one size together. <paramref name="isText"/>: without the run an Enter gives a half with no text.</summary>
    private static string Shown(IEnumerable<string> paragraphs, bool isText = false) => string.Join(" / ", paragraphs.Select(xml => Regex.Replace(string.Concat(Regex.Matches(xml, "<w:r>(?:<w:rPr>.*?<w:sz w:val=\"(\\d+)\"/>.*?</w:rPr>)?(?:<w:t[^>]*>([^<]*)</w:t>)?</w:r>")
        .Where(run => !isText || run.Groups[2].Length > 0).Select(run => $"{run.Groups[2].Value}({(run.Groups[1].Success ? int.Parse(run.Groups[1].Value) / 2 : 0)})")), @"\((\d+)\)(?=[^()]+\(\1\))", "")));

    private static void Is(string made, string expected, string what) => TestReport.Check(made == expected, what + (made == expected ? "" : $": {made}, expected {expected}"));

    public static void Run()
    {
        TestReport.Step("Runs a deletion empties");
        static string Delete(string xml, int at, int length) => DocxParagraphEditor.ReplaceTextDeletingNotes(xml, at, length, "");
        foreach ((string where, string xml, int at, string left, int typed) in Places)
        {
            Is(Delete(xml, at, 3), left, $"{where}: a selected word deleted");
            Is(Delete(Delete(Delete(xml, at + 2, 1), at + 1, 1), at, 1), left, $"{where}: by Backspace, letter by letter");
            Is(Delete(Delete(Delete(xml, at, 1), at, 1), at, 1), left, $"{where}: by Delete, letter by letter");
            string withLetter = DocxParagraphEditor.ReplaceText(left, at, 0, "x");
            TestReport.Check(Regex.IsMatch(Shown([withLetter]), $@"x[a-z]*\({typed}\)"), $"{where}: a letter typed then has {typed} pt: {Shown([withLetter])}");
            string before = where is "middle" or "end" ? "ab(12)" : "", after = where is "start" or "middle" ? "cd(14)" : "";
            string Over(params string[] lines) => Shown(DocxParagraphEditor.ReplaceRange([xml], at, at + 3, lines));
            Is(Over("new"), $"{before}new(20){after}", $"{where}: typed over");
            Is(Over("n1", "n2"), $"{before}n1(20) / n2(20){after}", $"{where}: two lines over it");
            Is(Over("n1", "n2", "n3"), $"{before}n1(20) / n2(20) / n3(20){after}", $"{where}: three lines over it");
            Is(Shown(DocxParagraphEditor.ReplaceRange([xml], at, at + 3, ["", "n2"]), isText: true), $"{before} / n2(20){after}", $"{where}: an empty line and one more over it");
            Is(Shown(DocxParagraphEditor.ReplaceRange([xml], at, at + 3, ["", ""]), isText: true), $"{before} / {after}", $"{where}: Enter over it");
            Is(DocxParagraphEditor.ReplaceEach(xml, [(at, at + 3, "")]), left, $"{where}: replaced with nothing");
        }
        string[] two = [P(Ab + Big), P(R("TOP", 16) + Cd)], whole = [P(Big), P(R("TOP", 16), 30)];
        string Range(string[] paragraphs, int from, int to, params string[] lines) => Shown(DocxParagraphEditor.ReplaceRange(paragraphs, from, to, lines));
        Is(Range(two, 2, 3, ""), "ab(12)cd(14)", "over two paragraphs, the end of one and the start of the next");
        Is(Range(two, 2, 3, "new"), "ab(12)new(20)cd(14)", "typed over them");
        Is(Range(two, 3, 1, "new"), "ab(12)Bnew(20)OP(16)cd(14)", "typed over a part of each");
        Is(Range(two, 5, 1, "new"), "ab(12)BIG(20)newOP(16)cd(14)", "typed over from the end of the first: the look of the next one's");
        Is(Range([two[0], P(R("mid", 18)), two[1]], 5, 1, "new"), "ab(12)BIG(20)new(18)OP(16)cd(14)", "from the end of the first over one between");
        Is(Range(whole, 0, 1, "new"), "new(20)OP(16)", "typed over all of the first and a part of the next");
        Is(Range(whole, 0, 3, ""), "", "all of both deleted: no run stays");
        // the first one's properties, the last one's mark (scripts/word-emptied-runs-probe.ps1; docedt.cxx sw_JoinText)
        const string center = "<w:jc w:val=\"center\"/>", inserted = "<w:ins w:id=\"1\" w:author=\"a\"/>";
        string First(string look) => $"<w:p><w:pPr>{center}{look}</w:pPr></w:p>";
        string[] centered = [$"<w:p><w:pPr>{center}{Size(11)}</w:pPr>{Big}</w:p>", whole[1]];
        Is(DocxParagraphEditor.ReplaceRange(centered, 0, 3, [""])[0], First(Size(30)), "all of both deleted: the first one's properties, the last one's mark");
        Is(DocxParagraphEditor.ReplaceRange([centered[0], P(R("mid", 18), 25), whole[1]], 0, 3, [""])[0], First(Size(30)), "the same over one between");
        Is(Shown(DocxParagraphEditor.ReplaceRange(centered, 0, 3, ["new"])), "new(20)", "typed over all of both: the look of the first letter");
        Is(DocxParagraphEditor.Join(First(Size(11)), P("", 30)), First(Size(30)), "two empty paragraphs joined: the same");
        Is(DocxParagraphEditor.Join(First(Size(11)), "<w:p/>"), $"<w:p><w:pPr>{center}</w:pPr></w:p>", "the last one's mark without a look");
        Is(DocxParagraphEditor.Join(First("<w:rPr>" + inserted + Size(11).Substring(7)), P("", 30)), First(Size(30)), "the first one's end was inserted in tracked changes: gone with it");
        Is(DocxParagraphEditor.ReplaceRange(centered, 0, 2, [""])[0], P(R("P", 16), 30), "something of the last left: all its own");
        Is(DocxParagraphEditor.ReplaceRange(centered, 1, 3, [""])[0], centered[0].Replace("BIG", "B"), "something of the first left: all its own");
        Is(Shown([DocxParagraphEditor.ReplaceText(P(Ab + Big + Cd), 2, 5, "new")]), "ab(12)new(20)", "typed over the word and the text after it");
        // beside the text
        string marked = P(Ab + "<w:bookmarkStart w:id=\"1\" w:name=\"b\"/>" + Big + "<w:bookmarkEnd w:id=\"1\"/>" + Cd);
        Is(Delete(marked, 2, 1 + 2), marked.Replace(Big, ""), "a bookmark around it");
        string comment = "<w:commentRangeStart w:id=\"0\"/>{0}<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>";
        TestReport.Check(!Delete(P(Ab + string.Format(comment, Big) + Cd), 2, 3).Contains(Size(20)), "a comment on it");
        string note = $"<w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/><w:sz w:val=\"40\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>";
        Is(Delete(P(Ab + Big + note + Cd), 2, 3), P(Ab + note + Cd), "a note's mark after it stays");
        const string link = "<w:hyperlink w:anchor=\"b\">{0}</w:hyperlink>";
        Is(Delete(P(Ab + string.Format(link, Big) + Cd), 2, 3), P(Ab + Cd), "a link on it goes");
        Is(Delete(P(string.Format(link, Big)), 0, 3), P(""), "a link on it, alone");
        Is(Delete(P(string.Format(link, Big + Cd)), 0, 3), P(string.Format(link, Cd)), "a part of a link");
        // what a file already has and no edit empties stays
        string held = P(Ab + $"<w:r>{Size(20)}</w:r>" + Cd);
        Is(Delete(held, 3, 1), held.Replace("cd", "c"), "an empty run the file has stays");
        Is(Delete(P(Ab + $"<w:r>{Size(20)}<w:lastRenderedPageBreak/><w:t>BIG</w:t></w:r>" + Cd), 2, 3), P(Ab + Cd), "a layout hint does not keep it");
        // in a document: undo gives it back, redo takes it, byte for byte; a range over paragraphs between
        string path = DocxFormatEditTest.WritePackage("emptied-runs-v1.docx", "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>",
            string.Concat(Places.Select(place => place.Xml)) + P(Ab + Big) + P("") + P(R("mid", 18)) + P(R("TOP", 16)));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path);
        document.ScanAhead(int.MaxValue);
        for (int i = 0; i < Places.Length; i++)
        {
            string was = document.BlockXml(i);
            document.ApplyParagraphEdit(i, new DocxParagraphReplaceText(Places[i].At, 3, ""));
            string made = document.BlockXml(i);
            document.Undo();
            string undone = document.BlockXml(i);
            document.Redo();
            TestReport.Check(Shown([made]) == Shown([Places[i].Left]) && undone == was && document.BlockXml(i) == made, $"{Places[i].Where}: undo and redo in a document");
        }
        document.ApplyParagraphEdit(5, new DocxParagraphReplaceRange(5, 8, 1, ["new"]));
        Is(Shown([document.BlockXml(5)]), "ab(12)BIG(20)new(18)OP(16)", "in a document, from a paragraph's end over an empty one and one between");
        // the same by a replacement over paragraphs' ends
        string all = DocxFormatEditTest.WritePackage("emptied-replaced-v1.docx", "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>",
            string.Concat(centered) + P(Ab) + string.Concat(centered) + P(Ab));
        using DocxWindowedDocument replaced = DocxWindowedDocument.Open(all);
        replaced.ScanAhead(int.MaxValue);
        foreach ((string source, string with, string first, string what) in new[] {
            (@"BIG\nTOP", "", First(Size(30)), "a replacement with nothing takes all of both: the first one's properties, the last one's mark"),
            (@"BIG\nTO", "", P(R("P", 16), 30), "something of the last left: all its own"),
            (@"IG\nTOP", "", centered[0].Replace("BIG", "B"), "something of the first left: all its own") })
        {
            string before = string.Concat(Enumerable.Range(0, replaced.BlockCount).Select(replaced.BlockXml));
            replaced.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, replaced.BlockCount - 1, int.MaxValue, new DocxExpressionFind(source, true, false), new DocxReplaceText(with, true, false)));
            Is(replaced.BlockXml(0) + replaced.BlockXml(2), first + first, what);
            replaced.Undo();
            TestReport.Check(string.Concat(Enumerable.Range(0, replaced.BlockCount).Select(replaced.BlockXml)) == before, "and undone");
        }
    }
}
