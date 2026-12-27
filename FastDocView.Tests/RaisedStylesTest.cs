using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A paragraph style that raises or lowers its text (superscript, subscript, w:position): the paragraph's element keeps its real size and
/// line, the runs and the list number are raised. On the element the line-height 0 of a raised run left the lines no height, and they were
/// all drawn at one place. Files: test-data/raised-styles (make-raised-styles.py; .doc and .odt saved by LibreOffice 24.2).
/// </summary>
public static class RaisedStylesTest
{
    private const string Super = "<span style=\"vertical-align:super;font-size:58%;line-height:0;\">", Sub = "<span style=\"vertical-align:sub;font-size:58%;line-height:0;\">";

    public static void Run()
    {
        TestReport.Step("Paragraph styles that raise or lower their text");
        string folder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "raised-styles"));
        // (LibreOffice's import makes a raised w:position of a style an automatic superscript, DomainMapper.cxx LN_EG_RPrBase_position, and saves that)
        foreach ((string file, string raised, string lowered) in new[] { ("raised-styles-v2.docx", "<span style=\"vertical-align:6pt;\">", "<span style=\"vertical-align:-3pt;\">"),
                                                                         ("raised-styles-v2.doc", Super, "<span style=\"vertical-align:-3pt;\">"), ("raised-styles-v2.odt", Super, Sub.Replace("58%", "100%")) })
        {
            using var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles"));
            string id = set.Open(Path.Combine(folder, file), WordIndexMode.InMemory, null, default);
            string[] html = set.Use(id, document => { document.ScanAhead(int.MaxValue); return document.RenderBlocks(0, 16).Select(block => block.Html).ToArray(); });
            void Is(int block, string content, string what) => TestReport.Check(Regex.Replace(html[block], "^<p [^>]*>|</p>$|(word\\d+ ?)+", "") == content, $"{file}: {what}: {html[block]}");
            string[] tags = html.Select(block => Regex.Match(block, "^<p [^>]*>").Value).ToArray();
            TestReport.Check(tags.All(tag => tag.Contains("font-size:12pt;") && !tag.Contains("vertical-align")) && tags.Where((_, block) => block != 9).All(tag => !tag.Contains("line-height:0")), $"{file}: every paragraph has its size and its line");
            Is(0, "Ordinary ", "an ordinary paragraph has no span");
            Is(1, $"{Super}Super </span>", "superscript by the style");
            Is(2, $"{Sub}Sub </span>", "subscript by the style");
            Is(3, $"{raised}Raised </span>", "raised by the style");
            Is(4, $"{lowered}Lowered </span>", "lowered by the style");
            // LibreOffice builds the number's font from the paragraph's (txtfld.cxx SwTextFormatter::NewNumberPortion)
            Is(5, "<span class=\"list-marker\" style=\"vertical-align:super;font-size:58%;line-height:0;min-width:18pt;\"><span style=\"padding-inline-end:0.25em\">1.</span></span>" + $"{Super}Number </span>", "the list number is raised too");
            Is(6, "", "an empty paragraph");
            Is(7, $"Off here{Super} Again </span>", "a run that is not raised in a raised style");
            Is(8, $"Direct {Super}up </span>", "a raised run in an ordinary paragraph");
            // a line of raised runs alone is as high as the run would be unraised, whatever stands in another face or size beside it or on the mark
            Is(9, file.EndsWith(".odt") ? $"<span style=\"font-family:'Liberation Sans';\">Face </span>{Super}</span>"
                : $"<span style=\"line-height:1.1499;font-family:'Liberation Sans';\">Face </span><span style=\"line-height:1.1499;\">{Super}</span></span>", "a run of another face");
            TestReport.Check(html[10].Contains($"{Super}Mark word0"), $"{file}: a mark of another size: {html[10]}");
            Is(11, "<span class=\"list-marker\" style=\"min-width:18pt;\"><span style=\"padding-inline-end:0.25em\">1.</span></span>" + $"{Super}Level </span>", "a level that sets its number on the baseline");
            TestReport.Check(tags[12].Contains("line-height:12pt") && tags[13].Contains("line-height:12pt") && new[] { html[12], html[13] }.All(block => Regex.IsMatch(block, "<span style=\"[^\"]*line-height:0;")),
                             $"{file}: exact lines stay as high as they are: {html[12]}");
            // (.docx: the runs of the ruby themselves, base and guide; the others hold the ruby in the raised run)
            TestReport.Check(file.EndsWith(".docx") ? html[14].Contains($"<ruby>{Super}base</span><rt style=\"font-size:6pt;\">{Super}gd</span></rt></ruby>") : Regex.Matches(html[14], "vertical-align").Count == 2, $"{file}: a ruby is raised once: {html[14]}");
            TestReport.Check(html[15].Contains(Super + "<span class=\"field-page-placeholder\""), $"{file}: a page number is raised: {html[15]}");
        }

        // text:span in text:span: raised once, and what is set back stands on the baseline
        string nested = Path.Combine(TestReport.OutputDirectory, "raised-styles-spans-v3.fodt");
        File.WriteAllText(nested, """
            <?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:styles><style:style style:name="Up" style:family="paragraph"><style:text-properties fo:font-size="12pt" style:text-position="super 58%"/></style:style><style:style style:name="Bold" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="Line" style:family="text"><style:text-properties style:text-underline-style="solid"/></style:style><style:style style:name="Off" style:family="text"><style:text-properties style:text-position="0% 100%"/></style:style><style:style style:name="Raise" style:family="text"><style:text-properties style:text-position="super 58%"/></style:style><style:style style:name="Lower" style:family="text"><style:text-properties style:text-position="sub 58%"/></style:style><style:style style:name="Huge" style:family="text"><style:text-properties fo:font-size="60pt" style:text-position="super 58%"/></style:style></office:styles><office:body><office:text><text:p text:style-name="Up"><text:span text:style-name="Line">u</text:span>a<text:span><text:span>b</text:span></text:span><text:span text:style-name="Bold">c<text:span text:style-name="Off">d</text:span></text:span></text:p><text:p>x<text:span text:style-name="Huge"><text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>n</text:p></text:note-body></text:note></text:span></text:p><text:p><text:span text:style-name="Raise">u<text:span text:style-name="Off">o</text:span><text:span text:style-name="Lower">l</text:span></text:span></text:p></office:text></office:body></office:document>
            """.Trim());
        using (var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles")))
        {
            string html = set.Use(set.Open(nested, WordIndexMode.InMemory, null, default), document => { document.ScanAhead(int.MaxValue); return document.RenderBlocks(0, 1)[0].Html + "\n" + document.RenderBlocks(2, 1)[0].Html + "\n" + document.RenderBlocks(1, 1)[0].Html; });
            TestReport.Check(Regex.IsMatch(html, "x<span style=\"line-height:0;font-size:60pt;\"><sup class=\"note-reference\"[^>]*>1</sup></span></p>$"), "a span with only a note's number adds no line: " + html);
            TestReport.Check(html.Split('\n')[1].EndsWith($"{Super}u</span>o{Sub}l</span></p>"), "in a raised span one on the baseline and a lowered one stand there: " + html);
            html = html.Split('\n')[0];
            TestReport.Check(html.EndsWith($"{Super.Replace("\"vertical", "\"text-decoration:underline;vertical")}u</span>{Super}a</span>{Super}b</span><span style=\"font-weight:bold;\">{Super}c</span>d</span></p>"), "text:span in text:span, a line under raised text with it: " + html);
        }

        // runs raised by themselves where each run has its own line (no strut): a span as the run would stand unraised gives a line of raised text alone its height, 18.4 / 9.2 /
        // 13.8 pt for 16 / 8 / 12 pt as LibreOffice's PDF of the file, and leaves a line that also holds other text as high as it was
        foreach (string file in new[] { "raised-runs-v2.docx", "raised-runs-v2.doc", "raised-runs-v2.rtf" })
        {
            using var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles"));
            string[] html = set.Use(set.Open(Path.Combine(folder, file), WordIndexMode.InMemory, null, default), document => { document.ScanAhead(int.MaxValue); return document.RenderBlocks(0, 10).Select(block => block.Html).ToArray(); });
            void Is(int block, bool hasStrut, string content, string what) => TestReport.Check(Regex.Replace(html[block], "^<p [^>]*>|</p>$|(word\\d+ ?)+", "") == content
                && Regex.Match(html[block], "^<p [^>]*>").Value.Contains("line-height:0;") != hasStrut, $"{file}: {what}: {html[block]}");
            static string Line(string look, string text) => $"<span style=\"line-height:1.1499;{look}\">{text}</span>";
            static string Raised(string text, string shift = "super") => $"<span style=\"vertical-align:{shift};font-size:58%;line-height:0;\">{text}</span>";
            const string Sans = "font-family:'Liberation Sans';";
            Is(0, true, "Same " + Raised(""), "the paragraph's own size and face: its strut is the line, no span more");
            Is(1, false, Line("font-size:16pt;", "Larger ") + Line("font-size:16pt;", Raised("up ")) + Line("font-size:16pt;", " on"), "a larger run");
            Is(2, false, Line("font-size:8pt;", "Smaller ") + Line("font-size:8pt;", Raised("up")) + Line("font-size:8pt;", " "), "a smaller run");
            Is(3, false, Line(Sans, "Face ") + Line(Sans, Raised("down ", "sub")) + Line(Sans, " on"), "a run of another face");
            Is(4, false, Line("font-size:8pt;", Raised("All ")), "all of it raised, another size than the mark's");
            Is(5, false, Line("font-size:16pt;", "Space") + $"<span style=\"font-size:8pt;\">{Raised(" ")}</span>" + Line("font-size:16pt;", "on"), "white space sets no line");
            // blank lines, 18.4 pt each as in LibreOffice: a line break has its run's line
            foreach (int block in new[] { 6, 7 })
                TestReport.Check(Regex.Matches(html[block], "<br>").Count == 2 && Regex.IsMatch(html[block], "(<br>(</span>)*<span style=\"line-height:1.1499;font-size:16pt;\">(<span style=\"vertical-align:super;[^>]*>)?|<span style=\"line-height:1.1499;font-size:16pt;\"><span style=\"vertical-align:super;[^>]*>(one)?<br>)<br>"),
                                 $"{file}: a blank line in raised text has its run's line: {html[block]}");
            Is(8, false, Line("font-size:8pt;", "Blank ") + $"<span style=\"font-size:8pt;\">{Raised(" ")}</span>" + Line("font-size:8pt;", ""), "raised white space sets no line");
            TestReport.Check(Regex.IsMatch(html[9], "<span style=\"line-height:[\\d.]+;font-size:16pt;[^\"]*\"><span style=\"vertical-align:super;font-size:58%;line-height:0;"), $"{file}: a raised symbol has its line: {html[9]}");
        }

        // .docx: a break of raised text in an insertion and one beside it each have the line of their run; a paragraph of many raised runs is drawn in the time of its runs
        string tracked = Path.Combine(TestReport.OutputDirectory, "raised-breaks-v1.docx");
        const string Up = "<w:rPr><w:sz w:val=\"32\"/><w:vertAlign w:val=\"superscript\"/></w:rPr>", Plain = "<w:rPr><w:sz w:val=\"32\"/></w:rPr>";
        string Verses(int count) => "<w:p>" + string.Concat(Enumerable.Range(0, count).Select(i => $"<w:r>{Plain}<w:t>w</w:t></w:r><w:r>{Up}<w:t>1</w:t></w:r>")) + "</w:p>";
        DocxNoteEditTest.WritePackage(tracked, $"<w:p><w:r>{Plain}<w:t>a</w:t></w:r><w:ins w:id=\"1\" w:author=\"x\"><w:r>{Up}<w:br/></w:r></w:ins><w:r>{Up}<w:br/></w:r><w:r>{Plain}<w:t>b</w:t></w:r></w:p>" + Verses(2000) + Verses(16000));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(tracked, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            string html = document.RenderBlocks(0, 1)[0].Html;
            TestReport.Check(Regex.Matches(html, "<span style=\"line-height:[\\d.]+;font-size:16pt;[^\"]*\"><span style=\"vertical-align:super;[^>]*><br>").Count == 2, "a break in an insertion and one beside it are each as high as their run: " + html);
            double Time(int block) { document.RenderBlocks(block, 1); var watch = System.Diagnostics.Stopwatch.StartNew(); document.RenderBlocks(block, 1); return watch.Elapsed.TotalMilliseconds; }
            double small = Math.Min(Time(1), Time(1)), large = Math.Min(Time(2), Time(2));
            TestReport.Check(large < small * 40 + 50, $"8 times the raised runs, not 64 times the work: {small:0.0} ms, {large:0.0} ms");
        }

        // .docx: a space of its own between raised words is raised with them; a raised link of a field leaves nothing of the field's characters; an initial fills its frame, raised or not
        string pieces = Path.Combine(TestReport.OutputDirectory, "raised-pieces-v1.docx");
        const string Raise = "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>";
        static string Raised12(string content) => $"<w:r>{Raise}{content}</w:r>";
        DocxNoteEditTest.WritePackage(pieces, "<w:p><w:r><w:t>A</w:t></w:r>" + Raised12("<w:t>a</w:t>") + Raised12("<w:t xml:space=\"preserve\"> </w:t>") + Raised12("<w:t>b</w:t>") + "</w:p>"
            + $"<w:p><w:r><w:rPr><w:sz w:val=\"16\"/></w:rPr><w:t>A</w:t></w:r>" + Raised12("<w:fldChar w:fldCharType=\"begin\"/>") + Raised12("<w:instrText xml:space=\"preserve\"> HYPERLINK \"http://x.com/\" </w:instrText>")
            + Raised12("<w:fldChar w:fldCharType=\"separate\"/>") + "<w:r><w:rPr><w:sz w:val=\"16\"/><w:vertAlign w:val=\"superscript\"/></w:rPr><w:t>up</w:t></w:r>" + Raised12("<w:fldChar w:fldCharType=\"end\"/>") + "</w:p>"
            + $"<w:p><w:pPr><w:spacing w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"32\"/></w:rPr><w:t>A</w:t></w:r><w:r>{Raise.Replace("<w:vertAlign", "<w:sz w:val=\"60\"/><w:vertAlign")}<w:t xml:space=\"preserve\"> </w:t></w:r><w:r><w:rPr><w:sz w:val=\"32\"/></w:rPr><w:t>B</w:t></w:r></w:p>"
            + "<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap=\"drop\" w:lines=\"2\" w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"text\"/></w:pPr>" + Raised12("<w:t>D</w:t>") + "</w:p><w:p><w:r><w:t>rop</w:t></w:r></w:p>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(pieces, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            string[] html = document.RenderBlocks(0, 5).Select(block => block.Html).ToArray();
            TestReport.Check(html[0].EndsWith($"A{Super}a</span>{Super} </span>{Super}b</span></p>"), "a space between raised words is raised with them: " + html[0]);
            TestReport.Check(Regex.Matches(html[1], "<span").Count == 3 && Regex.Matches(html[1], "<a ").Count == 1, "a raised link: its text's spans alone: " + html[1]);
            TestReport.Check(html[2].Contains("font-size:17.4pt;line-height:0;") && !html[2].Contains("font-size:30pt"), "a raised space larger than its line leaves an exact line as it is: " + html[2]);
            string initial = html.First(block => block.Contains("drop-cap"));
            TestReport.Check(!initial.Contains("vertical-align") && !initial.Contains("58%"), "a raised initial has its full size: " + initial);
        }

        // .rtf: a note starts from the defaults, not from the raised heading its mark stands in; after it the heading goes on as it was
        string noted = Path.Combine(TestReport.OutputDirectory, "raised-note-v1.rtf");
        File.WriteAllText(noted, @"{\rtf1\ansi\deff0{\fonttbl{\f0 Liberation Serif;}{\f1 Liberation Sans;}}\pard\plain\qc\f1\b\fs36 Heading{\super $a{\footnote $\pard\plain\fs20  note}b}c\par}");
        using (var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles")))
        {
            (string heading, string note) = set.Use(set.Open(noted, WordIndexMode.InMemory, null, default), document =>
                { document.ScanAhead(int.MaxValue); return (document.RenderBlocks(0, 1)[0].Html, document.RenderNotesForDisplay(0, 10).Single().Html); });
            TestReport.Check(note.Contains("$") && !note.Contains("vertical-align") && !note.Contains("18pt") && !note.Contains("bold") && !note.Contains("center"), "an .rtf note's typed mark is not as large and raised as its heading: " + note);
            TestReport.Check(heading.Contains("center") && Regex.Matches(heading, "vertical-align:super").Count >= 2 && Regex.IsMatch(heading, "font-size:18pt[^>]*>c<"), "the heading after the note is as before it: " + heading);
        }

        // ... and its number has the Hebrew size (\afs) in a right-to-left paragraph
        string hebrew = Path.Combine(TestReport.OutputDirectory, "raised-note-hebrew-v1.rtf");
        File.WriteAllText(hebrew, @"{\rtf1\ansi\deff0{\fonttbl{\f0 Liberation Serif;}}\pard\plain\rtlpar{\rtlch\afs40\ltrch\fs24 \u1488?{\footnote \pard\plain n}}\par}");
        using (var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles")))
        {
            string html = set.Use(set.Open(hebrew, WordIndexMode.InMemory, null, default), document => { document.ScanAhead(int.MaxValue); return document.RenderBlocks(0, 1)[0].Html; });
            TestReport.Check(Regex.IsMatch(html, "font-size:20pt;[^>]*><sup class=\"note-reference"), "a note's number after Hebrew text has its size: " + html);
        }

        // .rtf: a break beside text takes the line it stands in (LibreOffice porrst.cxx SwBreakPortion::Format), on a blank line it is as high as its run, in Hebrew by \afs
        string broken = Path.Combine(TestReport.OutputDirectory, "raised-breaks-v1.rtf");
        File.WriteAllText(broken, @"{\rtf1\ansi\deff0{\fonttbl{\f0 Liberation Serif;}}\pard\plain{\fs16 one}\line{\fs16 two}\line\line{\fs16 three}\par\pard\plain\rtlpar{\ltrch\fs24\rtlch\afs40 \u1488?\line\line \u1489?}\par\pard\plain{\fs16 a}\line{\v hidden}\line{\fs16 b}\par}");
        using (var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles")))
        {
            string[] html = set.Use(set.Open(broken, WordIndexMode.InMemory, null, default), document => { document.ScanAhead(int.MaxValue); return document.RenderBlocks(0, 3).Select(block => block.Html).ToArray(); });
            TestReport.Check(html[0].Contains("one</span><br><span") && Regex.IsMatch(html[0], "two</span><br><span style=\"line-height:1.1499;(font-size:12pt;)?\"><br></span>"), "one break takes its line, the next ends a blank one: " + html[0]);
            TestReport.Check(html[2].Contains("<br><span style=\"line-height:1.1499;\"><br></span>") || Regex.IsMatch(html[2], "<br><span [^>]*>.*?</span><span style=\"line-height:1.1499;(font-size:12pt;)?\"><br></span>"), "hidden text leaves a line blank: " + html[2]);
            TestReport.Check(Regex.IsMatch(html[1], "<br><span style=\"line-height:1.1499;font-size:20pt;[^\"]*\"><br></span>"), "a blank Hebrew line by the Hebrew size: " + html[1]);
        }

        string copy = Path.Combine(TestReport.OutputDirectory, "raised-styles-typing-v1.docx");
        File.Copy(Path.Combine(folder, "raised-styles-v2.docx"), copy, overwrite: true);
        using DocxWindowedDocument typed = DocxWindowedDocument.Open(copy, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        typed.ScanAhead(int.MaxValue);
        string before = typed.BlockXml(1);
        typed.ApplyParagraphEdit(1, new DocxParagraphReplaceText(5, 0, "X"));
        TestReport.Check(typed.BlockXml(1) == before.Replace(">Super ", ">SuperX "), "a letter typed in a raised style writes no property: " + typed.BlockXml(1));
        TestReport.Check(typed.RenderBlocks(1, 1)[0].Html.Contains(Super + "SuperX "), "and is drawn raised");
    }
}
