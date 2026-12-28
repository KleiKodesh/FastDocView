namespace FastDocView.Tests;

public static partial class DocxFidelityTest
{
    private const string Mode15 = "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat>";
    private const string Mode14 = "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"14\"/></w:compat>";

    /// <summary>Compatibility-dependent layout read from LibreOffice dmapper (see DocxCompatibilitySettings and the renderer comments).</summary>
    private static void CompatibilityLayout()
    {
        // 2. a justified line ending in a manual break is stretched, unless doNotExpandShiftReturn
        string justified = "<w:p><w:pPr><w:jc w:val=\"both\"/><w:ind w:firstLine=\"360\"/></w:pPr><w:r><w:t>one</w:t><w:br/><w:t>two</w:t></w:r></w:p>";
        string stretched = RenderAll("compat-justify", justified)[0];
        string plain = RenderAll("compat-justify-off", justified, settings: "<w:compat><w:doNotExpandShiftReturn/></w:compat>")[0];
        TestReport.Check(stretched.Contains("<span class=\"justified-lines\" style=\"display:block;text-align-last:justify\">one<br></span><span class=\"after-justified-lines\" style=\"display:block;text-indent:0\">two</span>"),
                         "justified paragraph: the line before a manual break is stretched, the last line is not");
        TestReport.Check(!plain.Contains("justified-lines") && plain.Contains("one<br>two"), "doNotExpandShiftReturn: a plain break");

        string ending = RenderAll("compat-justify-end", justified.Replace("<w:t>two</w:t>", ""))[0];
        TestReport.Check(ending.Contains("text-align-last:justify\">one<br></span><span class=\"after-justified-lines\" style=\"display:block;text-indent:0\"><br class=\"last-line\"></span></p>"), "justified paragraph that ends with a manual break: the empty line stands in the box after it");

        // a paragraph that ends with a manual break has an empty line after it, as high as its mark (WordLastLineHtml), in the break's run where that is as high
        string last = RenderAll("compat-last-line", "<w:p><w:r><w:t>one</w:t><w:br/></w:r></w:p>" + "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>one</w:t><w:br/></w:r></w:p>"
            + "<w:p><w:pPr><w:rPr><w:sz w:val=\"60\"/></w:rPr></w:pPr><w:r><w:t>one</w:t><w:br/></w:r></w:p>" + "<w:p><w:r><w:t>one</w:t><w:br/></w:r><w:r><w:t>two</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t>one</w:t><w:br/></w:r><w:del w:id=\"1\" w:author=\"a\"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>")
            .Aggregate((one, two) => one + "\n" + two);
        string[] lines = last.Split('\n');
        TestReport.Check(lines[0].Contains("one<br><br class=\"last-line\"></p>") && lines[1].Contains("one<br><br class=\"last-line\"></span></p>"), "a manual break that ends the paragraph: an empty line in its run (" + lines[1] + ")");
        TestReport.Check(System.Text.RegularExpressions.Regex.IsMatch(lines[2], "<br></span><span class=\"mark-line\" style=\"line-height:[^\"]*font-size:30pt;\"><br class=\"last-line\"></span></p>"), "the empty line of a mark of another size: outside the run, as high as the mark (" + lines[2] + ")");
        TestReport.Check(!lines[3].Contains("last-line") && lines[4].Contains("last-line"), "text after the break: no line more; deleted text after it is none");
        // the same in a tracked insertion, a content control and a field; after a field and a link the line stands outside, where the text typed there does
        const string Ending = "<w:r><w:t>one</w:t><w:br/></w:r>", InRun = "one<br><br class=\"last-line\"></p>";
        string Around(string open, string close) => $"<w:p>{open}{Ending}{close}</w:p>";
        List<string> around = RenderAll("compat-last-line-around", Around("<w:ins w:id=\"1\" w:author=\"a\">", "</w:ins>") + Around("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>")
            + Around("<w:ins w:id=\"2\" w:author=\"a\"><w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt></w:ins>") + Around("<w:bookmarkStart w:id=\"3\" w:name=\"place\"/>", "<w:bookmarkEnd w:id=\"3\"/>")
            + Around("<w:fldSimple w:instr=\" QUOTE x \">", "</w:fldSimple>")
            + Around("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> QUOTE x </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")
            + Around("<w:hyperlink w:anchor=\"place\">", "</w:hyperlink>"));
        for (int i = 0; i < 4; i++) TestReport.Check(WithoutPlaces(around[i]).Contains(InRun), "the empty last line inside an insertion, a content control, both, a bookmark: in the break's run (" + around[i] + ")");
        for (int i = 4; i < 7; i++) TestReport.Check(System.Text.RegularExpressions.Regex.IsMatch(around[i], "</(span|a)><span class=\"mark-line\"[^>]*><br class=\"last-line\"></span></p>$"), "the empty last line after a field, a link: outside it (" + around[i] + ")");

        // 3. autospacing: 280 twips (14pt), 100 (5pt) with doNotUseHTMLParagraphAutoSpacing; none before the document's first paragraph
        string auto = "<w:p><w:pPr><w:spacing w:before=\"0\" w:beforeAutospacing=\"1\" w:after=\"0\" w:afterAutospacing=\"1\"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>";
        List<string> automatic = RenderAll("compat-autospacing", auto + auto);
        List<string> small = RenderAll("compat-autospacing-html", auto + auto, settings: "<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>");
        TestReport.Check(!automatic[0].Contains("margin-top") && automatic[0].Contains("margin-bottom:14pt") && automatic[1].Contains("margin-top:14pt"), "autospacing: 14pt, none before the first paragraph");
        TestReport.Check(small[0].Contains("margin-top:5pt") && small[1].Contains("margin-bottom:5pt"), "doNotUseHTMLParagraphAutoSpacing: 5pt and no adjustments");

        // 4. mode 15: a paragraph that starts with a page break has no space before
        string broken = "<w:p><w:pPr><w:spacing w:before=\"240\"/></w:pPr><w:r><w:br w:type=\"page\"/><w:t>after</w:t></w:r></w:p>";
        TestReport.Check(!RenderAll("compat-break-15", broken, settings: Mode15)[0].Contains("margin-top") && RenderAll("compat-break-14", broken, settings: Mode14)[0].Contains("margin-top:12pt"),
                         "mode 15: no space before a paragraph that starts with a page break (mode 14 keeps it)");

        // 5. mode 11-14 (stated): trailing spaces of a table-cell paragraph are removed
        string cell = "<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t xml:space=\"preserve\">right   </w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        TestReport.Check(RenderAll("compat-cell-14", cell, settings: Mode14)[0].Contains(">right</p>") && RenderAll("compat-cell-15", cell, settings: Mode15)[0].Contains(">right   </p>"),
                         "mode 14: trailing spaces in a table cell are removed (mode 15 keeps them)");
    }
}
