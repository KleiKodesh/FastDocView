using System.Xml.Linq;
using FastDocView.Docx;
using FastDocView.Fields;

namespace FastDocView.Tests;

/// <summary>The XML of a field put into a text (<see cref="DocxFieldWriter"/>): Word's five runs, read back by our own reader of a field's code.</summary>
public static class DocxFieldWriterTest
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    public static void Run()
    {
        TestReport.Step("The runs of a field put into a text");
        const string look = "<w:rPr><w:rtl/></w:rPr>";
        TestReport.Check(DocxFieldWriter.Complex("w:", "PAGE", "1", look) ==
            $"<w:r>{look}<w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>{look}<w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r>{look}<w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            $"<w:r>{look}<w:t>1</w:t></w:r><w:r>{look}<w:fldChar w:fldCharType=\"end\"/></w:r>", "five runs, each with the look of the text");
        XElement plain = Read("w:", DocxFieldWriter.Complex("w:", "REF a", ""));
        TestReport.Check(plain.Elements(W + "r").Count() == 4 && !plain.Descendants(W + "rPr").Any(), "no result: no result run; no look: no w:rPr");
        XElement unprefixed = Read("", DocxFieldWriter.Complex("", "SEQ Figure \\* ARABIC", "a <&> b "));
        TestReport.Check(unprefixed.Elements(W + "r").Count() == 5 && (string)unprefixed.Descendants(W + "t").Single() == "a <&> b "
            && (string?)unprefixed.Descendants(W + "t").Single().Attribute(XNamespace.Xml + "space") == "preserve", "a part whose elements have no prefix; a result with marks and a space at its end");
        foreach (string name in new[] { "Figure", "איור", "my label", "a \"quoted\" one", @"back\slash", "a=b", "רש\"י", "רש״י", "" })
        {
            string code = (string)Read("w:", DocxFieldWriter.Complex("w:", $"SEQ {DocxFieldWriter.Argument(name)} \\* ARABIC", "1")).Descendants(W + "instrText").Single();
            WordFieldInstruction read = WordFieldInstruction.Parse(code);
            TestReport.Check(read.Name == "SEQ" && read.Arguments.Count == 1 && read.Arguments[0] == name && read.GeneralFormats.SequenceEqual(["ARABIC"]), $"the argument {(name.Length == 0 ? "(empty)" : name)} is read back");
        }
        foreach ((string code, string what) in new[] { ("QUOTE \u0001", "a character XML forbids"), ("", "no code"), ("  ", "a blank code"), ("QUOTE \t a", "a tab in the code"), ("QUOTE\na", "a line break in the code"), ("PAGE\r\n", "a line break after the code") })
        {
            bool isRefused = false;
            try { DocxFieldWriter.Complex("w:", code, ""); } catch (ArgumentException) { isRefused = true; }
            TestReport.Check(isRefused, $"{what} is refused");
        }
    }

    private static XElement Read(string prefix, string runs) =>
        XElement.Parse($"<{prefix}p xmlns{(prefix.Length == 0 ? "" : ":w")}=\"{W}\">{runs}</{prefix}p>", LoadOptions.PreserveWhitespace);
}
