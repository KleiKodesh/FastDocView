using System.Text;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// WordDocumentXml.LoadUntilFirstError — what LibreOffice keeps from a malformed .docx part in repair
/// mode (libxml2 without XML_PARSE_RECOVER: every SAX event before the first fatal error, none after)
/// — one case per error class, plus the scanners' &lt;!DOCTYPE&gt; skipping.
/// </summary>
public static class MalformedXmlRecoveryTest
{
    public static void Run()
    {
        TestReport.Step("Malformed XML: content before the first error is kept (LibreOffice repair mode)");

        // mismatched end tag (math-malformed_xml.docx): "a" is delivered, the error stops everything after it
        XElement? mismatched = Load("<r><t>+</t><t>a</sPre></r><after/>");
        TestReport.Check(mismatched is not null && mismatched.Elements("t").Select(t => t.Value).SequenceEqual(["+", "a"]) && !mismatched.Descendants("after").Any(),
                         $"mismatched end tag: text before it kept, nothing after — {mismatched}");

        // duplicate attribute (tdf165348): the element with the error is not delivered (libxml2 errs in xmlParseStartTag2 before startElementNs)
        XElement? duplicate = Load("<p><pPr><before/><jc val=\"center\" val=\"center\"/></pPr><r><t>test</t></r></p>");
        TestReport.Check(duplicate is not null && duplicate.Element("pPr")?.Element("before") is not null && !duplicate.Descendants("jc").Any() && !duplicate.Descendants("r").Any(),
                         $"duplicate attribute: its element and everything after are dropped — {duplicate}");

        // undeclared entity (ExternalEntityInText.docx): never resolved; nothing after the reference
        XElement? entity = Load("<p><t>site: &quot;&testent;&quot;</t><t>after</t></p>");
        TestReport.Check(entity is not null && !entity.Value.Contains("after") && entity.Element("t") is not null,
                         $"undeclared entity: not resolved, nothing after it — {entity}");

        // unclosed elements at end of input: closed where the input ends
        XElement? unclosed = Load("<p><r><t>abc");
        TestReport.Check(unclosed?.Element("r")?.Element("t")?.Value == "abc", $"unclosed at end: elements closed, text kept — {unclosed}");

        // garbage byte (a control character is not an XML Char): content before it kept
        XElement? garbage = Load("<p><t>ok</t>\u0001<t>no</t></p>");
        TestReport.Check(garbage is not null && garbage.Elements("t").Select(t => t.Value).SequenceEqual(["ok"]), $"illegal character: content before it kept — {garbage}");

        // namespaces survive (block fragments are parsed inside the part's root tag)
        XElement? namespaced = Load("<w:document xmlns:w=\"urn:w\" xmlns=\"urn:d\"><w:p><w:t>x</w:t></w:q></w:document>");
        XNamespace w = "urn:w";
        TestReport.Check(namespaced?.Element(w + "p")?.Element(w + "t")?.Value == "x", $"namespaced elements keep their namespace — {namespaced}");

        // <!DOCTYPE> with an internal subset holding '>' / ']' in a literal and in a comment ends only at its own '>'
        const string doctype = "OCTYPE x [<!ENTITY e \"a>]b\"> <!-- ]> --> <!ENTITY f SYSTEM 'http://x/'>]>";
        var skipper = new DocxDocumentTypeDeclarationSkipper();
        int endAt = -1;
        byte[] bytes = Encoding.ASCII.GetBytes(doctype);
        for (int i = 0; i < bytes.Length; i++) if (skipper.Feed(bytes[i])) { endAt = i; break; }
        TestReport.Check(endAt == bytes.Length - 1, $"<!DOCTYPE …> internal subset skipped to its own '>' (ended at {endAt} of {bytes.Length - 1})");

        // the body scanner: a DOCTYPE before the root, and a comment holding "D", "'" and "[" between blocks
        const string body = "<?xml version=\"1.0\"?><!DOCTYPE d [<!ENTITY e SYSTEM \"http://x/\">]>"
                          + "<w:document xmlns:w=\"urn:w\"><w:body><w:p/><!-- Don't [x] Draft --><w:p/><w:p/></w:body></w:document>";
        foreach (int chunkSize in new[] { 1, 7, 4096 })
        {
            var scanner = new DocxBodyBlockScanner();
            byte[] all = Encoding.UTF8.GetBytes(body);
            for (int i = 0; i < all.Length; i += chunkSize)
            {
                int count = Math.Min(chunkSize, all.Length - i);
                scanner.Feed(all.AsSpan(i, count).ToArray(), count);
            }
            scanner.Finish();
            TestReport.Check(scanner.BlockStartOffsets.Count == 3 && scanner.BodyEndOffset > 0,
                             $"body scanner, chunks of {chunkSize}: DOCTYPE and a comment with D/'/[ skipped — {scanner.BlockStartOffsets.Count} blocks");
        }
        RunDamagedNumbering();
    }

    /// <summary>
    /// A w:abstractNum with an error inside (a duplicate attribute in a level's w:lvlText) costs that list what follows the error,
    /// never another list its label or a paragraph its text: the scan counts every list before a window asks for the first label.
    /// </summary>
    private static void RunDamagedNumbering()
    {
        const string w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        static string Level(int level, string text) => $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/>{text}</w:lvl>";
        static string Item(int numId, string text, int level = 0)
            => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{numId}\"/></w:numPr></w:pPr>{text}</w:p>";
        static string Run(string text) => $"<w:r><w:t>{text}</w:t></w:r>";
        string numbering = $"<w:numbering {w}><w:abstractNum w:abstractNumId=\"1\">{Level(0, "<w:lvlText w:val=\"%1)\"/>")}</w:abstractNum>"
                         + $"<w:abstractNum w:abstractNumId=\"2\">{Level(0, "<w:lvlText w:val=\"[%1]\"/>")}{Level(1, "<w:lvlText w:val=\"(%2)\" w:val=\"(%2)\"/>")}</w:abstractNum>"
                         + string.Concat(new[] { (1, 1), (2, 2), (3, 1) }.Select(num => $"<w:num w:numId=\"{num.Item1}\"><w:abstractNumId w:val=\"{num.Item2}\"/></w:num>")) + "</w:numbering>";
        static string Reference(string switches) => $"<w:p><w:r><w:t xml:space=\"preserve\">see </w:t></w:r><w:fldSimple w:instr=\" REF first {switches} \"><w:r><w:t>old</w:t></w:r></w:fldSimple></w:p>";
        string body = $"<w:document {w}><w:body>"
                    + Item(1, "<w:bookmarkStart w:id=\"1\" w:name=\"first\"/>" + Run("alpha") + "<w:bookmarkEnd w:id=\"1\"/>") + Item(2, Run("beta")) + Item(1, Run("gamma"))
                    + Item(2, Run("delta")) + Item(3, Run("epsilon")) + Reference("\\n") + Reference("\\r") + Reference("\\w") + "<w:sectPr/></w:body></w:document>";
        string[] expected = ["1)alpha", "[1]beta", "2)gamma", "[2]delta", "3)epsilon", "see 1)", "see 1)", "see 1)"];

        string folder = Path.Combine(Path.GetTempPath(), "damaged-numbering-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            string path = Path.Combine(folder, "damaged.docx");
            using (var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create))
            {
                void Part(string name, string xml) { using var writer = new StreamWriter(zip.CreateEntry(name).Open()); writer.Write(xml); }
                const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", types = "application/vnd.openxmlformats-officedocument.wordprocessingml";
                Part("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                     + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}.document.main+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"{types}.numbering+xml\"/></Types>");
                Part("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relationships}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
                Part("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relationships}/numbering\" Target=\"numbering.xml\"/></Relationships>");
                Part("word/document.xml", body);
                Part("word/numbering.xml", numbering);
            }
            var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(folder, "index"), ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true };
            using (var building = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(path, policy))
            {
                Check("while the index is built", building, expected.Take(5));
                building.ScanAhead(int.MaxValue);
                Check("the index just finished", building, expected);
            }
            using (var reopened = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(path, policy)) Check("from its sidecar", reopened, expected);
            using (var lastFirst = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(path, policy))
            {
                lastFirst.RenderBlocks(3, 1);
                Check("from its sidecar, the damaged list asked for first", lastFirst, expected);
            }
        }
        finally { Directory.Delete(folder, true); }

        static void Check(string when, DocxWindowedDocument document, IEnumerable<string> expected)
        {
            string[] shown = document.RenderBlocks(0, expected.Count()).Select(block => System.Text.RegularExpressions.Regex.Replace(block.Html, "<[^>]*>", "").Trim()).ToArray();
            TestReport.Check(shown.SequenceEqual(expected), $"damaged numbering.xml, {when}: {string.Join(" | ", shown)}");
        }
    }

    private static XElement? Load(string xml)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        using var reader = WordDocumentXml.CreateReader(stream, tolerateUndeclaredPrefixes: false, ignoreWhitespace: true);
        return WordDocumentXml.LoadUntilFirstError(reader);
    }
}
