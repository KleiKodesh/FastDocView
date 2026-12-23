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
        RunLevelsWithoutText();
        RunListsAddedToDamagedNumbering();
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
            WriteNumbered(path, numbering, body);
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

    /// <summary>A .docx of this document.xml and numbering.xml alone.</summary>
    private static void WriteNumbered(string path, string numbering, string body)
    {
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
    }

    /// <summary>
    /// A level whose w:lvlText is missing, empty or without w:val shows no label (Word 16: scripts/word-list-label-limits-probe.ps1); one whose
    /// w:lvlText is malformed keeps nothing of it, so the same (Word does not open such a file). It once showed "%1." as a bullet.
    /// </summary>
    private static void RunLevelsWithoutText()
    {
        const string w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        string[] texts = ["", "<w:lvlText w:val=\"\"/>", "<w:lvlText/>", "<w:lvlText w:val=\"%1.\" w:val=\"%1.\"/>"];
        string[] levels = new[] { "bullet", "decimal" }.SelectMany(format => texts.Select(text => $"<w:start w:val=\"1\"/><w:numFmt w:val=\"{format}\"/>{text}")).ToArray();
        string numbering = $"<w:numbering {w}>" + string.Concat(levels.Select((level, i) => $"<w:abstractNum w:abstractNumId=\"{i + 1}\"><w:lvl w:ilvl=\"0\">{level}</w:lvl></w:abstractNum>"))
                         + string.Concat(levels.Select((_, i) => $"<w:num w:numId=\"{i + 1}\"><w:abstractNumId w:val=\"{i + 1}\"/></w:num>")) + "</w:numbering>";
        string body = $"<w:document {w}><w:body>" + string.Concat(levels.Select((_, i) =>
            $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{i + 1}\"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>")) + "</w:body></w:document>";
        string folder = Path.Combine(Path.GetTempPath(), "levels-without-text-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            string path = Path.Combine(folder, "levels.docx");
            WriteNumbered(path, numbering, body);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            string[] shown = document.RenderBlocks(0, levels.Length).Select(block => System.Text.RegularExpressions.Regex.Replace(block.Html, "<[^>]*>", "").Trim()).ToArray();
            TestReport.Check(shown.Length == levels.Length && shown.All(text => text == "item"), $"bullet and number levels without a usable w:lvlText show no label: {string.Join(" | ", shown)}");
        }
        finally { Directory.Delete(folder, true); }
    }

    /// <summary>
    /// New lists in a document whose numbering.xml is damaged, as the editor makes them (the Numbering and Bullets buttons, a pasted list),
    /// then saved: every byte of the part stays, the new lists stand between them and count after a reopen. A part no list can be put into
    /// refuses the edit when it is made, and the document still takes other edits and is saved.
    /// </summary>
    private static void RunListsAddedToDamagedNumbering()
    {
        const string w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        static string Abstract(int id, string level) => $"<w:abstractNum w:abstractNumId=\"{id}\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/>{level}</w:abstractNum>";
        static string Num(int id) => $"<w:num w:numId=\"{id}\"><w:abstractNumId w:val=\"{id}\"/></w:num>";
        string body = $"<w:document {w}><w:body>"
                    + string.Concat(new[] { (1, "alpha"), (2, "beta"), (0, "plain"), (0, "point"), (0, "end") }.Select(item => "<w:p>"
                        + (item.Item1 > 0 ? $"<w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{item.Item1}\"/></w:numPr></w:pPr>" : "") + $"<w:r><w:t>{item.Item2}</w:t></w:r></w:p>"))
                    + "<w:sectPr/></w:body></w:document>";
        const string good = "<w:lvlText w:val=\"[%1]\"/></w:lvl>";
        string Part(string damaged, string end = "</w:numbering>") => $"<w:numbering {w}>{Abstract(1, damaged)}{Abstract(2, good)}{Num(1)}{Num(2)}{end}";
        string folder = Path.Combine(Path.GetTempPath(), "damaged-lists-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
            string path = Path.Combine(folder, "lists.docx");
            foreach ((string damage, string numbering) in new[]
            {
                ("a duplicate attribute", Part("<w:lvlText w:val=\"%1)\"/><w:lvlJc w:val=\"left\" w:val=\"left\"/></w:lvl>")),
                ("a missing end tag", Part("<w:lvlText w:val=\"%1)\"/>")),
                ("an end tag too many", Part("<w:lvlText w:val=\"%1)\"/></w:lvl></w:lvl>")),
                ("an undamaged part", Part("<w:lvlText w:val=\"%1)\"/></w:lvl>")),
            })
            {
                File.Delete(path);
                WriteNumbered(path, numbering, body);
                string[] expected = ["1)alpha", "[1]beta", "a)plain", "\u2022point", "1.pasted", "2.last"];
                using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
                {
                    document.ScanAhead(int.MaxValue);
                    AddLists(document);
                    TestReport.Check(Shown(document).SequenceEqual(expected), $"lists added beside {damage}: {string.Join(" | ", Shown(document))}");
                    document.SaveEdits();
                }
                using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path, policy))
                {
                    saved.ScanAhead(int.MaxValue);
                    TestReport.Check(Shown(saved).SequenceEqual(expected), $"lists added beside {damage}, saved and reopened: {string.Join(" | ", Shown(saved))}");
                    // a second edit and save: ids of the first save's lists are taken, none is written twice
                    saved.ApplyParagraphEdit(2, new DocxParagraphSetFormat(2, new DocxParagraphFormat { List = "new:number:upperRoman:%1." }));
                    saved.SaveEdits();
                }
                using System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.OpenRead(path);
                using var reader = new StreamReader(zip.GetEntry("word/numbering.xml")!.Open());
                string part = reader.ReadToEnd();
                string[] ids = System.Text.RegularExpressions.Regex.Matches(part, "<w:num w:numId=\"([0-9]+)\"").Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value).ToArray();
                TestReport.Check(ids.SequenceEqual(["1", "2", "3", "4", "5", "6"]), $"lists added beside {damage}: each written once, after the file's own ({string.Join(" ", ids)})");
                if (damage != "an undamaged part")
                {
                    int abstractsEnd = numbering.IndexOf("<w:num ", StringComparison.Ordinal), numsEnd = numbering.Length - "</w:numbering>".Length;
                    TestReport.Check(part.StartsWith(numbering.Substring(0, abstractsEnd), StringComparison.Ordinal) && part.Contains(numbering.Substring(abstractsEnd, numsEnd - abstractsEnd)),
                                     $"{damage}: the part's own bytes are kept");
                }
            }

            File.Delete(path);
            WriteNumbered(path, Part(good, end: ""), body);          // cut short
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                string[] before = Shown(document);
                int refused = 0;
                foreach (DocxParagraphEdit edit in new DocxParagraphEdit[]
                {
                    new DocxParagraphSetFormat(2, new DocxParagraphFormat { List = "number:lowerLetter:%1)" }),
                    new DocxParagraphReplaceRangeFormatted(0, 2, 5, [new DocxPastedParagraph([new DocxPastedRun("pasted")], ListKind: "number"), new DocxPastedParagraph([new DocxPastedRun("last")], ListKind: "number")]),
                })
                {
                    try { document.ApplyParagraphEdit(2, edit); }
                    catch (DocxEditRefusedException exception) when (exception.Reason == DocxEditRefusal.Lists) { refused++; }
                }
                TestReport.Check(refused == 2 && Shown(document).SequenceEqual(before), $"a numbering.xml cut short: a new list is refused when it is made ({refused} of 2), nothing changed: {string.Join(" | ", Shown(document))}");
                document.ApplyParagraphEdit(4, new DocxParagraphReplaceRangeFormatted(0, 4, 3, [new DocxPastedParagraph([new DocxPastedRun("typed")])]));
                document.SaveEdits();
            }
            using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path, policy))
            {
                saved.ScanAhead(int.MaxValue);
                TestReport.Check(saved.ParagraphText(4) == "typed", "a numbering.xml cut short: other edits are saved");
            }
        }
        finally { Directory.Delete(folder, true); }

        static void AddLists(DocxWindowedDocument document)
        {
            document.ApplyParagraphEdit(2, new DocxParagraphSetFormat(2, new DocxParagraphFormat { List = "new:number:lowerLetter:%1)" }));
            document.ApplyParagraphEdit(3, new DocxParagraphSetFormat(3, new DocxParagraphFormat { List = "bullet:\u2022" }));
            document.ApplyParagraphEdit(4, new DocxParagraphReplaceRangeFormatted(0, 4, 3, [new DocxPastedParagraph([new DocxPastedRun("pasted")], ListKind: "number"), new DocxPastedParagraph([new DocxPastedRun("last")], ListKind: "number")]));
        }
        static string[] Shown(DocxWindowedDocument document)
            => document.RenderBlocks(0, document.BlockCount).Select(block => System.Text.RegularExpressions.Regex.Replace(block.Html, "<[^>]*>", "").Trim()).Where(text => text.Length > 0).ToArray();
    }

    private static XElement? Load(string xml)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        using var reader = WordDocumentXml.CreateReader(stream, tolerateUndeclaredPrefixes: false, ignoreWhitespace: true);
        return WordDocumentXml.LoadUntilFirstError(reader);
    }
}
