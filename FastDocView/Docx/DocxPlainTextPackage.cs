using System.IO.Compression;
using System.Text;
using System.Xml;

namespace FastDocView.Docx;

/// <summary>
/// A plain new .docx holding only the text of a document.xml body: one paragraph per w:p (text boxes and table cells
/// included, in body order), tabs, line and page breaks kept, each paragraph's direction kept (its own w:bidi, else the
/// document's default); no formatting, pictures or notes. Markup-compatibility content counts once (mc:Choice, never
/// mc:Fallback). The rescue copy when the edited body cannot go with the file's other parts
/// (<see cref="DocxWindowedDocument.SaveEditsAsCopy"/>). Written to a temp file in the target folder, then moved in;
/// an existing file is never overwritten.
/// </summary>
public static class DocxPlainTextPackage
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    /// <summary>In <see cref="Paragraph.Text"/>: a page break.</summary>
    public const char PageBreak = '\f';

    private const string ContentTypes =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
        + "</Types>";

    private const string PackageRelationships =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
        + "</Relationships>";

    /// <summary>A paragraph's text ('\t' a tab, '\n' a line break, <see cref="PageBreak"/> a page break) and its direction (null: not set on it).</summary>
    public sealed class Paragraph
    {
        internal readonly StringBuilder Builder = new();
        public string Text => Builder.ToString();
        public bool? RightToLeft { get; internal set; }
        internal int OpenRuns;
    }

    public static List<Paragraph> Paragraphs(byte[] documentXml) => ParagraphsOf(new MemoryStream(documentXml, writable: false)).ToList();

    /// <summary>
    /// The paragraphs of a document.xml read from <paramref name="documentXml"/> as it streams: each top-level paragraph (with the
    /// paragraphs inside it, a text box's) is handed out when it ends, so only one is held at a time.
    /// </summary>
    public static IEnumerable<Paragraph> ParagraphsOf(Stream documentXml)
    {
        var paragraphs = new List<Paragraph>();     // the top-level paragraph being read and those inside it
        var open = new Stack<Paragraph>();
        using var reader = XmlReader.Create(documentXml,
                                            new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        while (!reader.EOF)
        {
            Paragraph? current = open.Count > 0 ? open.Peek() : null;
            if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == MarkupCompatibility && reader.LocalName == "Fallback")
            {
                reader.Skip();          // the same content as mc:Choice, for older readers
                continue;
            }
            if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == W)
            {
                switch (reader.LocalName)
                {
                    case "sectPr" or "tabs" or "pPrChange" when current is not null && current.OpenRuns == 0:
                        reader.Skip();  // a section's, tab stops' or tracked old properties' elements (bidi, tab) are not the paragraph's
                        continue;
                    case "p":
                        // listed where it starts: a text box's paragraphs come after the paragraph holding it
                        var paragraph = new Paragraph();
                        paragraphs.Add(paragraph);
                        if (!reader.IsEmptyElement) open.Push(paragraph);
                        else if (open.Count == 0)
                        {
                            foreach (Paragraph done in paragraphs) yield return done;
                            paragraphs.Clear();
                        }
                        break;
                    case "r" when current is not null && !reader.IsEmptyElement:
                        current.OpenRuns++;
                        break;
                    case "t" when current is not null && current.OpenRuns > 0:
                        // a raw tab or newline inside w:t is white space to Word, not a tab or break
                        current.Builder.Append(reader.ReadElementContentAsString().Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' '));
                        continue;
                    case "tab" when current is not null && current.OpenRuns > 0: current.Builder.Append('\t'); break;
                    case "cr" when current is not null && current.OpenRuns > 0: current.Builder.Append('\n'); break;
                    case "br" when current is not null && current.OpenRuns > 0:
                        current.Builder.Append(reader.GetAttribute("type", W) == "page" ? PageBreak : '\n');
                        break;
                    case "bidi" when current is not null && current.OpenRuns == 0:
                        current.RightToLeft = IsOn(reader.GetAttribute("val", W));
                        break;
                }
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.NamespaceURI == W && current is not null)
            {
                if (reader.LocalName == "r" && current.OpenRuns > 0) current.OpenRuns--;
                else if (reader.LocalName == "p")
                {
                    open.Pop();
                    if (open.Count == 0)
                    {
                        foreach (Paragraph done in paragraphs) yield return done;
                        paragraphs.Clear();
                    }
                }
            }
            reader.Read();
        }
        foreach (Paragraph done in paragraphs) yield return done;
    }

    private static bool IsOn(string? value) => value is null or "1" or "true" or "on";

    /// <summary>
    /// Whether the package's paragraphs are right-to-left unless they say otherwise: w:bidi of the default paragraph
    /// style, else of the document defaults (ECMA-376 Part 1, 17.7.2 style hierarchy). False when the part is missing.
    /// </summary>
    public static bool DefaultRightToLeft(string packagePath, string? stylesPartName)
    {
        if (stylesPartName is null) return false;
        using FileStream file = WordDocumentFileStream.OpenShared(packagePath);
        using var zip = new ZipArchive(file, ZipArchiveMode.Read);
        ZipArchiveEntry? entry = zip.Entries.FirstOrDefault(e => string.Equals(e.FullName, stylesPartName, StringComparison.OrdinalIgnoreCase));
        if (entry is null) return false;
        using Stream data = entry.Open();
        DirectionDefaults styles = DirectionDefaults.Load(data);
        return styles.DefaultStyleBidi ?? styles.DocDefaultsBidi ?? false;
    }

    /// <summary>The two w:bidi values that decide a paragraph's default direction.</summary>
    private sealed class DirectionDefaults
    {
        public bool? DefaultStyleBidi;
        public bool? DocDefaultsBidi;

        public static DirectionDefaults Load(Stream data)
        {
            var w = System.Xml.Linq.XNamespace.Get(W);
            var document = System.Xml.Linq.XDocument.Load(data);
            bool? Bidi(System.Xml.Linq.XElement? pPr) =>
                pPr?.Element(w + "bidi") is { } bidi ? IsOn((string?)bidi.Attribute(w + "val")) : null;
            System.Xml.Linq.XElement? root = document.Root;
            return new DirectionDefaults
            {
                DocDefaultsBidi = Bidi(root?.Element(w + "docDefaults")?.Element(w + "pPrDefault")?.Element(w + "pPr")),
                DefaultStyleBidi = Bidi(root?.Elements(w + "style")
                    .FirstOrDefault(s => (string?)s.Attribute(w + "type") == "paragraph" && s.Attribute(w + "default") is { } isDefault && IsOn((string)isDefault))
                    ?.Element(w + "pPr")),
            };
        }
    }

    /// <param name="defaultRightToLeft">The direction of paragraphs that do not set one (<see cref="DefaultRightToLeft"/>).</param>
    public static void Write(string copyPath, byte[] documentXml, bool defaultRightToLeft) =>
        Write(copyPath, new MemoryStream(documentXml, writable: false), defaultRightToLeft);

    /// <summary><see cref="Write(string, byte[], bool)"/> from a document.xml read as it streams (one paragraph held at a time).</summary>
    public static void Write(string copyPath, Stream documentXml, bool defaultRightToLeft)
    {
        string targetPath = Path.GetFullPath(copyPath);
        string folder = Path.GetDirectoryName(targetPath) ?? throw new ArgumentException("The copy has no folder.", nameof(copyPath));
        Directory.CreateDirectory(folder);      // the folder deleted or renamed outside: made again, the copy is not lost
        string tempPath = Path.Combine(folder, DocxPackageSave.TempFilePrefix + Guid.NewGuid().ToString("N") + DocxPackageSave.TempFileExtension);
        try
        {
            using (var file = new FileStream(tempPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                using (var zip = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
                {
                    WriteText(zip, "[Content_Types].xml", ContentTypes);
                    WriteText(zip, "_rels/.rels", PackageRelationships);
                    using Stream part = zip.CreateEntry("word/document.xml").Open();
                    WriteDocument(part, ParagraphsOf(documentXml), defaultRightToLeft);
                }
                file.Flush(flushToDisk: true);
            }
            File.Move(tempPath, targetPath);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    private static void WriteText(ZipArchive zip, string name, string text)
    {
        using Stream entry = zip.CreateEntry(name).Open();
        byte[] bytes = new UTF8Encoding(false).GetBytes(text);
        entry.Write(bytes, 0, bytes.Length);
    }

    private static void WriteDocument(Stream part, IEnumerable<Paragraph> paragraphs, bool defaultRightToLeft)
    {
        using var writer = XmlWriter.Create(part, new XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        writer.WriteStartDocument(standalone: true);
        writer.WriteStartElement("w", "document", W);
        writer.WriteStartElement("w", "body", W);
        foreach (Paragraph paragraph in paragraphs)
        {
            bool rightToLeft = paragraph.RightToLeft ?? defaultRightToLeft;
            writer.WriteStartElement("p", W);
            // the direction written on every paragraph: the copy has no styles part to carry the default
            writer.WriteStartElement("pPr", W);
            writer.WriteStartElement("bidi", W);
            writer.WriteAttributeString("val", W, rightToLeft ? "1" : "0");
            writer.WriteEndElement();
            writer.WriteEndElement();
            writer.WriteStartElement("r", W);
            if (rightToLeft)
            {
                writer.WriteStartElement("rPr", W);
                writer.WriteElementString("rtl", W, "");
                writer.WriteEndElement();
            }
            var pending = new StringBuilder();
            foreach (char c in paragraph.Text)
            {
                if (c is not ('\t' or '\n' or PageBreak)) { pending.Append(c); continue; }
                WriteRunText(writer, pending);
                if (c == '\t') writer.WriteElementString("tab", W, "");
                else
                {
                    writer.WriteStartElement("br", W);
                    if (c == PageBreak) writer.WriteAttributeString("type", W, "page");
                    writer.WriteEndElement();
                }
            }
            WriteRunText(writer, pending);
            writer.WriteEndElement();
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
        writer.WriteEndElement();
        writer.WriteEndDocument();
    }

    private static void WriteRunText(XmlWriter writer, StringBuilder pending)
    {
        if (pending.Length == 0) return;
        writer.WriteStartElement("t", W);
        writer.WriteAttributeString("xml", "space", null, "preserve");
        writer.WriteString(pending.ToString());
        writer.WriteEndElement();
        pending.Clear();
    }
}
