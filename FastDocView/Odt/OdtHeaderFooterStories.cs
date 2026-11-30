using System.Xml;
using System.Xml.Linq;
using SeekableDeflate;

namespace FastDocView.Odt;

/// <summary>A master page's header / footer element (ODF 1.3 part 3 16.10-16.13: style:header, style:header-left, style:header-first, ...).</summary>
internal enum OdtHeaderFooterKind : byte { Header, HeaderLeft, HeaderFirst, Footer, FooterLeft, FooterFirst }

/// <summary>
/// The header and footer stories of an OpenDocument text: every header / footer element of every style:master-page, numbered
/// 1, 2, ... in document order (the ids <see cref="OdtPageSetup"/> gives the sections at index time). Read when a story is first
/// asked for - only office:master-styles is built as a tree: styles.xml of a package (its list styles and named styles cut from
/// the bytes unparsed, as the index pass reads it), or the automatic / master style sections a byte search cuts from a .fodt's
/// head (<see cref="OdtFlatPageSetupReader"/>). Never the body.
/// </summary>
internal static class OdtHeaderFooterStories
{
    private const string StyleNamespace = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    private const string LibreOfficeNamespace = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
    private const string OfficeNamespace = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";

    public const int KindCount = 6;

    /// <summary>The story kind of a master page child element; null when it is not a header / footer. LibreOffice reads
    /// header-first / footer-first in the style namespace (ODF 1.3) and in its own loext one (XMLTextMasterPageContext.cxx:224-231).</summary>
    public static OdtHeaderFooterKind? KindOf(string namespaceUri, string localName)
    {
        bool isStyle = namespaceUri == StyleNamespace;
        if (!isStyle && namespaceUri != LibreOfficeNamespace) return null;
        return localName switch
        {
            "header" when isStyle => OdtHeaderFooterKind.Header,
            "header-left" when isStyle => OdtHeaderFooterKind.HeaderLeft,
            "header-first" => OdtHeaderFooterKind.HeaderFirst,
            "footer" when isStyle => OdtHeaderFooterKind.Footer,
            "footer-left" when isStyle => OdtHeaderFooterKind.FooterLeft,
            "footer-first" => OdtHeaderFooterKind.FooterFirst,
            _ => null,
        };
    }

    public static bool IsFooter(OdtHeaderFooterKind kind) => kind >= OdtHeaderFooterKind.Footer;

    /// <summary>The stories by id; empty when the document has no master styles (or they cannot be read).</summary>
    public static Dictionary<int, XElement> Read(Stream file, bool isFlat)
    {
        XElement? masterStyles = null;
        try { masterStyles = isFlat ? ReadFlat(file) : ReadPackage(file); }
        catch (XmlException) { }                  // malformed: no stories (the sections name none that can be shown)
        return masterStyles is null ? new Dictionary<int, XElement>() : FromMasterStyles(masterStyles);
    }

    /// <summary>The stories of an office:master-styles element, numbered as <see cref="OdtPageSetup"/> numbers them.</summary>
    public static Dictionary<int, XElement> FromMasterStyles(XElement masterStyles)
    {
        var stories = new Dictionary<int, XElement>();
        int id = 0;
        foreach (XElement master in masterStyles.Elements(XName.Get("master-page", StyleNamespace)))
            foreach (XElement child in master.Elements())
                if (KindOf(child.Name.NamespaceName, child.Name.LocalName) is not null) stories[++id] = child;
        return stories;
    }

    private static XElement? ReadPackage(Stream file)
    {
        long position = file.Position;
        try
        {
            ZipEntryLocation? entry = ZipEntryLocator.Locate(file, OdtPackage.StylesEntryName);
            if (entry is null) return null;
            // list styles and style:style elements cut from the bytes, unparsed and dropped: the XmlReader sees only the rest
            using Stream view = new OdtStylesListStyleFilterStream(OdtPackage.OpenEntry(file, entry), (_, _) => { }, (_, _, _) => { });
            return MasterStyles(view);
        }
        finally { file.Position = position; }
    }

    private static XElement? ReadFlat(Stream file)
    {
        long position = file.Position;
        try
        {
            if (OdtFlatPageSetupReader.TryReadStyleSections(file) is { } sections) return MasterStyles(sections);
            file.Position = 0;
            using Stream view = new OdtStylesListStyleFilterStream(new OdtPackage.NonClosingStream(file), (_, _) => { }, (_, _, _) => { });
            return MasterStyles(view);
        }
        finally { file.Position = position; }
    }

    /// <summary>office:master-styles of a styles document as a tree; the other top-level sections are stepped over, office:body ends the search.</summary>
    private static XElement? MasterStyles(Stream xml)
    {
        using XmlReader reader = WordDocumentXml.CreateReader(xml, tolerateUndeclaredPrefixes: true);
        reader.MoveToContent();
        if (!reader.Read()) return null;
        while (!reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1) { reader.Read(); continue; }
            if (reader.NamespaceURI == OfficeNamespace && reader.LocalName == "master-styles") return (XElement)XNode.ReadFrom(reader);
            if (reader.NamespaceURI == OfficeNamespace && reader.LocalName == "body") return null;
            reader.Skip();
        }
        return null;
    }
}
