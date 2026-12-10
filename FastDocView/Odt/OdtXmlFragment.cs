using System.Text;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Odt;

/// <summary>Parses one block cut out of content.xml / a .fodt: its bytes wrapped in the root open tag (namespaces) and a closing tag.</summary>
internal static class OdtXmlFragment
{
    public static XElement Parse(byte[] rootOpenTagBytes, string rootElementName, byte[] bytes, int start, int length)
    {
        byte[] closeTag = Encoding.UTF8.GetBytes("</" + rootElementName + ">");
        using var wrapped = new MemoryStream(rootOpenTagBytes.Length + length + closeTag.Length);
        wrapped.Write(rootOpenTagBytes, 0, rootOpenTagBytes.Length);
        wrapped.Write(bytes, start, length);
        wrapped.Write(closeTag, 0, closeTag.Length);
        wrapped.Position = 0;
        return WordDocumentXml.ReadFirstChildElement(wrapped, LoadOptions.PreserveWhitespace, tolerateUndeclaredPrefixes: true, "OpenDocument body", keepContentBeforeFirstError: true);
    }

    /// <summary>The end (exclusive) of the element whose start tag begins at <paramref name="start"/>: tags counted by depth (comments,
    /// CDATA, processing instructions and quoted attribute values skipped); -1 when it does not end inside <paramref name="xml"/>.</summary>
    public static int ElementEnd(ReadOnlySpan<byte> xml, int start)
    {
        int depth = 0, position = start;
        while (position < xml.Length)
        {
            int open = xml.Slice(position).IndexOf((byte)'<');
            if (open < 0) return -1;
            position += open;
            ReadOnlySpan<byte> rest = xml.Slice(position);
            if (rest.StartsWith("<!--"u8)) { int close = rest.IndexOf("-->"u8); if (close < 0) return -1; position += close + 3; continue; }
            if (rest.StartsWith("<![CDATA["u8)) { int close = rest.IndexOf("]]>"u8); if (close < 0) return -1; position += close + 3; continue; }
            if (rest.StartsWith("<?"u8)) { int close = rest.IndexOf("?>"u8); if (close < 0) return -1; position += close + 2; continue; }
            bool isEnd = rest.Length > 1 && rest[1] == (byte)'/';
            byte quote = 0;
            int at = 1;
            for (; at < rest.Length; at++)
            {
                byte b = rest[at];
                if (quote != 0) { if (b == quote) quote = 0; }
                else if (b is (byte)'"' or (byte)0x27) quote = b;
                else if (b == (byte)'>') break;
            }
            if (at >= rest.Length) return -1;
            bool isEmpty = !isEnd && rest[at - 1] == (byte)'/';
            position += at + 1;
            if (isEnd) depth--;
            else if (!isEmpty) depth++;
            if (depth == 0) return position;
        }
        return -1;
    }

    public static string RootElementName(string rootOpenTag) => DocxXmlFragment.RootElementName(rootOpenTag);

    public static byte[] ReadRange(Stream view, long start, long end) => DocxXmlFragment.ReadRange(view, start, end);
}
