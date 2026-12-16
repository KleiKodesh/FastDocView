using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A paragraph's text straight from its bytes, for a find that goes through the whole document: the same text as
/// <see cref="DocxParagraphEditor.Text"/> without the tags and runs made on the way. It answers only for the plain case; anything else
/// (a note reference, comments, CDATA, markup it does not expect) is left to the full reader.
/// </summary>
internal static class DocxParagraphText
{
    /// <summary>False: not read here. True with a null <paramref name="text"/>: a paragraph the editor does not model (field codes, tracked deletions).</summary>
    public static bool TryRead(ReadOnlySpan<byte> xml, out string? text)
    {
        text = null;
        if (xml.IndexOf("noteReference"u8) >= 0) return false;
        string? only = null;             // most paragraphs: one piece of text
        StringBuilder? several = null;
        void Add(string piece)
        {
            if (several is not null) several.Append(piece);
            else if (only is null) only = piece;
            else several = new StringBuilder(only, Math.Max(256, only.Length * 2)).Append(piece);
        }
        ReadOnlySpan<byte> prefix = default;
        int depth = 0, at = 0;
        bool isInRun = false;
        while (true)
        {
            int open = xml.Slice(at).IndexOf((byte)'<');
            if (open < 0) return false;
            at += open + 1;
            if (at >= xml.Length) return false;
            byte first = xml[at];
            if (first is (byte)'!' or (byte)'?') return false;
            bool isClose = first == '/';
            if (isClose) at++;
            int end = TagEnd(xml, at);
            if (end < 0) return false;
            ReadOnlySpan<byte> tag = xml.Slice(at, end - at);
            at = end + 1;
            if (isClose)
            {
                depth--;
                if (depth == 1) isInRun = false;
                if (depth > 0) continue;
                if (depth < 0) return false;
                text = several?.ToString() ?? only ?? "";
                return true;
            }
            bool isEmpty = tag.Length > 0 && tag[tag.Length - 1] == '/';
            if (isEmpty) tag = tag.Slice(0, tag.Length - 1);
            int nameEnd = tag.IndexOfAny((byte)' ', (byte)'\t', (byte)'\n');
            if (nameEnd >= 0) tag = tag.Slice(0, nameEnd);
            if (tag.IndexOf((byte)'\r') >= 0) return false;
            int colon = tag.IndexOf((byte)':');
            ReadOnlySpan<byte> name = tag.Slice(colon + 1);
            if (depth == 0)
            {
                if (!name.SequenceEqual("p"u8)) return false;
                prefix = tag.Slice(0, colon + 1);
                if (isEmpty) { text = ""; return true; }
            }
            else if (depth == 1) isInRun = !isEmpty && name.SequenceEqual("r"u8) && tag.Slice(0, colon + 1).SequenceEqual(prefix);
            else if (depth == 2 && isInRun)
            {
                if (name.SequenceEqual("t"u8))
                {
                    if (!isEmpty)
                    {
                        int length = xml.Slice(at).IndexOf((byte)'<');
                        if (length < 0 || at + length + 1 >= xml.Length || xml[at + length + 1] != '/') return false;
                        if (length > 0)
                        {
                            ReadOnlySpan<byte> raw = xml.Slice(at, length);
                            Add(raw.IndexOf((byte)'&') < 0 ? TextOf(raw) : DocxEditXmlText.Unescape(TextOf(raw)));
                        }
                        at += length;
                    }
                }
                else if (name.SequenceEqual("tab"u8)) Add("\t");
                else if (name.SequenceEqual("br"u8) || name.SequenceEqual("cr"u8)) Add("\n");
                else if (name.SequenceEqual("fldChar"u8) || name.SequenceEqual("instrText"u8) || name.SequenceEqual("delText"u8) || name.SequenceEqual("delInstrText"u8)) return true;
            }
            if (!isEmpty) depth++;
        }
    }

    /// <summary>Where the tag's '>' is, a '>' inside an attribute's value passed over; -1: none.</summary>
    internal static int TagEnd(ReadOnlySpan<byte> xml, int from)
    {
        while (from < xml.Length)
        {
            int stop = xml.Slice(from).IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (stop < 0) return -1;
            from += stop;
            if (xml[from] == '>') return from;
            int close = xml.Slice(from + 1).IndexOf(xml[from]);
            if (close < 0) return -1;
            from += close + 2;
        }
        return -1;
    }

    private static string TextOf(ReadOnlySpan<byte> bytes)
    {
#if NET
        return Encoding.UTF8.GetString(bytes);
#else
        return Encoding.UTF8.GetString(bytes.ToArray());
#endif
    }
}
