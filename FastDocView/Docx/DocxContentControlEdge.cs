using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The first or last paragraph of a content control, its opening tag and properties alone: what a paragraph beside the control goes by (contextual spacing). A control may
/// hold a whole book, so it is read from that edge inwards, in windows, no further than the paragraph. The scanner's names (<see cref="DocxBodyBlockScanner"/>): "w:".
/// </summary>
internal static class DocxContentControlEdge
{
    private const int FirstWindow = 4096;

    /// <summary><c>&lt;w:p&gt;&lt;w:pPr&gt;…&lt;/w:pPr&gt;&lt;/w:p&gt;</c> of the paragraph at the edge; null when a table stands there or nothing does.</summary>
    /// <param name="read">The control's bytes [from, from + length).</param>
    /// <param name="ofLast">The last paragraph (the control stands above), else the first one.</param>
    public static byte[]? Read(Func<long, int, byte[]> read, long length, bool ofLast)
    {
        for (long window = FirstWindow; ; window *= 4)
        {
            int size = (int)Math.Min(window, length);
            byte[] bytes = read(ofLast ? length - size : 0, size);
            if ((ofLast ? Last(bytes, size == length) : First(bytes, 0, size == length)) is { IsKnown: true } found) return found.Paragraph;
            if (size == length) return null;
        }
    }

    private readonly record struct Edge(bool IsKnown, byte[]? Paragraph);

    /// <summary>The first paragraph from <paramref name="at"/> on; not known when the bytes end inside its properties.</summary>
    private static Edge First(byte[] bytes, int at, bool isWhole)
    {
        ReadOnlySpan<byte> all = bytes;
        for (; ; at++)
        {
            int next = all.Slice(at).IndexOf((byte)'<');
            if (next < 0) return new Edge(isWhole, null);
            at += next;
            if (IsTag(all, at, "<w:tbl"u8)) return new Edge(true, null);
            if (!IsTag(all, at, "<w:p"u8)) continue;
            int open = TagEnd(all, at);
            if (open < 0) return new Edge(isWhole, null);
            if (all[open - 1] == (byte)'/') return new Edge(true, Encoding.UTF8.GetBytes("<w:p/>"));
            int properties = open + 1, end = properties;
            while (properties < all.Length && all[properties] <= (byte)' ') properties++;
            if (all.Length - properties < "<w:pPr>".Length && !isWhole) return default;
            if (IsTag(all, properties, "<w:pPr"u8))
            {
                // w:pPrChange, a tracked change, holds the properties before it: one more w:pPr inside
                int depth = 0;
                for (int tag = properties; ; )
                {
                    int close = TagEnd(all, tag);
                    if (close < 0) return new Edge(isWhole, null);
                    if (IsTag(all, tag, "</w:pPr"u8)) depth--;
                    else if (IsTag(all, tag, "<w:pPr"u8) && all[close - 1] != (byte)'/') depth++;
                    if (depth == 0) { end = close + 1; break; }
                    int following = all.Slice(close).IndexOf((byte)'<');
                    if (following < 0) return new Edge(isWhole, null);
                    tag = close + following;
                }
            }
            return new Edge(true, [.. all.Slice(at, end - at), .. "</w:p>"u8]);
        }
    }

    /// <summary>The last paragraph of a control's end, found from its closing tag back (a text box in it holds paragraphs of its own); not known when it starts before the bytes.</summary>
    private static Edge Last(byte[] bytes, bool isWhole)
    {
        ReadOnlySpan<byte> all = bytes;
        int depth = 0;
        for (int at = all.LastIndexOf((byte)'<'); at >= 0; at = all.Slice(0, at).LastIndexOf((byte)'<'))
        {
            if (depth == 0 && IsTag(all, at, "</w:tbl"u8)) return new Edge(true, null);
            if (IsTag(all, at, "</w:p"u8)) depth++;
            else if (IsTag(all, at, "<w:p"u8) && TagEnd(all, at) is >= 0 and var end)
            {
                bool isEmpty = all[end - 1] == (byte)'/';
                if (isEmpty ? depth == 0 : --depth == 0) return First(bytes, at, isWhole: true);
            }
        }
        return new Edge(isWhole, null);
    }

    private static bool IsTag(ReadOnlySpan<byte> bytes, int at, ReadOnlySpan<byte> start)
        => bytes.Length > at + start.Length && bytes.Slice(at, start.Length).SequenceEqual(start) && bytes[at + start.Length] is (byte)'>' or (byte)'/' or (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n';

    /// <summary>Where a tag's "&gt;" is (one in an attribute's value is not it), -1 when the bytes end before it.</summary>
    private static int TagEnd(ReadOnlySpan<byte> bytes, int at)
    {
        byte quote = 0;
        for (; at < bytes.Length; at++)
        {
            byte one = bytes[at];
            if (quote != 0) { if (one == quote) quote = 0; }
            else if (one is (byte)'"' or (byte)'\'') quote = one;
            else if (one == (byte)'>') return at;
        }
        return -1;
    }
}
