using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Where the blocks of a raw piece of the body start and end, for a find that goes through the whole document: only each block's own
/// start and end tags are looked for, no style, list or field is read. It answers for a body of paragraphs, tables, bookmarks and the section's own settings, which end it;
/// with anything else in it, or another number of blocks than the index has, it does not (null) and the index is asked.
/// </summary>
internal static class DocxBlockSpans
{
    /// <param name="inBytes">The blocks the index has in the bytes, <paramref name="count"/> or more: they end where the one after them starts, and are gone through to there. Tags that do not match are paired here
    /// by their names, in the index by their depth: without that look, a block's text would be told for another one (ofz9934-1.docx).</param>
    public static List<(int blockIndex, int start, int length)>? Find(ReadOnlySpan<byte> bytes, int first, int count, int inBytes, out WordDocumentBlockKind[] kinds)
    {
        kinds = new WordDocumentBlockKind[count];
        if (bytes.IndexOf("<!"u8) >= 0 || bytes.IndexOf("<?"u8) >= 0) return null;
        var blocks = new List<(int, int, int)>(count);
        int at = 0;
        bool hasSection = false;
        for (int i = 0; i < inBytes; i++)
        {
            int open = bytes.Slice(at).IndexOf((byte)'<');
            if (open < 0) return null;
            int start = at + open, end = DocxParagraphText.TagEnd(bytes, start + 1);
            if (end < 0 || bytes[start + 1] == '/') return null;
            ReadOnlySpan<byte> tag = bytes.Slice(start, end - start);
            int nameEnd = tag.IndexOfAny((byte)' ', (byte)'/', (byte)'\t');
            if (nameEnd < 0) nameEnd = tag.Length;
            ReadOnlySpan<byte> name = tag.Slice(0, nameEnd), local = name.Slice(name.IndexOf((byte)':') + 1);
            if (name.IndexOf((byte)':') < 0) local = name.Slice(1);
            WordDocumentBlockKind kind;
            if (local.SequenceEqual("p"u8)) kind = WordDocumentBlockKind.Paragraph;
            else if (local.SequenceEqual("tbl"u8)) kind = WordDocumentBlockKind.Table;
            else if (local.SequenceEqual("sdt"u8)) kind = WordDocumentBlockKind.ContentControl;
            else if (local.SequenceEqual("bookmarkStart"u8) || local.SequenceEqual("bookmarkEnd"u8) || (hasSection = local.SequenceEqual("sectPr"u8))) kind = WordDocumentBlockKind.Other;
            else return null;
            at = end + 1;
            if (tag[tag.Length - 1] != '/' && (at = ElementEnd(bytes, at, name)) < 0) return null;
            if (i >= count) continue;
            kinds[i] = kind;
            blocks.Add((first + blocks.Count, start, at - start));
        }
        // the body's end: a small document is all in here, and the number of blocks alone says little there
        if (hasSection && !AreSameByDepth(bytes.Slice(0, at), blocks, inBytes)) return null;
        // the piece's last bytes: nothing more, or the body's own section
        int rest = bytes.Slice(at).IndexOf((byte)'<');
        return rest < 0 || bytes.Slice(at + rest + 1).IndexOf("sectPr"u8) is >= 0 and < 12 ? blocks : null;
    }

    /// <summary>Whether the blocks begin where the index has them, which pairs the tags by their depth: tags that do not match may give as many blocks, cut elsewhere.</summary>
    private static bool AreSameByDepth(ReadOnlySpan<byte> bytes, List<(int blockIndex, int start, int length)> blocks, int inBytes)
    {
        int count = 0, depth = 0;
        for (int at = 0; ;)
        {
            int open = bytes.Slice(at).IndexOf((byte)'<');
            if (open < 0) return depth == 0 && count == inBytes;
            int start = at + open, end = DocxParagraphText.TagEnd(bytes, start + 1);
            if (end < 0) return false;
            at = end + 1;
            if (bytes[start + 1] == '/')
            {
                if (--depth < 0) return false;
                continue;
            }
            if (depth == 0 && count++ is var block && block < blocks.Count && blocks[block].start != start) return false;
            if (bytes[end - 1] != '/') depth++;
        }
    }

    /// <summary>The end of the element whose start tag (<paramref name="opening"/>: "&lt;w:p") ended before <paramref name="at"/>; its like nested in it (a text box's paragraphs, a cell's table) passed over. -1: not closed, or its end tag is not written plainly ("&lt;/w:p &gt;").</summary>
    private static int ElementEnd(ReadOnlySpan<byte> bytes, int at, ReadOnlySpan<byte> opening)
    {
        Span<byte> closing = stackalloc byte[opening.Length + 1];
        closing[0] = (byte)'<';
        closing[1] = (byte)'/';
        opening.Slice(1).CopyTo(closing.Slice(2));
        for (int depth = 1; ;)
        {
            int close = 0;
            for (; ; close += closing.Length)      // past "</w:pPr>"
            {
                int next = bytes.Slice(at + close).IndexOf(closing);
                if (next < 0 || at + (close += next) + closing.Length >= bytes.Length) return -1;
                byte after = bytes[at + close + closing.Length];
                if (after == '>') break;
                if (after is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') return -1;
            }
            for (ReadOnlySpan<byte> inside = bytes.Slice(at, close); ;)
            {
                int nested = inside.IndexOf(opening);
                if (nested < 0) break;
                inside = inside.Slice(nested + opening.Length);
                if (inside.IsEmpty || inside[0] is not ((byte)'>' or (byte)' ' or (byte)'/' or (byte)'\t' or (byte)'\r' or (byte)'\n')) continue;
                int end = DocxParagraphText.TagEnd(inside, 0);
                if (end < 0) return -1;
                if (end == 0 || inside[end - 1] != '/') depth++;
            }
            at += close + closing.Length + 1;
            if (--depth == 0) return at;
        }
    }
}
