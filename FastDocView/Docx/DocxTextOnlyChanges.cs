namespace FastDocView.Docx;

/// <summary>
/// What a big change that touched only the texts of blocks did to the index (Replace All): the changed blocks (ascending), and by
/// how much each one's bytes and text grew. Every other fact of a block (kind, style, list item, notes, bookmarks, fields) is as it
/// was, so the index follows from these numbers alone, and goes back by them on undo: the body is not read again.
/// </summary>
internal sealed record DocxTextOnlyChanges(int[] Blocks, int[] ByteDeltas, int[] TextDeltas,
                                           DocxTextOnlyChanges.HeadingChange[] Headings, DocxTextOnlyChanges.PageChange[] Pages)
{
    /// <summary>A heading's text before and after.</summary>
    internal readonly record struct HeadingChange(int Block, string Before, string After);

    /// <summary>Whether the <paramref name="Ordinal"/>-th saved page break of a block stands before all its text, after the change (before it: the opposite).</summary>
    internal readonly record struct PageChange(int Block, int Ordinal, bool IsAtBlockStartAfter);

    public long ByteDelta { get { long sum = 0; foreach (int delta in ByteDeltas) sum += delta; return sum; } }

    /// <summary>
    /// Whether two versions of a block are the same but for what stands between w:t tags (and those tags' attributes).
    /// <paramref name="textDelta"/>: by how much the text grew, in bytes, as the index pass counts it
    /// (<see cref="DocxBodyBlockScanner.BlockTextLengths"/>).
    /// </summary>
    public static bool OnlyTextsDiffer(ReadOnlySpan<byte> before, ReadOnlySpan<byte> after, out int textDelta)
    {
        textDelta = 0;
        for (bool isText = false; ;)
        {
            int oldText = before.IndexOf((byte)'<'), newText = after.IndexOf((byte)'<');
            if (oldText < 0 || newText < 0) return !isText && before.SequenceEqual(after);
            if (isText) textDelta += newText - oldText;
            else if (!before.Slice(0, oldText).SequenceEqual(after.Slice(0, newText))) return false;
            before = before.Slice(oldText);
            after = after.Slice(newText);
            int oldTag = before.IndexOf((byte)'>') + 1, newTag = after.IndexOf((byte)'>') + 1;
            if (oldTag == 0 || newTag == 0) return false;
            ReadOnlySpan<byte> tag = before.Slice(0, oldTag), other = after.Slice(0, newTag);
            isText = OpensText(tag);
            if (!tag.SequenceEqual(other) && !(isText && OpensText(other))) return false;
            before = before.Slice(oldTag);
            after = after.Slice(newTag);
        }
    }

    /// <summary>
    /// False when the text surely holds a character that is not white space, in any script. The index pass decodes and trims a heading's
    /// text (<see cref="DocxBodyBlockScanner"/>); character references, and characters of the UTF-8 rows that hold Unicode's white space
    /// (U+0085, U+00A0, U+1680, U+2000-U+202F, U+205F, U+3000), are left to that.
    /// </summary>
    private static bool IsTextMaybeBlank(ReadOnlySpan<byte> text)
    {
        for (int i = 0; i < text.Length; i++)
        {
            byte lead = text[i];
            if (lead <= (byte)' ') continue;
            if (lead == (byte)'&')
            {
                int length = text.Slice(i).IndexOf((byte)';');
                if (length < 0) return true;
                i += length;
                continue;
            }
            if (lead == 0xC2) i++;
            else if (lead is 0xE1 or 0xE2 or 0xE3) i += 2;
            else return false;
        }
        return true;
    }

    /// <summary>Whether a block's texts (between its w:t tags) may all be blank (<see cref="IsTextMaybeBlank"/>).</summary>
    public static bool MayBeBlank(ReadOnlySpan<byte> block)
    {
        while (true)
        {
            int open = block.IndexOf((byte)'<');
            if (open < 0) return true;
            block = block.Slice(open);
            int tagEnd = block.IndexOf((byte)'>') + 1;
            if (tagEnd == 0) return true;
            bool isText = OpensText(block.Slice(0, tagEnd));
            block = block.Slice(tagEnd);
            if (isText && !IsTextMaybeBlank(block.IndexOf((byte)'<') is var length and >= 0 ? block.Slice(0, length) : block)) return false;
        }
    }

    /// <summary>
    /// Whether a changed paragraph ends a section (before or after) and did not hold text both before and after: a list paragraph
    /// that ends a section is an item only with something in it (<see cref="DocxBodyBlockScanner"/> LookForContent), so the change
    /// may have made it one, or none. A scan of the two decides (DocxWindowedDocument.ChangesSectionEndItem).
    /// </summary>
    public static bool MayChangeSectionEndItem(ReadOnlySpan<byte> before, ReadOnlySpan<byte> after) =>
        !(HoldsText(before) && HoldsText(after)) && (EndsSection(before) || EndsSection(after));

    /// <summary>Whether a paragraph that held text ends a section and holds none now.</summary>
    public static bool EmptiesSectionEnd(ReadOnlySpan<byte> after) => !HoldsText(after) && EndsSection(after);

    private static bool EndsSection(ReadOnlySpan<byte> paragraph) => paragraph.IndexOf("<w:sectPr"u8) >= 0;

    /// <summary>Whether any w:t of the block holds a character (a space too).</summary>
    private static bool HoldsText(ReadOnlySpan<byte> block)
    {
        while (block.IndexOf("<w:t"u8) is var open and >= 0)
        {
            block = block.Slice(open);
            int tagEnd = block.IndexOf((byte)'>') + 1;
            if (tagEnd == 0) return false;
            if (OpensText(block.Slice(0, tagEnd)) && tagEnd < block.Length && block[tagEnd] != (byte)'<') return true;
            block = block.Slice(tagEnd);
        }
        return false;
    }

    private static bool OpensText(ReadOnlySpan<byte> tag) =>
        tag.StartsWith("<w:t"u8) && (tag[4] == (byte)'>' || tag[4] == (byte)' ') && tag[tag.Length - 2] != (byte)'/';
}
