using System.IO.Compression;
using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// A one-section .docx's page setup before the on-demand index reaches it. A section's w:sectPr comes at its END in
/// document.xml, so a one-section document's only w:sectPr is the body's last child: until the index has read the whole body,
/// no block's section is known and the paged view can lay out nothing (<see cref="IWordDocumentWithSectionReach"/>). This pass
/// inflates the body once as a stream (nothing kept but the bytes after the first w:sectPr, at most <see cref="MaxTailBytes"/>)
/// and byte-searches it. When the body holds exactly one "&lt;w:sectPr" and one "&lt;w:body", and that w:sectPr is the body's
/// last child, the document has one section and its properties are that element: it is read by a <see cref="DocxBodyBlockScanner"/>
/// seeded at body level (the same code, the same settings and rels as the index's scanner), so the section equals the one the
/// index reads at the end. Anything else (several sections, a w:sectPrChange, a cell's w:sectPr, several bodies) gives null:
/// the index's own reach rules apply.
/// </summary>
internal sealed class DocxSingleSectionPrescan
{
    /// <summary>The bytes from the first w:sectPr to the end of the part: more means the w:sectPr is not the body's last child.</summary>
    public const int MaxTailBytes = 64 * 1024;

    public WordDocumentSection Layout { get; }
    public WordDocumentNoteNumberRule FootnoteRule { get; }
    public WordDocumentNoteNumberRule EndnoteRule { get; }
    public IReadOnlyList<string> HeaderFooterParts { get; }

    private DocxSingleSectionPrescan(WordDocumentSection layout, WordDocumentNoteNumberRule footnoteRule, WordDocumentNoteNumberRule endnoteRule,
                                     IReadOnlyList<string> headerFooterParts)
        => (Layout, FootnoteRule, EndnoteRule, HeaderFooterParts) = (layout, footnoteRule, endnoteRule, headerFooterParts);

    private static ReadOnlySpan<byte> SectionOpen => "<w:sectPr"u8;
    private static ReadOnlySpan<byte> SectionClose => "</w:sectPr>"u8;
    private static ReadOnlySpan<byte> BodyOpen => "<w:body"u8;
    private static ReadOnlySpan<byte> BodyClose => "</w:body>"u8;

    /// <summary>Null when the body is not one section ending in its own w:sectPr, or the entry is not a plain stored / deflated one.</summary>
    public static DocxSingleSectionPrescan? Run(Stream package, ZipEntryLocation entry, Func<DocxBodyBlockScanner> createScanner)
    {
        if (entry.CompressionMethod != ZipEntryLocation.MethodDeflate && entry.CompressionMethod != ZipEntryLocation.MethodStored) return null;
        using var raw = new ZipStoredEntryStream(package, entry.DataOffset, entry.CompressedSize);
        using Stream body = entry.IsDeflate ? new DeflateStream(raw, CompressionMode.Decompress) : raw;
        byte[]? tail;
        // a damaged entry: no prediction here (the old rule); the index's own scan reports the damage where it reads it
        try { tail = FindSingleSectionTail(body); }
        catch (InvalidDataException) { return null; }
        if (tail is null) return null;
        // the element: up to its first '>' when self-closing ("<w:sectPr .../>"), else through its "</w:sectPr>"
        int firstClose = tail.AsSpan().IndexOf((byte)'>');
        int end = tail.AsSpan().IndexOf(SectionClose);
        int fragmentLength = firstClose > 0 && tail[firstClose - 1] == (byte)'/' ? firstClose + 1 : end >= 0 ? end + SectionClose.Length : -1;
        if (fragmentLength < 0) return null;
        // the w:sectPr must be the body's last child: only white space between it and </w:body>
        ReadOnlySpan<byte> after = tail.AsSpan(fragmentLength);
        int bodyClose = after.IndexOf(BodyClose);
        if (bodyClose < 0 || !IsWhiteSpace(after.Slice(0, bodyClose))) return null;

        DocxBodyBlockScanner scanner = createScanner();
        scanner.SeedAtBodyLevel(0);
        var fedStream = new MemoryStream();
        fedStream.Write("<w:p></w:p>"u8.ToArray(), 0, 11);
        fedStream.Write(tail, 0, fragmentLength);
        fedStream.Write("</w:body>"u8.ToArray(), 0, 9);
        byte[] fed = fedStream.ToArray();
        scanner.Feed(fed, fed.Length);
        scanner.Finish();
        if (scanner.SectionLayouts.Count != 1) return null;
        return new DocxSingleSectionPrescan(scanner.SectionLayouts[0], scanner.SectionFootnoteRules[0], scanner.SectionEndnoteRules[0],
                                            scanner.HeaderFooterParts.ToArray());
    }

    /// <summary>The bytes from the only "&lt;w:sectPr" to the end of the part; null unless the part holds exactly one of it and
    /// exactly one "&lt;w:body" (each followed by white space, '&gt;' or '/'), and the tail fits <see cref="MaxTailBytes"/>.</summary>
    private static byte[]? FindSingleSectionTail(Stream body)
    {
        // Each read is searched for match starts in [0, limit); the last Carry bytes (a match starting there may end in the next
        // read) move to the front of the buffer and are searched with the next read, so every position is looked at once.
        const int Carry = 16;                                    // a pattern + its next byte fits
        byte[] buffer = new byte[Carry + DocxEntryInflation.ChunkSize];
        int carried = 0, sections = 0, bodies = 0;
        MemoryStream? tail = null;
        while (true)
        {
            int read = ReadFull(body, buffer, carried);
            bool isLast = read < buffer.Length - carried;
            int length = carried + read;
            int limit = isLast ? length : length - Carry;
            ReadOnlySpan<byte> span = buffer.AsSpan(0, length);
            sections += Count(span, SectionOpen, limit, out int firstSection);
            bodies += Count(span, BodyOpen, limit, out _);
            if (sections > 1 || bodies > 1) return null;
            if (tail is not null) tail.Write(buffer, 0, limit);
            else if (firstSection >= 0) { tail = new MemoryStream(); tail.Write(buffer, firstSection, limit - firstSection); }
            if (tail is { Length: > MaxTailBytes }) return null;
            if (isLast) break;
            Buffer.BlockCopy(buffer, limit, buffer, 0, length - limit);
            carried = length - limit;
        }
        return sections == 1 && bodies == 1 && tail is not null ? tail.ToArray() : null;
    }

    /// <summary>Matches of <paramref name="pattern"/> followed by white space, '&gt;' or '/' that start in [0, limit).</summary>
    private static int Count(ReadOnlySpan<byte> span, ReadOnlySpan<byte> pattern, int limit, out int first)
    {
        first = -1;
        int count = 0;
        for (int start = 0; start < limit;)
        {
            int found = span.Slice(start).IndexOf(pattern);
            if (found < 0 || start + found >= limit) break;
            int at = start + found, next = at + pattern.Length;
            if (next < span.Length && span[next] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n' or (byte)'>' or (byte)'/')
            {
                count++;
                if (first < 0) first = at;
            }
            start = at + 1;
        }
        return count;
    }

    private static bool IsWhiteSpace(ReadOnlySpan<byte> bytes)
    {
        foreach (byte b in bytes) if (b is not ((byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')) return false;
        return true;
    }

    /// <summary>Reads until the buffer is full from <paramref name="offset"/> or the stream ends; the bytes read.</summary>
    private static int ReadFull(Stream stream, byte[] buffer, int offset)
    {
        int total = 0;
        for (int read; offset + total < buffer.Length && (read = stream.Read(buffer, offset + total, buffer.Length - offset - total)) > 0;) total += read;
        return total;
    }
}
