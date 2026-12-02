namespace FastDocView.Rtf;

/// <summary>Which header / footer destination a story came from (RTF 1.5 spec "Headers and Footers": &lt;hdrctl&gt;).</summary>
internal enum RtfHeaderFooterKind : byte
{
    Header, HeaderLeft, HeaderRight, HeaderFirst, Footer, FooterLeft, FooterRight, FooterFirst,
    /// <summary>{\*\ftnsep}: the document's footnote separator (one for the document; not a section's story).</summary>
    FootnoteSeparator,
}

/// <summary>
/// The header and footer stories of an RTF file, found by the index pass: each {\header} ... {\footerf} group of the main text
/// with its byte range (after the destination word, up to its closing brace) and the parser snapshot there (interned) - what
/// a render needs to parse that group alone, never the body (as note blocks keep theirs, <see cref="RtfNoteBlockTable"/>).
/// Per section the six story ids of <see cref="WordDocumentHeaderFooterSet"/>, linked-to-previous resolved; and the document's
/// \facingp. A story's id is its place here + 1.
/// </summary>
internal sealed class RtfHeaderFooterTable
{
    public static readonly RtfHeaderFooterTable Empty = new([], [], [], [], [], [], false);

    /// <summary>Values per section in <see cref="SectionStories"/>: the order of <see cref="WordDocumentHeaderFooterSet"/>.</summary>
    public const int SectionStride = 6;

    private readonly long[] _starts, _ends;
    private readonly byte[] _kinds;
    private readonly int[] _snapshotIds;
    private readonly byte[][] _snapshots;

    /// <summary>Per section, <see cref="SectionStride"/> story ids (0 = none): header default, first, even, footer default, first, even.</summary>
    public int[] SectionStories { get; }

    /// <summary>\facingp: even pages use their own header / footer.</summary>
    public bool HasFacingPages { get; }

    public int Count => _starts.Length;

    public RtfHeaderFooterTable(long[] starts, long[] ends, byte[] kinds, int[] snapshotIds, byte[][] snapshots, int[] sectionStories, bool hasFacingPages)
    {
        _starts = starts;
        _ends = ends;
        _kinds = kinds;
        _snapshotIds = snapshotIds;
        _snapshots = snapshots;
        SectionStories = sectionStories;
        HasFacingPages = hasFacingPages;
    }

    public bool Contains(int id) => id >= 1 && id <= _starts.Length;

    /// <summary>The first {\*\ftnsep} group's story id; 0 when the document has none.</summary>
    public int FootnoteSeparatorId => Array.IndexOf(_kinds, (byte)RtfHeaderFooterKind.FootnoteSeparator) + 1;
    public long StartOf(int id) => _starts[id - 1];
    public long EndOf(int id) => _ends[id - 1];
    public RtfHeaderFooterKind KindOf(int id) => (RtfHeaderFooterKind)_kinds[id - 1];
    public byte[] SnapshotOf(int id) => _snapshots[_snapshotIds[id - 1]];

    /// <summary>Section <paramref name="section"/>'s stories (empty past the stored ones).</summary>
    public WordDocumentHeaderFooterSet SectionSet(int section)
    {
        int at = section * SectionStride;
        if (section < 0 || at + SectionStride > SectionStories.Length) return default;
        return new WordDocumentHeaderFooterSet(SectionStories[at], SectionStories[at + 1], SectionStories[at + 2], SectionStories[at + 3], SectionStories[at + 4], SectionStories[at + 5]);
    }

    /// <summary>
    /// A section's six ids from the groups it has itself (<paramref name="own"/>: the first story id of each <see cref="RtfHeaderFooterKind"/>,
    /// 0 = none) and the previous section's resolved ids. \header / \footer are "on all pages" and \headerr / \headerl "right / left
    /// pages only" (RTF 1.5 spec, Headers and Footers): default (odd) = \headerr, else \header; even = \headerl, else \header; first =
    /// \headerf. A slot the section leaves empty is the previous section's ("If no headers or footers are defined for a given section,
    /// the headers and footers from the previous section (if any) are used", ibid.; per slot, as LibreOffice links each one to the
    /// previous: writerfilter dmapper PropertyMap.cxx:1036-1147 copies the right / left / first header and footer of the previous
    /// page style separately, :2170-2180 unlinks only the one a section defines).
    /// </summary>
    public static int[] Resolve(ReadOnlySpan<int> own, ReadOnlySpan<int> previous)
    {
        int[] ids =
        [
            First(own[(int)RtfHeaderFooterKind.HeaderRight], own[(int)RtfHeaderFooterKind.Header]),
            own[(int)RtfHeaderFooterKind.HeaderFirst],
            First(own[(int)RtfHeaderFooterKind.HeaderLeft], own[(int)RtfHeaderFooterKind.Header]),
            First(own[(int)RtfHeaderFooterKind.FooterRight], own[(int)RtfHeaderFooterKind.Footer]),
            own[(int)RtfHeaderFooterKind.FooterFirst],
            First(own[(int)RtfHeaderFooterKind.FooterLeft], own[(int)RtfHeaderFooterKind.Footer]),
        ];
        for (int i = 0; i < ids.Length; i++)
            if (ids[i] == 0 && i < previous.Length) ids[i] = previous[i];
        return ids;

        static int First(int a, int b) => a != 0 ? a : b;
    }

    public void Write(BinaryWriter writer)
    {
        writer.Write(HasFacingPages);
        IndexBinaryArrays.WriteDeltaVarints(writer, _starts);
        IndexBinaryArrays.WriteVarints(writer, _ends.Select((end, i) => checked((int)(end - _starts[i]))).ToArray());
        IndexBinaryArrays.WriteVarints(writer, _kinds.Select(kind => (int)kind).ToArray());
        IndexBinaryArrays.WriteVarints(writer, _snapshotIds);
        IndexBinaryArrays.WriteVarints(writer, SectionStories);
        var raw = new List<byte>();
        IndexBinaryArrays.AppendVarint(raw, (uint)_snapshots.Length);
        foreach (byte[] snapshot in _snapshots)
        {
            IndexBinaryArrays.AppendVarint(raw, (uint)snapshot.Length);
            raw.AddRange(snapshot);
        }
        WordIndexDeflatedBlob.Write(writer, raw.ToArray());
    }

    public static RtfHeaderFooterTable Read(BinaryReader reader, long sourceLength, int sectionCount)
    {
        bool hasFacingPages = reader.ReadBoolean();
        long[] starts = IndexBinaryArrays.ReadDeltaVarints(reader);
        int[] lengths = IndexBinaryArrays.ReadVarints(reader);
        int[] kinds = IndexBinaryArrays.ReadVarints(reader);
        int[] snapshotIds = IndexBinaryArrays.ReadVarints(reader);
        int[] sectionStories = IndexBinaryArrays.ReadVarints(reader);
        byte[] raw = WordIndexDeflatedBlob.Read(reader);
        int count = starts.Length;
        if (lengths.Length != count || kinds.Length != count || snapshotIds.Length != count || sectionStories.Length != sectionCount * SectionStride
            || kinds.Any(kind => kind > (int)RtfHeaderFooterKind.FootnoteSeparator) || sectionStories.Any(id => id < 0 || id > count))
            throw new InvalidDataException("RTF index: header / footer stories do not match.");
        var ends = new long[count];
        for (int i = 0; i < count; i++)
        {
            ends[i] = starts[i] + lengths[i];
            if (starts[i] < 0 || lengths[i] < 0 || ends[i] > sourceLength) throw new InvalidDataException("RTF index: header / footer stories damaged.");
        }
        int position = 0;
        int snapshotCount = (int)IndexBinaryArrays.ReadVarint(raw, ref position);
        if (snapshotCount < 0 || snapshotCount > raw.Length) throw new InvalidDataException("RTF index: header / footer snapshots damaged.");
        var snapshots = new byte[snapshotCount][];
        for (int i = 0; i < snapshotCount; i++)
        {
            int length = (int)IndexBinaryArrays.ReadVarint(raw, ref position);
            if (length < 0 || length > raw.Length - position) throw new InvalidDataException("RTF index: header / footer snapshots damaged.");
            snapshots[i] = raw.AsSpan(position, length).ToArray();
            position += length;
        }
        if (snapshotIds.Any(id => (uint)id >= (uint)snapshotCount)) throw new InvalidDataException("RTF index: header / footer snapshots damaged.");
        return new RtfHeaderFooterTable(starts, ends, kinds.Select(kind => (byte)kind).ToArray(), snapshotIds, snapshots, sectionStories, hasFacingPages);
    }
}
