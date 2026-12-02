namespace FastDocView.DocBinary;

/// <summary>
/// The header document's stories ([MS-DOC] 2.3.3 Headers, 2.8.22 Plcfhdd): the header document follows the footnotes and is
/// ccpHdd characters long; Plcfhdd (FibRgFcLcb97 pair 11, LibreOffice ww8scan.cxx:6032 read order) is a PLC of CPs only, one
/// per story start, counted from the header document's start. A non-empty story ends with a guard paragraph mark that is not
/// part of it; an empty story has the same CP as the next.
/// <list type="bullet">
/// <item>Word 97 and later: six separator stories (footnote / endnote separator, continuation separator, continuation notice),
/// then six stories for every section, in the order even header, odd header, even footer, odd footer, first header, first
/// footer ([MS-DOC] 2.3.3); LibreOffice reads story nI + (section + 1) * 6 (ww8par.cxx:2499, ww8par6.cxx:1259).</item>
/// <item>Word 6/95 and Word 1/2: only the stories present are stored. The Dop's grpfIhdt has a bit per separator story there is,
/// a section's sprmSGprfIhdt (sprm 153; Word 2: 128) a bit per header / footer story it has, in the same order (bit 0x01 even
/// header ... 0x20 first footer): LibreOffice WW8PLCF_HdFt (ww8scan.cxx:7495-7581, GetTextPos / UpdateIndex).</item>
/// </list>
/// A story's id (<see cref="WordDocumentHeaderFooterSet"/>) is its Plcfhdd story number minus the separators, plus 1: one id per
/// story, stable for the file, read back without any table. The PLC is small (a few CPs per section) and read at open.
/// </summary>
internal sealed class DocBinaryHeaderStories
{
    /// <summary>grpfIhdt bits ([MS-DOC] 2.3.3 story order; LibreOffice ww8scan.hxx:1592-1597 WW8_HEADER_EVEN ... WW8_FOOTER_FIRST).</summary>
    public const byte HeaderEven = 0x01, HeaderOdd = 0x02, FooterEven = 0x04, FooterOdd = 0x08, HeaderFirst = 0x10, FooterFirst = 0x20;
    private const int StoriesPerSection = 6;

    private readonly int[] _cps;            // Plcfhdd's CPs, the sorted prefix (LibreOffice TruncToSortedRange)
    private readonly int _storyCount;       // stories with a start and an end CP
    private readonly int _separatorCount;
    private readonly int _headerStoryStart; // the header document's first CP
    private readonly int _headerLength;     // ccpHdd
    private readonly bool _isWord6;

    public static readonly DocBinaryHeaderStories Empty = new([], 0, 0, 0, 0, false);

    private DocBinaryHeaderStories(int[] cps, int storyCount, int separatorCount, int headerStoryStart, int headerLength, bool isWord6)
    {
        _cps = cps;
        _storyCount = storyCount;
        _separatorCount = separatorCount;
        _headerStoryStart = headerStoryStart;
        _headerLength = headerLength;
        _isWord6 = isWord6;
    }

    /// <summary>Dop fFacingPages: different even and odd page headers ([MS-DOC] 2.7.2 DopBase bit A; LibreOffice ww8scan.cxx:7642-7643).</summary>
    public bool IsFacingPages { get; private init; }

    /// <summary>Reads Plcfhdd and the Dop's first word (fFacingPages; Word 6/95 / 1/2: grpfIhdt, the separators there are).</summary>
    public static DocBinaryHeaderStories Read(Stream tableStream, DocBinaryFileInformationBlock fib)
    {
        (uint offset, uint length) dop = fib.DocumentProperties;
        ushort dopWord = dop.length >= 2 && DocBinaryStructureReader.TryRead(tableStream, (dop.offset, 2)) is { } word ? BitConverter.ToUInt16(word, 0) : (ushort)0;
        bool isFacingPages = (dopWord & 0x0001) != 0;
        (uint offset, uint length) plc = fib.HeaderStories;
        if (fib.HeaderCharacterCount <= 0 || plc.length < 8 || DocBinaryStructureReader.TryRead(tableStream, plc) is not { } bytes)
            return new DocBinaryHeaderStories([], 0, 0, fib.HeaderStoryStart, 0, fib.IsWord6) { IsFacingPages = isFacingPages };
        int entries = (int)(plc.length / 4) - 1;
        var cps = new int[entries + 1];
        for (int i = 0; i <= entries; i++) cps[i] = BitConverter.ToInt32(bytes, i * 4);
        int storyCount = DocBinaryStructureReader.SortedEntryCount(i => cps[i], entries);
        // Word 6/95: the Dop's grpfIhdt (bits 8-15 of its first word) has a bit per separator story stored (ww8scan.cxx:7511-7513, 7648)
        int separators = fib.IsWord6 ? BitCount((byte)(dopWord >> 8)) : StoriesPerSection;
        return new DocBinaryHeaderStories(cps, storyCount, separators, fib.HeaderStoryStart, fib.HeaderCharacterCount, fib.IsWord6) { IsFacingPages = isFacingPages };
    }

    private static int BitCount(byte bits) { int n = 0; for (; bits != 0; bits &= (byte)(bits - 1)) n++; return n; }

    /// <summary>
    /// Word 97+: the footnote separator story (the first of the six separator stories, [MS-DOC] 2.3.3) as <see cref="RangeOf"/>
    /// gives a story; null when it has no content (Word then draws its own) or the file is Word 6/95 and older.
    /// </summary>
    public (int start, int end)? FootnoteSeparatorRange() => _isWord6 || _separatorCount < 1 ? null : StoryRange(0);

    /// <summary>
    /// The CP range (absolute, the guard paragraph mark left out) of story <paramref name="id"/>; null when the id names no story
    /// with content: as LibreOffice reads a story only when its length is at least 2 (contents + guard) and its start lies in
    /// the header document (ww8par.cxx:2440-2444 isValid_HdFt_CP, :2496-2500; [MS-DOC] 2.8.22: each CP below ccpHdd).
    /// </summary>
    public (int start, int end)? RangeOf(int id)
    {
        long story = (long)id - 1 + _separatorCount;
        return id < 1 ? null : StoryRange(story);
    }

    private (int start, int end)? StoryRange(long story)
    {
        if (story < 0 || story >= _storyCount) return null;
        int start = _cps[story], end = _cps[story + 1];
        if (start < 0 || start >= _headerLength || (long)end - start < 2) return null;
        end = Math.Min(end, _headerLength);                  // [MS-DOC] 2.8.22: the last story ends at ccpHdd - 1
        return end - 1 > start ? (_headerStoryStart + start, _headerStoryStart + end - 1) : null;
    }

    /// <summary>
    /// Each section's header / footer stories, previous sections' inherited ([MS-DOC] 2.3.3: "An empty header or footer story
    /// specifies that the header or footer of the corresponding type of the previous section is used. For the first section,
    /// an empty header or footer story specifies that it does not have a header or footer of this type").
    /// <list type="bullet">
    /// <item>Word 97+: the odd and first stories always count, the even ones only with fFacingPages (ww8par6.cxx:1237-1250).
    /// A story LibreOffice cannot read (shorter than 2, a start outside the header document) takes the previous section's,
    /// none for the first section (ww8par6.cxx:1252-1270: an empty one with no previous one is dropped; ww8par.cxx:2496-2567
    /// Read_HdFt copies the previous page style's otherwise). A first-page story is kept without sprmSFTitlePage: a later
    /// section may inherit it (ww8par.cxx:2508-2511); the paginator uses it only with a title page.</item>
    /// <item>Word 6/95, 1/2: the section's grpfIhdt (sprmSGprfIhdt) names the stories it has; one it does not name is none, one
    /// shorter than 2 takes the previous section's (ww8par.cxx:2492-2496, 2566-2567).</item>
    /// </list>
    /// </summary>
    /// <param name="word6Bits">Word 6/95, 1/2: each section's grpfIhdt (sprmSGprfIhdt, 0 when absent); ignored for Word 97+.</param>
    public WordDocumentHeaderFooterSet[] Resolve(int sectionCount, IReadOnlyList<byte> word6Bits)
    {
        var sets = new WordDocumentHeaderFooterSet[sectionCount];
        var previous = new int[StoriesPerSection];
        var current = new int[StoriesPerSection];
        long word6Story = _separatorCount;                   // Word 6: the running story index (WW8PLCF_HdFt m_nIdxOffset)
        for (int section = 0; section < sectionCount; section++)
        {
            byte bits = _isWord6 ? (section < word6Bits.Count ? word6Bits[section] : (byte)0)
                                 : (byte)(HeaderOdd | FooterOdd | HeaderFirst | FooterFirst | (IsFacingPages ? HeaderEven | FooterEven : 0));
            for (int k = 0; k < StoriesPerSection; k++)
            {
                current[k] = 0;
                if ((bits & (1 << k)) == 0) continue;
                long story = _isWord6 ? word6Story++ : _separatorCount + (long)section * StoriesPerSection + k;
                int id = story - _separatorCount + 1 is var candidate and > 0 and <= int.MaxValue ? (int)candidate : 0;
                current[k] = id > 0 && RangeOf(id) is not null ? id : previous[k];
            }
            sets[section] = new WordDocumentHeaderFooterSet(HeaderDefault: current[1], HeaderFirst: current[4], HeaderEven: current[0],
                                                            FooterDefault: current[3], FooterFirst: current[5], FooterEven: current[2]);
            Array.Copy(current, previous, StoriesPerSection);
        }
        return sets;
    }
}
