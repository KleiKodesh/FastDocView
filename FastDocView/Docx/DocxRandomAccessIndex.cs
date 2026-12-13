using System.Globalization;
using System.Text;
using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// The compact index of one .docx body. It no longer lists every block: it holds the deflate checkpoints
/// (positions + all sparse windows in one store), and per <b>span</b> (the blocks from the first block at
/// or after a checkpoint up to the next span's first block) one <see cref="DocxIndexAnchor"/>: that block's
/// index and offset, the block before it (so a window starting there needs no rescan of the previous
/// span), and the list-numbering state at that point. A block's position, kind, style, list label and
/// text length are recovered by rescanning its span from its anchor with the same
/// <see cref="DocxBodyBlockScanner"/> that built the index (<see cref="DocxCompactBlockTable"/>) — a few
/// ms, and the same bytes the renderer is about to read anyway. Index-time lists that a reader needs
/// without any scan stay: headings, note references, sections, bookmarks, the fields open at a block,
/// text-length totals per 64 blocks (scroll weights). Measured on a 91 MB body: ~45 KB, where the
/// per-block layout took 1.17 MB.
/// </summary>
public sealed class DocxRandomAccessIndex
{
    private const string Magic = "KHWORDIDX";
    private const int FormatVersion = 32;     // 32: the footnotes part's separator note (id, range among the notes'); 31: section page borders (w:pgBorders) in the layout table; 30: section vertical alignment (w:vAlign) in the layout flags; 29: both 28 (paged view: section page-number format, header / footer stories) and master's mc:Fallback rule; 28: per section its page number format (w:pgNumType w:fmt) and header / footer story ids (linked-to-previous resolved), the story → part table; 27: each section's whole page layout (paper size, columns, break type, direction, title page, header / footer distance, page number start) and the saved page breaks (w:lastRenderedPageBreak); 26: a note in a saved result Word replaces (recomputed DATE ...) is not numbered or listed; 25: a separated open field is stored locked ('L') / dirty ('D') / plain ('S') - restored as at its separator; 24: a note reference in a field code is a placeholder in the open-field stacks (the field-type rule); 23: per-section top / bottom margins; 22: per-section footnote / endnote numbering (numFmt / numStart / numRestart); 21: a symbol bullet resolved against the level's Latin font only (not w:cs); 20: list label CSS for both the Latin and the complex-script set; 19: picture bullets (numPicBullet); 18: list labels in every Word number format, symbol-font bullets resolved; 17: gutter placement (w:rtlGutter / w:gutterAtTop) in section widths; 16: section column lefts; 15: XE / TA entries;     // 14: field counters (SEQ / AUTONUM / LISTNUM) in the open-field stacks; 12: compact per-block tables; 13: no per-block tables — span anchors + list counter state, one window store, Elias-Fano block lists ; master 27: fields, note references and bookmarks in an mc:Fallback after an mc:Choice are not followed (the Choice is shown); 26: a note in a saved result Word replaces (recomputed DATE ...) is not numbered or listed; 25: a separated open field is stored locked ('L') / dirty ('D') / plain ('S') - restored as at its separator; 24: a note reference in a field code is a placeholder in the open-field stacks (the field-type rule); 23: per-section top / bottom margins; 22: per-section footnote / endnote numbering (numFmt / numStart / numRestart); 21: a symbol bullet resolved against the level's Latin font only (not w:cs); 20: list label CSS for both the Latin and the complex-script set; 19: picture bullets (numPicBullet); 18: list labels in every Word number format, symbol-font bullets resolved; 17: gutter placement (w:rtlGutter / w:gutterAtTop) in section widths; 16: section column lefts; 15: XE / TA entries;     // 14: field counters (SEQ / AUTONUM / LISTNUM) in the open-field stacks; 12: compact per-block tables; 13: no per-block tables — span anchors + list counter state, one window store, Elias-Fano block lists
    public const int TextLengthGroupSize = 64;
    /// <summary>Output bytes between span anchors: a random block rescans at most this much (~1-2 ms) on top of the inflate from its checkpoint.</summary>
    public const long AnchorSpanBytes = 256 << 10;

    public long SourceFileLength { get; }
    public long SourceLastWriteTicksUtc { get; }
    public ZipEntryLocation DocumentEntry { get; }
    public string RootOpenTag { get; }
    public long BodyEndOffset { get; }
    public IReadOnlyList<DeflateCheckpoint> Checkpoints { get; }
    public int BlockCount { get; }
    public DocxIndexAnchor[] Anchors { get; }
    /// <summary>Sum of the text lengths of blocks [64 i, 64 i + 64) (from <see cref="Records"/> when the index has them, made at the first ask).</summary>
    public int[] TextLengthGroupTotals => _textLengthGroupTotals ??= Records!.GroupTotals(TextLengthGroupSize);
    private int[]? _textLengthGroupTotals;
    /// <summary>The headings in block order (from <see cref="Records"/> when the index has them, listed at the first ask).</summary>
    public WordDocumentHeading[] Headings => _headings ??= Records!.Headings();
    private WordDocumentHeading[]? _headings;
    public DocxNoteReference[] NoteReferences { get; }      // in body order
    public DocxNotesPartIndex? FootnotesPart { get; }
    public DocxNotesPartIndex? EndnotesPart { get; }
    /// <summary>Blocks (ascending) where a complex field is open at the start, and the index into <see cref="OpenFieldStacks"/> for each.</summary>
    public int[] OpenFieldBlocks { get; private set; } = [];
    public int[] OpenFieldIds { get; private set; } = [];
    public string[] OpenFieldStacks { get; private set; } = [];
    /// <summary>Per section: its last block (inclusive) and its page layout (see DocxBodyBlockScanner; FirstBlockIndex unused).</summary>
    public int[] SectionLastBlocks { get; private set; } = [];
    public WordDocumentSection[] SectionLayouts { get; private set; } = [];
    /// <summary>The header / footer stories (<see cref="WordDocumentSection.Headers"/>): story id i + 1 is the package part at i.</summary>
    public string[] HeaderFooterParts { get; private set; } = [];
    /// <summary>The saved page breaks (w:lastRenderedPageBreak) in body order; PageIndex is the anchor's position + 1.</summary>
    public WordDocumentPageAnchor[] PageAnchors
    {
        get => _pageAnchors ??= FreshRecords?.PageAnchors() ?? [];
        private set => _pageAnchors = value;
    }
    private WordDocumentPageAnchor[]? _pageAnchors;
    /// <summary>Per section: its footnote and endnote numbering rules (<see cref="WordDocumentNoteNumberRule.Serialize"/>).</summary>
    public WordDocumentNoteNumberRule[] SectionFootnoteRules { get; private set; } = [];
    public WordDocumentNoteNumberRule[] SectionEndnoteRules { get; private set; } = [];
    /// <summary>Bookmarks in body order: name and the block it marks (see DocxBodyBlockScanner.BookmarkNames).</summary>
    public string[] BookmarkNames { get; private set; } = [];
    public int[] BookmarkBlocks { get; private set; } = [];

    /// <summary>XE / TA field codes with their blocks ("block U+0001 code", DocxBodyBlockScanner.IndexEntries).</summary>
    public string[] IndexEntries { get; private set; } = [];

    /// <summary>
    /// This index for the same document after a save of run edits (docs/EDITING-PLAN.md, step 4): the new file's stamp and
    /// part locations, the new body checkpoints, every byte position shifted by <paramref name="shift"/>, the given
    /// text-length group totals, headings and saved page breaks. Every block-level fact (kinds, styles, list state, notes, fields,
    /// bookmarks, sections, pages) is carried over: run edits change none of them.
    /// </summary>
    internal DocxRandomAccessIndex Rebased(long sourceFileLength, long sourceLastWriteTicksUtc, ZipEntryLocation documentEntry,
                                           IReadOnlyList<DeflateCheckpoint> checkpoints, Func<long, long> shift, int[]? textLengthGroupTotals,
                                           WordDocumentHeading[]? headings, WordDocumentPageAnchor[]? pageAnchors,
                                           DocxNotesPartIndex? footnotesPart, DocxNotesPartIndex? endnotesPart)
    {
        DocxIndexAnchor[] anchors = Anchors
            .Select(a => a with { Offset = shift(a.Offset), PreviousBlockOffset = a.PreviousBlockOffset < 0 ? a.PreviousBlockOffset : shift(a.PreviousBlockOffset) })
            .ToArray();
        return new DocxRandomAccessIndex(sourceFileLength, sourceLastWriteTicksUtc, documentEntry, RootOpenTag, shift(BodyEndOffset), checkpoints,
                                         BlockCount, anchors, textLengthGroupTotals, headings, NoteReferences, footnotesPart, endnotesPart)
        {
            OpenFieldBlocks = OpenFieldBlocks, OpenFieldIds = OpenFieldIds, OpenFieldStacks = OpenFieldStacks,
            SectionLastBlocks = SectionLastBlocks, SectionLayouts = SectionLayouts, HeaderFooterParts = HeaderFooterParts,
            _pageAnchors = pageAnchors, SectionFootnoteRules = SectionFootnoteRules, SectionEndnoteRules = SectionEndnoteRules,
            BookmarkNames = BookmarkNames, BookmarkBlocks = BookmarkBlocks, IndexEntries = IndexEntries,
        };
    }

    /// <summary>
    /// In-memory mode: every block's text length (what <see cref="TextLengthGroupTotals"/> sums), so an edit that adds or
    /// removes blocks regroups the totals without a scan. Null in sidecar mode and in an index read from a sidecar.
    /// </summary>
    internal int[]? BlockTextLengths { get; private set; }

    internal DocxRandomAccessIndex WithBlockTextLengths(int[]? lengths)
    {
        BlockTextLengths = lengths;
        return this;
    }

    /// <summary>
    /// The held body's block records (text lengths, headings, page breaks) as a tree (<see cref="DocxBlockRecordTree"/>), made
    /// from <see cref="BlockTextLengths"/> at the first block-changing edit and from then on shared by the index of every
    /// edit (each edit changes it in place, O(changed blocks · log n)). Null when the index has no per-block lengths (sidecar).
    /// </summary>
    internal DocxBlockRecordTree? Records
    {
        get
        {
            if (_records is null && BlockTextLengths is { } lengths) Records = new DocxBlockRecordTree(lengths, Headings, PageAnchors);
            return FreshRecords;
        }
        private set
        {
            _records = value;
            _recordsVersion = value?.Version ?? 0;
        }
    }
    private DocxBlockRecordTree? _records;
    /// <summary>The <see cref="DocxBlockRecordTree.Version"/> this index describes (as DocxPieceTreeStream holds its tree's).</summary>
    private long _recordsVersion;

    /// <summary>
    /// The shared records, when they are still the ones this index describes; an older index (an edit changed the tree in
    /// place since) refuses to answer from them instead of answering for a newer body.
    /// </summary>
    private DocxBlockRecordTree? FreshRecords =>
        _records is { } records && records.Version != _recordsVersion
            ? throw new InvalidOperationException("This index is older than the block records it shares: an edit changed them since it was made.")
            : _records;

    /// <summary>Whether a block-changing edit can update this index locally (it knows every block's text length).</summary>
    internal bool HasBlockRecords => _records is not null || BlockTextLengths is not null;

    /// <summary>
    /// This index (a <see cref="Rebased"/> copy) over <paramref name="records"/>, changed in place after it was made (a
    /// one-block edit): its lists are made from them at the next ask.
    /// </summary>
    internal DocxRandomAccessIndex WithRecords(DocxBlockRecordTree records)
    {
        Records = records;
        BlockTextLengths = null;
        _textLengthGroupTotals = null;
        _headings = null;
        _pageAnchors = null;
        _estimatedGroup = -1;
        return this;
    }

    /// <summary>
    /// This index after blocks [<paramref name="first"/>, first + <paramref name="removed"/>) of the held body were replaced
    /// by the blocks <paramref name="inserted"/> found (a scanner seeded at the first block's start offset and fed the new
    /// bytes): VS Code's line index after an edit - the facts of the blocks before stay, those after shift by the block and
    /// byte deltas, the new blocks' own facts come from <paramref name="inserted"/>. No scan of the body. The caller has
    /// made sure the replaced and the new blocks hold nothing whose effect reaches other blocks (list items, fields, notes,
    /// bookmarks, section breaks, index entries). Needs <see cref="Records"/>; null when the index has none (sidecar).
    /// </summary>
    /// <summary>For tests: Stopwatch ticks spent in <see cref="WithBlocksReplaced"/> (the index update of a block-changing edit).</summary>
    internal static long WithBlocksReplacedTicks;

    internal DocxRandomAccessIndex? WithBlocksReplaced(int first, int removed, long oldEnd, long byteDelta, DocxBodyBlockScanner inserted)
    {
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        try { return WithBlocksReplacedTimed(first, removed, oldEnd, byteDelta, inserted); }
        finally { WithBlocksReplacedTicks += System.Diagnostics.Stopwatch.GetTimestamp() - began; }
    }

    private DocxRandomAccessIndex? WithBlocksReplacedTimed(int first, int removed, long oldEnd, long byteDelta, DocxBodyBlockScanner inserted)
    {
        if (Records is not { } records) return null;
        int added = inserted.BlockStartOffsets.Count;
        if (added == 0 || removed <= 0 || first + removed > BlockCount) return null;
        int lastOld = first + removed - 1, delta = added - removed;
        long Shift(long offset) => offset >= oldEnd ? offset + byteDelta : offset;
        int Block(int block) => block > lastOld ? block + delta : block;

        string? StyleOfInserted(int block) => inserted.BlockStyleIds[block] is var style and >= 0 ? inserted.StyleIdTable[style] : null;
        var anchors = new List<DocxIndexAnchor>(Anchors.Length + 4);
        byte[] pending = [];
        int next = 0;
        for (; next < Anchors.Length && Anchors[next].FirstBlock <= first; next++) anchors.Add(Anchors[next]);
        // anchors inside the replaced blocks go; their list-state changes (made by blocks before the range) move on to the next anchor
        for (; next < Anchors.Length && Anchors[next].FirstBlock <= lastOld; next++)
            pending = DocxHtml.DocxListCounter.ApplyDelta(pending, Anchors[next].ListStateDelta);
        // New anchors in the inserted blocks, a span apart, as the index pass places them. Their list state is the one at the
        // range's start: the changes since the last kept anchor are made by blocks before the range (it holds no list item),
        // and an anchor right after the range carries exactly those (its delta's values are absolute: applied twice, the same).
        // Otherwise (no anchor there, or blocks after the range before it) those changes are not known apart: no new anchor.
        bool knowsStart = next < Anchors.Length && Anchors[next].FirstBlock == lastOld + 1 && anchors.Count > 0;
        byte[] carried = knowsStart ? DocxHtml.DocxListCounter.ApplyDelta(pending, Anchors[next].ListStateDelta) : [];
        long nextAnchorAt = knowsStart ? anchors[anchors.Count - 1].Offset + AnchorSpanBytes : long.MaxValue;
        for (int block = 1; block < added; block++)
        {
            long offset = inserted.BlockStartOffsets[block];
            if (offset < nextAnchorAt) continue;
            anchors.Add(new DocxIndexAnchor(first + block, offset, inserted.BlockStartOffsets[block - 1], inserted.BlockKinds[block - 1],
                                            StyleOfInserted(block - 1), carried));
            carried = [];
            pending = [];
            nextAnchorAt = offset + AnchorSpanBytes;
        }
        for (; next < Anchors.Length; next++)
        {
            DocxIndexAnchor anchor = Anchors[next];
            DocxIndexAnchor moved = anchor.FirstBlock == lastOld + 1
                ? anchor with { PreviousBlockOffset = inserted.BlockStartOffsets[added - 1], PreviousBlockKind = inserted.BlockKinds[added - 1],
                                PreviousStyleId = StyleOfInserted(added - 1) }
                : anchor with { PreviousBlockOffset = anchor.PreviousBlockOffset < 0 ? anchor.PreviousBlockOffset : Shift(anchor.PreviousBlockOffset) };
            moved = moved with { FirstBlock = anchor.FirstBlock + delta, Offset = Shift(anchor.Offset) };
            if (pending.Length > 0) { moved = moved with { ListStateDelta = DocxHtml.DocxListCounter.ApplyDelta(pending, anchor.ListStateDelta) }; pending = []; }
            anchors.Add(moved);
        }

        int blockCount = BlockCount + delta;
        DocxNoteReference[] notes = NoteReferencesSpliced(first, lastOld, delta, inserted.NoteReferences);
        string[] indexEntries = IndexEntries.Select(entry =>
        {
            int split = entry.IndexOf('\u0001');
            int block = int.Parse(entry.Substring(0, split), System.Globalization.CultureInfo.InvariantCulture);
            return Block(block).ToString(System.Globalization.CultureInfo.InvariantCulture) + entry.Substring(split);
        }).ToArray();
        // the block records last, every check done: blocks [first, lastOld] become the new ones (VS Code delete + insert)
        records.Replace(first, removed, inserted.BlockTextLengths, inserted.Headings, inserted.PageAnchors);
        return new DocxRandomAccessIndex(SourceFileLength, SourceLastWriteTicksUtc, DocumentEntry, RootOpenTag, Shift(BodyEndOffset), Checkpoints,
                                         blockCount, anchors.ToArray(), null, null, notes, FootnotesPart, EndnotesPart)
        {
            OpenFieldBlocks = OpenFieldBlocks.Select(Block).ToArray(), OpenFieldIds = OpenFieldIds, OpenFieldStacks = OpenFieldStacks,
            SectionLastBlocks = SectionLastBlocks.Select(Block).ToArray(), SectionLayouts = SectionLayouts, HeaderFooterParts = HeaderFooterParts,
            SectionFootnoteRules = SectionFootnoteRules, SectionEndnoteRules = SectionEndnoteRules,
            BookmarkNames = BookmarkNames, BookmarkBlocks = BookmarkBlocks.Select(Block).ToArray(), IndexEntries = indexEntries,
            Records = records,
        };
    }

    /// <summary>
    /// The note references after blocks [<paramref name="first"/>, <paramref name="lastOld"/>] were replaced: those before
    /// stay, the replaced blocks' go, the new blocks' (<paramref name="inserted"/>, numbered from 1 per kind by their own scan)
    /// come in numbered on from the last auto-numbered reference of their kind before the range, and those after move by
    /// <paramref name="blockDelta"/> blocks and by the change in auto-numbered references of their kind. LibreOffice does the
    /// same over its sorted footnote array (sw/source/core/doc/ftnidx.cxx SwFootnoteIdxs::UpdateFootnote: numbers counted on
    /// from the changed position; a custom mark, GetNumStr() not empty, keeps no number). The same array when nothing moved.
    /// </summary>
    private DocxNoteReference[] NoteReferencesSpliced(int first, int lastOld, int blockDelta, List<DocxNoteReference> inserted)
    {
        int start = LowerBound(first), end = LowerBound(lastOld + 1);
        if (start == end && inserted.Count == 0 && (blockDelta == 0 || end == NoteReferences.Length)) return NoteReferences;
        var numberBefore = new int[2];
        var found = new bool[2];
        for (int i = start - 1; i >= 0 && !(found[0] && found[1]); i--)
        {
            DocxNoteReference reference = NoteReferences[i];
            int kind = (int)reference.Kind;
            if (found[kind] || reference.Number == 0) continue;
            numberBefore[kind] = reference.Number;
            found[kind] = true;
        }
        var removedNumbered = new int[2];
        for (int i = start; i < end; i++) if (NoteReferences[i].Number > 0) removedNumbered[(int)NoteReferences[i].Kind]++;
        var addedNumbered = new int[2];
        if (blockDelta == 0 && end - start == inserted.Count)
        {
            // the same references in the same blocks (typing in a paragraph that holds one): the same array, nothing moved
            bool same = true;
            for (int i = 0; i < inserted.Count && same; i++)
            {
                DocxNoteReference was = NoteReferences[start + i], now = inserted[i];
                same = was.Kind == now.Kind && was.NoteId == now.NoteId && was.BlockIndex == now.BlockIndex + first
                       && (was.Number == 0) == (now.Number == 0) && (now.Number == 0 || was.Number == numberBefore[(int)now.Kind] + now.Number);
            }
            if (same) return NoteReferences;
        }
        var result = new DocxNoteReference[NoteReferences.Length - (end - start) + inserted.Count];
        Array.Copy(NoteReferences, 0, result, 0, start);
        int at = start;
        foreach (DocxNoteReference reference in inserted)
        {
            int kind = (int)reference.Kind;
            if (reference.Number > 0) addedNumbered[kind]++;
            result[at++] = reference with { BlockIndex = reference.BlockIndex + first, Number = reference.Number > 0 ? numberBefore[kind] + reference.Number : 0 };
        }
        for (int i = end; i < NoteReferences.Length; i++)
        {
            DocxNoteReference reference = NoteReferences[i];
            int kind = (int)reference.Kind;
            result[at++] = reference with
            {
                BlockIndex = reference.BlockIndex + blockDelta,
                Number = reference.Number > 0 ? reference.Number + addedNumbered[kind] - removedNumbered[kind] : 0,
            };
        }
        return result;
    }

    internal DocxRandomAccessIndex WithIndexEntries(string[] entries)
    {
        IndexEntries = entries;
        return this;
    }
    private Dictionary<string, int>? _bookmarkLookup;

    public DocxRandomAccessIndex(long sourceFileLength, long sourceLastWriteTicksUtc, ZipEntryLocation documentEntry,
                                 string rootOpenTag, long bodyEndOffset, IReadOnlyList<DeflateCheckpoint> checkpoints,
                                 int blockCount, DocxIndexAnchor[] anchors, int[]? textLengthGroupTotals,
                                 WordDocumentHeading[]? headings, DocxNoteReference[] noteReferences,
                                 DocxNotesPartIndex? footnotesPart, DocxNotesPartIndex? endnotesPart)
    {
        SourceFileLength = sourceFileLength;
        SourceLastWriteTicksUtc = sourceLastWriteTicksUtc;
        DocumentEntry = documentEntry;
        RootOpenTag = rootOpenTag;
        BodyEndOffset = bodyEndOffset;
        Checkpoints = checkpoints;
        BlockCount = blockCount;
        Anchors = anchors;
        _textLengthGroupTotals = textLengthGroupTotals;
        _headings = headings;
        NoteReferences = noteReferences;
        FootnotesPart = footnotesPart;
        EndnotesPart = endnotesPart;
    }

    internal DocxRandomAccessIndex WithBookmarks(string[] names, int[] blocks)
    {
        BookmarkNames = names;
        BookmarkBlocks = blocks;
        _bookmarkLookup = null;
        return this;
    }

    internal DocxRandomAccessIndex WithSections(int[] sectionLastBlocks, WordDocumentSection[] sectionLayouts,
                                                WordDocumentNoteNumberRule[] footnoteRules, WordDocumentNoteNumberRule[] endnoteRules)
    {
        SectionFootnoteRules = footnoteRules;
        SectionEndnoteRules = endnoteRules;
        SectionLastBlocks = sectionLastBlocks;
        SectionLayouts = sectionLayouts;
        return this;
    }

    internal DocxRandomAccessIndex WithHeaderFooterParts(string[] parts)
    {
        HeaderFooterParts = parts;
        return this;
    }

    internal DocxRandomAccessIndex WithPageAnchors(WordDocumentPageAnchor[] anchors)
    {
        PageAnchors = anchors;
        return this;
    }

    /// <summary>From the scanner's per-block ids (-1 = none): only the set blocks are kept.</summary>
    internal DocxRandomAccessIndex WithOpenFields(IReadOnlyList<int> blockOpenFieldIds, string[] openFieldStacks)
    {
        var blocks = new List<int>();
        var ids = new List<int>();
        for (int block = 0; block < blockOpenFieldIds.Count; block++)
            if (blockOpenFieldIds[block] >= 0) { blocks.Add(block); ids.Add(blockOpenFieldIds[block]); }
        OpenFieldBlocks = blocks.ToArray();
        OpenFieldIds = ids.ToArray();
        OpenFieldStacks = openFieldStacks;
        return this;
    }

    private DocxRandomAccessIndex WithOpenFieldPairs(int[] blocks, int[] ids, string[] stacks)
    {
        OpenFieldBlocks = blocks;
        OpenFieldIds = ids;
        OpenFieldStacks = stacks;
        return this;
    }

    /// <summary>The fields open where a block starts (see DocxBodyBlockScanner.OpenFieldStacks), or null.</summary>
    public string? OpenFieldsAt(int blockIndex)
    {
        int position = Array.BinarySearch(OpenFieldBlocks, blockIndex);
        return position >= 0 ? OpenFieldStacks[OpenFieldIds[position]] : null;
    }

    /// <summary>The block a bookmark marks (the first one of that name, as Word resolves duplicates), or null.</summary>
    public int? BlockOfBookmark(string name)
    {
        if (_bookmarkLookup is null)
        {
            var lookup = new Dictionary<string, int>(BookmarkNames.Length, StringComparer.Ordinal);
            for (int i = 0; i < BookmarkNames.Length; i++)
                if (!lookup.ContainsKey(BookmarkNames[i])) lookup[BookmarkNames[i]] = Math.Min(BookmarkBlocks[i], Math.Max(0, BlockCount - 1));
            _bookmarkLookup = lookup;
        }
        return _bookmarkLookup.TryGetValue(name, out int block) ? block : null;
    }

    private byte[]?[]? _anchorStates;

    /// <summary>
    /// The list-numbering state at anchor <paramref name="anchorIndex"/> (what the span's scan starts counting from): the
    /// deltas applied from the start, each anchor's full state kept once computed (a few hundred bytes per anchor).
    /// </summary>
    public byte[] ListStateOf(int anchorIndex)
    {
        _anchorStates ??= new byte[]?[Anchors.Length];
        if (_anchorStates[anchorIndex] is { } known) return known;
        int from = anchorIndex;
        while (from > 0 && _anchorStates[from - 1] is null) from--;
        byte[] current = from > 0 ? _anchorStates[from - 1]! : [];
        for (int i = from; i <= anchorIndex; i++) _anchorStates[i] = current = DocxHtml.DocxListCounter.ApplyDelta(current, Anchors[i].ListStateDelta);
        return current;
    }

    /// <summary>The anchor (span) a block belongs to: the last anchor whose first block is ≤ the block.</summary>
    public int AnchorIndexOf(int blockIndex)
    {
        int low = 0, high = Anchors.Length - 1;
        while (low < high)
        {
            int middle = (low + high + 1) / 2;
            if (Anchors[middle].FirstBlock <= blockIndex) low = middle; else high = middle - 1;
        }
        return low;
    }

    /// <summary>The average text length of the block's 64-block group — the scroll weight before the span is scanned.</summary>
    public int EstimatedTextLength(int blockIndex)
    {
        if ((uint)blockIndex >= (uint)BlockCount) return 0;
        int group = blockIndex / TextLengthGroupSize;
        int members = Math.Min(TextLengthGroupSize, BlockCount - group * TextLengthGroupSize);
        if (_textLengthGroupTotals is null && FreshRecords is { } records)
        {
            // two O(log n) sums per group, the last group kept (callers walk blocks in order)
            if (_estimatedGroup != group)
            {
                _estimatedGroupTotal = (int)(records.TextBefore(group * TextLengthGroupSize + members) - records.TextBefore(group * TextLengthGroupSize));
                _estimatedGroup = group;
            }
            return _estimatedGroupTotal / members;
        }
        return TextLengthGroupTotals[group] / members;
    }

    private int _estimatedGroup = -1, _estimatedGroupTotal;

    /// <summary>The note references inside blocks [first, last] — a slice of the body-ordered array.</summary>
    public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex)
    {
        int start = LowerBound(firstBlockIndex), end = LowerBound(lastBlockIndex + 1);
        return NoteReferences.AsSpan(start, end - start);
    }

    private int LowerBound(int blockIndex)
    {
        int low = 0, high = NoteReferences.Length;
        while (low < high)
        {
            int middle = (low + high) / 2;
            if (NoteReferences[middle].BlockIndex < blockIndex) low = middle + 1; else high = middle;
        }
        return low;
    }

    public bool MatchesSource(long fileLength, long lastWriteTicksUtc)
        => fileLength == SourceFileLength && lastWriteTicksUtc == SourceLastWriteTicksUtc;

    public bool MatchesSource(string documentPath)
    {
        var info = new FileInfo(documentPath);
        return info.Exists && MatchesSource(info.Length, info.LastWriteTimeUtc.Ticks);
    }

    // ── serialisation ─────────────────────────────────────────────────────────────────

    /// <summary>Bytes per section of the serialised index — for size reports.</summary>
    public IReadOnlyList<(string section, long bytes)> SizeBreakdown()
    {
        var sizes = new List<(string, long)>();
        using var buffer = new MemoryStream();
        Write(buffer, sizes);
        return sizes;
    }

    public void Write(Stream destination) => Write(destination, null);

    private void Write(Stream destination, List<(string, long)>? sizes)
    {
        var writer = new BinaryWriter(destination, Encoding.UTF8, leaveOpen: true);
        long mark = destination.Position;
        void Section(string name) { writer.Flush(); sizes?.Add((name, destination.Position - mark)); mark = destination.Position; }
        writer.Write(Magic);
        writer.Write(FormatVersion);
        writer.Write(SourceFileLength);
        writer.Write(SourceLastWriteTicksUtc);
        WriteEntry(writer, DocumentEntry);
        IndexBinaryArrays.WriteCompressedString(writer, RootOpenTag);
        writer.Write(BodyEndOffset);
        writer.Write(BlockCount);
        Section("header");
        DeflateCheckpointTable.Write(writer, Checkpoints);
        Section("checkpoints + windows");
        DocxIndexAnchor.WriteAll(writer, Anchors);
        Section("anchors (list state)");
        IndexBinaryArrays.WriteVarints(writer, TextLengthGroupTotals);
        Section("text-length groups");

        // headings: blocks as Elias-Fano, then level + text each
        new EliasFanoSequence(Headings.Select(h => h.BlockIndex).ToArray()).Write(writer);
        foreach (WordDocumentHeading heading in Headings) { writer.Write((byte)heading.Level); writer.Write(heading.Text); }
        Section("headings");
        // note references: blocks as Elias-Fano; kind, id and number as varints (ids / numbers delta-coded per kind: Word numbers in order)
        new EliasFanoSequence(NoteReferences.Select(r => r.BlockIndex).ToArray()).Write(writer);
        var noteBytes = new List<byte>(NoteReferences.Length * 3);
        var previousId = new int[2];
        var previousNumber = new int[2];
        foreach (DocxNoteReference reference in NoteReferences)
        {
            int kind = (int)reference.Kind;
            noteBytes.Add((byte)kind);
            IndexBinaryArrays.AppendVarint(noteBytes, Zigzag(reference.NoteId - previousId[kind]));
            IndexBinaryArrays.AppendVarint(noteBytes, Zigzag(reference.Number - previousNumber[kind]));
            previousId[kind] = reference.NoteId;
            previousNumber[kind] = reference.Number;
        }
        writer.Write(noteBytes.Count);
        writer.Write(noteBytes.ToArray());
        Section("note references");
        foreach (DocxNotesPartIndex? part in new[] { FootnotesPart, EndnotesPart })
        {
            writer.Write(part is not null);
            part?.Write(writer);
            Section(part is null ? "no notes part" : $"notes part {part.Entry.Name} ({part.NoteIds.Length} notes, {part.Checkpoints.Count} checkpoints)");
        }
        IndexBinaryArrays.WriteCompressedStrings(writer, OpenFieldStacks);
        IndexBinaryArrays.WriteDeltaVarints(writer, OpenFieldBlocks);
        IndexBinaryArrays.WriteVarints(writer, OpenFieldIds);
        Section($"open fields ({OpenFieldBlocks.Length} blocks)");
        IndexBinaryArrays.WriteDeltaVarints(writer, SectionLastBlocks);
        // layouts: a few distinct ones over many sections -> a table of layouts + one id per section
        var layoutTable = new List<WordDocumentSection>();
        var layoutIds = new int[SectionLayouts.Length];
        var layoutLookup = new Dictionary<WordDocumentSection, int>();
        for (int i = 0; i < SectionLayouts.Length; i++)
        {
            WordDocumentSection layout = SectionLayouts[i].At(0);
            if (!layoutLookup.TryGetValue(layout, out int id)) { id = layoutTable.Count; layoutTable.Add(layout); layoutLookup[layout] = id; }
            layoutIds[i] = id;
        }
        var pageNumberFormats = new List<string>();     // the layouts' page number formats: an index + 1 into this table, 0 = decimal
        foreach (WordDocumentSection layout in layoutTable)
            if (layout.PageNumberFormat is { } format && !pageNumberFormats.Contains(format)) pageNumberFormats.Add(format);
        IndexBinaryArrays.WriteCompressedStrings(writer, pageNumberFormats.ToArray());
        IndexBinaryArrays.WriteVarints(writer, layoutTable.SelectMany(layout => LayoutFields(layout, pageNumberFormats)).ToArray());
        IndexBinaryArrays.WriteVarints(writer, layoutIds);
        IndexBinaryArrays.WriteCompressedStrings(writer, SectionFootnoteRules.Select(rule => rule.Serialize()).ToArray());
        IndexBinaryArrays.WriteCompressedStrings(writer, SectionEndnoteRules.Select(rule => rule.Serialize()).ToArray());
        IndexBinaryArrays.WriteCompressedStrings(writer, HeaderFooterParts);
        Section("sections");
        // saved page breaks: blocks as Elias-Fano, the at-block-start flags as bits; PageIndex is implicit (position + 1)
        new EliasFanoSequence(PageAnchors.Select(anchor => anchor.BlockIndex).ToArray()).Write(writer);
        var startBits = new byte[(PageAnchors.Length + 7) / 8];
        for (int i = 0; i < PageAnchors.Length; i++) if (PageAnchors[i].IsAtBlockStart) startBits[i >> 3] |= (byte)(1 << (i & 7));
        IndexBinaryArrays.Write(writer, startBits);
        Section($"page anchors ({PageAnchors.Length})");
        IndexBinaryArrays.WriteCompressedStrings(writer, BookmarkNames);
        new EliasFanoSequence(BookmarkBlocks).Write(writer);
        Section($"bookmarks ({BookmarkNames.Length})");
        IndexBinaryArrays.WriteCompressedStrings(writer, IndexEntries);
        Section($"index entries ({IndexEntries.Length})");
        writer.Flush();
    }

    public static DocxRandomAccessIndex Read(Stream source)
    {
        var reader = new BinaryReader(source, Encoding.UTF8, leaveOpen: true);
        if (reader.ReadString() != Magic) throw new InvalidDataException("Not a word index.");
        if (reader.ReadInt32() != FormatVersion) throw new InvalidDataException("Word index: unsupported version.");
        long sourceLength = reader.ReadInt64();
        long sourceTicks = reader.ReadInt64();
        ZipEntryLocation entry = ReadEntry(reader);
        string rootOpenTag = IndexBinaryArrays.ReadCompressedString(reader);
        long bodyEnd = reader.ReadInt64();
        int blockCount = reader.ReadInt32();
        if (blockCount < 0) throw new InvalidDataException("Word index: negative block count.");
        List<DeflateCheckpoint> checkpoints = DeflateCheckpointTable.Read(reader);
        DocxIndexAnchor[] anchors = DocxIndexAnchor.ReadAll(reader, blockCount);
        int[] groupTotals = IndexBinaryArrays.ReadVarints(reader);
        if (groupTotals.Length != (blockCount + TextLengthGroupSize - 1) / TextLengthGroupSize) throw new InvalidDataException("Word index: text-length groups do not match the blocks.");

        int[] headingBlocks = EliasFanoSequence.Read(reader).ToArray();
        var headings = new WordDocumentHeading[headingBlocks.Length];
        for (int i = 0; i < headings.Length; i++) headings[i] = new WordDocumentHeading(headingBlocks[i], reader.ReadByte(), reader.ReadString());
        int[] noteBlocks = EliasFanoSequence.Read(reader).ToArray();
        byte[] noteBytes = reader.ReadBytes(reader.ReadInt32());
        var noteReferences = new DocxNoteReference[noteBlocks.Length];
        {
            int position = 0;
            var previousId = new int[2];
            var previousNumber = new int[2];
            for (int i = 0; i < noteReferences.Length; i++)
            {
                if (position >= noteBytes.Length) throw new EndOfStreamException("Word index: note references truncated.");
                int kind = noteBytes[position++];
                if (kind > 1) throw new InvalidDataException("Word index: bad note kind.");
                previousId[kind] += Unzigzag(IndexBinaryArrays.ReadVarint(noteBytes, ref position));
                previousNumber[kind] += Unzigzag(IndexBinaryArrays.ReadVarint(noteBytes, ref position));
                noteReferences[i] = new DocxNoteReference(noteBlocks[i], (WordDocumentNoteKind)kind, previousId[kind], previousNumber[kind]);
            }
        }
        DocxNotesPartIndex? footnotesPart = reader.ReadBoolean() ? DocxNotesPartIndex.Read(reader) : null;
        DocxNotesPartIndex? endnotesPart = reader.ReadBoolean() ? DocxNotesPartIndex.Read(reader) : null;
        string[] openFieldStacks = IndexBinaryArrays.ReadCompressedStrings(reader);
        int[] openFieldBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        int[] openFieldIds = IndexBinaryArrays.ReadVarints(reader);
        if (openFieldIds.Length != openFieldBlocks.Length || openFieldIds.Any(id => id >= openFieldStacks.Length) || openFieldBlocks.Any(block => block >= blockCount))
            throw new InvalidDataException("Word index: open-field table does not match the blocks.");
        int[] sectionLastBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        string[] pageNumberFormats = IndexBinaryArrays.ReadCompressedStrings(reader);
        int[] layoutFields = IndexBinaryArrays.ReadVarints(reader);
        if (layoutFields.Length % LayoutFieldCount != 0) throw new InvalidDataException("Word index: section layout table truncated.");
        var layoutTable = new WordDocumentSection[layoutFields.Length / LayoutFieldCount];
        for (int i = 0; i < layoutTable.Length; i++) layoutTable[i] = LayoutFrom(layoutFields, i * LayoutFieldCount, pageNumberFormats);
        int[] layoutIds = IndexBinaryArrays.ReadVarints(reader);
        if (layoutIds.Any(id => id < 0 || id >= layoutTable.Length)) throw new InvalidDataException("Word index: section layouts out of range.");
        WordDocumentSection[] sectionLayouts = layoutIds.Select(id => layoutTable[id]).ToArray();
        WordDocumentNoteNumberRule[] footnoteRules = IndexBinaryArrays.ReadCompressedStrings(reader).Select(WordDocumentNoteNumberRule.Parse).ToArray();
        WordDocumentNoteNumberRule[] endnoteRules = IndexBinaryArrays.ReadCompressedStrings(reader).Select(WordDocumentNoteNumberRule.Parse).ToArray();
        string[] headerFooterParts = IndexBinaryArrays.ReadCompressedStrings(reader);
        foreach (WordDocumentSection layout in layoutTable)
        {
            WordDocumentHeaderFooterSet stories = layout.Headers;
            foreach (int story in new[] { stories.HeaderDefault, stories.HeaderFirst, stories.HeaderEven, stories.FooterDefault, stories.FooterFirst, stories.FooterEven })
                if (story > headerFooterParts.Length) throw new InvalidDataException("Word index: header / footer story out of range.");
        }
        if (sectionLastBlocks.Length != sectionLayouts.Length || sectionLastBlocks.Any(block => (uint)block >= (uint)blockCount)
            || footnoteRules.Length != sectionLastBlocks.Length || endnoteRules.Length != sectionLastBlocks.Length)
            throw new InvalidDataException("Word index: section table does not match the blocks.");
        int[] anchorBlocks = EliasFanoSequence.Read(reader).ToArray();
        byte[] startBits = IndexBinaryArrays.Read<byte>(reader);
        if (startBits.Length != (anchorBlocks.Length + 7) / 8 || anchorBlocks.Any(block => (uint)block >= (uint)blockCount))
            throw new InvalidDataException("Word index: page anchors do not match the blocks.");
        var pageAnchors = new WordDocumentPageAnchor[anchorBlocks.Length];
        for (int i = 0; i < pageAnchors.Length; i++) pageAnchors[i] = new WordDocumentPageAnchor(anchorBlocks[i], (startBits[i >> 3] & (1 << (i & 7))) != 0, i + 1);
        string[] bookmarkNames = IndexBinaryArrays.ReadCompressedStrings(reader);
        int[] bookmarkBlocks = EliasFanoSequence.Read(reader).ToArray();
        if (bookmarkBlocks.Length != bookmarkNames.Length || bookmarkBlocks.Any(block => block < 0 || block > blockCount))
            throw new InvalidDataException("Word index: bookmark table does not match the blocks.");
        string[] indexEntries = IndexBinaryArrays.ReadCompressedStrings(reader);

        return new DocxRandomAccessIndex(sourceLength, sourceTicks, entry, rootOpenTag, bodyEnd, checkpoints, blockCount, anchors, groupTotals,
                                         headings, noteReferences, footnotesPart, endnotesPart)
            .WithOpenFieldPairs(openFieldBlocks, openFieldIds, openFieldStacks)
            .WithSections(sectionLastBlocks, sectionLayouts, footnoteRules, endnoteRules)
            .WithHeaderFooterParts(headerFooterParts)
            .WithPageAnchors(pageAnchors)
            .WithBookmarks(bookmarkNames, bookmarkBlocks)
            .WithIndexEntries(indexEntries);
    }

    // a section layout as varints: values that may be -1 are stored + 1; the flags in one value
    private const int LayoutFieldCount = 37;

    /// <summary>Whether a page border style is stored by name (else it is read back as single).</summary>
    internal static bool IsStoredBorderStyle(string style) => Array.IndexOf(BorderStyles, style) >= 0;

    // page border line styles stored by their place here + 1 (0 = none); a style not listed is kept as single
    private static readonly string[] BorderStyles = ["single", "double", "dotted", "dashed", "thick", "triple", "dotDash", "dotDotDash", "thinThickSmallGap",
        "thickThinSmallGap", "thinThickMediumGap", "thickThinMediumGap", "thinThickLargeGap", "thickThinLargeGap", "wave", "doubleWave", "dashSmallGap",
        "dashDotStroked", "threeDEmboss", "threeDEngrave", "outset", "inset"];

    internal static IEnumerable<int> BorderFields(WordDocumentPageBorderSide side)
    {
        if (!side.IsShown) { yield return 0; yield return 0; yield return 0; yield return 0; yield break; }
        int style = Array.IndexOf(BorderStyles, side.Style);
        yield return (style < 0 ? 0 : style) + 1;
        yield return side.WidthEighths;
        yield return side.Color is { } color && int.TryParse(color, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int rgb) ? rgb + 1 : 0;
        yield return side.SpacePoints;
    }

    internal static WordDocumentPageBorderSide BorderFrom(int[] fields, int at)
    {
        if ((uint)fields[at] > (uint)BorderStyles.Length || fields[at + 2] < 0 || fields[at + 2] > 0x1000000) throw new InvalidDataException("Word index: bad page border.");
        return fields[at] == 0 ? default
            : new WordDocumentPageBorderSide(BorderStyles[fields[at] - 1], fields[at + 1], fields[at + 2] == 0 ? null : (fields[at + 2] - 1).ToString("X6", CultureInfo.InvariantCulture), fields[at + 3]);
    }

    private static IEnumerable<int> LayoutFields(WordDocumentSection layout, List<string> pageNumberFormats)
    {
        yield return layout.TextWidthTwips;
        yield return layout.ColumnLeftTwips + 1;
        yield return layout.TopMarginTwips + 1;
        yield return layout.BottomMarginTwips + 1;
        yield return layout.PageWidthTwips + 1;
        yield return layout.PageHeightTwips + 1;
        yield return layout.ColumnCount;
        yield return layout.ColumnSpacingTwips + 1;
        yield return (layout.HasColumnSeparator ? 1 : 0) | (layout.IsRightToLeft ? 2 : 0) | (layout.HasTitlePage ? 4 : 0) | (layout.IsColumnBalanceOff ? 8 : 0)
                   | ((int)layout.VerticalAlignment << 4);
        yield return (int)layout.Start;
        yield return layout.HeaderDistanceTwips + 1;
        yield return layout.FooterDistanceTwips + 1;
        yield return layout.PageNumberStart + 1;
        yield return layout.PageNumberFormat is { } format ? pageNumberFormats.IndexOf(format) + 1 : 0;
        WordDocumentHeaderFooterSet stories = layout.Headers;
        yield return stories.HeaderDefault;
        yield return stories.HeaderFirst;
        yield return stories.HeaderEven;
        yield return stories.FooterDefault;
        yield return stories.FooterFirst;
        yield return stories.FooterEven;
        WordDocumentPageBorders borders = layout.PageBorders;
        yield return (borders.IsFromPageEdge ? 1 : 0) | ((int)borders.Display << 1);
        foreach (WordDocumentPageBorderSide side in new[] { borders.Top, borders.Left, borders.Bottom, borders.Right })
            foreach (int field in BorderFields(side)) yield return field;
    }

    private static WordDocumentSection LayoutFrom(int[] fields, int at, string[] pageNumberFormats)
    {
        int flags = fields[at + 8];
        if ((uint)fields[at + 9] > (uint)WordDocumentSectionStart.NextColumn || (uint)fields[at + 6] == 0) throw new InvalidDataException("Word index: bad section start.");
        int format = fields[at + 13];
        if ((uint)format > (uint)pageNumberFormats.Length) throw new InvalidDataException("Word index: bad page number format.");
        for (int i = 14; i < 20; i++) if (fields[at + i] < 0) throw new InvalidDataException("Word index: bad header / footer story.");
        return new WordDocumentSection(0, fields[at], fields[at + 1] - 1, fields[at + 2] - 1, fields[at + 3] - 1,
            fields[at + 4] - 1, fields[at + 5] - 1, fields[at + 6], fields[at + 7] - 1,
            (flags & 1) != 0, (WordDocumentSectionStart)fields[at + 9], (flags & 2) != 0, (flags & 4) != 0, (flags & 8) != 0,
            fields[at + 10] - 1, fields[at + 11] - 1, fields[at + 12] - 1,
            format == 0 ? null : pageNumberFormats[format - 1],
            new WordDocumentHeaderFooterSet(fields[at + 14], fields[at + 15], fields[at + 16], fields[at + 17], fields[at + 18], fields[at + 19]),
            (WordDocumentVerticalAlignment)((flags >> 4) & 3),
            new WordDocumentPageBorders(BorderFrom(fields, at + 21), BorderFrom(fields, at + 25), BorderFrom(fields, at + 29), BorderFrom(fields, at + 33), (fields[at + 20] & 1) != 0,
                (WordDocumentPageBorderDisplay)Math.Min((fields[at + 20] >> 1) & 3, 2)));
    }

    internal static ulong Zigzag(int value) => (ulong)(uint)((value << 1) ^ (value >> 31));
    internal static int Unzigzag(ulong value) => (int)((uint)value >> 1) ^ -(int)((uint)value & 1);

    // ── shared record layouts (also used by the .odt index) ───────────────────────────

    internal static void WriteEntry(BinaryWriter writer, ZipEntryLocation entry)
    {
        writer.Write(entry.Name);
        writer.Write(entry.DataOffset);
        writer.Write(entry.CompressedSize);
        writer.Write(entry.UncompressedSize);
        writer.Write(entry.CompressionMethod);
        writer.Write(entry.Crc32);
    }

    internal static ZipEntryLocation ReadEntry(BinaryReader reader)
        => new(reader.ReadString(), reader.ReadInt64(), reader.ReadInt64(), reader.ReadInt64(), reader.ReadUInt16(), reader.ReadUInt32());

    /// <summary>The per-checkpoint layout (each window deflated on its own), still used by the .odt index.</summary>
    internal static void WriteCheckpoints(BinaryWriter writer, IReadOnlyList<DeflateCheckpoint> checkpoints)
    {
        writer.Write(checkpoints.Count);
        foreach (DeflateCheckpoint checkpoint in checkpoints)
        {
            writer.Write(checkpoint.CompressedBytePosition);
            writer.Write((byte)checkpoint.LeftoverBitCount);
            writer.Write((byte)checkpoint.LeftoverBits);
            writer.Write(checkpoint.UncompressedOffset);
            byte[] blob = checkpoint.CompressedWindow;                         // sparse + deflated window (see DeflateCheckpoint)
            var lengths = new List<byte>(8);
            IndexBinaryArrays.AppendVarint(lengths, (uint)checkpoint.WindowLength);
            IndexBinaryArrays.AppendVarint(lengths, (uint)blob.Length);
            writer.Write(lengths.ToArray());
            writer.Write(blob);
        }
    }

    internal static List<DeflateCheckpoint> ReadCheckpoints(BinaryReader reader)
    {
        int count = reader.ReadInt32();
        var checkpoints = new List<DeflateCheckpoint>(count);
        for (int i = 0; i < count; i++)
        {
            long compressedPosition = reader.ReadInt64();
            int leftoverBitCount = reader.ReadByte();
            int leftoverBits = reader.ReadByte();
            long uncompressedOffset = reader.ReadInt64();
            int windowLength = (int)ReadVarint(reader);
            int blobLength = (int)ReadVarint(reader);
            if (windowLength > DeflateCheckpoint.WindowSize || blobLength < 0) throw new InvalidDataException("Word index: checkpoint window out of range.");
            byte[] window = reader.ReadBytes(blobLength);
            if (window.Length != blobLength) throw new EndOfStreamException("Word index: checkpoint truncated.");
            checkpoints.Add(new DeflateCheckpoint(compressedPosition, leftoverBitCount, leftoverBits, uncompressedOffset, windowLength, window));
        }
        return checkpoints;
    }

    internal static ulong ReadVarint(BinaryReader reader)
    {
        ulong value = 0;
        int shift = 0;
        while (true)
        {
            byte b = reader.ReadByte();
            value |= (ulong)(b & 0x7F) << shift;
            if (b < 0x80) return value;
            shift += 7;
            if (shift > 63) throw new InvalidDataException("Word index: varint too long.");
        }
    }

    // ── sidecar file helpers (file-system hosts) ───────────────────────────────────────

    /// <summary>Saves the sidecar atomically with its record (<see cref="WordDocumentIndexCache.Save"/>); a failure leaves the old one or none - it is a cache.</summary>
    public void Save(string indexPath, string? documentPath = null) => WordDocumentIndexCache.Save(indexPath, Write, documentPath);

    public static DocxRandomAccessIndex? TryLoad(string indexPath, string documentPath)
    {
        if (!File.Exists(indexPath)) return null;
        try
        {
            using BinaryReader? reader = IndexBinaryArrays.TryOpenInMemory(indexPath);
            if (reader is null) return null;                  // gone, held or pending delete this instant: a cache miss
            DocxRandomAccessIndex index = Read(reader.BaseStream);
            return index.MatchesSource(documentPath) ? WordDocumentIndexCache.MarkUsed(indexPath, index) : null;
        }
        catch (Exception exception) when (exception is IOException or InvalidDataException or EndOfStreamException)
        {
            return null;
        }
    }
}

/// <summary>
/// One span of the compact index: where the rescan of blocks [FirstBlock, next anchor's FirstBlock) starts
/// (<see cref="Offset"/> = that block's start, at or after a deflate checkpoint), the block just before it
/// (offset, kind, paragraph style — a window that starts at this span's first block reads its predecessor as a
/// neighbour without scanning the previous span), and the list numbering state the scan continues from.
/// </summary>
public sealed record DocxIndexAnchor(int FirstBlock, long Offset, long PreviousBlockOffset, WordDocumentBlockKind PreviousBlockKind,
                                     string? PreviousStyleId, byte[] ListStateDelta)
{
    internal static void WriteAll(BinaryWriter writer, DocxIndexAnchor[] anchors)
    {
        writer.Write(anchors.Length);
        int previousBlock = 0;
        long previousOffset = 0;
        foreach (DocxIndexAnchor anchor in anchors)
        {
            byte[] delta = anchor.ListStateDelta;
            var bytes = new List<byte>(24);
            IndexBinaryArrays.AppendVarint(bytes, (uint)(anchor.FirstBlock - previousBlock));
            IndexBinaryArrays.AppendVarint(bytes, (ulong)(anchor.Offset - previousOffset));
            IndexBinaryArrays.AppendVarint(bytes, anchor.PreviousBlockOffset < 0 ? 0UL : (ulong)(anchor.Offset - anchor.PreviousBlockOffset));   // 0 = no previous block
            bytes.Add((byte)anchor.PreviousBlockKind);
            writer.Write(bytes.ToArray());
            writer.Write(anchor.PreviousStyleId ?? "");
            writer.Write(delta.Length);
            writer.Write(delta);
            previousBlock = anchor.FirstBlock;
            previousOffset = anchor.Offset;
        }
    }

    internal static DocxIndexAnchor[] ReadAll(BinaryReader reader, int blockCount)
    {
        int count = reader.ReadInt32();
        if (count < 0 || (count == 0) != (blockCount == 0)) throw new InvalidDataException("Word index: anchors do not match the blocks.");
        var anchors = new DocxIndexAnchor[count];
        int previousBlock = 0;
        long previousOffset = 0;
        for (int i = 0; i < count; i++)
        {
            int firstBlock = previousBlock + (int)DocxRandomAccessIndex.ReadVarint(reader);
            long offset = previousOffset + (long)DocxRandomAccessIndex.ReadVarint(reader);
            long back = (long)DocxRandomAccessIndex.ReadVarint(reader);
            var kind = (WordDocumentBlockKind)reader.ReadByte();
            string style = reader.ReadString();
            byte[] state = reader.ReadBytes(reader.ReadInt32());
            if (firstBlock >= blockCount || (i > 0 && firstBlock <= previousBlock) || (i == 0 && firstBlock != 0)) throw new InvalidDataException("Word index: anchor blocks out of order.");
            anchors[i] = new DocxIndexAnchor(firstBlock, offset, back == 0 ? -1 : offset - back, kind, style.Length == 0 ? null : style, state);
            previousBlock = firstBlock;
            previousOffset = offset;
        }
        return anchors;
    }
}
