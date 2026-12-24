using System.Globalization;
using System.Text;
using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// The compact index of one .docx body. Of every block it holds only where it starts (<see cref="BlockStarts"/>, 2 bytes a
/// block); besides that, the deflate checkpoints
/// (positions + all sparse windows in one store), and per <b>span</b> (the blocks from the first block at
/// or after a checkpoint up to the next span's first block) one <see cref="DocxIndexAnchor"/>: that block's
/// index and offset, the block before it (so a window starting there needs no rescan of the previous
/// span), and the list-numbering state at that point. A block's kind, style, list label and
/// text length are recovered by rescanning its span from its anchor with the same
/// <see cref="DocxBodyBlockScanner"/> that built the index (<see cref="DocxCompactBlockTable"/>) — a few
/// ms, and the same bytes the renderer is about to read anyway. Index-time lists that a reader needs
/// without any scan stay: headings, note references, sections, bookmarks, the fields open at a block,
/// text-length totals per 64 blocks (scroll weights).
/// </summary>
public sealed class DocxRandomAccessIndex
{
    private const string Magic = "KHWORDIDX";
    internal const int FormatVersion = 33;     // 33: every block's start (VS Code lineStarts); 32: the footnotes part's separator note (id, range among the notes'); 31: section page borders (w:pgBorders) in the layout table; 30: section vertical alignment (w:vAlign) in the layout flags; 29: both 28 (paged view: section page-number format, header / footer stories) and master's mc:Fallback rule; 28: per section its page number format (w:pgNumType w:fmt) and header / footer story ids (linked-to-previous resolved), the story → part table; 27: each section's whole page layout (paper size, columns, break type, direction, title page, header / footer distance, page number start) and the saved page breaks (w:lastRenderedPageBreak); 26: a note in a saved result Word replaces (recomputed DATE ...) is not numbered or listed; 25: a separated open field is stored locked ('L') / dirty ('D') / plain ('S') - restored as at its separator; 24: a note reference in a field code is a placeholder in the open-field stacks (the field-type rule); 23: per-section top / bottom margins; 22: per-section footnote / endnote numbering (numFmt / numStart / numRestart); 21: a symbol bullet resolved against the level's Latin font only (not w:cs); 20: list label CSS for both the Latin and the complex-script set; 19: picture bullets (numPicBullet); 18: list labels in every Word number format, symbol-font bullets resolved; 17: gutter placement (w:rtlGutter / w:gutterAtTop) in section widths; 16: section column lefts; 15: XE / TA entries;     // 14: field counters (SEQ / AUTONUM / LISTNUM) in the open-field stacks; 12: compact per-block tables; 13: no per-block tables — span anchors + list counter state, one window store, Elias-Fano block lists ; master 27: fields, note references and bookmarks in an mc:Fallback after an mc:Choice are not followed (the Choice is shown); 26: a note in a saved result Word replaces (recomputed DATE ...) is not numbered or listed; 25: a separated open field is stored locked ('L') / dirty ('D') / plain ('S') - restored as at its separator; 24: a note reference in a field code is a placeholder in the open-field stacks (the field-type rule); 23: per-section top / bottom margins; 22: per-section footnote / endnote numbering (numFmt / numStart / numRestart); 21: a symbol bullet resolved against the level's Latin font only (not w:cs); 20: list label CSS for both the Latin and the complex-script set; 19: picture bullets (numPicBullet); 18: list labels in every Word number format, symbol-font bullets resolved; 17: gutter placement (w:rtlGutter / w:gutterAtTop) in section widths; 16: section column lefts; 15: XE / TA entries;     // 14: field counters (SEQ / AUTONUM / LISTNUM) in the open-field stacks; 12: compact per-block tables; 13: no per-block tables — span anchors + list counter state, one window store, Elias-Fano block lists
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
    /// <summary>The span anchors (from <see cref="Records"/> when the index has them, listed at the first ask: readers use
    /// <see cref="AnchorCount"/> / <see cref="AnchorAt"/>, O(log n) each).</summary>
    public DocxIndexAnchor[] Anchors => _anchors ??= Records!.Anchors();
    private DocxIndexAnchor[]? _anchors;
    /// <summary>Sum of the text lengths of blocks [64 i, 64 i + 64) (from <see cref="Records"/> when the index has them, made at the first ask).</summary>
    public int[] TextLengthGroupTotals => _textLengthGroupTotals ??= Records!.GroupTotals(TextLengthGroupSize);
    private int[]? _textLengthGroupTotals;
    /// <summary>The headings in block order (from <see cref="Records"/> when the index has them, listed at the first ask).</summary>
    public WordDocumentHeading[] Headings => _headings ??= Records!.Headings();
    private WordDocumentHeading[]? _headings;
    /// <summary>In body order (from <see cref="Records"/> when the index has them, listed at the first ask).</summary>
    public DocxNoteReference[] NoteReferences => _noteReferences ??= Records!.NoteReferences();
    private DocxNoteReference[]? _noteReferences;

    /// <summary>
    /// Changes whenever the note references as the host lists them may have changed (a reference came, went or moved to
    /// another block): the opened index's own; an edit's index keeps its predecessor's when no reference moved.
    /// </summary>
    internal object NoteListToken { get; private set; } = new();
    public DocxNotesPartIndex? FootnotesPart { get; }
    public DocxNotesPartIndex? EndnotesPart { get; }
    /// <summary>Blocks (ascending) where a complex field is open at the start, and the index into <see cref="OpenFieldStacks"/> for each.</summary>
    public int[] OpenFieldBlocks { get { ListRangeItems(RangeItems.OpenFields); return _openFieldBlocks; } private set => _openFieldBlocks = value; }
    private int[] _openFieldBlocks = [];
    public int[] OpenFieldIds { get { ListRangeItems(RangeItems.OpenFields); return _openFieldIds; } private set => _openFieldIds = value; }
    private int[] _openFieldIds = [];
    public string[] OpenFieldStacks { get { ListRangeItems(RangeItems.OpenFields); return _openFieldStacks; } private set => _openFieldStacks = value; }
    private string[] _openFieldStacks = [];
    /// <summary>Per section: its last block (inclusive) and its page layout (see DocxBodyBlockScanner; FirstBlockIndex unused).</summary>
    public int[] SectionLastBlocks { get { ListRangeItems(RangeItems.Sections); return _sectionLastBlocks; } private set => _sectionLastBlocks = value; }
    private int[] _sectionLastBlocks = [];
    public WordDocumentSection[] SectionLayouts { get { ListRangeItems(RangeItems.Sections); return _sectionLayouts; } private set => _sectionLayouts = value; }
    private WordDocumentSection[] _sectionLayouts = [];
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
    public WordDocumentNoteNumberRule[] SectionFootnoteRules { get { ListRangeItems(RangeItems.Sections); return _sectionFootnoteRules; } private set => _sectionFootnoteRules = value; }
    private WordDocumentNoteNumberRule[] _sectionFootnoteRules = [];
    public WordDocumentNoteNumberRule[] SectionEndnoteRules { get { ListRangeItems(RangeItems.Sections); return _sectionEndnoteRules; } private set => _sectionEndnoteRules = value; }
    private WordDocumentNoteNumberRule[] _sectionEndnoteRules = [];
    /// <summary>Bookmarks in body order: name and the block it marks (see DocxBodyBlockScanner.BookmarkNames).</summary>
    public string[] BookmarkNames { get { ListRangeItems(RangeItems.Bookmarks); return _bookmarkNames; } private set => _bookmarkNames = value; }
    private string[] _bookmarkNames = [];
    public int[] BookmarkBlocks { get { ListRangeItems(RangeItems.Bookmarks); return _bookmarkBlocks; } private set => _bookmarkBlocks = value; }
    private int[] _bookmarkBlocks = [];

    // Over edited records the range items (open fields, sections, bookmarks, index entries) live in the records and move
    // with their blocks (VS Code decorations in an IntervalTree; DocxBlockRecordTree keeps them per record, positions as
    // block sums): the arrays are listed from them only when asked.
    [Flags]
    private enum RangeItems { None = 0, OpenFields = 1, Sections = 2, Bookmarks = 4, IndexEntries = 8, All = 15 }

    // the kinds still only in the records (each listed at its own first ask, from the pieces holding any)
    private RangeItems _rangeItemsInRecords;

    private void ListRangeItems(RangeItems kind)
    {
        if ((_rangeItemsInRecords & kind) == 0) return;
        DocxBlockRecordTree records = FreshRecords!;
        _rangeItemsInRecords &= ~kind;
        switch (kind)
        {
            case RangeItems.OpenFields:
            {
                var stacks = new List<string>();
                var stackIds = new Dictionary<string, int>(StringComparer.Ordinal);
                var blocks = new List<int>();
                var ids = new List<int>();
                foreach ((int block, string stack) in records.OpenFields())
                {
                    if (!stackIds.TryGetValue(stack, out int id)) { id = stacks.Count; stackIds[stack] = id; stacks.Add(stack); }
                    blocks.Add(block);
                    ids.Add(id);
                }
                _openFieldBlocks = blocks.ToArray();
                _openFieldIds = ids.ToArray();
                _openFieldStacks = stacks.ToArray();
                break;
            }
            case RangeItems.Sections:
            {
                DocxBlockRecordTree.SectionRecord[] sections = records.Sections();
                _sectionLastBlocks = sections.Select(x => x.Record).ToArray();
                _sectionLayouts = sections.Select(x => x.Layout).ToArray();
                _sectionFootnoteRules = sections.Select(x => x.FootnoteRule).ToArray();
                _sectionEndnoteRules = sections.Select(x => x.EndnoteRule).ToArray();
                break;
            }
            case RangeItems.Bookmarks:
            {
                (int Block, string Name)[] bookmarks = records.Bookmarks();
                _bookmarkNames = bookmarks.Select(b => b.Name).ToArray();
                _bookmarkBlocks = bookmarks.Select(b => b.Block).ToArray();
                break;
            }
            case RangeItems.IndexEntries:
                _indexEntries = records.IndexEntries().Select(e => e.Block.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\u0001" + e.Code).ToArray();
                break;
        }
    }

    /// <summary>XE / TA field codes with their blocks ("block U+0001 code", DocxBodyBlockScanner.IndexEntries).</summary>
    public string[] IndexEntries { get { ListRangeItems(RangeItems.IndexEntries); return _indexEntries; } private set => _indexEntries = value; }
    private string[] _indexEntries = [];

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
        // over shared records (the held body): anchors and notes are positions the records give, nothing to copy or shift
        DocxBlockRecordTree? records = _records is not null ? FreshRecords : null;
        DocxIndexAnchor[]? anchors = records is not null ? null : Anchors
            .Select(a => a with { Offset = shift(a.Offset), PreviousBlockOffset = a.PreviousBlockOffset < 0 ? a.PreviousBlockOffset : shift(a.PreviousBlockOffset) })
            .ToArray();
        return new DocxRandomAccessIndex(sourceFileLength, sourceLastWriteTicksUtc, documentEntry, RootOpenTag, shift(BodyEndOffset), checkpoints,
                                         BlockCount, anchors!, textLengthGroupTotals, headings, records is not null ? null! : NoteReferences, footnotesPart, endnotesPart)
        {
            Records = records, NoteListToken = NoteListToken, HeaderFooterParts = HeaderFooterParts, _pageAnchors = pageAnchors,
            // over records the range items stay in them (nothing copied per keystroke); otherwise the arrays are shared
            _rangeItemsInRecords = records is not null ? RangeItems.All : RangeItems.None,
            _openFieldBlocks = records is not null ? [] : OpenFieldBlocks, _openFieldIds = records is not null ? [] : OpenFieldIds,
            _openFieldStacks = records is not null ? [] : OpenFieldStacks, _sectionLastBlocks = records is not null ? [] : SectionLastBlocks,
            _sectionLayouts = records is not null ? [] : SectionLayouts, _sectionFootnoteRules = records is not null ? [] : SectionFootnoteRules,
            _sectionEndnoteRules = records is not null ? [] : SectionEndnoteRules, _bookmarkNames = records is not null ? [] : BookmarkNames,
            _bookmarkBlocks = records is not null ? [] : BookmarkBlocks, _indexEntries = records is not null ? [] : IndexEntries,
        };
    }

    /// <summary>
    /// In-memory mode: every block's text length (what <see cref="TextLengthGroupTotals"/> sums), so an edit that adds or
    /// removes blocks regroups the totals without a scan. Null in sidecar mode and in an index read from a sidecar.
    /// </summary>
    internal int[]? BlockTextLengths { get; private set; }

    internal DocxRandomAccessIndex WithBlockTextLengths(int[]? lengths, long[]? startOffsets)
    {
        BlockTextLengths = lengths;
        _blockStartOffsets = startOffsets;
        // the records' original buffer, made here while indexing (one pass over the lengths the scan just gave): every
        // edit session starts from a one-piece tree over it, O(1) (VS Code PieceTreeBase.create keeps its original chunks)
        _originalRecords = lengths is not null && startOffsets is not null
            ? DocxBlockRecordTree.BuildOriginal(lengths, startOffsets, BodyEndOffset, Headings, PageAnchors, NoteReferences, Anchors,
                  BookmarkNames.Select((name, i) => (BookmarkBlocks[i], name)),
                  IndexEntries.Select(FieldLookups.ParseEntry).Select(e => (e.block, e.code)),
                  SectionLastBlocks.Select((last, i) => new DocxBlockRecordTree.SectionRecord(last, 0, i < SectionLayouts.Length ? SectionLayouts[i] : default,
                      i < SectionFootnoteRules.Length ? SectionFootnoteRules[i] : default, i < SectionEndnoteRules.Length ? SectionEndnoteRules[i] : default)),
                  OpenFieldBlocks.Select((block, i) => (block, OpenFieldStacks[OpenFieldIds[i]]))) : null;
        return this;
    }

    private DocxBlockRecordTree.OriginalRecords? _originalRecords;

    /// <summary>
    /// A sidecar index (no per-block arrays) made editable: its records' original buffer reads the blocks' text lengths and
    /// offsets (those from <see cref="BlockStarts"/> when it has them) per group from <paramref name="originalTable"/> (a block table over the file's body, which never changes while
    /// the edits are held), O(groups) now and one span per group an edit reaches (<see cref="DocxBlockRecordTree.BuildOriginalOverSpans"/>).
    /// </summary>
    /// <returns>Whether the records were set here (false: the index had records already).</returns>
    internal bool UseRecordsOverSpans(IDocxBlockTable originalTable)
    {
        if (_originalRecords is not null || _records is not null) return false;
        _originalRecords = DocxBlockRecordTree.BuildOriginalOverSpans(originalTable, TextLengthGroupTotals, TextLengthGroupSize, BodyEndOffset,
            Headings, PageAnchors, NoteReferences, Anchors,
            BookmarkNames.Select((name, i) => (BookmarkBlocks[i], name)),
            IndexEntries.Select(FieldLookups.ParseEntry).Select(e => (e.block, e.code)),
            SectionLastBlocks.Select((last, i) => new DocxBlockRecordTree.SectionRecord(last, 0, i < SectionLayouts.Length ? SectionLayouts[i] : default,
                i < SectionFootnoteRules.Length ? SectionFootnoteRules[i] : default, i < SectionEndnoteRules.Length ? SectionEndnoteRules[i] : default)),
            OpenFieldBlocks.Select((block, i) => (block, OpenFieldStacks[OpenFieldIds[i]])));
        return true;
    }

    /// <summary>Takes back <see cref="UseRecordsOverSpans"/> (its table's view is closed): the index has no records again.</summary>
    internal void DropRecordsOverSpans()
    {
        if (_records is not null) throw new InvalidOperationException("The records were already changed by an edit.");
        _originalRecords = null;
    }

    /// <summary>
    /// Every block's start, 2 bytes a block, as the pass over the file found them (VS Code keeps each buffer's lineStarts whatever
    /// the file's size, pieceTreeBase.ts StringBuffer): a block is found without scanning its span. Null on an edit's index, which
    /// has them in its <see cref="Records"/>.
    /// </summary>
    internal DocxChunkedBlockStarts? BlockStarts { get; private set; }

    internal DocxRandomAccessIndex WithBlockStarts(DocxChunkedBlockStarts? starts)
    {
        if (starts is not null && starts.Count != BlockCount) throw new InvalidDataException("Word index: the block starts do not match the blocks.");
        BlockStarts = starts;
        return this;
    }

    /// <summary>Where block <paramref name="block"/> starts, without reading the body: from the edited body's records, else the file's starts; null when neither is held.</summary>
    internal long? HeldBlockStart(int block) =>
        _records is not null ? FreshRecords!.OffsetOf(block) : BlockStarts?.Start(block);

    /// <summary>In-memory mode: every block's start offset (the records' byte lengths), with <see cref="BlockTextLengths"/>.</summary>
    private long[]? _blockStartOffsets;

    /// <summary>Every block's start offset as the pass that made this index found them (in-memory mode); null when not held.</summary>
    internal long[]? ScannedBlockStartOffsets => _blockStartOffsets;

    /// <summary>Lets the pass's block starts go (an edited body keeps its own chunked copy; the next index has its own).</summary>
    internal void DropScannedBlockStartOffsets() => _blockStartOffsets = null;

    /// <summary>This index's identity, held where keeping the index itself alive is not wanted (a reference compare).</summary>
    internal object Identity { get; } = new();

    /// <summary>
    /// The held body's block records (text lengths, headings, page breaks) as a tree (<see cref="DocxBlockRecordTree"/>), made
    /// from <see cref="BlockTextLengths"/> at the first block-changing edit and from then on shared by the index of every
    /// edit (each edit changes it in place, O(changed blocks · log n)). Null when the index has no per-block lengths (sidecar).
    /// </summary>
    internal DocxBlockRecordTree? Records
    {
        get => FreshRecords;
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

    /// <summary>
    /// The records an edit of this index changes: its own (shared, still current), or - for an index read whole from the
    /// file (the opened one, which the piece tree's original buffer keeps reading) - new ones made from its per-block arrays,
    /// not attached to it: it stays as it is.
    /// </summary>
    internal DocxBlockRecordTree? RecordsForEdit() =>
        _records is not null ? FreshRecords
        : _originalRecords is { } original ? new DocxBlockRecordTree(original) : null;

    /// <summary>Whether a block-changing edit can update this index locally (it knows every block's text length).</summary>
    internal bool HasBlockRecords => _records is not null || _originalRecords is not null;

    /// <summary>
    /// This index (a <see cref="Rebased"/> copy) over <paramref name="records"/>, changed in place after it was made (a
    /// one-block edit): its lists are made from them at the next ask.
    /// </summary>
    internal DocxRandomAccessIndex WithRecords(DocxBlockRecordTree records)
    {
        Records = records;
        BlockTextLengths = null;
        _blockStartOffsets = null;
        _textLengthGroupTotals = null;
        _headings = null;
        _pageAnchors = null;
        _anchors = null;
        _noteReferences = null;
        _estimatedGroup = -1;
        _rangeItemsInRecords = RangeItems.All;
        _bookmarkLookup = null;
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

    /// <summary>For tests: Stopwatch ticks spent in <see cref="RecordsForEdit"/> and in the records' Replace within it.</summary>
    internal static long RecordsForEditTicks, RecordsReplaceTicks;

    internal DocxRandomAccessIndex? WithBlocksReplaced(int first, int removed, long oldEnd, long byteDelta, DocxBodyBlockScanner inserted, bool listItems = false, string? openFieldsInside = null,
                                                       DocxBlockRecordTree.SectionRecord? carriedSection = null)
    {
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        try { return WithBlocksReplacedTimed(first, removed, oldEnd, byteDelta, inserted, listItems, openFieldsInside, carriedSection); }
        finally { WithBlocksReplacedTicks += System.Diagnostics.Stopwatch.GetTimestamp() - began; }
    }

    private DocxRandomAccessIndex? WithBlocksReplacedTimed(int first, int removed, long oldEnd, long byteDelta, DocxBodyBlockScanner inserted, bool listItems, string? openFieldsInside,
                                                           DocxBlockRecordTree.SectionRecord? carriedSection)
    {
        long recordsBegan = System.Diagnostics.Stopwatch.GetTimestamp();
        DocxBlockRecordTree? recordsOrNull = RecordsForEdit();
        RecordsForEditTicks += System.Diagnostics.Stopwatch.GetTimestamp() - recordsBegan;
        if (recordsOrNull is not { } records) return null;
        int added = inserted.BlockStartOffsets.Count;
        if (added == 0 || removed <= 0 || first + removed > BlockCount) return null;
        // list items in the old or new blocks, or an anchor in the range whose state still waits to be folded (its delta is
        // stale, so is the one it would hand on): the list states after the range are folded again lazily, from the anchor
        // after it on, until one equals its old state (VS Code TrackingTokenizationStateStore acceptChange). Any other edit
        // leaves the states (and the anchors still to fold elsewhere, which move with their records) as they are.
        bool refold = listItems || records.InvalidListAnchorsIn(first + 1, first + removed) > 0;
        int lastOld = first + removed - 1, delta = added - removed;
        long Shift(long offset) => offset >= oldEnd ? offset + byteDelta : offset;

        string? StyleOfInserted(int block) => inserted.BlockStyleIds[block] is var style and >= 0 ? inserted.StyleIdTable[style] : null;
        // Anchors through the records, O((anchors in the range) · log n): those up to the range's first block stay (the
        // records keep the one at its start), those inside go - their list-state changes (made by blocks before the range)
        // move on to the next anchor.
        int kept = records.AnchorsBefore(first + 1), next = records.AnchorsBefore(lastOld + 1);
        byte[] pending = [];
        for (int i = kept; i < next; i++) pending = DocxHtml.DocxListCounter.ApplyDelta(pending, records.AnchorAt(i).Facts.ListStateDelta);
        (int Block, DocxBlockRecordTree.AnchorFacts Facts)? after = next < records.Total.Anchors ? records.AnchorAt(next) : null;
        // New anchors in the inserted blocks, a span apart, as the index pass places them. Their list state is the one at the
        // range's start: the changes since the last kept anchor are made by blocks before the range (it holds no list item),
        // and an anchor right after the range carries exactly those (its delta's values are absolute: applied twice, the same).
        // Otherwise (no anchor there, or blocks after the range before it) those changes are not known apart: no new anchor.
        bool knowsStart = !refold && after is { } right && right.Block == lastOld + 1 && kept > 0 && !right.Facts.ListStateInvalid;
        byte[] carried = knowsStart ? DocxHtml.DocxListCounter.ApplyDelta(pending, after!.Value.Facts.ListStateDelta) : [];
        long nextAnchorAt = knowsStart || (refold && kept > 0) ? records.OffsetOf(records.AnchorAt(kept - 1).Block) + AnchorSpanBytes : long.MaxValue;
        var newAnchors = new List<(int Block, DocxBlockRecordTree.AnchorFacts Facts)>();
        for (int block = 1; block < added; block++)
        {
            long offset = inserted.BlockStartOffsets[block];
            if (offset < nextAnchorAt) continue;
            newAnchors.Add((block, new DocxBlockRecordTree.AnchorFacts(inserted.BlockKinds[block - 1], StyleOfInserted(block - 1), carried, -1)
                               { ListStateInvalid = refold }));     // refold: no state before the edit (ListState null)
            carried = [];
            pending = [];
            nextAnchorAt = offset + AnchorSpanBytes;
        }
        // the anchor after the range: its predecessor is the last new block when it follows the range, and it takes the pending changes
        DocxBlockRecordTree.AnchorFacts? afterFacts = null;
        if (refold && after is { } invalidated)
        {
            // its state before the edit kept as the old one (VS Code acceptChange keeps the last state to compare with)
            DocxBlockRecordTree.AnchorFacts was = invalidated.Facts;
            bool adjacent = invalidated.Block == lastOld + 1;
            afterFacts = new DocxBlockRecordTree.AnchorFacts(adjacent ? inserted.BlockKinds[added - 1] : was.PreviousBlockKind,
                                                             adjacent ? StyleOfInserted(added - 1) : was.PreviousStyleId, was.ListStateDelta, was.FirstPreviousOffset)
            { ListState = records.ListStateBeforeEdit(next), ListStateInvalid = true };
        }
        else if (after is { } following && (following.Block == lastOld + 1 || pending.Length > 0))
        {
            DocxBlockRecordTree.AnchorFacts was = following.Facts;
            bool adjacent = following.Block == lastOld + 1;
            afterFacts = new DocxBlockRecordTree.AnchorFacts(adjacent ? inserted.BlockKinds[added - 1] : was.PreviousBlockKind,
                                                             adjacent ? StyleOfInserted(added - 1) : was.PreviousStyleId,
                                                             pending.Length > 0 ? DocxHtml.DocxListCounter.ApplyDelta(pending, was.ListStateDelta) : was.ListStateDelta,
                                                             was.FirstPreviousOffset)
            { ListState = was.ListState, ListStateInvalid = was.ListStateInvalid };     // the state at it is the same (the range holds no list item); still to fold if it was
        }

        // notes: the list moved for the host when references came or went, or blocks after them moved
        int notesBefore = records.NotesBefore(first), notesThrough = records.NotesBefore(lastOld + 1);
        // (an edit or an undo in a paragraph with a note keeps the list when it holds the same numbered references in the same blocks;
        // one with a mark of its own is listed again: the mark is text of the paragraph)
        bool notesMoved = (delta != 0 && notesThrough < records.Total.Notes) || !HoldsSameNotes();
        bool HoldsSameNotes()
        {
            if (inserted.NoteReferences.Count != notesThrough - notesBefore) return false;
            for (int i = 0; i < inserted.NoteReferences.Count; i++)
            {
                DocxNoteReference now = inserted.NoteReferences[i], was = records.NoteAt(notesBefore + i);
                if (first + now.BlockIndex != was.BlockIndex || now.Kind != was.Kind || now.NoteId != was.NoteId || now.Number == 0 || was.Number == 0) return false;
            }
            return true;
        }
        var byteLengths = new long[added];
        for (int block = 0; block < added; block++)
            byteLengths[block] = (block + 1 < added ? inserted.BlockStartOffsets[block + 1] : oldEnd + byteDelta) - inserted.BlockStartOffsets[block];

        int blockCount = BlockCount + delta;
        // the block records last, every check done: blocks [first, lastOld] become the new ones (VS Code delete + insert)
        long replaceBegan = System.Diagnostics.Stopwatch.GetTimestamp();
        records.Replace(first, removed, new DocxBlockRecordTree.NewBlocks(inserted.BlockTextLengths, byteLengths, inserted.Headings, inserted.PageAnchors,
            inserted.NoteReferences.Select(n => new DocxBlockRecordTree.NoteRecord(n.BlockIndex, n.Kind, n.NoteId, n.Number > 0)), newAnchors,
            inserted.BookmarkNames.Select((name, i) => (Math.Min(inserted.BookmarkBlocks[i], added - 1), name)),
            inserted.IndexEntries.Select(FieldLookups.ParseEntry).Select(e => (Math.Min(e.block, added - 1), e.code)),
            carriedSection is { } section ? [section] : null,
            openFieldsInside is null ? null : Enumerable.Range(0, added).Select(block => (block, openFieldsInside))));
        RecordsReplaceTicks += System.Diagnostics.Stopwatch.GetTimestamp() - replaceBegan;
        if (afterFacts is not null) records.SetAnchorFacts(after!.Value.Block + delta, afterFacts);
        if (refold)
        {
            foreach ((int block, _) in newAnchors) records.InvalidateListState(first + block);
            if (after is { } moved) records.InvalidateListState(moved.Block + delta);
        }
        return new DocxRandomAccessIndex(SourceFileLength, SourceLastWriteTicksUtc, DocumentEntry, RootOpenTag, Shift(BodyEndOffset), Checkpoints,
                                         blockCount, null!, null, null, null!, FootnotesPart, EndnotesPart)
        {
            NoteListToken = notesMoved ? new object() : NoteListToken,
            HeaderFooterParts = HeaderFooterParts, _rangeItemsInRecords = RangeItems.All,
            Records = records,
        };
    }

    /// <summary>
    /// This index after a change of texts only (<see cref="DocxTextOnlyChanges"/>), or after it is taken back: nothing is read. Null
    /// when the index has no block records.
    /// </summary>
    internal DocxRandomAccessIndex? WithTextsChanged(DocxTextOnlyChanges changes, bool isUndone)
    {
        if (RecordsForEdit() is not { } records) return null;
        records.ChangeTexts(changes, isUndone);
        return new DocxRandomAccessIndex(SourceFileLength, SourceLastWriteTicksUtc, DocumentEntry, RootOpenTag, BodyEndOffset + (isUndone ? -changes.ByteDelta : changes.ByteDelta),
                                         Checkpoints, BlockCount, null!, null, null, null!, FootnotesPart, EndnotesPart)
        {
            NoteListToken = NoteListToken, HeaderFooterParts = HeaderFooterParts, _rangeItemsInRecords = RangeItems.All, Records = records,
        };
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
        _anchors = anchors;
        _textLengthGroupTotals = textLengthGroupTotals;
        _headings = headings;
        _noteReferences = noteReferences;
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
        if (_records is not null) return FreshRecords!.OpenFieldsAt(blockIndex);
        int position = Array.BinarySearch(OpenFieldBlocks, blockIndex);
        return position >= 0 ? OpenFieldStacks[OpenFieldIds[position]] : null;
    }

    /// <summary>The block a bookmark marks (the first one of that name, as Word resolves duplicates), or null.</summary>
    public int? BlockOfBookmark(string name)
    {
        // over records: the bookmark pieces walked in body order, the first of the name (nothing listed or cached per edit)
        if (_records is not null) return FreshRecords!.BlockOfBookmark(name);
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
    /// deltas applied from the nearest known state, the state asked for kept (a few hundred bytes per anchor).
    /// </summary>
    public byte[] ListStateOf(int anchorIndex)
    {
        if (_records is not null) return FreshRecords!.ListStateOf(anchorIndex);
        _anchorStates ??= new byte[]?[Anchors.Length];
        if (_anchorStates[anchorIndex] is { } known) return known;
        int from = anchorIndex;
        while (from > 0 && _anchorStates[from - 1] is null) from--;
        byte[] before = from > 0 ? _anchorStates[from - 1]! : [];
        return _anchorStates[anchorIndex] = DocxHtml.DocxListCounter.ApplyDeltas(before, Anchors.Skip(from).Take(anchorIndex - from + 1).Select(anchor => anchor.ListStateDelta));
    }

    /// <summary>The anchor (span) a block belongs to: the last anchor whose first block is ≤ the block.</summary>
    public int AnchorIndexOf(int blockIndex)
    {
        if (_records is not null) return Math.Max(0, FreshRecords!.AnchorsBefore(blockIndex + 1) - 1);
        int low = 0, high = Anchors.Length - 1;
        while (low < high)
        {
            int middle = (low + high + 1) / 2;
            if (Anchors[middle].FirstBlock <= blockIndex) low = middle; else high = middle - 1;
        }
        return low;
    }

    /// <summary>
    /// Over an edited body's records: the auto-numbered references of <paramref name="kind"/> before <paramref name="blockIndex"/>
    /// (the last one's running number), O(log n); null otherwise (the caller searches <see cref="NoteReferences"/>).
    /// </summary>
    internal int? NumberedNotesBefore(WordDocumentNoteKind kind, int blockIndex) =>
        _records is not null ? FreshRecords!.CountsBefore(blockIndex).Numbered(kind) : null;

    /// <summary>The first anchor at or before <paramref name="anchorIndex"/> whose list state must be folded again (edited records only).</summary>
    internal int? FirstInvalidListAnchor(int anchorIndex) => _records is not null ? FreshRecords!.FirstInvalidListAnchor(anchorIndex) : null;

    /// <summary>Stores the list state folded again at <paramref name="anchorIndex"/> (<see cref="DocxBlockRecordTree.SetRefoldedListState"/>).</summary>
    internal bool SetRefoldedListState(int anchorIndex, byte[] state) => FreshRecords!.SetRefoldedListState(anchorIndex, state);

    /// <summary>The list state anchor <paramref name="anchorIndex"/> had before the edits not yet folded (edited records only; null when unknown).</summary>
    internal byte[]? ListStateBeforeEdit(int anchorIndex) => _records is not null ? FreshRecords!.ListStateBeforeEdit(anchorIndex) : null;

    /// <summary>The headings, note references and saved page breaks in blocks [<paramref name="first"/>, <paramref name="last"/>]; no whole list is made for them.</summary>
    internal (WordDocumentHeading[] Headings, DocxNoteReference[] Notes, WordDocumentPageAnchor[] Pages) ItemsIn(int first, int last)
    {
        if (_records is not null && FreshRecords is { } records) return (records.HeadingsIn(first, last), records.NotesInBlocks(first, last), records.PageAnchorsIn(first, last));
        return (In(Headings, heading => heading.BlockIndex), In(NoteReferences, note => note.BlockIndex), In(PageAnchors, page => page.BlockIndex));

        T[] In<T>(T[] items, Func<T, int> blockOf)
        {
            int from = Before(first), to = Before(last + 1);
            return items.AsSpan(from, to - from).ToArray();

            int Before(int block)
            {
                int low = 0, high = items.Length;
                while (low < high)
                {
                    int middle = (low + high) / 2;
                    if (blockOf(items[middle]) < block) low = middle + 1; else high = middle;
                }
                return low;
            }
        }
    }

    /// <summary>Whether a field elsewhere may show the number of a list item in blocks [<paramref name="first"/>, <paramref name="last"/>]: one holds a bookmark
    /// (REF) or is a heading (STYLEREF, a caption's chapter number). True when not known.</summary>
    internal bool MayNumbersBeReferredTo(int first, int last)
    {
        if (last < first) return false;
        if (_records is null || FreshRecords is not { } records) return true;
        DocxBlockRecordTree.Metrics from = records.CountsBefore(first), to = records.CountsBefore(last + 1);
        return to.Bookmarks > from.Bookmarks || to.Headings > from.Headings;
    }

    /// <summary>The blocks from <paramref name="first"/> on that hold a note reference of these kinds, [first, last] pairs, and the block from which on they were
    /// not looked for (null: none).</summary>
    internal (List<int> Pairs, int? From) NotesFrom(int first, bool footnotes, bool endnotes)
    {
        var pairs = new List<int>();
        if (_records is null || FreshRecords is not { } records) return (pairs, first);
        for (int note = records.NotesBefore(first), left = MaxNotesListed; note < records.Total.Notes; note++, left--)
        {
            DocxNoteReference reference = records.NoteAt(note);
            if (left == 0) return (pairs, reference.BlockIndex);
            if (!(reference.Kind == WordDocumentNoteKind.Footnote ? footnotes : endnotes) || (pairs.Count > 0 && pairs[pairs.Count - 1] == reference.BlockIndex)) continue;
            if (pairs.Count > 0 && pairs[pairs.Count - 1] == reference.BlockIndex - 1) pairs[pairs.Count - 1]++;
            else pairs.AddRange([reference.BlockIndex, reference.BlockIndex]);
        }
        return (pairs, null);
    }

    private const int MaxNotesListed = 256;

    /// <summary>Whether <paramref name="block"/> is one of <see cref="Headings"/>, O(log n): the list is not made for it.</summary>
    internal bool IsHeading(int block)
    {
        if (block < 0 || block >= BlockCount) return false;
        if (_records is not null) return FreshRecords!.HeadingAndPagesAt(block).Heading is not null;
        WordDocumentHeading[] headings = Headings;
        int low = 0, high = headings.Length;
        while (low < high)
        {
            int middle = (low + high) / 2;
            if (headings[middle].BlockIndex < block) low = middle + 1;
            else high = middle;
        }
        return low < headings.Length && headings[low].BlockIndex == block;
    }

    /// <summary>Over edited records: every footnote and endnote reference, from the totals (O(1)); null otherwise.</summary>
    internal (int footnotes, int endnotes)? NoteReferenceCounts =>
        _records is not null && FreshRecords!.Total is var total ? (total.FootnoteReferences, total.Notes - total.FootnoteReferences) : null;

    /// <summary>The highest note id of <paramref name="kind"/> the body's references use (a bound over edited records, O(1)).</summary>
    internal int MaxReferencedNoteId(WordDocumentNoteKind kind)
    {
        if (_records is not null) return FreshRecords!.MaxNoteId(kind);
        if (_originalRecords is { } original) return kind == WordDocumentNoteKind.Footnote ? original.Buffer.MaxFootnoteId : original.Buffer.MaxEndnoteId;
        int max = 0;
        foreach (DocxNoteReference reference in NoteReferences) if (reference.Kind == kind) max = Math.Max(max, reference.NoteId);
        return max;
    }

    /// <summary>The number of span anchors.</summary>
    public int AnchorCount => _records is not null ? FreshRecords!.Total.Anchors : Anchors.Length;

    /// <summary>Span anchor <paramref name="anchorIndex"/> (over records: its block, offsets from the bytes before it, O(log n)).</summary>
    public DocxIndexAnchor AnchorAt(int anchorIndex)
    {
        if (_records is null) return Anchors[anchorIndex];
        DocxBlockRecordTree records = FreshRecords!;
        (int block, DocxBlockRecordTree.AnchorFacts facts) = records.AnchorAt(anchorIndex);
        return records.ToAnchor(block, facts);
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

    /// <summary><see cref="EstimatedTextLength"/> of every block, group by group.</summary>
    public void EstimatedTextLengths(int[] lengths)
    {
        int known = Math.Min(lengths.Length, BlockCount);
        for (int first = 0; first < known; first += TextLengthGroupSize)
        {
            int length = EstimatedTextLength(first);
            for (int block = first; block < Math.Min(known, first + TextLengthGroupSize); block++) lengths[block] = length;
        }
    }

    private int _estimatedGroup = -1, _estimatedGroupTotal;

    /// <summary>The note references inside blocks [first, last] — a slice of the body-ordered array.</summary>
    public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex)
    {
        if (_records is not null && _noteReferences is null) return FreshRecords!.NotesInBlocks(firstBlockIndex, lastBlockIndex);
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
        bool holdsStarts = BlockCount > 0 && HeldBlockStart(0) is not null;
        writer.Write(holdsStarts);
        if (holdsStarts)
        {
            var starts = new long[BlockCount];
            for (int block = 0; block < starts.Length; block++) starts[block] = HeldBlockStart(block)!.Value;
            IndexBinaryArrays.WriteDeltaVarints(writer, starts);
        }
        Section("block starts");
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
        DocxChunkedBlockStarts? blockStarts = null;
        if (reader.ReadBoolean())
        {
            long[] starts = IndexBinaryArrays.ReadDeltaVarints(reader);
            if (starts.Length != blockCount) throw new InvalidDataException("Word index: the block starts do not match the blocks.");
            for (int i = 0; i < starts.Length; i++)
                if (starts[i] < (i == 0 ? 0 : starts[i - 1]) || starts[i] > bodyEnd) throw new InvalidDataException("Word index: the block starts are not in order.");
            blockStarts = new DocxChunkedBlockStarts(starts);
        }

        return new DocxRandomAccessIndex(sourceLength, sourceTicks, entry, rootOpenTag, bodyEnd, checkpoints, blockCount, anchors, groupTotals,
                                         headings, noteReferences, footnotesPart, endnotesPart)
            .WithOpenFieldPairs(openFieldBlocks, openFieldIds, openFieldStacks)
            .WithSections(sectionLastBlocks, sectionLayouts, footnoteRules, endnoteRules)
            .WithHeaderFooterParts(headerFooterParts)
            .WithPageAnchors(pageAnchors)
            .WithBookmarks(bookmarkNames, bookmarkBlocks)
            .WithIndexEntries(indexEntries)
            .WithBlockStarts(blockStarts);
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
