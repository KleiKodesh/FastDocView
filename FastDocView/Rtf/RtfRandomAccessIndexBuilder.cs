using FastDocView.Html;
using System.Text;
using FastDocView.DocxHtml;

namespace FastDocView.Rtf;

/// <summary>
/// The one streaming pass over an RTF file. Blocks: a paragraph ends at \par (or \sect) outside a table; a table
/// row (\trowd … \cell … \row) is one block, like the .doc reader's rows. A block's range starts right after the
/// previous block's terminator (or after the last header group), and the parser's group-state stack at that point
/// is stored with it (interned), so any block renders from its own bytes. List labels, note numbers and headings
/// are settled here; nothing of the text is kept.
/// </summary>
internal sealed class RtfRandomAccessIndexBuilder : RtfSink
{
    private const int HeadingTextLimit = 200;
    private const long MaxRowBytes = 4L << 20;

    private readonly RtfParser _parser;
    private readonly RtfDocumentTables _tables = new();
    private RtfListNumbering? _lists;
    private readonly IProgress<WordDocumentIndexProgress>? _progress;
    private CancellationToken _cancellation;

    /// <summary>An on-demand open hands the pass to the document: later steps are not tied to the open's cancellation.</summary>
    public void ClearCancellation() => _cancellation = default;
    private readonly long _totalBytes;

    private readonly List<long> _starts = new(), _ends = new();
    private readonly List<WordDocumentBlockKind> _kinds = new();
    private readonly List<int> _textLengths = new(), _stateIds = new(), _labelIds = new();
    private readonly List<byte> _listLevels = new();
    private readonly List<byte[]> _states = new();
    private readonly Dictionary<ulong, List<int>> _stateIdsByHash = new();
    private byte[] _snapshotBuffer = new byte[1024];
    private readonly List<string> _labels = new();
    private readonly Dictionary<string, int> _labelIdByText = new();
    private readonly List<WordDocumentHeading> _headings = new();
    private readonly List<RtfNoteReference> _notes = new();
    private readonly List<string> _bookmarkNames = new();
    private readonly List<int> _bookmarkBlocks = new();

    // fields open at each block start and the SEQ / AUTONUM / LISTNUM counters there (RtfFieldTracker), interned: the
    // renderer and the search restore them, so a field running across blocks and a result-less counted field read right
    private RtfFieldTracker _fields = new(null, counts: true);

    /// <summary>
    /// The main pass's search text reads fields with this context (a second tracker beside the index's context-free one): the
    /// index never depends on who opened the file, while the text a reader following the pass gets is what a span search with the
    /// field context reads. Null: the search reads the index's tracker.
    /// </summary>
    public Fields.WordFieldContext? SearchFieldContext
    {
        set
        {
            if (value is null) { _searchFields = null; return; }
            _searchFields = new RtfFieldTracker(value, counts: true);
            _searchFields.Restore(_fields.Serialize());
        }
    }
    private RtfFieldTracker? _searchFields;
    private RtfFieldTracker SearchFields => _searchFields ?? _fields;
    private readonly List<int> _fieldStateIds = new();
    private readonly List<string> _fieldStates = new() { "" };
    private readonly Dictionary<string, int> _fieldStateIdByText = new() { [""] = 0 };
    private int _fieldStateId;

    /// <summary>What a field without a result is computed from, for the text a span search reads (the renderer's context).</summary>
    public Fields.WordFieldContext? FieldContext
    {
        set
        {
            string state = _fields.Serialize();
            _fields = new RtfFieldTracker(value, counts: true);
            _fields.Restore(state);
        }
    }

    /// <summary>The fields open where span-local block <paramref name="localIndex"/> starts (<see cref="RtfFieldTracker.Serialize"/>).</summary>
    public string FieldStateOf(int localIndex) => _fieldStates[_fieldStateIds[localIndex]];

    private int InternFieldState()
    {
        string state = _fields.Serialize();
        if (!_fieldStateIdByText.TryGetValue(state, out int id))
        {
            id = _fieldStates.Count;
            _fieldStates.Add(state);
            _fieldStateIdByText[state] = id;
        }
        return id;
    }

    /// <summary>
    /// An anchor's head: the parser snapshot and the field state, as varint(snapshot length) + snapshot + the field state in
    /// UTF-8 (index format 7).
    /// </summary>
    internal static byte[] AnchorHead(byte[] snapshot, string fieldState)
    {
        var bytes = new List<byte>(snapshot.Length + fieldState.Length + 4);
        IndexBinaryArrays.AppendVarint(bytes, (uint)snapshot.Length);
        bytes.AddRange(snapshot);
        bytes.AddRange(Encoding.UTF8.GetBytes(fieldState));
        return bytes.ToArray();
    }

    internal static (byte[] snapshot, string fieldState) SplitAnchorHead(byte[] head)
    {
        if (head.Length == 0) return ([], "");
        int position = 0;
        int length = (int)IndexBinaryArrays.ReadVarint(head, ref position);
        if (length < 0 || length > head.Length - position) throw new InvalidDataException("RTF index: anchor head damaged.");
        byte[] snapshot = new byte[length];
        Buffer.BlockCopy(head, position, snapshot, 0, length);
        return (snapshot, Encoding.UTF8.GetString(head, position + length, head.Length - position - length));
    }

    // the block being read
    private bool _hasStart, _hasContent, _isRow;
    private bool _hasItems;            // the paragraph being read holds something: text, a break, a field, a picture, a note (not its number's text, a bookmark)
    private long _start;
    private int _stateId;
    private int _textLength;
    private readonly StringBuilder _paragraphText = new();
    private readonly StringBuilder _listText = new();
    private int _rowCells;
    private int _rightToLeftParagraphs, _paragraphs;
    /// <summary>Blocks the direction majority is counted over (= the on-demand first open's first blocks).</summary>
    internal const int DirectionSampleBlocks = 100;

    // page setup (RTF 1.5 spec defaults: \paperw 12240, \margl / \margr 1800, \gutter 0); a \sectd
    // resets the section's values to the document's
    // \margt / \margb 1440 (RTF 1.5 spec), \margtsxn / \margbsxn per section; negative = exact, the distance is the absolute value
    private int _paperWidth = 12240, _leftMargin = 1800, _rightMargin = 1800, _gutter, _topMargin = 1440, _bottomMargin = 1440;
    private int? _sectionPageWidth, _sectionLeftMargin, _sectionRightMargin, _sectionGutter, _sectionTopMargin, _sectionBottomMargin;
    private bool _sectionRightToLeftGutter, _isGutterAtTop;      // \rtlgutter (section), \gutterprl (document)
    private readonly List<int> _sectionLastBlocks = new(), _sectionTextWidths = new(), _sectionColumnLefts = new(),
                               _sectionTopMargins = new(), _sectionBottomMargins = new();
    private bool _isSectionEndPending;                          // a \sect inside a table row: the section ends with the row
    // the paged view's section data (RTF 1.5 spec "Section Formatting Properties" defaults, all reset by \sectd): \paperh 15840 (document,
    // the default of \pghsxn), \cols 1, \colsx 720, \sbkpage, \ltrsect, \headery / \footery 720, \pgncont, \pgnstarts 1
    private int _paperHeight = 15840;
    private int? _sectionPageHeight;
    private int _sectionColumns = 1, _sectionColumnSpacing = 720, _sectionHeaderDistance = 720, _sectionFooterDistance = 720, _sectionPageNumberStart = 1;
    private bool _sectionHasColumnLine, _isSectionRightToLeft, _sectionHasTitlePage, _isSectionPageNumberRestart;
    private WordDocumentVerticalAlignment _sectionVerticalAlignment;   // \vertal* (\sectd: top)
    private readonly WordDocumentPageBorderSide[] _sectionPageBorders = new WordDocumentPageBorderSide[4];   // \pgbrdrt / l / b / r (\sectd: none)
    private bool _isSectionPageBorderFromEdge;                          // \pgbrdropt bits 5-7 = 1
    private bool _isColumnBalanceOff;                           // \nocolbal (document)
    private WordDocumentSectionStart _sectionStart = WordDocumentSectionStart.NextPage;
    private readonly List<int> _sectionLayouts = new();         // RtfRandomAccessIndex.SectionLayoutStride values per closed section
    private int _sectionPageNumberFormat;                       // RtfRandomAccessIndex.PageNumberFormats index (\pgndec ... \pgnlcltr), reset by \sectd

    // header / footer stories (index pass only): each {\header*} / {\footer*} group of the main text - its bytes after the destination
    // word up to its closing brace and the parser snapshot there - so a story renders from its own bytes; per section the resolved ids
    private readonly List<long> _storyStarts = new(), _storyEnds = new();
    private readonly List<byte> _storyKinds = new();
    private readonly List<int> _storySnapshotIds = new();
    private int _pendingStoryDepth = -1;                        // the open story group's depth (its end is where that group closes)
    private readonly int[] _ownStories = new int[9];            // the current section's first story of each RtfHeaderFooterKind (0 = none)
    private int[] _previousSectionStories = new int[RtfHeaderFooterTable.SectionStride];
    private readonly List<int> _sectionStories = new();         // RtfHeaderFooterTable.SectionStride ids per closed section
    private bool _hasFacingPages;                               // \facingp (document)
    private bool _hasMirrorMargins;                             // \margmirror (document)
    private bool _usesLargerParagraphSpacing;                   // \htmautsp (document)

    // notes
    private bool _hasAutoMark;
    private int _footnoteCount, _endnoteCount;
    // the current section's note numbering (null = the document's, from the header tables) and the counts before the section
    private WordDocumentNoteNumberRule? _sectionFootnoteRule, _sectionEndnoteRule;
    private int _footnotesBeforeSection, _endnotesBeforeSection;

    // span anchors of the compact index: the block start past every AnchorSpanBytes (and block 0), with the parser snapshot
    // + list state there (captured at TakeStart, committed when that block is added - a re-taken start replaces it)
    private readonly List<(int block, long start, byte[] state)> _anchors = new();
    private (int block, long start, byte[] state)? _pendingAnchor;
    private long _nextAnchorAt;
    private readonly bool _isSpanScan;

    private RtfRandomAccessIndexBuilder(Stream file, IProgress<WordDocumentIndexProgress>? progress, CancellationToken cancellation)
    {
        _parser = new RtfParser(this, _tables, readsHeaderTables: true);
        _progress = progress;
        _cancellation = cancellation;
        _totalBytes = file.Length;
    }

    /// <summary>A span rescan: the same block rules over the header tables the index stores, from an anchor's parser snapshot and list state.</summary>
    private RtfRandomAccessIndexBuilder(RtfDocumentTables tables, long anchorOffset, byte[] scanState)
    {
        _tables = tables;
        _parser = new RtfParser(this, tables, readsHeaderTables: false);
        _isSpanScan = true;
        (byte[] head, byte[] numbering) = WordIndexScanState.Split(scanState);
        (byte[] snapshot, string fieldState) = SplitAnchorHead(head);
        if (snapshot.Length == 0) throw new InvalidDataException("RTF index: an anchor without a parser snapshot.");
        _parser.RestoreSnapshot(snapshot);
        _fields.Restore(fieldState);
        _lists = new RtfListNumbering(tables);
        _lists.ImportState(numbering);
        TakeStart(anchorOffset);
    }

    public static RtfRandomAccessIndex Build(Stream file, long sourceLength, long sourceLastWriteTicksUtc,
                                             IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
    {
        RtfRandomAccessIndexBuilder builder = Incremental(file, sourceLength, sourceLastWriteTicksUtc, progress, cancellation);
        builder.AdvanceUntilKnown(int.MaxValue);
        return builder.Complete();
    }

    /// <summary>
    /// The index pass run in steps (an on-demand first open): <see cref="AdvanceUntilKnown"/> parses on until that many blocks
    /// are known, pausing the parser right after a block ends; <see cref="CreatePartialIndex"/> is the index of the blocks known
    /// so far (the same compact form: a window reads them as it reads a finished index); <see cref="Complete"/> the final one.
    /// One parse either way: the same blocks and values as one run to the end.
    /// </summary>
    public static RtfRandomAccessIndexBuilder Incremental(Stream file, long sourceLength, long sourceLastWriteTicksUtc,
                                                          IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
        => new(file, progress, cancellation) { _mainFile = file, _sourceLength = sourceLength, _sourceTicks = sourceLastWriteTicksUtc };

    private Stream? _mainFile;
    private long _sourceLength, _sourceTicks;
    private bool _isMainStarted;

    /// <summary>The index pass reached the end of the file: every block is known.</summary>
    public bool IsEveryBlockKnown { get; private set; }

    /// <summary>Blocks known so far (final values: each has ended). The pass never pauses at a row whose merged cells the next one may go on in.</summary>
    public int KnownBlockCount => _starts.Count;

    /// <summary>Parses on until at least <paramref name="blocks"/> blocks are known or the file ends.</summary>
    public void AdvanceUntilKnown(int blocks)
    {
        using WordDocumentRereads.Scope pass = WordDocumentRereads.Pass();     // the index pass reading the file (IndexWithText counts it)
        _cancellation.ThrowIfCancellationRequested();       // also when the blocks asked for are known already
        while (!IsEveryBlockKnown && (_starts.Count < blocks || _mergedRows.IsOpen))
        {
            _cancellation.ThrowIfCancellationRequested();
            _pauseAtBlockCount = blocks;
            if (!_isMainStarted) { _isMainStarted = true; _parser.Run(_mainFile!, 0, _totalBytes); }
            else _parser.Continue();
            if (_parser.IsPaused) continue;
            EndBlock(_parser.Position, final: true);
            if (_pendingStoryDepth >= 0) { _storyEnds[_storyEnds.Count - 1] = _parser.Position; _pendingStoryDepth = -1; }   // a group the file never closed
            EndSection();
            _progress?.Report(new WordDocumentIndexProgress(_totalBytes, _totalBytes, _starts.Count));
            IsEveryBlockKnown = true;
            _mainFile = null;
        }
        _pauseAtBlockCount = int.MaxValue;
    }

    /// <summary>The finished index (parses on to the end first when needed).</summary>
    public RtfRandomAccessIndex Complete()
    {
        if (!IsEveryBlockKnown) AdvanceUntilKnown(int.MaxValue);
        return CreateIndex(_sourceLength, _sourceTicks, isPartial: false);
    }

    /// <summary>
    /// The index of the blocks known so far: its last span ends at the last known block's end, so a window reads those blocks
    /// exactly as it will from the final index. Notes and bookmarks of the block still being read are left out; the open
    /// section is closed provisionally at the last known block. Never saved.
    /// </summary>
    public RtfRandomAccessIndex CreatePartialIndex() => CreateIndex(_sourceLength, _sourceTicks, isPartial: !IsEveryBlockKnown);

    /// <summary>
    /// A resumable rescan of one span of the compact index: the blocks from the anchor's start up to <paramref name="end"/> (the
    /// next anchor's start, or the last block's end with <paramref name="isLast"/>, which closes a trailing block the way the pass
    /// did). Nothing is read here; <see cref="ScanThrough"/> parses only as far as the asked-for block, pausing the parser right
    /// after that block ends, and a later call resumes there (the same parse as one run to the end: same blocks, same values).
    /// </summary>
    public static RtfRandomAccessIndexBuilder ResumableSpan(Stream file, RtfDocumentTables tables, long anchorOffset, byte[] scanState, long end, bool isLast)
        => new(tables, anchorOffset, scanState) { _spanFile = file, _spanEnd = end, _isLastSpan = isLast };

    /// <summary>The whole span rescanned in one go (the reference the resumable scan must equal).</summary>
    public static RtfRandomAccessIndexBuilder ScanSpan(Stream file, RtfDocumentTables tables, long anchorOffset, byte[] scanState, long end, bool isLast)
    {
        RtfRandomAccessIndexBuilder scanner = ResumableSpan(file, tables, anchorOffset, scanState, end, isLast);
        scanner.ScanThrough(int.MaxValue - 1);
        return scanner;
    }

    // a resumable span rescan
    private Stream? _spanFile;
    private long _spanEnd;
    private bool _isLastSpan, _isSpanStarted;
    private int _pauseAtBlockCount = int.MaxValue;

    /// <summary>The span has been parsed to its end: every block of it is known.</summary>
    public bool IsComplete { get; private set; }

    /// <summary>Parses on until span-local block <paramref name="localIndex"/> has ended (or the span is complete).</summary>
    public void ScanThrough(int localIndex)
    {
        while (!IsComplete && (_starts.Count <= localIndex || _mergedRows.IsOpen))
        {
            _pauseAtBlockCount = localIndex + 1;
            if (!_isSpanStarted) { _isSpanStarted = true; _parser.Run(_spanFile!, _start, _spanEnd); }
            else _parser.Continue();
            if (_parser.IsPaused) continue;
            if (_isLastSpan) EndBlock(_parser.Position, final: true);
            IsComplete = true;
            _spanFile = null;
        }
    }

    /// <summary>
    /// Feeds the matcher while the span goes on being scanned: the blocks from span-local block <paramref name="firstLocalIndex"/> (not read yet) through
    /// <paramref name="lastLocalIndex"/> - their text and separators from the same parse that finds their bounds (one pass).
    /// </summary>
    public void Search(RtfSpanSearch search, int firstLocalIndex, int lastLocalIndex)
    {
        _search = search;
        _searchFrom = firstLocalIndex;
        try { ScanThrough(lastLocalIndex); }
        finally { _search = null; }
    }

    private RtfSpanSearch? _search;

    /// <summary>
    /// The main pass parses on until <paramref name="blocks"/> blocks are known, feeding <paramref name="search"/> the text of the
    /// blocks from the one it is at (the pass pauses right after a block ends, so that is where the last call stopped): the index and
    /// the search text from one parse (<see cref="WordDocumentIndexing.IndexWithText"/>).
    /// </summary>
    public void SearchAhead(RtfSpanSearch search, int blocks)
    {
        _search = search;
        _searchFrom = _starts.Count;
        try { AdvanceUntilKnown(blocks); }
        finally { _search = null; }
    }

    /// <summary>The block (this parse's index) a note of this parse is in.</summary>
    public int NoteBlockOf(int noteIndex) => _notes[noteIndex].BlockIndex;


    /// <summary>The block (this parse's index) being read.</summary>
    public int CurrentBlockIndex => _starts.Count;

    /// <summary>The notes' text while this parse reads them (<see cref="RtfNoteText"/>): the main pass of <see cref="WordDocumentIndexing.IndexWithText"/>,
    /// or a span rescan reading one block's notes; null: notes are not read as text.</summary>
    public RtfNoteText? NoteText { get => _noteText; set => _noteText = value; }
    private RtfNoteText? _noteText;
    private int _searchFrom;
    private bool IsSearching => _search is not null && _starts.Count >= _searchFrom;

    // the span's blocks (span-local indexes), read by RtfCompactBlockTable
    public IReadOnlyList<long> Starts => _starts;
    public IReadOnlyList<long> Ends => _ends;
    public IReadOnlyList<WordDocumentBlockKind> Kinds => _kinds;
    public IReadOnlyList<int> TextLengths => _textLengths;
    public IReadOnlyList<byte> ListLevels => _listLevels;

    // the paragraph style (\sN) of each block's first paragraph, from the scan itself (span rescans recompute it: no index storage)
    private readonly List<int> _blockStyles = new();
    private int _blockStyle = -1;
    public IReadOnlyList<int> BlockStyles => _blockStyles;
    private readonly List<int> _blockLists = new();
    private int _blockList = -1;
    public IReadOnlyList<int> BlockLists => _blockLists;
    private readonly List<bool> _blocksContextual = new();
    private bool _isBlockContextual;
    public IReadOnlyList<bool> BlocksContextual => _blocksContextual;
    public byte[] SnapshotOf(int localIndex) => _states[_stateIds[localIndex]];
    public string? LabelOf(int localIndex) => _labelIds[localIndex] >= 0 ? _labels[_labelIds[localIndex]] : null;

    private RtfRandomAccessIndex CreateIndex(long sourceLength, long sourceTicks, bool isPartial = false)
    {
        int known = _starts.Count;
        bool isRightToLeft = _tables.IsRightToLeftDocument || (_paragraphs > 0 && _rightToLeftParagraphs * 2 >= _paragraphs);
        var anchors = new WordIndexSpanAnchor[_anchors.Count];
        byte[] previousState = [];
        for (int i = 0; i < anchors.Length; i++)
        {
            (int block, long start, byte[] state) = _anchors[i];
            anchors[i] = new WordIndexSpanAnchor(block, start, block > 0 ? _starts[block - 1] : -1, block > 0 ? _kinds[block - 1] : WordDocumentBlockKind.Other,
                                                 WordIndexScanState.Delta(previousState, state));
            previousState = state;
        }
        return new RtfRandomAccessIndex(sourceLength, sourceTicks, _tables, isRightToLeft, _starts.Count, _starts.Count > 0 ? _ends[_ends.Count - 1] : 0,
                                        anchors, WordIndexTextLengthGroups.Totals(_textLengths),
                                        isPartial ? _headings.Where(h => h.BlockIndex < known).ToArray() : _headings.ToArray(),
                                        isPartial ? _notes.Where(n => n.BlockIndex < known).ToArray() : _notes.ToArray())
        {
            SectionLastBlocks = SectionsFor(isPartial, known, _sectionLastBlocks, known - 1),
            SectionTextWidths = SectionsFor(isPartial, known, _sectionTextWidths, CurrentSectionTextWidth()),
            SectionColumnLefts = SectionsFor(isPartial, known, _sectionColumnLefts, CurrentSectionColumnLeft()),
            SectionTopMargins = SectionsFor(isPartial, known, _sectionTopMargins, CurrentSectionTopMargin()).Select(margin => margin + 1).ToArray(),
            SectionBottomMargins = SectionsFor(isPartial, known, _sectionBottomMargins, CurrentSectionBottomMargin()).Select(margin => margin + 1).ToArray(),
            SectionLayouts = SectionLayoutsFor(isPartial, known),
            HeadersFooters = HeaderFooterTableFor(isPartial, known),
            HasMirrorMargins = _hasMirrorMargins,
            UsesLargerParagraphSpacing = _usesLargerParagraphSpacing,
            // a bookmark after the last block's end (nothing followed it) marks the last block
            Bookmarks = isPartial
                ? new WordDocumentBookmarkTable(_bookmarkNames.Where((_, i) => _bookmarkBlocks[i] < known).ToArray(), _bookmarkBlocks.Where(block => block < known).ToArray())
                : new WordDocumentBookmarkTable(_bookmarkNames.ToArray(), _bookmarkBlocks.Select(block => Math.Min(block, Math.Max(0, known - 1))).ToArray()),
            IndexEntries = _indexEntries.ToArray(),      // entries of the block being read too: an INDEX lists them as found so far
            FrameJoinedBlocks = _frameJoinedBlocks.Where(block => block + 1 < known).ToArray(),
            BorderJoinedBlocks = _borderJoinedBlocks.Where(block => block + 1 < known).ToArray(),
            NoteBlocks = RtfNoteBlockTable.From(_notes.Select(n => n.BlockIndex).Where(block => block < known).Distinct().ToArray(), _starts, _ends, _kinds,
                                                block => _labelIds[block] >= 0 ? _labels[_labelIds[block]] : null,
                                                block => _fieldStateIds[block], _fieldStates, block => _stateIds[block], _states),
        };
    }

    private int CurrentSectionTextWidth() => WordDocumentPageSetup.TextWidth(_sectionPageWidth ?? _paperWidth, _sectionLeftMargin ?? _leftMargin,
                                                                            _sectionRightMargin ?? _rightMargin, CurrentGutter().WidthGutter);

    private int CurrentSectionColumnLeft() => WordDocumentPageSetup.ColumnLeft(_sectionLeftMargin ?? _leftMargin, CurrentGutter().LeftGutter);

    /// <summary>The top margin, plus the gutter when it sits at the top (\gutterprl; <see cref="WordDocumentPageSetup.TopGutter"/>); -1 = not known.</summary>
    private int CurrentSectionTopMargin()
        => WordDocumentPageSetup.VerticalMargin(_sectionTopMargin ?? _topMargin) is >= 0 and var top ? top + WordDocumentPageSetup.TopGutter(_sectionGutter ?? _gutter, _isGutterAtTop) : -1;

    private int CurrentSectionBottomMargin() => WordDocumentPageSetup.VerticalMargin(_sectionBottomMargin ?? _bottomMargin);

    private (int WidthGutter, int LeftGutter) CurrentGutter() => WordDocumentPageSetup.GutterPlacement(_sectionGutter ?? _gutter, _sectionRightToLeftGutter, _isGutterAtTop);

    /// <summary>
    /// The open section's page layout beyond widths and margins, as stored (<see cref="RtfRandomAccessIndex.SectionLayoutStride"/> values,
    /// -1 = not known stored as 0). Page width and height as given: \landscape / \lndscpsxn only flag the orientation - LibreOffice turns
    /// them into pgSz orient (rtfdispatchflag.cxx:1213-1228) and keeps \paperw / \paperh as they are (DomainMapper.cxx:2863-2883
    /// inserts Width / Height unchanged next to IsLandscape); Word writes the turned size.
    /// </summary>
    private int[] CurrentSectionLayout()
    {
        int width = _sectionPageWidth ?? _paperWidth, height = _sectionPageHeight ?? _paperHeight;
        int flags = (int)_sectionStart | (_sectionHasColumnLine ? RtfRandomAccessIndex.SectionColumnLineFlag : 0)
                    | (_isSectionRightToLeft ? RtfRandomAccessIndex.SectionRightToLeftFlag : 0) | (_sectionHasTitlePage ? RtfRandomAccessIndex.SectionTitlePageFlag : 0)
                    | (_isColumnBalanceOff ? RtfRandomAccessIndex.SectionColumnBalanceOffFlag : 0)
                    | ((int)_sectionVerticalAlignment << RtfRandomAccessIndex.SectionVerticalAlignmentShift);
        return
        [
            width > 0 ? Stored(width) : 0,
            height > 0 ? Stored(height) : 0,
            Math.Max(1, _sectionColumns),
            Stored(_sectionColumnSpacing),
            flags,
            Stored(_sectionHeaderDistance),
            Stored(_sectionFooterDistance),
            _isSectionPageNumberRestart ? Stored(Math.Max(0, _sectionPageNumberStart)) : 0,
            _sectionPageNumberFormat,
            _isSectionPageBorderFromEdge ? 1 : 0,
            .. Docx.DocxRandomAccessIndex.BorderFields(_sectionPageBorders[0]), .. Docx.DocxRandomAccessIndex.BorderFields(_sectionPageBorders[1]),
            .. Docx.DocxRandomAccessIndex.BorderFields(_sectionPageBorders[2]), .. Docx.DocxRandomAccessIndex.BorderFields(_sectionPageBorders[3]),
        ];

        static int Stored(int value) => value is >= 0 and < int.MaxValue ? value + 1 : 0;   // + 1, 0 = not known
    }

    private int[] SectionLayoutsFor(bool isPartial, int known)
    {
        bool isOpen = isPartial && known > 0 && (_sectionLastBlocks.Count == 0 || _sectionLastBlocks[_sectionLastBlocks.Count - 1] < known - 1);
        return isOpen ? [.. _sectionLayouts, .. CurrentSectionLayout()] : _sectionLayouts.ToArray();
    }

    /// <summary>The stories found so far and each section's ids (a partial index closes the open section with the stories it has so far).</summary>
    private RtfHeaderFooterTable HeaderFooterTableFor(bool isPartial, int known)
    {
        bool isOpen = isPartial && known > 0 && (_sectionLastBlocks.Count == 0 || _sectionLastBlocks[_sectionLastBlocks.Count - 1] < known - 1);
        int[] sections = isOpen ? [.. _sectionStories, .. RtfHeaderFooterTable.Resolve(_ownStories, _previousSectionStories)] : _sectionStories.ToArray();
        if (_storyStarts.Count == 0 && !_hasFacingPages && sections.All(id => id == 0))
            return sections.Length == 0 ? RtfHeaderFooterTable.Empty : new RtfHeaderFooterTable([], [], [], [], [], sections, false);
        // a story still being read (a partial index) ends where the pass is; snapshots kept once each
        long[] ends = _storyEnds.Select(end => end >= 0 ? end : Math.Max(0, _parser.Position)).ToArray();
        var snapshotIds = new int[_storySnapshotIds.Count];
        var kept = new List<byte[]>();
        var map = new Dictionary<int, int>();
        for (int i = 0; i < snapshotIds.Length; i++)
        {
            if (!map.TryGetValue(_storySnapshotIds[i], out int id)) { id = kept.Count; kept.Add(_states[_storySnapshotIds[i]]); map[_storySnapshotIds[i]] = id; }
            snapshotIds[i] = id;
        }
        return new RtfHeaderFooterTable(_storyStarts.ToArray(), ends, _storyKinds.ToArray(), snapshotIds, kept.ToArray(), sections, _hasFacingPages);
    }

    /// <summary>A partial index closes the open section at the last known block (the values in effect there).</summary>
    private int[] SectionsFor(bool isPartial, int known, List<int> closed, int openValue)
    {
        bool isOpen = isPartial && known > 0 && (_sectionLastBlocks.Count == 0 || _sectionLastBlocks[_sectionLastBlocks.Count - 1] < known - 1);
        if (!isOpen) return closed.ToArray();
        var values = new int[closed.Count + 1];
        closed.CopyTo(values);
        values[closed.Count] = openValue;
        return values;
    }

    // ── block boundaries ─────────────────────────────────────────────────────────────

    private void TakeStart() => TakeStart(_parser.Position);

    private void TakeStart(long position)
    {
        _start = position;
        _stateId = InternState();
        _fieldStateId = InternFieldState();
        _hasStart = true;
        _hasContent = _hasItems = false;
        _isRow = false;
        _textLength = 0;
        _blockStyle = -1;
        _blockList = -1;
        _isBlockContextual = false;
        _rowCells = 0;
        _paragraphText.Clear();
        _listText.Clear();
        if (!_isSpanScan && (_starts.Count == 0 || _start >= _nextAnchorAt))
            _pendingAnchor = (_starts.Count, _start, WordIndexScanState.Join(AnchorHead(_states[_stateId], _fieldStates[_fieldStateId]), _lists?.ExportState() ?? []));
    }

    private void EndBlock(long end, bool final = false, string? listLabel = null, int listLevel = -1)
    {
        if (!_hasStart || (final && !_hasContent)) return;
        int blockIndex = _starts.Count;
        _starts.Add(_start);
        _ends.Add(end);
        _kinds.Add(_isRow ? WordDocumentBlockKind.TableRow : WordDocumentBlockKind.Paragraph);
        _textLengths.Add(_textLength);
        _stateIds.Add(_stateId);
        _fieldStateIds.Add(_fieldStateId);
        _listLevels.Add(listLabel is null ? (byte)255 : (byte)Math.Max(0, Math.Min(254, listLevel)));
        _blockStyles.Add(_blockStyle);
        _blockLists.Add(_blockList);
        _blocksContextual.Add(_isBlockContextual);
        _labelIds.Add(listLabel is null ? -1 : InternLabel(listLabel));
        if (_search is not null && blockIndex >= _searchFrom) _search.BlockEnded(blockIndex);
        if (!final) PauseWhenKnown();
        if (_pendingAnchor is { } pending && pending.block == blockIndex)
        {
            _anchors.Add(pending);
            _nextAnchorAt = pending.start + RtfRandomAccessIndex.AnchorSpanBytes;
            _pendingAnchor = null;
        }
        if ((blockIndex & 4095) == 0)
        {
            _cancellation.ThrowIfCancellationRequested();
            _progress?.Report(new WordDocumentIndexProgress(end, _totalBytes, blockIndex));
        }
        if (!final) TakeStart();
        else _hasStart = false;
        BlockSettled?.Invoke();
    }

    /// <summary>Pauses once the blocks asked for are known; a row that may still grow is not (<see cref="_mergedRows"/>).</summary>
    private void PauseWhenKnown()
    {
        if (_starts.Count >= _pauseAtBlockCount && !_mergedRows.IsOpen) _parser.RequestPause();
    }

    /// <summary>The id of the parser's current snapshot; equal stacks share one stored copy (most blocks start alike).</summary>
    private int InternState()
    {
        int size = _parser.SnapshotSize;
        if (_snapshotBuffer.Length < size) _snapshotBuffer = new byte[Math.Max(size, _snapshotBuffer.Length * 2)];
        Span<byte> snapshot = _snapshotBuffer.AsSpan(0, size);
        _parser.WriteSnapshot(snapshot);
        ulong hash = 14695981039346656037;
        foreach (byte b in snapshot) hash = (hash ^ b) * 1099511628211;
        if (!_stateIdsByHash.TryGetValue(hash, out List<int>? candidates)) _stateIdsByHash[hash] = candidates = new List<int>(1);
        foreach (int candidate in candidates)
            if (_states[candidate].AsSpan().SequenceEqual(snapshot)) return candidate;
        int id = _states.Count;
        _states.Add(snapshot.ToArray());
        candidates.Add(id);
        return id;
    }

    private int InternLabel(string label)
    {
        if (!_labelIdByText.TryGetValue(label, out int id))
        {
            id = _labels.Count;
            _labels.Add(label);
            _labelIdByText[label] = id;
        }
        return id;
    }

    // ── parser events ───────────────────────────────────────────────────────────────

    public override bool WantsText => IsSearching || IndexWantsText || _noteText is not null;

    private bool IndexWantsText
    {
        get
        {
            if (_parser.IsInFootnote || _parser.IsInTextBox) return false;
            if (_parser.IsInListText) return true;
            if (_paragraphText.Length >= HeadingTextLimit) return false;
            ref readonly RtfGroupState state = ref _parser.Current;
            return state.OutlineLevel is >= 0 and <= 8 || OutlineLevelOfStyle(state.Style) >= 0;
        }
    }

    private int _memoStyle = int.MinValue, _memoOutline;

    private int OutlineLevelOfStyle(int style)
    {
        if (style != _memoStyle) { _memoStyle = style; _memoOutline = _tables.OutlineLevelOfStyle(style); }
        return _memoOutline;
    }

    public override void DocumentStarted() => TakeStart();

    /// <summary>
    /// A {\header} {\headerl} {\headerr} {\headerf} {\footer} {\footerl} {\footerr} {\footerf} group of the main text (the parser skips it
    /// as a destination): its range and the parser snapshot at its start are kept, as LibreOffice keeps the group's position and
    /// parses it as a substream later (rtftok rtfdispatchdestination.cxx:201-262, rtfdocumentimpl.cxx:381-412). The first group of a
    /// kind in a section counts (LibreOffice: the first \header / \footer / \headerf / \footerf of a section, :215-252).
    /// </summary>
    public override void DestinationSkipped(ReadOnlySpan<byte> name)
    {
        // an index or contents entry alone in a paragraph is something in it, as its XE / TC field is in a .docx
        if (!_parser.IsInFootnote && (name.SequenceEqual("xe"u8) || name.SequenceEqual("tc"u8) || name.SequenceEqual("tcn"u8))) _hasItems = true;
        if (_isSpanScan || _pendingStoryDepth >= 0 || name.Length < 6 || name[0] is not ((byte)'h' or (byte)'f')) return;
        RtfHeaderFooterKind? kind = HeaderFooterKindOf(name);
        if (kind is null || _parser.IsInFootnote || _parser.IsInTextBox || _parser.Current.Destination != RtfDestination.Body) return;
        _storyStarts.Add(_parser.Position);
        _storyEnds.Add(-1);
        _storyKinds.Add((byte)kind.Value);
        _storySnapshotIds.Add(InternState());
        _pendingStoryDepth = _parser.Depth;
        if (_ownStories[(int)kind.Value] == 0) _ownStories[(int)kind.Value] = _storyStarts.Count;     // ids are 1-based
    }

    private static RtfHeaderFooterKind? HeaderFooterKindOf(ReadOnlySpan<byte> name)
    {
        if (name.SequenceEqual("header"u8)) return RtfHeaderFooterKind.Header;
        if (name.SequenceEqual("headerl"u8)) return RtfHeaderFooterKind.HeaderLeft;
        if (name.SequenceEqual("headerr"u8)) return RtfHeaderFooterKind.HeaderRight;
        if (name.SequenceEqual("headerf"u8)) return RtfHeaderFooterKind.HeaderFirst;
        if (name.SequenceEqual("footer"u8)) return RtfHeaderFooterKind.Footer;
        if (name.SequenceEqual("footerl"u8)) return RtfHeaderFooterKind.FooterLeft;
        if (name.SequenceEqual("footerr"u8)) return RtfHeaderFooterKind.FooterRight;
        if (name.SequenceEqual("footerf"u8)) return RtfHeaderFooterKind.FooterFirst;
        if (name.SequenceEqual("ftnsep"u8)) return RtfHeaderFooterKind.FootnoteSeparator;     // RTF 1.5 spec "Footnotes": {\*\ftnsep}
        return null;
    }

    public override void GroupClosed(int depth)
    {
        if (_pendingStoryDepth >= 0 && depth < _pendingStoryDepth)
        {
            _storyEnds[_storyEnds.Count - 1] = Math.Max(_storyStarts[_storyStarts.Count - 1], _parser.Position - 1);   // up to its closing brace
            _pendingStoryDepth = -1;
        }
        if (_searchFields is { IsIdle: false } searchFields) searchFields.GroupClosed(depth, (output, _) => SearchOutput(output));
        if (!_fields.IsIdle) _fields.GroupClosed(depth, (output, _) => { if (_searchFields is null) SearchOutput(output); });
        if (depth == 0 && _hasStart && !_hasContent) TakeStart();          // header tables and other root-level groups before the text
    }

    // fields: tracked for the block-start state, and for the text a span search reads (the renderer's rules)
    public override void FieldStart(int depth)
    {
        _fields.Start(depth);
        if (!_parser.IsInFootnote) _hasItems = true;
        _searchFields?.Start(depth);
        if (_parser.IsInFootnote) _noteText?.FieldStarted();
    }


    public override void FieldModifier(RtfWord word)
    {
        if (word == RtfWord.FieldLock) { _fields.Lock(); _searchFields?.Lock(); }
        else { _fields.Private(); _searchFields?.Private(); }
    }
    public override void FormField(Fields.WordFormFieldState state) { _fields.Form(state); _searchFields?.Form(state); }
    public override void FieldInstruction(string instruction)
    {
        _fields.Instruction(instruction);
        _searchFields?.Instruction(instruction);
        // XE / TA entries for a result-less INDEX / TOA (the full pass only; a field in another field's code is part of that code)
        // the code may come in pieces around a nested field: the entry is the field's whole code so far, replaced as it grows
        if (_isSpanScan || _fields.Depth != 1 || _fields.Innermost is not { } field) return;
        string code = field.Instruction.ToString();
        if (WordFieldInstructionName(code) is not ("XE" or "TA")) return;
        string entry = IndexEntryOf(_starts.Count) + code;
        if (ReferenceEquals(_indexEntryField, field) && _indexEntries.Count > 0) _indexEntries[_indexEntries.Count - 1] = entry;
        else _indexEntries.Add(entry);
        _indexEntryField = field;
    }

    private Fields.WordFieldStack.Field? _indexEntryField;

    private readonly List<string> _indexEntries = new();

    private static string WordFieldInstructionName(string instruction)
    {
        string trimmed = instruction.TrimStart();
        int end = 0;
        while (end < trimmed.Length && char.IsLetter(trimmed[end])) end++;
        return trimmed.Substring(0, end).ToUpperInvariant();
    }
    public override void FieldResultStart()
    {
        Fields.WordFieldOutput output = _fields.ResultStart(out _);
        SearchOutput(_searchFields is { } searchFields ? searchFields.ResultStart(out _) : output);
    }

    private void SearchOutput(Fields.WordFieldOutput output)
    {
        if (output is not { Text: { } text, IsSearchable: true }) return;
        if (IsSearching) _search!.Text(text.AsSpan(), _parser);
        _noteText?.Text(text.AsSpan(), _parser);
    }

    public override void Text(ReadOnlySpan<char> text, in RtfGroupState state)
    {
        if (IsSearching || _noteText is not null)
        {
            bool shows = _parser.IsNoteInFieldInstruction || SearchFields.IsIdle || SearchFields.Shows(text);
            if (shows && IsSearching) _search!.Text(text, _parser);
            if (shows) _noteText?.Text(text, _parser);
            if (!IndexWantsText) { TextLength(_parser.TextByteCount, state); return; }   // what the index pass saw
        }
        if (_parser.IsInTextBox) return;              // text-box text: searched, not the block's own text (the shape counts as a placeholder)
        if (_parser.IsInListText) { _hasContent = true; _listText.Append(text.ToArray()); return; }
        if (_parser.IsInFootnote) return;
        _hasContent = _hasItems = true;
        _textLength += text.Length;
        int room = HeadingTextLimit - _paragraphText.Length;
        if (room > 0) _paragraphText.Append(text.Slice(0, Math.Min(room, text.Length)).ToArray());
    }

    public override void TextLength(int length, in RtfGroupState state)
    {
        if (_parser.IsInFootnote || _parser.IsInListText || _parser.IsInTextBox) return;
        _hasContent = _hasItems = true;
        _textLength += length;
    }

    public override void ListTextStart() { if (!_parser.IsInTextBox) _listText.Clear(); }

    /// <summary>A drawing object counts as the placeholder it was before shapes were read (block values unchanged); its text-box text is searched only.</summary>
    public override void ShapeStart(in RtfGroupState state) { if (IsSearching) _search!.Separator(); _noteText?.Separator(_parser); Embedded(RtfEmbeddedKind.Picture, state); }
    public override void ShapeEnd(RtfShapePlacement shape, in RtfGroupState state) { if (IsSearching) _search!.Separator(); _noteText?.Separator(_parser); }
    public override void TextBoxParagraphEnd(in RtfGroupState state) { if (IsSearching) _search!.Separator(); _noteText?.Separator(_parser); }

    public override void Embedded(RtfEmbeddedKind kind, in RtfGroupState state) { if (!_parser.IsInFootnote) { _hasContent = _hasItems = true; _textLength += 8; } }

    /// <summary>A span search reads an equation's text (as RtfSearchTextSink); the block counts it as the index pass did (an embedded object).</summary>
    public override bool WantsMath => IsSearching || _noteText is not null;

    public override void Equation(byte[] group, in RtfGroupState state)
    {
        if (!_parser.IsInListText && (_parser.IsNoteInFieldInstruction || SearchFields.IsIdle || SearchFields.ResultShowsHere))   // the search sink's rules (RtfSpanSearch.Text drops note text when notes are not searched)
        {
            if (RtfOfficeMath.ToOmml(group, state.CodePage, _ => null) is { } equation)
            {
                string mathText = WordOfficeMathHtml.SearchText(equation);
                if (IsSearching) _search!.Text(mathText.AsSpan(), _parser);
                _noteText?.Text(mathText.AsSpan(), _parser);
            }
        }
        Embedded(RtfEmbeddedKind.Equation, state);
    }

    /// <summary>A span search reads an embedded chart's texts (as RtfSearchTextSink); the block counts it as the index pass did (an embedded object).</summary>
    public override bool WantsObjects => IsSearching || _noteText is not null;

    public override void Object(byte[] group, in RtfGroupState state)
    {
        if (!_parser.IsInListText && (_parser.IsNoteInFieldInstruction || SearchFields.IsIdle || SearchFields.ResultShowsHere) && RtfObjectChart.Read(group) is { } found)
            foreach (string text in found.Chart.Texts())
            {
                if (IsSearching) { _search!.Separator(); _search.Text(text.AsSpan(), _parser); _search.Separator(); }
                if (_noteText is { } notes) { notes.Separator(_parser); notes.Text(text.AsSpan(), _parser); notes.Separator(_parser); }
            }
        Embedded(RtfEmbeddedKind.Object, state);
    }

    public override void Break(RtfWord word, in RtfGroupState state)
    {
        if (IsSearching) _search!.Separator();
        _noteText?.Separator(_parser);
        if (!_parser.IsInFootnote) _hasContent = _hasItems = true;
    }

    /// <summary>
    /// A page border side's modifiers, as LibreOffice reads them (rtfdispatchvalue.cxx:1032-1054): \brdrw twips to eighths of a point
    /// (2 → 1, else × 2 / 5), \brsp twips to points, \brdrcf from the colour table; style words as rtfdispatchflag.cxx:262-325 (\brdrth,
    /// \brdrtriple, \brdrwavy, \brdrwavydb, \brdrdashdotstr, \brdrtnthtn*: the RTF 1.5 spec's names, which LibreOffice does not map).
    /// </summary>
    public override void PageBorder(int side, RtfWord word, ReadOnlySpan<byte> name, int value)
    {
        ref WordDocumentPageBorderSide border = ref _sectionPageBorders[side];
        switch (word)
        {
            case RtfWord.BorderWidth: border = border with { WidthEighths = Math.Min(96, value == 2 ? 1 : value > 1 ? (int)((long)value * 2 / 5) : Math.Max(0, value)) }; return;
            case RtfWord.BorderSpacing: border = border with { SpacePoints = Math.Max(0, Math.Min(31, value / 20)) }; return;
            case RtfWord.BorderColor: border = border with { Color = _tables.ColorHex(value) }; return;
            case RtfWord.BorderShadow: return;
        }
        string? style = Encoding.ASCII.GetString(name.ToArray()) switch
        {
            "brdrs" or "brdrhair" => "single", "brdrth" => "thick", "brdrdb" => "double", "brdrtriple" => "triple", "brdrdot" => "dotted",
            "brdrdash" => "dashed", "brdrdashsm" => "dashSmallGap", "brdrdashd" => "dotDash", "brdrdashdd" => "dotDotDash", "brdrdashdotstr" => "dashDotStroked",
            "brdrtnthsg" => "thinThickSmallGap", "brdrthtnsg" => "thickThinSmallGap", "brdrtnthmg" => "thinThickMediumGap", "brdrthtnmg" => "thickThinMediumGap",
            "brdrtnthlg" => "thinThickLargeGap", "brdrthtnlg" => "thickThinLargeGap", "brdrwavy" => "wave", "brdrwavydb" => "doubleWave",
            "brdremboss" => "threeDEmboss", "brdrengrave" => "threeDEngrave", "brdroutset" => "outset", "brdrinset" => "inset",
            "brdrnone" or "brdrnil" or "brdrtbl" => "none",
            _ => "single",   // \brdrtnthtn* (thin-thick-thin, not stored) and \brdrframe
        };
        border = border with { Style = style };
    }

    public override void PageSetup(RtfWord word, int value)
    {
        switch (word)
        {
            case RtfWord.PaperWidth: _paperWidth = value; break;
            case RtfWord.LeftMargin: _leftMargin = value; break;
            case RtfWord.RightMargin: _rightMargin = value; break;
            case RtfWord.Gutter: _gutter = value; break;
            case RtfWord.TopMargin: _topMargin = value; break;
            case RtfWord.BottomMargin: _bottomMargin = value; break;
            case RtfWord.SectionTopMargin: _sectionTopMargin = value; break;
            case RtfWord.SectionBottomMargin: _sectionBottomMargin = value; break;
            case RtfWord.SectionDefault:
                _sectionPageNumberFormat = 0;
                _sectionPageWidth = _sectionLeftMargin = _sectionRightMargin = _sectionGutter = _sectionTopMargin = _sectionBottomMargin = null; _sectionRightToLeftGutter = false;
                _sectionFootnoteRule = _sectionEndnoteRule = null;
                _sectionPageHeight = null;
                _sectionColumns = 1; _sectionColumnSpacing = 720; _sectionHeaderDistance = 720; _sectionFooterDistance = 720; _sectionPageNumberStart = 1;
                _sectionHasColumnLine = _isSectionRightToLeft = _sectionHasTitlePage = _isSectionPageNumberRestart = false;
                _sectionVerticalAlignment = WordDocumentVerticalAlignment.Top;
                Array.Clear(_sectionPageBorders, 0, 4); _isSectionPageBorderFromEdge = false;
                _sectionStart = WordDocumentSectionStart.NextPage;
                break;
            case RtfWord.PaperHeight: _paperHeight = value; break;
            case RtfWord.SectionPageHeight: _sectionPageHeight = value; break;
            case RtfWord.SectionColumns: _sectionColumns = value; break;
            case RtfWord.SectionColumnSpacing: _sectionColumnSpacing = value; break;
            case RtfWord.SectionColumnLine: _sectionHasColumnLine = value != 0; break;
            case RtfWord.SectionBreakNone: _sectionStart = WordDocumentSectionStart.Continuous; break;
            case RtfWord.SectionBreakColumn: _sectionStart = WordDocumentSectionStart.NextColumn; break;
            case RtfWord.SectionBreakPage: _sectionStart = WordDocumentSectionStart.NextPage; break;
            case RtfWord.SectionBreakEven: _sectionStart = WordDocumentSectionStart.EvenPage; break;
            case RtfWord.SectionBreakOdd: _sectionStart = WordDocumentSectionStart.OddPage; break;
            case RtfWord.RightToLeftSection: _isSectionRightToLeft = true; break;
            case RtfWord.LeftToRightSection: _isSectionRightToLeft = false; break;
            case RtfWord.SectionTitlePage: _sectionHasTitlePage = value != 0; break;
            case RtfWord.SectionVerticalTop: _sectionVerticalAlignment = WordDocumentVerticalAlignment.Top; break;
            case RtfWord.SectionVerticalCenter: _sectionVerticalAlignment = WordDocumentVerticalAlignment.Center; break;
            case RtfWord.SectionVerticalBottom: _sectionVerticalAlignment = WordDocumentVerticalAlignment.Bottom; break;
            case RtfWord.SectionVerticalJustified: _sectionVerticalAlignment = WordDocumentVerticalAlignment.Justified; break;
            // a side named is a single line until a style word says otherwise (Word writes one; LibreOffice starts it empty, rtfdispatchflag.cxx:737-760)
            case RtfWord.PageBorderTop: case RtfWord.PageBorderLeft: case RtfWord.PageBorderBottom: case RtfWord.PageBorderRight:
                _sectionPageBorders[word - RtfWord.PageBorderTop] = new WordDocumentPageBorderSide("single", 0, null, 0);
                break;
            // LibreOffice rtfdispatchvalue.cxx:1802-1813: offsetFrom = (N & 0xE0) >> 5, 1 = from the page edge (RTF 1.5 spec: 8 text, 32 / 40 page edge)
            case RtfWord.PageBorderOptions: _isSectionPageBorderFromEdge = ((value & 0xE0) >> 5) == 1; break;
            case RtfWord.SectionHeaderDistance: _sectionHeaderDistance = value; break;
            case RtfWord.SectionFooterDistance: _sectionFooterDistance = value; break;
            case RtfWord.SectionPageNumberStart: _sectionPageNumberStart = value; break;
            case RtfWord.SectionPageNumberRestart: _isSectionPageNumberRestart = true; break;
            case RtfWord.SectionPageNumberContinue: _isSectionPageNumberRestart = false; break;
            case RtfWord.NoColumnBalance: _isColumnBalanceOff = value != 0; break;
            case RtfWord.FacingPages: _hasFacingPages = value != 0; break;
            case RtfWord.MirrorMargins: _hasMirrorMargins = value != 0; break;
            case RtfWord.HtmlAutoSpacing: _usesLargerParagraphSpacing = value != 0; break;
            case RtfWord.SectionPageNumberDecimal: _sectionPageNumberFormat = 0; break;
            case RtfWord.SectionPageNumberUpperRoman: _sectionPageNumberFormat = 1; break;
            case RtfWord.SectionPageNumberLowerRoman: _sectionPageNumberFormat = 2; break;
            case RtfWord.SectionPageNumberUpperLetter: _sectionPageNumberFormat = 3; break;
            case RtfWord.SectionPageNumberLowerLetter: _sectionPageNumberFormat = 4; break;
            case RtfWord.RightToLeftGutter: _sectionRightToLeftGutter = value != 0; break;
            case RtfWord.GutterAtTop: _isGutterAtTop = value != 0; break;
            case RtfWord.SectionPageWidth: _sectionPageWidth = value; break;
            case RtfWord.SectionLeftMargin: _sectionLeftMargin = value; break;
            case RtfWord.SectionRightMargin: _sectionRightMargin = value; break;
            case RtfWord.SectionGutter: _sectionGutter = value; break;
        }
    }

    /// <summary>
    /// A section's note numbering: RTF 1.9.1 \sftnn* / \saftnn* (format), \sftnstartN / \saftnstartN, \sftnrstcont / \sftnrestart /
    /// \sftnrstpg and the endnote pair. LibreOffice reads only the document-level words, as every section's default
    /// (sw/source/writerfilter/rtftok/rtfdispatchflag.cxx:367-450, rtfdispatchvalue.cxx:1505-1514), and ignores these; Word numbers
    /// each section by its own (test-data/word-notes), which we follow. A \sectd resets them to the document's.
    /// </summary>
    public override void SectionNoteNumbering(RtfWord word, int value)
    {
        WordDocumentNoteNumberRule footnote = CurrentNoteRule(WordDocumentNoteKind.Footnote), endnote = CurrentNoteRule(WordDocumentNoteKind.Endnote);
        switch (word)
        {
            case RtfWord.SectionFootnoteArabic: footnote = footnote with { Format = "decimal" }; break;
            case RtfWord.SectionFootnoteLowerAlpha: footnote = footnote with { Format = "lowerLetter" }; break;
            case RtfWord.SectionFootnoteUpperAlpha: footnote = footnote with { Format = "upperLetter" }; break;
            case RtfWord.SectionFootnoteLowerRoman: footnote = footnote with { Format = "lowerRoman" }; break;
            case RtfWord.SectionFootnoteUpperRoman: footnote = footnote with { Format = "upperRoman" }; break;
            case RtfWord.SectionFootnoteChicago: footnote = footnote with { Format = "chicago" }; break;
            case RtfWord.SectionEndnoteArabic: endnote = endnote with { Format = "decimal" }; break;
            case RtfWord.SectionEndnoteLowerAlpha: endnote = endnote with { Format = "lowerLetter" }; break;
            case RtfWord.SectionEndnoteUpperAlpha: endnote = endnote with { Format = "upperLetter" }; break;
            case RtfWord.SectionEndnoteLowerRoman: endnote = endnote with { Format = "lowerRoman" }; break;
            case RtfWord.SectionEndnoteUpperRoman: endnote = endnote with { Format = "upperRoman" }; break;
            case RtfWord.SectionEndnoteChicago: endnote = endnote with { Format = "chicago" }; break;
            case RtfWord.SectionFootnoteStart: footnote = footnote with { Start = value }; break;
            case RtfWord.SectionEndnoteStart: endnote = endnote with { Start = value }; break;
            case RtfWord.SectionFootnoteRestartContinuous: footnote = footnote with { Restart = WordDocumentNoteRestart.Continuous }; break;
            case RtfWord.SectionFootnoteRestartEachSection: footnote = footnote with { Restart = WordDocumentNoteRestart.EachSection }; break;
            case RtfWord.SectionFootnoteRestartEachPage: footnote = footnote with { Restart = WordDocumentNoteRestart.EachPage }; break;
            case RtfWord.SectionEndnoteRestartContinuous: endnote = endnote with { Restart = WordDocumentNoteRestart.Continuous }; break;
            case RtfWord.SectionEndnoteRestartEachSection: endnote = endnote with { Restart = WordDocumentNoteRestart.EachSection }; break;
        }
        _sectionFootnoteRule = footnote; _sectionEndnoteRule = endnote;
    }

    private WordDocumentNoteNumberRule CurrentNoteRule(WordDocumentNoteKind kind) => kind == WordDocumentNoteKind.Footnote
        ? _sectionFootnoteRule ?? new(_tables.FootnoteFormat, _tables.FootnoteStart, _tables.FootnoteRestart)
        : _sectionEndnoteRule ?? new(_tables.EndnoteFormat, _tables.EndnoteStart, _tables.EndnoteRestart);

    /// <summary>A \sect (or the end of the file) closes the section at the last block with the page setup in effect.</summary>
    private void EndSection()
    {
        _mergedRows.Clear();
        _footnotesBeforeSection = _footnoteCount; _endnotesBeforeSection = _endnoteCount;
        // the section's stories: its own groups, the rest linked to the previous section's; a section without blocks (not listed)
        // still passes its stories on. LibreOffice reads the groups of a section at its end the same way and clears its "has a
        // header" flags there (rtftok rtfdocumentimpl.cxx:780-821).
        int[] stories = RtfHeaderFooterTable.Resolve(_ownStories, _previousSectionStories);
        _previousSectionStories = stories;
        Array.Clear(_ownStories, 0, _ownStories.Length);
        if (_starts.Count == 0) return;
        int lastBlock = _starts.Count - 1;
        int width = CurrentSectionTextWidth();
        if (_sectionLastBlocks.Count > 0 && _sectionLastBlocks[_sectionLastBlocks.Count - 1] >= lastBlock) return;
        _sectionStories.AddRange(stories);
        _sectionLastBlocks.Add(lastBlock);
        _sectionTextWidths.Add(width);
        _sectionColumnLefts.Add(CurrentSectionColumnLeft());
        _sectionTopMargins.Add(CurrentSectionTopMargin());
        _sectionBottomMargins.Add(CurrentSectionBottomMargin());
        _sectionLayouts.AddRange(CurrentSectionLayout());
    }

    public override void ParagraphEnd(in RtfGroupState state, bool isSectionEnd)
    {
        if (IsSearching) _search!.Separator();
        _noteText?.Separator(_parser);
        if (_parser.IsInFootnote || _parser.IsInListText) return;
        if (_blockStyle < 0 && !_parser.IsInTextBox) // the block's (first) paragraph style and list (\ls) - STYLEREF, REF \r \w - and its contextual spacing
            (_blockStyle, _blockList, _isBlockContextual) = (state.Style, state.ListOverride, (state.Keep & RtfParagraphKeep.ContextualSpacing) != 0);
        _hasContent = true;
        bool isInRow = state.IsInTable || _rowCells > 0;
        // one that holds nothing but the end of its section is no item (DocxBodyBlockScanner.LookForContent; after a \par,
        // LibreOffice's rtfdispatchsymbol.cxx RTFKeyword::SECT ends the section without a paragraph for it)
        bool hasListParagraph = false;
        string? label = isSectionEnd && !isInRow && !_hasItems ? null : CountList(state, out hasListParagraph);
        // in a row until the row mark; a stray cell mark or in-table flag without one must not swallow the rest of the file
        bool isStray = (!state.IsInTable && _rowCells > 0) || _parser.Position - _start > MaxRowBytes;
        if ((state.IsInTable || _rowCells > 0) && !isStray)
        {
            _isRow = true;
            _paragraphText.Clear();
            if (isSectionEnd) _isSectionEndPending = true;          // the section ends with this row
            return;
        }
        // the document's direction is decided from its first DirectionSampleBlocks blocks: the data an on-demand first open
        // has too, so the first open and a reopen from the saved index show the same direction
        if (_starts.Count < DirectionSampleBlocks)
        {
            _paragraphs++;
            if (state.Has(RtfStateFlags.RightToLeftParagraph)) _rightToLeftParagraphs++;
        }
        int outline = state.OutlineLevel is >= 0 and <= 8 ? state.OutlineLevel : state.OutlineLevel == 9 ? -1 : OutlineLevelOfStyle(state.Style);
        if (outline >= 0)
        {
            string text = _paragraphText.ToString().Trim();
            if (text.Length > 0) _headings.Add(new WordDocumentHeading(_starts.Count, outline + 1, text));
        }
        NoteBorderGroup(state);
        NoteFrame(state);
        _mergedRows.Clear();
        // the counted label is stored even beside Word's flat {\listtext}: Word re-counts from the list table when it opens the file
        // and prints that, not the saved copy (list-overrides-v1.rtf: the saved "2.1.1." prints 2.1.4); the renderer draws it instead
        EndBlock(_parser.Position, listLabel: label, listLevel: hasListParagraph ? state.ListLevel : -1);
        if (isSectionEnd) { EndSection(); _lastBorderKey = null; }      // a section break ends a border group
    }

    // border groups (index pass): the border key of the last paragraph block and that block
    private string? _lastBorderKey;
    private int _lastBorderKeyBlock = -1;
    private readonly List<int> _borderJoinedBlocks = new();

    /// <summary>
    /// A paragraph block with the same borders (lines, \brsp, \brdrsh, \brdrbtw) and indents as the paragraph block right before it
    /// joins its border group (ECMA-376 17.3.1.24 pBdr "the same set of paragraph border settings"; LibreOffice frmtool.cxx
    /// SwBorderAttrs::JoinWithCmp :2566-2582 compares the lines, the shadow and the left / right edges): the block before is marked.
    /// </summary>
    private void NoteBorderGroup(in RtfGroupState state)
    {
        int blockIndex = _starts.Count;                                   // the block this paragraph ends
        string? key = BorderGroupKey(state);
        if (key is not null && key == _lastBorderKey && _lastBorderKeyBlock == blockIndex - 1) _borderJoinedBlocks.Add(blockIndex - 1);
        _lastBorderKey = key;
        _lastBorderKeyBlock = blockIndex;
    }

    private Html.WordParagraphFrame? _lastFrame;
    private int _lastFrameBlock = -1;
    private readonly List<int> _frameJoinedBlocks = [];

    /// <summary>Framed paragraph blocks one after another with the same frame stand in one: the block before is marked.</summary>
    private void NoteFrame(in RtfGroupState state)
    {
        Html.WordParagraphFrame? frame = RtfBlockHtmlRenderer.FrameOf(state);
        if (frame is not null && _lastFrameBlock == _starts.Count - 1 && frame.Equals(_lastFrame)) _frameJoinedBlocks.Add(_lastFrameBlock);
        (_lastFrame, _lastFrameBlock) = (frame, _starts.Count);
    }

    private static string? BorderGroupKey(in RtfGroupState state)
    {
        static bool IsDrawn(in RtfBorder border) => border.Style is not (RtfBorderStyle.Absent or RtfBorderStyle.None);
        if (!IsDrawn(state.BorderTop) && !IsDrawn(state.BorderBottom) && !IsDrawn(state.BorderLeft) && !IsDrawn(state.BorderRight) && !IsDrawn(state.BorderBetween)) return null;
        static string Of(in RtfBorder border) => $"{(byte)border.Style},{border.Width},{border.Color},{border.Space},{border.IsShadowed}";
        return string.Join("|", Of(state.BorderTop), Of(state.BorderBottom), Of(state.BorderLeft), Of(state.BorderRight), Of(state.BorderBetween),
                           state.LeftIndent, state.RightIndent, state.StartIndent, state.EndIndent,
                           state.Has(RtfStateFlags.HasStartIndent), state.Has(RtfStateFlags.HasEndIndent), state.Has(RtfStateFlags.RightToLeftParagraph));
    }

    /// <summary>Runs the list counter for a list paragraph; returns its label when the index should store one.</summary>
    private string? CountList(in RtfGroupState state, out bool hasListParagraph)
    {
        hasListParagraph = state.ListOverride > 0;
        if (!hasListParagraph) return null;
        _lists ??= new RtfListNumbering(_tables);
        return _lists.Next(state.ListOverride, state.ListLevel);
    }

    /// <summary>The rows tied by a cell merged down, which are one block: the last block may grow by the next row while one is open.</summary>
    private readonly Html.WordMergedRows _mergedRows = new();

    /// <summary>The block being read may turn out to be more rows of the one before it.</summary>
    public bool MayJoinLastBlock => _mergedRows.IsOpen;

    /// <summary>Raised when it is known which block the row or paragraph just read is in: the last one.</summary>
    public Action? BlockSettled { get; set; }

    /// <summary>The row just read goes on in the merged cells of the block before: it is part of that block, and so is what was found in it.</summary>
    private void JoinLastBlock(long end)
    {
        int joined = _starts.Count, block = joined - 1;
        _ends[block] = end;
        _textLengths[block] += _textLength;
        for (int i = _notes.Count - 1; i >= 0 && _notes[i].BlockIndex == joined; i--) _notes[i] = _notes[i] with { BlockIndex = block };
        for (int i = _bookmarkBlocks.Count - 1; i >= 0 && _bookmarkBlocks[i] == joined; i--) _bookmarkBlocks[i] = block;
        string entry = IndexEntryOf(joined);
        for (int i = _indexEntries.Count - 1; i >= 0 && _indexEntries[i].StartsWith(entry, StringComparison.Ordinal); i--) _indexEntries[i] = IndexEntryOf(block) + _indexEntries[i].Substring(entry.Length);
        if (_pendingAnchor?.block == joined) _pendingAnchor = null;
        if (_search is not null && block >= _searchFrom) _search.BlockGrew(block);
        else if (_search is not null && joined >= _searchFrom) _search.Forget();
        PauseWhenKnown();
        TakeStart();
        BlockSettled?.Invoke();
    }

    private static string IndexEntryOf(int block) => block.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\u0001";

    public override void CellEnd(in RtfGroupState state, bool isNested)
    {
        if (IsSearching) _search!.Separator();
        _noteText?.Separator(_parser);
        if (_parser.IsInFootnote) return;
        _hasContent = true;
        _isRow = true;
        if (!isNested) _rowCells++;
        CountList(state, out _);
        _paragraphText.Clear();
    }

    public override void RowEnd(in RtfGroupState state, bool isNested)
    {
        if (IsSearching) _search!.Separator();
        _noteText?.Separator(_parser);
        if (_parser.IsInFootnote || isNested) return;
        _hasContent = true;
        _isRow = true;
        if (_mergedRows.Follow(RtfBlockHtmlRenderer.MergedCellsOf(_parser.Cells, _parser.RowLeftTwips, _mergedRows.IsOpen))) JoinLastBlock(_parser.Position);
        else EndBlock(_parser.Position);
        if (_isSectionEndPending) { _isSectionEndPending = false; EndSection(); }
    }

    public override void FootnoteMark(in RtfGroupState state)
    {
        if (!_parser.IsInFootnote) _hasAutoMark = true;
        else _noteText?.Mark();
    }

    /// <summary>{\*\bkmkstart name}: the block being read is the bookmark's target (in a note: the block that holds the note).</summary>
    public override void BookmarkStart(string name)
    {
        _bookmarkNames.Add(name);
        _bookmarkBlocks.Add(_starts.Count);
        _hasContent = true;          // the bookmark's group belongs to this block (a root-level group would otherwise move the block start past it)
    }

    public override void FootnoteStart()
    {
        if (IsSearching && !_parser.IsNoteInFieldInstruction && !SearchFields.IsInReplacedResult) _search!.Separator();   // a note in a field code draws no mark (as RtfSearchTextSink)
        _noteText?.Begin(isInField: !_fields.IsIdle || _parser.IsNoteInFieldInstruction);
        _hasContent = _hasItems = true;
    }

    public override void FootnoteEnd(bool isEndnote)
    {
        if (IsSearching && !_parser.IsNoteInFieldInstruction && !SearchFields.IsInReplacedResult) _search!.Separator();
        if (!_parser.IsNoteInFieldInstruction && _fields.IsInReplacedResult) { _hasAutoMark = false; _noteText?.Drop(); return; }   // gone with the replaced result
        WordDocumentNoteKind kind = isEndnote ? WordDocumentNoteKind.Endnote : WordDocumentNoteKind.Footnote;
        int number = 0;
        string label = "*";
        if (_hasAutoMark)
        {
            number = isEndnote ? ++_endnoteCount : ++_footnoteCount;
            // each page: a flow view has no pages - counted like each section (WordDocumentNoteNumberRule)
            WordDocumentNoteNumberRule rule = CurrentNoteRule(kind);
            label = FormatNoteNumber(rule.Number(number, isEndnote ? _endnotesBeforeSection : _footnotesBeforeSection), rule.Format);
        }
        _hasAutoMark = false;
        _notes.Add(new RtfNoteReference(_starts.Count, kind, number, label));
        _noteText?.End(_notes.Count - 1, label);
    }

    /// <summary>\ftnn* formats.</summary>
    internal static string FormatNoteNumber(int number, string format)
        => format == "chicago" && number <= 0 ? "*" : DocxNumberingDefinitions.FormatNumber(number, format);
}
