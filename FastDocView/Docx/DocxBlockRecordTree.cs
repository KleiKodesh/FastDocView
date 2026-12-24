using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// The held body's per-block facts the index sums or lists - text length (scroll weights), byte length (block offsets),
/// headings, saved page breaks, note references, span anchors - as a second red-black tree beside <see cref="DocxPieceTree"/>,
/// over block records instead of bytes. It is VS Code's piece tree again (src/vs/editor/common/model/pieceTreeTextBuffer/
/// pieceTreeBase.ts, rbTreeBase.ts; github.com/microsoft/vscode, main, read 2026-12-13) with a block as the unit: buffers
/// of records (buffer 1 = the opened index's blocks, read-only; buffer 0 = the change buffer, append-only, VS Code
/// <c>_buffers[0]</c>), pieces = record ranges of one buffer, every node caches its left subtree's sums (VS Code
/// <c>size_left</c> / <c>lf_left</c>). Per buffer, prefix arrays (VS Code <c>lineStarts</c>): text and bytes before each
/// record, numbered notes before each note. A block-changing edit is VS Code's delete + insert over block positions:
/// O((changed blocks + pieces touched) · log n), the rest of the document is never copied.
/// Positions are never stored: a block's offset is the bytes before it, a note's number the numbered notes of its kind
/// before it plus one (Word numbers notes in reference order per kind; LibreOffice sw/source/core/doc/ftnidx.cxx
/// SwFootnoteIdxs::UpdateFootnote counts on from the change), an anchor's index the anchors before it - each an O(log n)
/// descent (VS Code <c>getAccumulatedValue</c> / <c>nodeAt2</c>). Lists (headings, notes, anchors) are made only when asked.
/// </summary>
internal sealed class DocxBlockRecordTree : DocxRedBlackTree<DocxBlockRecordTree.Piece, DocxBlockRecordTree.Metrics>, IDocxCounts
{
    /// <summary>A subtree's sums (VS Code <c>size_left</c> + <c>lf_left</c>).</summary>
    /// <remarks><c>Footnotes</c> / <c>Endnotes</c> count numbered references; <c>FootnoteReferences</c> every footnote reference.</remarks>
    internal readonly record struct Metrics(int Blocks, long Text, long Bytes, int Headings, int Pages, int Notes, int Footnotes, int Endnotes, int Anchors,
                                            int FootnoteReferences = 0, int InvalidAnchors = 0,
                                            int Bookmarks = 0, int IndexEntries = 0, int Sections = 0, int OpenFields = 0, int Counts = 0)
        : IDocxTreeMetrics<Metrics>
    {
        public Metrics Plus(Metrics o) => new(Blocks + o.Blocks, Text + o.Text, Bytes + o.Bytes, Headings + o.Headings, Pages + o.Pages,
                                              Notes + o.Notes, Footnotes + o.Footnotes, Endnotes + o.Endnotes, Anchors + o.Anchors,
                                              FootnoteReferences + o.FootnoteReferences, InvalidAnchors + o.InvalidAnchors,
                                              Bookmarks + o.Bookmarks, IndexEntries + o.IndexEntries, Sections + o.Sections, OpenFields + o.OpenFields, Counts + o.Counts);
        public Metrics Minus(Metrics o) => new(Blocks - o.Blocks, Text - o.Text, Bytes - o.Bytes, Headings - o.Headings, Pages - o.Pages,
                                               Notes - o.Notes, Footnotes - o.Footnotes, Endnotes - o.Endnotes, Anchors - o.Anchors,
                                               FootnoteReferences - o.FootnoteReferences, InvalidAnchors - o.InvalidAnchors,
                                               Bookmarks - o.Bookmarks, IndexEntries - o.IndexEntries, Sections - o.Sections, OpenFields - o.OpenFields, Counts - o.Counts);
        public bool IsZero => this == default;
        /// <summary>Numbered references of <paramref name="kind"/>.</summary>
        public int Numbered(WordDocumentNoteKind kind) => kind == WordDocumentNoteKind.Footnote ? Footnotes : Endnotes;
    }

    /// <summary>A piece (VS Code <c>Piece</c>): records [Start, Start + Count) of one buffer, with its sums.</summary>
    internal readonly record struct Piece(int Buffer, int Start, int Count, Metrics Sums, int FirstHeading, int FirstPage, int FirstNote, int FirstAnchor,
                                          int FirstBookmark = 0, int FirstIndexEntry = 0, int FirstSection = 0, int FirstOpenField = 0, int FirstCount = 0);

    /// <summary>
    /// A section break's record: the block whose paragraph ends the section (<see cref="Over"/> added: the index may name a
    /// last block past the body's last record), its layout and note numbering rules.
    /// </summary>
    internal readonly record struct SectionRecord(int Record, int Over, WordDocumentSection Layout, WordDocumentNoteNumberRule FootnoteRule, WordDocumentNoteNumberRule EndnoteRule);

    /// <summary>A note reference's record: its block (record ordinal), kind, note id, and whether it is numbered (no custom mark).</summary>
    internal readonly record struct NoteRecord(int Record, WordDocumentNoteKind Kind, int NoteId, bool Numbered);

    /// <summary>
    /// A span anchor's own facts (<see cref="DocxIndexAnchor"/> without its block and offsets, which are positions): its
    /// predecessor's kind and style, its list-state delta, and the full list state at it once computed - kept across edits,
    /// which never change a list state (a local edit holds no list item; anything else scans the body again).
    /// </summary>
    internal sealed class AnchorFacts(WordDocumentBlockKind previousBlockKind, string? previousStyleId, byte[] listStateDelta, long firstPreviousOffset)
    {
        public WordDocumentBlockKind PreviousBlockKind { get; } = previousBlockKind;
        public string? PreviousStyleId { get; } = previousStyleId;
        /// <summary>
        /// The lists whose counters changed in the span before this anchor, with their absolute counters (and the start
        /// overrides newly applied): <see cref="DocxListCounter.DeltaState"/> of the states at the two anchors. Set again
        /// when the state at this anchor is folded again after an edit (<see cref="SetRefoldedListState"/>).
        /// </summary>
        public byte[] ListStateDelta { get; set; } = listStateDelta;
        /// <summary>The previous-block offset the index pass recorded for an anchor at block 0 (no block before it).</summary>
        public long FirstPreviousOffset { get; } = firstPreviousOffset;
        /// <summary>
        /// The list state at this anchor, once folded. While <see cref="ListStateInvalid"/>: the state it had before the edit
        /// (null when unknown, a new anchor), kept to tell when folding again reaches a state that did not change (VS Code
        /// <c>TokenizationStateStore.setEndState</c> compares with the old end state).
        /// </summary>
        public byte[]? ListState { get; set; }

        /// <summary>
        /// The state here must be folded again from the span before it (an edit changed list items before it): VS Code's
        /// <c>TrackingTokenizationStateStore</c> invalid end states.
        /// </summary>
        public bool ListStateInvalid { get; set; }

        public AnchorFacts Copy() => new(PreviousBlockKind, PreviousStyleId, ListStateDelta, FirstPreviousOffset) { ListState = ListState, ListStateInvalid = ListStateInvalid };
    }

    internal readonly record struct AnchorRecord(int Record, AnchorFacts Facts);

    /// <summary>A record buffer (VS Code <c>StringBuffer</c>): prefix sums per record and the sparse items in record order.</summary>
    internal sealed class RecordBuffer
    {
        // per record: the text / bytes before it (VS Code lineStarts). Held as lists for the change buffer and an in-memory
        // original; a sidecar original reads them per span from the index (DocxRecordPrefix.OverSpans): never the whole list
        public DocxRecordPrefix TextBefore = new DocxRecordPrefix.Listed();
        public DocxRecordPrefix BytesBefore = new DocxRecordPrefix.Listed();
        public readonly List<WordDocumentHeading> Headings = [];          // BlockIndex = record ordinal
        public readonly List<WordDocumentPageAnchor> Pages = [];          // BlockIndex = record ordinal
        public readonly List<NoteRecord> Notes = [];
        public readonly List<int> FootnotesBefore = [0], EndnotesBefore = [0];     // numbered notes before each note (Notes.Count + 1)
        public readonly List<int> FootnoteReferencesBefore = [0];                 // every footnote reference before each note
        // the highest note id of each kind ever put in this buffer (append-only: a bound over the ids its records hold)
        public int MaxFootnoteId, MaxEndnoteId;
        public readonly List<AnchorRecord> Anchors = [];
        // Range items that move with the blocks (VS Code decorations in an IntervalTree, here per record - their positions are
        // block sums, never stored): bookmarks (name at the block holding its start), XE / TA codes, section ends, and the
        // fields open where a block starts (sparse: only blocks with any; the stack string interned by the scanner)
        public readonly List<(int Record, string Name)> Bookmarks = [];
        public readonly List<(int Record, string Code)> IndexEntries = [];
        public readonly List<SectionRecord> Sections = [];
        public readonly List<(int Record, string Stack)> OpenFields = [];
        // the counted fields and headings (DocxBodyBlockScanner.Counts): what each does to the counters, never the counters themselves
        public readonly List<(int Record, Fields.WordFieldCount Count)> Counts = [];
        public int Count => TextBefore.Count - 1;

        public RecordBuffer() { }

        /// <summary><paramref name="source"/> with other lengths, its items shared; its headings and page breaks copied when they are to be changed.</summary>
        public RecordBuffer(RecordBuffer source, DocxRecordPrefix textBefore, DocxRecordPrefix bytesBefore, bool copiesHeadingsAndPages)
        {
            TextBefore = textBefore;
            BytesBefore = bytesBefore;
            Headings = copiesHeadingsAndPages ? [.. source.Headings] : source.Headings;
            Pages = copiesHeadingsAndPages ? [.. source.Pages] : source.Pages;
            Notes = source.Notes;
            FootnotesBefore = source.FootnotesBefore;
            EndnotesBefore = source.EndnotesBefore;
            FootnoteReferencesBefore = source.FootnoteReferencesBefore;
            MaxFootnoteId = source.MaxFootnoteId;
            MaxEndnoteId = source.MaxEndnoteId;
            Anchors = source.Anchors;
            Bookmarks = source.Bookmarks;
            IndexEntries = source.IndexEntries;
            Sections = source.Sections;
            OpenFields = source.OpenFields;
            Counts = source.Counts;
        }

        public int BookmarksBefore(int record) => LowerBound(Bookmarks.Count, i => Bookmarks[i].Record, record);
        public int IndexEntriesBefore(int record) => LowerBound(IndexEntries.Count, i => IndexEntries[i].Record, record);
        public int SectionsBefore(int record) => LowerBound(Sections.Count, i => Sections[i].Record, record);
        public int OpenFieldsBefore(int record) => LowerBound(OpenFields.Count, i => OpenFields[i].Record, record);
        public int CountsBefore(int record) => LowerBound(Counts.Count, i => Counts[i].Record, record);
        public string? OpenFieldsAt(int record) =>
            LowerBound(OpenFields.Count, i => OpenFields[i].Record, record) is var at && at < OpenFields.Count && OpenFields[at].Record == record ? OpenFields[at].Stack : null;

        public int HeadingsBefore(int record) => LowerBound(Headings.Count, i => Headings[i].BlockIndex, record);
        public int PagesBefore(int record) => LowerBound(Pages.Count, i => Pages[i].BlockIndex, record);
        public int NotesBefore(int record) => LowerBound(Notes.Count, i => Notes[i].Record, record);
        public int AnchorsBefore(int record) => LowerBound(Anchors.Count, i => Anchors[i].Record, record);

        public void AddNote(NoteRecord note)
        {
            Notes.Add(note);
            bool foot = note.Kind == WordDocumentNoteKind.Footnote;
            FootnotesBefore.Add(FootnotesBefore[FootnotesBefore.Count - 1] + (note.Numbered && foot ? 1 : 0));
            EndnotesBefore.Add(EndnotesBefore[EndnotesBefore.Count - 1] + (note.Numbered && !foot ? 1 : 0));
            FootnoteReferencesBefore.Add(FootnoteReferencesBefore[FootnoteReferencesBefore.Count - 1] + (foot ? 1 : 0));
            if (foot) MaxFootnoteId = Math.Max(MaxFootnoteId, note.NoteId); else MaxEndnoteId = Math.Max(MaxEndnoteId, note.NoteId);
        }

        private static int LowerBound(int count, Func<int, int> record, int value)
        {
            int low = 0, high = count;
            while (low < high)
            {
                int middle = (low + high) >> 1;
                if (record(middle) < value) low = middle + 1; else high = middle;
            }
            return low;
        }
    }

    /// <summary>One new block's record for <see cref="Replace"/>.</summary>
    internal readonly record struct NewBlocks(IReadOnlyList<int> TextLengths, IReadOnlyList<long> ByteLengths, IEnumerable<WordDocumentHeading> Headings,
                                              IEnumerable<WordDocumentPageAnchor> Pages, IEnumerable<NoteRecord> Notes, IEnumerable<(int Block, AnchorFacts Facts)> Anchors,
                                              IEnumerable<(int Block, string Name)>? Bookmarks = null, IEnumerable<(int Block, string Code)>? IndexEntries = null,
                                              IEnumerable<SectionRecord>? Sections = null, IEnumerable<(int Block, string Stack)>? OpenFields = null,
                                              IEnumerable<(int Block, Fields.WordFieldCount Count)>? Counts = null);

    private readonly RecordBuffer[] _buffers = [new RecordBuffer(), new RecordBuffer()];

    // Per buffer, this tree's anchors whose list state waits to be folded again (1 = invalid), by the buffer's anchor index:
    // a piece's count is two prefix sums, so the count rides the left sums (Metrics.InvalidAnchors) and nothing shifts when
    // blocks come and go. VS Code keeps these lines in TrackingTokenizationStateStore._invalidEndStatesLineNumbers (a
    // RangePriorityQueueImpl, an array shifted on every change: O(ranges)); here O(log n). The shared original buffer is
    // never written: its counts are this tree's own.
    private readonly DocxFenwickCounts[] _invalid = [new DocxFenwickCounts(), new DocxFenwickCounts()];

    /// <summary>Goes up on every change (VS Code's version id): an index made at another version refuses to read the tree.</summary>
    public long Version { get; private set; }

    /// <summary>VS Code <c>_lastChangeBufferPos</c>: where the change buffer ended after the last records put into it.</summary>
    private int _lastChangeBufferPos;

    /// <summary>The whole tree's sums (VS Code <c>computeBufferMetadata</c>, after every change).</summary>
    public Metrics Total { get; private set; }

    public int BlockCount => Total.Blocks;

    /// <summary>Where block 0 starts in the body (edits replace whole blocks: the bytes before it never change).</summary>
    public long Origin { get; }

    /// <summary>
    /// The tree over the opened body's blocks (block order): text lengths, start offsets (the last block ends at
    /// <paramref name="bodyEndOffset"/>), headings, page breaks, note references and anchors. One pass for the prefixes
    /// (VS Code <c>createLineStarts</c> on an original chunk). Throws when an anchor is not at its block's start.
    /// </summary>
    public DocxBlockRecordTree(IReadOnlyList<int> textLengths, IReadOnlyList<long> startOffsets, long bodyEndOffset,
                               IReadOnlyList<WordDocumentHeading> headings, IReadOnlyList<WordDocumentPageAnchor> pages,
                               IReadOnlyList<DocxNoteReference> notes, IReadOnlyList<DocxIndexAnchor> anchors)
        : this(BuildOriginal(textLengths, startOffsets, bodyEndOffset, headings, pages, notes, anchors))
    {
    }

    /// <summary>
    /// The opened body's records, made once while indexing and shared, read-only, by every tree started from it (VS Code's
    /// original buffer: <c>PieceTreeBase.create</c> keeps the chunks it is given and never writes them).
    /// </summary>
    internal sealed class OriginalRecords
    {
        internal RecordBuffer Buffer { get; }
        internal long Origin { get; }
        internal OriginalRecords(RecordBuffer buffer, long origin) { Buffer = buffer; Origin = origin; }
    }

    /// <summary>
    /// The original buffer over the opened body's blocks (block order): text lengths, start offsets (the last block ends at
    /// <paramref name="bodyEndOffset"/>), headings, page breaks, note references and anchors. One pass for the prefixes
    /// (VS Code <c>createLineStarts</c> on an original chunk). Throws when an anchor is not at its block's start.
    /// </summary>
    internal static OriginalRecords BuildOriginal(IReadOnlyList<int> textLengths, IReadOnlyList<long> startOffsets, long bodyEndOffset,
                                                  IReadOnlyList<WordDocumentHeading> headings, IReadOnlyList<WordDocumentPageAnchor> pages,
                                                  IReadOnlyList<DocxNoteReference> notes, IReadOnlyList<DocxIndexAnchor> anchors,
                                                  IEnumerable<(int Block, string Name)>? bookmarks = null, IEnumerable<(int Block, string Code)>? indexEntries = null,
                                                  IEnumerable<SectionRecord>? sections = null, IEnumerable<(int Block, string Stack)>? openFields = null,
                                                  IEnumerable<(int Block, Fields.WordFieldCount Count)>? counts = null)
    {
        if (startOffsets.Count != textLengths.Count) throw new ArgumentException("A start offset per block.");
        var original = new RecordBuffer();
        int count = textLengths.Count;
        original.TextBefore.Capacity = original.BytesBefore.Capacity = count + 1;
        long origin = count > 0 ? startOffsets[0] : bodyEndOffset;
        long sum = 0;
        for (int i = 0; i < count; i++) original.TextBefore.Add(sum += textLengths[i]);
        for (int i = 0; i < count; i++) original.BytesBefore.Add((i + 1 < count ? startOffsets[i + 1] : bodyEndOffset) - origin);
        foreach (DocxIndexAnchor anchor in anchors)
            if (anchor.FirstBlock >= count || startOffsets[anchor.FirstBlock] != anchor.Offset
                || (anchor.FirstBlock > 0 && startOffsets[anchor.FirstBlock - 1] != anchor.PreviousBlockOffset))
                throw new InvalidDataException("A span anchor is not where its block starts.");
        AddItems(original, count, headings, pages, notes, anchors, bookmarks, indexEntries, sections, openFields, counts);
        return new OriginalRecords(original, origin);
    }

    /// <summary>
    /// The original buffer of a sidecar document (no per-block arrays held): the prefixes read per group of blocks from
    /// <paramref name="table"/> over the file's body (<see cref="DocxRecordPrefix.OverSpans"/>: the index's group totals,
    /// then one span scanned for a group's blocks), the sparse items from the index's lists (metadata it already holds).
    /// O(groups) at the start (n / 64 sums), never a pass over the blocks: VS Code keeps each original chunk's lineStarts;
    /// here the chunk is a span, read when an edit reaches it.
    /// </summary>
    internal static OriginalRecords BuildOriginalOverSpans(IDocxBlockTable table, int[] groupTotals, int groupSize, long bodyEndOffset,
                                                           IReadOnlyList<WordDocumentHeading> headings, IReadOnlyList<WordDocumentPageAnchor> pages,
                                                           IReadOnlyList<DocxNoteReference> notes, IReadOnlyList<DocxIndexAnchor> anchors,
                                                           IEnumerable<(int Block, string Name)>? bookmarks, IEnumerable<(int Block, string Code)>? indexEntries,
                                                           IEnumerable<SectionRecord>? sections, IEnumerable<(int Block, string Stack)>? openFields,
                                 IEnumerable<(int Block, Fields.WordFieldCount Count)>? counts)
    {
        int count = table.BlockCount;
        var original = new RecordBuffer
        {
            TextBefore = DocxRecordPrefix.OverSpans.Text(count, groupTotals, groupSize, table.BlockTextLengthOf),
            BytesBefore = DocxRecordPrefix.OverSpans.Bytes(count, table.BlockStartOffset, bodyEndOffset, groupSize),
        };
        AddItems(original, count, headings, pages, notes, anchors, bookmarks, indexEntries, sections, openFields, counts);
        return new OriginalRecords(original, count > 0 ? table.BlockStartOffset(0) : bodyEndOffset);
    }

    private static void AddItems(RecordBuffer original, int count, IReadOnlyList<WordDocumentHeading> headings, IReadOnlyList<WordDocumentPageAnchor> pages,
                                 IReadOnlyList<DocxNoteReference> notes, IReadOnlyList<DocxIndexAnchor> anchors,
                                 IEnumerable<(int Block, string Name)>? bookmarks, IEnumerable<(int Block, string Code)>? indexEntries,
                                 IEnumerable<SectionRecord>? sections, IEnumerable<(int Block, string Stack)>? openFields,
                                 IEnumerable<(int Block, Fields.WordFieldCount Count)>? counts)
    {
        original.Headings.AddRange(headings);
        original.Pages.AddRange(pages);
        foreach (DocxNoteReference note in notes) original.AddNote(new NoteRecord(note.BlockIndex, note.Kind, note.NoteId, note.Number > 0));
        foreach (DocxIndexAnchor anchor in anchors)
        {
            if (anchor.FirstBlock >= count) throw new InvalidDataException("A span anchor is past the last block.");
            original.Anchors.Add(new AnchorRecord(anchor.FirstBlock,
                new AnchorFacts(anchor.PreviousBlockKind, anchor.PreviousStyleId, anchor.ListStateDelta, anchor.PreviousBlockOffset)));
        }
        int Clamp(int block) => Math.Max(0, Math.Min(block, count - 1));
        if (count > 0)
        {
            if (bookmarks is not null) original.Bookmarks.AddRange(bookmarks.Select(b => (Clamp(b.Block), b.Name)).OrderBy(b => b.Item1));
            if (indexEntries is not null) original.IndexEntries.AddRange(indexEntries.Select(e => (Clamp(e.Block), e.Code)).OrderBy(e => e.Item1));
            if (sections is not null) original.Sections.AddRange(sections.Select(x => x with { Record = Clamp(x.Record), Over = x.Over + x.Record - Clamp(x.Record) }));
            if (openFields is not null) original.OpenFields.AddRange(openFields.Where(f => f.Block < count));
            if (counts is not null) original.Counts.AddRange(counts.Where(c => c.Block < count));
        }
    }

    /// <summary>A tree of one piece over <paramref name="original"/>: O(1), the buffer shared and never written.</summary>
    public DocxBlockRecordTree(OriginalRecords original)
    {
        _buffers[1] = original.Buffer;
        Origin = original.Origin;
        if (original.Buffer.Count > 0) RbInsertRight(null, CreatePiece(1, 0, original.Buffer.Count));
        ComputeTotal();
    }

    protected override Metrics MetricsOf(in Piece piece) => piece.Sums;

    private Piece CreatePiece(int bufferIndex, int start, int count)
    {
        RecordBuffer b = _buffers[bufferIndex];
        int end = start + count;
        Piece piece = CountedPiece(bufferIndex, start, count);
        return piece with { Sums = piece.Sums with { Text = b.TextBefore[end] - b.TextBefore[start], Bytes = b.BytesBefore[end] - b.BytesBefore[start] } };
    }

    /// <summary>A piece with its items counted, its text and bytes not summed (0).</summary>
    private Piece CountedPiece(int bufferIndex, int start, int count)
    {
        RecordBuffer b = _buffers[bufferIndex];
        int end = start + count;
        int firstHeading = b.HeadingsBefore(start), firstPage = b.PagesBefore(start), firstNote = b.NotesBefore(start), firstAnchor = b.AnchorsBefore(start);
        int endNote = b.NotesBefore(end);
        var sums = new Metrics(count, 0, 0,
                               b.HeadingsBefore(end) - firstHeading, b.PagesBefore(end) - firstPage, endNote - firstNote,
                               b.FootnotesBefore[endNote] - b.FootnotesBefore[firstNote], b.EndnotesBefore[endNote] - b.EndnotesBefore[firstNote],
                               b.AnchorsBefore(end) - firstAnchor, b.FootnoteReferencesBefore[endNote] - b.FootnoteReferencesBefore[firstNote]);
        int firstBookmark = b.BookmarksBefore(start), firstIndexEntry = b.IndexEntriesBefore(start), firstSection = b.SectionsBefore(start), firstOpenField = b.OpenFieldsBefore(start), firstCount = b.CountsBefore(start);
        sums = sums with { Bookmarks = b.BookmarksBefore(end) - firstBookmark, IndexEntries = b.IndexEntriesBefore(end) - firstIndexEntry, Sections = b.SectionsBefore(end) - firstSection,
                           OpenFields = b.OpenFieldsBefore(end) - firstOpenField, Counts = b.CountsBefore(end) - firstCount };
        DocxFenwickCounts invalid = _invalid[bufferIndex];
        if (invalid.Count > 0) sums = sums with { InvalidAnchors = invalid.Prefix(firstAnchor + sums.Anchors) - invalid.Prefix(firstAnchor) };
        return new Piece(bufferIndex, start, count, sums, firstHeading, firstPage, firstNote, firstAnchor, firstBookmark, firstIndexEntry, firstSection, firstOpenField, firstCount);
    }

    /// <summary>VS Code <c>computeBufferMetadata</c>: the totals down the right spine.</summary>
    private void ComputeTotal()
    {
        Metrics total = default;
        for (Node x = _root; x != _sentinel; x = x.Right) total = total.Plus(x.LeftMetrics).Plus(x.Piece.Sums);
        Total = total;
    }

    #region reading

    /// <summary>VS Code <c>nodeAt2</c> by block: the node holding <paramref name="block"/>, its ordinal in the piece, and the sums before the node.</summary>
    private (Node Node, int Remainder, Metrics Before) NodeAtBlock(int block)
    {
        Node x = _root;
        Metrics before = default;
        while (x != _sentinel)
        {
            if (x.LeftMetrics.Blocks > block) x = x.Left;
            else if (x.LeftMetrics.Blocks + x.Piece.Count > block) return (x, block - x.LeftMetrics.Blocks, before.Plus(x.LeftMetrics));
            else
            {
                block -= x.LeftMetrics.Blocks + x.Piece.Count;
                before = before.Plus(x.LeftMetrics).Plus(x.Piece.Sums);
                x = x.Right;
            }
        }
        throw new ArgumentOutOfRangeException(nameof(block));
    }

    /// <summary>
    /// The node holding the <paramref name="ordinal"/>-th item counted by <paramref name="count"/> (anchors, notes), its
    /// ordinal in the piece's items, and the sums before the node (VS Code <c>nodeAt2</c> by a second count).
    /// </summary>
    private (Node Node, int Remainder, Metrics Before) NodeAtItem(int ordinal, Func<Metrics, int> count)
    {
        Node x = _root;
        Metrics before = default;
        while (x != _sentinel)
        {
            int left = count(x.LeftMetrics), own = count(x.Piece.Sums);
            if (left > ordinal) x = x.Left;
            else if (left + own > ordinal) return (x, ordinal - left, before.Plus(x.LeftMetrics));
            else
            {
                ordinal -= left + own;
                before = before.Plus(x.LeftMetrics).Plus(x.Piece.Sums);
                x = x.Right;
            }
        }
        throw new ArgumentOutOfRangeException(nameof(ordinal));
    }

    /// <summary>
    /// How many items (notes, anchors, ...) blocks [0, <paramref name="block"/>) hold (VS Code <c>getAccumulatedValue</c>). Not their
    /// text and bytes: those have their own (<see cref="TextBefore"/>, <see cref="OffsetOf"/>), and a file's text lengths are read for them.
    /// </summary>
    public Metrics CountsBefore(int block)
    {
        if (block <= 0) return default;
        if (block >= BlockCount) return Total;
        var (node, remainder, before) = NodeAtBlock(block);
        Piece p = node.Piece;
        return remainder == 0 ? before : before.Plus(CountedPiece(p.Buffer, p.Start, remainder).Sums);
    }

    /// <summary>The text length of one block.</summary>
    public int TextLengthOf(int block)
    {
        var (node, remainder, _) = NodeAtBlock(block);
        DocxRecordPrefix before = _buffers[node.Piece.Buffer].TextBefore;
        int at = node.Piece.Start + remainder;
        return (int)(before[at + 1] - before[at]);
    }

    /// <summary>The text length of blocks [0, <paramref name="block"/>).</summary>
    public long TextBefore(int block)
    {
        if (block <= 0) return 0;
        if (block >= BlockCount) return Total.Text;
        var (node, remainder, before) = NodeAtBlock(block);
        DocxRecordPrefix starts = _buffers[node.Piece.Buffer].TextBefore;
        return before.Text + starts[node.Piece.Start + remainder] - starts[node.Piece.Start];
    }

    /// <summary>Where block <paramref name="block"/> starts in the body (<see cref="BlockCount"/>: where the last block ends).</summary>
    public long OffsetOf(int block)
    {
        if (block <= 0) return Origin;
        if (block >= BlockCount) return Origin + Total.Bytes;
        var (node, remainder, before) = NodeAtBlock(block);
        DocxRecordPrefix starts = _buffers[node.Piece.Buffer].BytesBefore;
        return Origin + before.Bytes + starts[node.Piece.Start + remainder] - starts[node.Piece.Start];
    }

    /// <summary>Text-length totals of every <paramref name="groupSize"/> blocks (what the index file stores): two sums a group, O(groups · log n).</summary>
    public int[] GroupTotals(int groupSize)
    {
        var totals = new int[(BlockCount + groupSize - 1) / groupSize];
        long before = 0;
        for (int group = 0; group < totals.Length; group++)
        {
            long through = TextBefore(Math.Min(BlockCount, (group + 1) * groupSize));
            totals[group] = (int)(through - before);
            before = through;
        }
        return totals;
    }

    /// <summary>The anchors whose block is before <paramref name="block"/>.</summary>
    public int AnchorsBefore(int block) => CountsBefore(block).Anchors;

    // This tree's own facts for anchors of the shared original buffer (it is never written): set or changed facts
    // go here, by record (copy on write).
    private readonly Dictionary<int, AnchorFacts> _ownOriginalFacts = new();

    /// <summary>For tests: original records with facts of this tree's own.</summary>
    internal int OwnOriginalFactsForTest => _ownOriginalFacts.Count;

    private AnchorFacts FactsOf(int bufferIndex, AnchorRecord anchor, bool forChange = false)
    {
        if (bufferIndex != 1) return anchor.Facts;
        if (_ownOriginalFacts.TryGetValue(anchor.Record, out AnchorFacts? own)) return own;
        if (!forChange) return anchor.Facts;
        AnchorFacts copy = anchor.Facts.Copy();
        _ownOriginalFacts[anchor.Record] = copy;
        return copy;
    }

    /// <summary>The <paramref name="ordinal"/>-th anchor: its block and facts.</summary>
    public (int Block, AnchorFacts Facts) AnchorAt(int ordinal, bool forChange = false)
    {
        var (node, remainder, before) = NodeAtItem(ordinal, static m => m.Anchors);
        AnchorRecord anchor = _buffers[node.Piece.Buffer].Anchors[node.Piece.FirstAnchor + remainder];
        return (before.Blocks + anchor.Record - node.Piece.Start, FactsOf(node.Piece.Buffer, anchor, forChange));
    }

    /// <summary>The anchor at <paramref name="block"/>'s start, or null.</summary>
    public AnchorFacts? AnchorFactsAtBlock(int block, bool forChange = false)
    {
        if ((uint)block >= (uint)BlockCount) return null;
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int at = buffer.AnchorsBefore(node.Piece.Start + remainder);
        return at < buffer.Anchors.Count && buffer.Anchors[at].Record == node.Piece.Start + remainder ? FactsOf(node.Piece.Buffer, buffer.Anchors[at], forChange) : null;
    }

    /// <summary>Replaces the facts of the anchor at <paramref name="block"/>'s start (its record stays).</summary>
    public void SetAnchorFacts(int block, AnchorFacts facts)
    {
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int record = node.Piece.Start + remainder, at = buffer.AnchorsBefore(record);
        if (at >= buffer.Anchors.Count || buffer.Anchors[at].Record != record) throw new InvalidOperationException($"No anchor at block {block}.");
        bool wasInvalid = FactsOf(node.Piece.Buffer, buffer.Anchors[at]).ListStateInvalid;
        if (node.Piece.Buffer == 1) _ownOriginalFacts[record] = facts;
        else buffer.Anchors[at] = new AnchorRecord(record, facts);
        if (wasInvalid != facts.ListStateInvalid) CountInvalid(node, at, facts.ListStateInvalid ? 1 : -1);
        Version++;
    }

    /// <summary>
    /// An id above every note id of <paramref name="kind"/> the records hold: the highest put into any buffer (buffers are
    /// append-only, so a bound - O(buffers)). Not in the node sums: a maximum cannot be taken back out of a left sum the way
    /// VS Code's <c>size_left</c> / <c>lf_left</c> deltas are (<c>updateTreeMetadata</c> adds and subtracts).
    /// </summary>
    public int MaxNoteId(WordDocumentNoteKind kind) =>
        _buffers.Max(b => kind == WordDocumentNoteKind.Footnote ? b.MaxFootnoteId : b.MaxEndnoteId);

    /// <summary>The note references before <paramref name="block"/>.</summary>
    public int NotesBefore(int block) => CountsBefore(block).Notes;

    /// <summary>The <paramref name="ordinal"/>-th note reference, numbered: the numbered references of its kind before it plus one.</summary>
    public DocxNoteReference NoteAt(int ordinal)
    {
        var (node, remainder, before) = NodeAtItem(ordinal, static m => m.Notes);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int at = node.Piece.FirstNote + remainder;
        NoteRecord note = buffer.Notes[at];
        List<int> numberedBefore = note.Kind == WordDocumentNoteKind.Footnote ? buffer.FootnotesBefore : buffer.EndnotesBefore;
        int number = note.Numbered ? before.Numbered(note.Kind) + numberedBefore[at] - numberedBefore[node.Piece.FirstNote] + 1 : 0;
        return new DocxNoteReference(before.Blocks + note.Record - node.Piece.Start, note.Kind, note.NoteId, number);
    }

    /// <summary>The note references in blocks [<paramref name="first"/>, <paramref name="last"/>], numbered.</summary>
    public DocxNoteReference[] NotesInBlocks(int first, int last)
    {
        int from = NotesBefore(first), to = NotesBefore(last + 1);
        var result = new DocxNoteReference[to - from];
        for (int i = from; i < to; i++) result[i - from] = NoteAt(i);
        return result;
    }

    /// <summary>One block's heading text (null: none), and of each saved page break in it whether it stands before all its text.</summary>
    public (string? Heading, bool[] Pages) HeadingAndPagesAt(int block)
    {
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int record = node.Piece.Start + remainder, heading = buffer.HeadingsBefore(record), first = buffer.PagesBefore(record), end = first;
        while (end < buffer.Pages.Count && buffer.Pages[end].BlockIndex == record) end++;
        var pages = end == first ? [] : new bool[end - first];
        for (int i = 0; i < pages.Length; i++) pages[i] = buffer.Pages[first + i].IsAtBlockStart;
        return (heading < buffer.Headings.Count && buffer.Headings[heading].BlockIndex == record ? buffer.Headings[heading].Text : null, pages);
    }

    /// <summary>
    /// <see cref="HeadingAndPagesAt"/> for blocks asked in ascending order (Replace All's build, one call a changed block): the
    /// piece and its heading and page positions are kept between calls and moved forward, not found again from the root with two
    /// binary searches each time. A block out of order or in another piece is found from the root. The tree must not change
    /// while the cursor is used.
    /// </summary>
    public sealed class HeadingsAndPagesCursor(DocxBlockRecordTree tree)
    {
        private Node? _node;
        private RecordBuffer? _buffer;
        private int _pieceFirst, _pieceEnd, _record = -1, _heading, _page;

        public (string? Heading, bool[] Pages) At(int block)
        {
            if (_node is null || block < _pieceFirst || block >= _pieceEnd || _node.Piece.Start + block - _pieceFirst < _record)
            {
                var (node, remainder, _) = tree.NodeAtBlock(block);
                _node = node;
                _pieceFirst = block - remainder;
                _pieceEnd = _pieceFirst + node.Piece.Count;
                _buffer = tree._buffers[node.Piece.Buffer];
                _record = node.Piece.Start + remainder;
                _heading = _buffer.HeadingsBefore(_record);
                _page = _buffer.PagesBefore(_record);
            }
            else
            {
                _record = _node.Piece.Start + block - _pieceFirst;
                while (_heading < _buffer!.Headings.Count && _buffer.Headings[_heading].BlockIndex < _record) _heading++;
                while (_page < _buffer.Pages.Count && _buffer.Pages[_page].BlockIndex < _record) _page++;
            }
            RecordBuffer buffer = _buffer!;
            int end = _page;
            while (end < buffer.Pages.Count && buffer.Pages[end].BlockIndex == _record) end++;
            var pages = end == _page ? [] : new bool[end - _page];
            for (int i = 0; i < pages.Length; i++) pages[i] = buffer.Pages[_page + i].IsAtBlockStart;
            return (_heading < buffer.Headings.Count && buffer.Headings[_heading].BlockIndex == _record ? buffer.Headings[_heading].Text : null, pages);
        }
    }

    /// <summary>The headings in block order, with their block indexes: only subtrees holding any are walked.</summary>
    public WordDocumentHeading[] Headings()
    {
        var result = new List<WordDocumentHeading>(Total.Headings);
        Walk(_root, Total.Headings, 0, static m => m.Headings, (piece, blockBase) =>
        {
            List<WordDocumentHeading> source = _buffers[piece.Buffer].Headings;
            for (int i = piece.FirstHeading; i < piece.FirstHeading + piece.Sums.Headings; i++)
                result.Add(source[i] with { BlockIndex = blockBase + source[i].BlockIndex - piece.Start });
        });
        return result.ToArray();
    }

    /// <summary>The saved page breaks in body order, with their block indexes and page numbers (position + 1).</summary>
    public WordDocumentPageAnchor[] PageAnchors()
    {
        var result = new List<WordDocumentPageAnchor>(Total.Pages);
        Walk(_root, Total.Pages, 0, static m => m.Pages, (piece, blockBase) =>
        {
            List<WordDocumentPageAnchor> source = _buffers[piece.Buffer].Pages;
            for (int i = piece.FirstPage; i < piece.FirstPage + piece.Sums.Pages; i++)
                result.Add(source[i] with { BlockIndex = blockBase + source[i].BlockIndex - piece.Start, PageIndex = result.Count + 1 });
        });
        return result.ToArray();
    }

    /// <summary>Every note reference in body order, numbered (one walk).</summary>
    public DocxNoteReference[] NoteReferences()
    {
        var result = new List<DocxNoteReference>(Total.Notes);
        int footnotes = 0, endnotes = 0;
        Walk(_root, Total.Notes, 0, static m => m.Notes, (piece, blockBase) =>
        {
            List<NoteRecord> source = _buffers[piece.Buffer].Notes;
            for (int i = piece.FirstNote; i < piece.FirstNote + piece.Sums.Notes; i++)
            {
                NoteRecord note = source[i];
                int number = !note.Numbered ? 0 : note.Kind == WordDocumentNoteKind.Footnote ? ++footnotes : ++endnotes;
                result.Add(new DocxNoteReference(blockBase + note.Record - piece.Start, note.Kind, note.NoteId, number));
            }
        });
        return result.ToArray();
    }

    /// <summary>The fields open where <paramref name="block"/> starts (its record's stack), or null: O(log n).</summary>
    public string? OpenFieldsAt(int block)
    {
        if ((uint)block >= (uint)BlockCount) return null;
        var (node, remainder, _) = NodeAtBlock(block);
        return _buffers[node.Piece.Buffer].OpenFieldsAt(node.Piece.Start + remainder);
    }

    public int CountsBeforeBlock(int block) => CountsBefore(block).Counts;

    /// <summary>The counted fields and headings from the <paramref name="first"/>-th on, with their blocks: O(log n), then a step each.</summary>
    public IEnumerable<(int Block, Fields.WordFieldCount Count)> CountsFrom(int first)
    {
        if (first >= Total.Counts) yield break;
        var (node, remainder, before) = NodeAtItem(first, static m => m.Counts);
        int blockBase = before.Blocks;
        for (; node != _sentinel; node = node.Next(_sentinel), remainder = 0)
        {
            Piece piece = node.Piece;
            var source = _buffers[piece.Buffer].Counts;
            for (int i = piece.FirstCount + remainder; i < piece.FirstCount + piece.Sums.Counts; i++) yield return (blockBase + source[i].Record - piece.Start, source[i].Count);
            blockBase += piece.Count;
        }
    }

    private DocxCounterStates? _counterStates;

    /// <summary>The counters where a block starts.</summary>
    public DocxCounterStates CounterStates => _counterStates ??= new DocxCounterStates(this);

    /// <summary>
    /// The numbers edits moved that the host was not told of yet: from the <c>From</c>-th counted field on, the counters there as they were
    /// shown (null: not known, every field from there on counts as changed) and as they are now. Null: none.
    /// </summary>
    public (int From, Fields.WordFieldSequenceCounters? Shown, Fields.WordFieldSequenceCounters Now)? NumbersToTell { get; set; }

    /// <summary>The first block after the changes made since this was null whose counters are not what they were; null: none.</summary>
    public int? CountersMovedFrom { get; set; }

    /// <summary>
    /// The references (REF) that may show an old number: those to <c>Names</c> (null: to any bookmark) and every counter at a bookmark (SEQ name bookmark), from the <c>From</c>-th record on. Null: none.
    /// LibreOffice updates its references after its number fields, in the same idle job (DocumentTimerManager.cxx DocumentTimerManager::DoIdleJobs:
    /// UpdateExpFields, UpdateTableFields, UpdateRefFields).
    /// </summary>
    public (HashSet<string>? Names, int From)? ReferencesToTell { get; set; }

    /// <summary>The bookmarks starting in <paramref name="count"/> blocks from <paramref name="first"/>: their references are to be told.</summary>
    public void TellReferencesTo(int first, int count, IEnumerable<string>? added = null)
    {
        int from = CountsBefore(first).Bookmarks, until = CountsBefore(first + count).Bookmarks;
        if (from == until && added?.Any() != true) return;
        HashSet<string>? names = ReferencesToTell is { } waiting ? waiting.Names : new HashSet<string>(StringComparer.Ordinal);
        if (from < until)
        {
            var (node, remainder, _) = NodeAtItem(from, static m => m.Bookmarks);
            for (; from < until && node != _sentinel; node = node.Next(_sentinel), remainder = 0)
                for (int i = remainder; i < node.Piece.Sums.Bookmarks && from < until; i++, from++) names?.Add(_buffers[node.Piece.Buffer].Bookmarks[node.Piece.FirstBookmark + i].Name);
        }
        foreach (string name in added ?? []) names?.Add(name);
        ReferencesToTell = (names, 0);
    }

    // SEQ name -> how many fields the body holds of it, and how many of them with \s; built at the first edit of a counted field (one walk of the records), then kept by Replace
    private Dictionary<string, (int All, int WithLevel)>? _sequenceUses;
    private int _countersAtBookmarks;       // how many { SEQ name bookmark }, with it

    private void CountUse(Fields.WordFieldCount count, int delta)
    {
        if (count.Kind == Fields.WordFieldCount.CountKind.SequenceAt) _countersAtBookmarks += delta;
        if (count.Kind != Fields.WordFieldCount.CountKind.Sequence) return;
        _sequenceUses!.TryGetValue(count.Name, out var uses);
        _sequenceUses[count.Name] = (uses.All + delta, uses.WithLevel + (count.Level is null ? 0 : delta));
    }

    private void CountUses()
    {
        _sequenceUses = new Dictionary<string, (int, int)>(StringComparer.OrdinalIgnoreCase);
        _countersAtBookmarks = 0;
        foreach (var (_, count) in CountsFrom(0)) CountUse(count, 1);
    }

    /// <summary>Whether no field of SEQ <paramref name="name"/> has \s: a heading changes nothing for it, so the kept states may not know the last ones.</summary>
    public bool HasNoLevel(string name) => _sequenceUses is not null && _sequenceUses.TryGetValue(name, out var uses) && uses.WithLevel == 0;

    /// <summary>Whether SEQ <paramref name="name"/> is in no other field than the <paramref name="added"/> from <paramref name="at"/> on.</summary>
    private bool IsOnlyIn(int at, int added, string name)
        => _sequenceUses is not null && _sequenceUses.TryGetValue(name, out var uses)
           && CountsFrom(at).Take(added).Count(c => c.Count.Kind == Fields.WordFieldCount.CountKind.Sequence && string.Equals(c.Count.Name, name, StringComparison.OrdinalIgnoreCase)) == uses.All;

    /// <summary>Counted fields [<paramref name="at"/>, at + removed) became <paramref name="added"/> others; the counters after them were <paramref name="before"/>, are <paramref name="now"/>.</summary>
    private void MoveNumbers(int at, int removed, int added, Fields.WordFieldSequenceCounters before, Fields.WordFieldSequenceCounters now, int blockAfter)
    {
        bool isMoved = !before.IsSameAs(now, null, HasNoLevel);
        // the counters at bookmarks: shown anywhere, so with the references once the count is through
        if (isMoved && _countersAtBookmarks > 0) ReferencesToTell = (ReferencesToTell is { } told ? told.Names : [], 0);
        // a counter no field outside the changed ones has (a new label's) shows nowhere else: nothing to tell, though the states after it hold it
        if (isMoved && NumbersToTell is null && before.IsSameAs(now, name => IsOnlyIn(at, added, name), HasNoLevel)) { _counterStates?.Replaced(at, removed, added, isMoved); return; }
        if (isMoved) CountersMovedFrom = Math.Min(CountersMovedFrom ?? int.MaxValue, blockAfter);
        _counterStates?.Replaced(at, removed, added, isMoved);
        int after = at + added;
        if (NumbersToTell is not { } waiting) { if (isMoved) NumbersToTell = (after, before, now); return; }
        int from = waiting.From >= at + removed ? waiting.From + added - removed : Math.Min(waiting.From, after);
        if (!isMoved && waiting.From >= at + removed) { NumbersToTell = (from, waiting.Shown, waiting.Now); return; }
        // two moves at once, or other fields where the count has not come yet: what each field showed is not known any more
        from = Math.Min(from, after);
        NumbersToTell = (from, null, CounterStates.Before(from).Clone());
    }

    /// <summary>Every block where fields are open at its start, with the stack, in body order (only pieces holding any).</summary>
    public (int Block, string Stack)[] OpenFields()
    {
        var result = new List<(int, string)>(Total.OpenFields);
        Walk(_root, Total.OpenFields, 0, static m => m.OpenFields, (piece, blockBase) =>
        {
            var source = _buffers[piece.Buffer].OpenFields;
            for (int i = piece.FirstOpenField; i < piece.FirstOpenField + piece.Sums.OpenFields; i++) result.Add((blockBase + source[i].Record - piece.Start, source[i].Stack));
        });
        return result.ToArray();
    }

    /// <summary>
    /// The block of the first bookmark named <paramref name="name"/> (Word resolves duplicates to the first), or null: the
    /// pieces holding bookmarks in body order, stopping at the first match. A name cannot be found by descent (the sums
    /// count items; a name is no sum), so this is O(bookmarks before it) - asked only when a REF / PAGEREF is drawn.
    /// </summary>
    public int? BlockOfBookmark(string name)
    {
        // VS Code textModel.ts keeps an id -> node map (_decorations): a name the body does not hold answers in O(1) here
        // without a walk. A held one is found by a walk over the subtrees holding bookmarks, stopping at the first match:
        // O(bookmarks before it + log n). (VS Code reaches the node's position by its parent links; a bookmark here is a
        // record of a buffer, and the piece holding that record is not reachable from the record without a per-buffer piece
        // index - not kept.)
        _bookmarkCounts ??= BuildBookmarkCounts();
        if (!_bookmarkCounts.TryGetValue(name, out int held) || held <= 0) return null;
        int? found = null;
        WalkUntil(_root, Total.Bookmarks, 0, static m => m.Bookmarks, (piece, blockBase) =>
        {
            var source = _buffers[piece.Buffer].Bookmarks;
            for (int i = piece.FirstBookmark; i < piece.FirstBookmark + piece.Sums.Bookmarks; i++)
                if (source[i].Name == name) { found = blockBase + source[i].Record - piece.Start; return true; }
            return false;
        });
        return found;
    }

    // bookmark name -> how many the body holds; built on the first lookup (one walk), then kept by Replace (O(bookmarks
    // the edit removes or adds)); dropped when a Replace fails halfway
    private Dictionary<string, int>? _bookmarkCounts;

    private Dictionary<string, int> BuildBookmarkCounts()
    {
        var counts = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var (_, name) in Bookmarks()) counts[name] = counts.TryGetValue(name, out int n) ? n + 1 : 1;
        return counts;
    }

    private void CountBookmarks(in Piece piece, int delta)
    {
        if (_bookmarkCounts is null || piece.Sums.Bookmarks == 0) return;
        var source = _buffers[piece.Buffer].Bookmarks;
        for (int i = piece.FirstBookmark; i < piece.FirstBookmark + piece.Sums.Bookmarks; i++)
            _bookmarkCounts[source[i].Name] = _bookmarkCounts.TryGetValue(source[i].Name, out int n) ? n + delta : delta;
    }

    /// <summary>Every bookmark in body order with its block (one walk over the subtrees holding any).</summary>
    public (int Block, string Name)[] Bookmarks()
    {
        var result = new List<(int, string)>(Total.Bookmarks);
        Walk(_root, Total.Bookmarks, 0, static m => m.Bookmarks, (piece, blockBase) =>
        {
            var source = _buffers[piece.Buffer].Bookmarks;
            for (int i = piece.FirstBookmark; i < piece.FirstBookmark + piece.Sums.Bookmarks; i++) result.Add((blockBase + source[i].Record - piece.Start, source[i].Name));
        });
        return result.ToArray();
    }

    /// <summary>Every XE / TA code in body order with its block.</summary>
    public (int Block, string Code)[] IndexEntries()
    {
        var result = new List<(int, string)>(Total.IndexEntries);
        Walk(_root, Total.IndexEntries, 0, static m => m.IndexEntries, (piece, blockBase) =>
        {
            var source = _buffers[piece.Buffer].IndexEntries;
            for (int i = piece.FirstIndexEntry; i < piece.FirstIndexEntry + piece.Sums.IndexEntries; i++) result.Add((blockBase + source[i].Record - piece.Start, source[i].Code));
        });
        return result.ToArray();
    }

    /// <summary>The section end recorded at <paramref name="block"/> (its Over kept), or null.</summary>
    public SectionRecord? SectionAt(int block)
    {
        if ((uint)block >= (uint)BlockCount) return null;
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int record = node.Piece.Start + remainder, at = buffer.SectionsBefore(record);
        return at < buffer.Sections.Count && buffer.Sections[at].Record == record ? buffer.Sections[at] : null;
    }

    /// <summary>Every section end in body order: its last block (the record's block plus its Over), layout and rules.</summary>
    public SectionRecord[] Sections()
    {
        var result = new List<SectionRecord>(Total.Sections);
        Walk(_root, Total.Sections, 0, static m => m.Sections, (piece, blockBase) =>
        {
            var source = _buffers[piece.Buffer].Sections;
            for (int i = piece.FirstSection; i < piece.FirstSection + piece.Sums.Sections; i++)
                result.Add(source[i] with { Record = blockBase + source[i].Record - piece.Start + source[i].Over, Over = 0 });
        });
        return result.ToArray();
    }

    /// <summary>Every anchor in body order, as the index lists them (offsets from the byte lengths).</summary>
    public DocxIndexAnchor[] Anchors()
    {
        var blocks = new List<(int Block, AnchorFacts Facts)>(Total.Anchors);
        Walk(_root, Total.Anchors, 0, static m => m.Anchors, (piece, blockBase) =>
        {
            List<AnchorRecord> source = _buffers[piece.Buffer].Anchors;
            for (int i = piece.FirstAnchor; i < piece.FirstAnchor + piece.Sums.Anchors; i++)
                blocks.Add((blockBase + source[i].Record - piece.Start, FactsOf(piece.Buffer, source[i])));
        });
        return blocks.Select(a => ToAnchor(a.Block, a.Facts)).ToArray();
    }

    public DocxIndexAnchor ToAnchor(int block, AnchorFacts facts) =>
        new(block, OffsetOf(block), block > 0 ? OffsetOf(block - 1) : facts.FirstPreviousOffset, facts.PreviousBlockKind, facts.PreviousStyleId, facts.ListStateDelta);

    /// <summary><see cref="Walk"/> that stops when <paramref name="visit"/> returns true; returns whether it stopped.</summary>
    private bool WalkUntil(Node node, int total, int blockBase, Func<Metrics, int> count, Func<Piece, int, bool> visit)
    {
        while (node != _sentinel && total > 0)
        {
            int left = count(node.LeftMetrics), own = count(node.Piece.Sums);
            if (WalkUntil(node.Left, left, blockBase, count, visit)) return true;
            blockBase += node.LeftMetrics.Blocks;
            if (own > 0 && visit(node.Piece, blockBase)) return true;
            blockBase += node.Piece.Count;
            total -= left + own;
            node = node.Right;
        }
        return false;
    }

    /// <summary>In order over the subtree at <paramref name="node"/> holding <paramref name="total"/> items; empty subtrees skipped.</summary>
    private void Walk(Node node, int total, int blockBase, Func<Metrics, int> count, Action<Piece, int> visit)
    {
        while (node != _sentinel && total > 0)
        {
            int left = count(node.LeftMetrics), own = count(node.Piece.Sums);
            Walk(node.Left, left, blockBase, count, visit);
            blockBase += node.LeftMetrics.Blocks;
            if (own > 0) visit(node.Piece, blockBase);
            blockBase += node.Piece.Count;
            total -= left + own;
            node = node.Right;
        }
    }

    #endregion

    #region editing

    /// <summary>Simple form for tests: records with text lengths only (one byte each).</summary>
    internal void Replace(int first, int removed, IReadOnlyList<int> textLengths, IEnumerable<WordDocumentHeading> headings, IEnumerable<WordDocumentPageAnchor> pages) =>
        Replace(first, removed, new NewBlocks(textLengths, textLengths.Select(_ => 1L).ToArray(), headings, pages, [], []));

    /// <summary>
    /// Blocks [<paramref name="first"/>, first + <paramref name="removed"/>) become <paramref name="blocks"/> (items' blocks
    /// from 0 = <paramref name="first"/>): VS Code <c>_doApplyEdits</c> for one operation - the new records appended to the
    /// change buffer, the range deleted (split at both ends, <c>deleteNodes</c>), the records inserted (appendToNode when
    /// they follow the last change piece, else one new piece). The anchor at <paramref name="first"/>'s start, if any, stays
    /// on the first new block (the block before it, and so its offset, are unchanged); other anchors of the range go.
    /// </summary>
    public void Replace(int first, int removed, NewBlocks blocks)
    {
        if (first < 0 || removed < 0 || first + removed > BlockCount) throw new ArgumentOutOfRangeException(nameof(first));
        int added = blocks.TextLengths.Count;
        if (blocks.ByteLengths.Count != added) throw new ArgumentException("A byte length per new block.");
        var newHeadings = blocks.Headings.ToList();
        var newPages = blocks.Pages.ToList();
        var newNotes = blocks.Notes.ToList();
        var newAnchors = blocks.Anchors.ToList();
        var newBookmarks = blocks.Bookmarks?.ToList() ?? [];
        var newIndexEntries = blocks.IndexEntries?.ToList() ?? [];
        var newSections = blocks.Sections?.ToList() ?? [];
        var newOpenFields = blocks.OpenFields?.ToList() ?? [];
        var newCounts = blocks.Counts?.ToList() ?? [];
        bool Outside(int block) => block < 0 || block >= added;
        if (newBookmarks.Any(b => Outside(b.Block)) || newIndexEntries.Any(e => Outside(e.Block)) || newSections.Any(x => Outside(x.Record)) || newOpenFields.Any(f => Outside(f.Block))
            || newCounts.Any(c => Outside(c.Block)))
            throw new ArgumentException("A bookmark, index entry, section end, open field or counted field lies outside the new blocks.");
        if (newHeadings.Any(h => Outside(h.BlockIndex)) || newPages.Any(p => Outside(p.BlockIndex)) || newNotes.Any(n => Outside(n.Record))
            || newAnchors.Any(a => Outside(a.Block) || a.Block == 0))
            throw new ArgumentException("A heading, page break, note or anchor lies outside the new blocks (or an anchor on the first).");
        // the counted fields of the old and the new blocks: the numbers after them move only when both leave other counters
        int firstCount = CountsBeforeBlock(first), oldCounts = CountsBeforeBlock(first + removed) - firstCount;
        Fields.WordFieldSequenceCounters? countersBefore = null, countersNow = null;
        if ((oldCounts > 0 || newCounts.Count > 0) && !CountsFrom(firstCount).Take(oldCounts).Select(c => c.Count).SequenceEqual(newCounts.Select(c => c.Count)))
        {
            if (_sequenceUses is null) CountUses();
            // the first \s of a counter: the states kept so far need not know the headings (HasNoLevel)
            if (newCounts.Any(c => c.Count.Kind == Fields.WordFieldCount.CountKind.Sequence && c.Count.Level is not null && HasNoLevel(c.Count.Name))) _counterStates = null;
            countersBefore = CounterStates.Before(firstCount).Clone();
            countersNow = countersBefore.Clone();
            foreach (var (_, count) in CountsFrom(firstCount).Take(oldCounts)) countersBefore.Apply(count);
            foreach (var (_, count) in newCounts) countersNow.Apply(count);
            foreach (var (_, count) in CountsFrom(firstCount).Take(oldCounts)) CountUse(count, -1);
            foreach (var (_, count) in newCounts) CountUse(count, 1);
            // the bookmarks around these fields: what the references to them show
            TellReferencesTo(first, removed, newBookmarks.Select(b => b.Name));
            if (ReferencesToTell is { } references) ReferencesToTell = (references.Names, 0);
        }
        AnchorFacts? kept = removed > 0 && added > 0 ? AnchorFactsAtBlock(first)?.Copy() : null;     // a copy: the original buffer's facts are never written
        if (kept is not null) newAnchors.Insert(0, (0, kept));

        // the pieces this change touches (the node before the range - appendToNode may grow it - through the node after
        // it), kept to put back when it fails halfway (as DocxPieceTree.Replace)
        int regionStart = Math.Max(0, first - 1), regionEndBlock = Math.Min(BlockCount, first + removed + 1);
        var touched = new List<Piece>();
        if (regionEndBlock > regionStart)
        {
            var (node, remainder, _) = NodeAtBlock(regionStart);
            regionStart -= remainder;
            int regionEnd = regionStart;
            for (; node != _sentinel && regionEnd < regionEndBlock; node = node.Next(_sentinel)) { touched.Add(node.Piece); regionEnd += node.Piece.Count; }
            regionEndBlock = regionEnd;
        }
        int blocksBefore = BlockCount;
        long version = Version;
        int lastChangeBufferPos = _lastChangeBufferPos;
        var removedOriginal = new List<Piece>();

        // append to the change buffer (VS Code appendToChangeBuffer / createNewPieces into _buffers[0])
        RecordBuffer change = _buffers[0];
        int start = change.Count;
        try
        {
            long text = change.TextBefore[start], bytes = change.BytesBefore[start];
            for (int i = 0; i < added; i++)
            {
                change.TextBefore.Add(text += blocks.TextLengths[i]);
                change.BytesBefore.Add(bytes += blocks.ByteLengths[i]);
            }
            change.Headings.AddRange(newHeadings.OrderBy(h => h.BlockIndex).Select(h => h with { BlockIndex = h.BlockIndex + start }));
            change.Pages.AddRange(newPages.OrderBy(p => p.BlockIndex).Select(p => p with { BlockIndex = p.BlockIndex + start }));
            foreach (NoteRecord note in newNotes) change.AddNote(note with { Record = note.Record + start });     // body order as given
            change.Bookmarks.AddRange(newBookmarks.OrderBy(b => b.Block).Select(b => (b.Block + start, b.Name)));          // stable: body order kept
            change.IndexEntries.AddRange(newIndexEntries.OrderBy(e => e.Block).Select(e => (e.Block + start, e.Code)));
            change.Sections.AddRange(newSections.OrderBy(x => x.Record).Select(x => x with { Record = x.Record + start }));
            change.OpenFields.AddRange(newOpenFields.OrderBy(f => f.Block).Select(f => (f.Block + start, f.Stack)));
            change.Counts.AddRange(newCounts.Select(c => (c.Block + start, c.Count)));      // body order as given
            foreach (var (block, facts) in newAnchors.OrderBy(a => a.Block))
            {
                // an anchor whose state waits to be folded again (kept, or made so by the caller) counts as invalid
                if (facts.ListStateInvalid) _invalid[0].Add(change.Anchors.Count, 1);
                change.Anchors.Add(new AnchorRecord(block + start, facts));
            }
            Version++;
            if (removed > 0)
            {
                Node? end = SplitBefore(first + removed);
                Node from = SplitBefore(first)!;
                var nodesToDel = new List<Node>();
                for (Node node = from; node != _sentinel && node != end; node = node.Next(_sentinel)) nodesToDel.Add(node);
                FailAfterDeleteForTest?.Invoke();
                foreach (Node node in nodesToDel)
                {
                    if (node.Piece.Buffer == 1 && node.Piece.Sums.Anchors > 0) removedOriginal.Add(node.Piece);
                    CountBookmarks(node.Piece, -1);
                    RbDelete(node);
                }
            }
            if (added > 0)
            {
                // VS Code insert (pieceTreeBase.ts): the node ending where the records go in, holding the end of the change buffer, grows
                // (appendToNode, the "changed buffer" branch); otherwise a new piece, left of the node starting there
                Node? before = first > 0 ? NodeEndingAt(first) : null;
                if (before is { } node && node.Piece.Buffer == 0 && node.Piece.Start + node.Piece.Count == _lastChangeBufferPos && _lastChangeBufferPos == start
                    && added < AverageBufferSize)
                {
                    Piece old = node.Piece;
                    node.Piece = CreatePiece(0, old.Start, old.Count + added);
                    UpdateTreeMetadata(node, node.Piece.Sums.Minus(old.Sums));
                }
                else
                {
                    Piece piece = CreatePiece(0, start, added);
                    if (first >= BlockCountNow()) RbInsertRight(_root == _sentinel ? null : Righttest(_root), piece);
                    else RbInsertLeft(SplitBefore(first), piece);
                }
                FailAfterInsertForTest?.Invoke();
                _lastChangeBufferPos = start + added;
            }
        }
        catch
        {
            // the region now: its old blocks less the deleted ones plus whatever the insert put in before it failed
            int regionNow = (regionEndBlock - regionStart) + (BlockCountNow() - blocksBefore);
            if (regionNow > 0)
            {
                Node? end = SplitBefore(regionStart + regionNow);
                var nodesToDel = new List<Node>();
                for (Node? node = SplitBefore(regionStart); node is not null && node != _sentinel && node != end; node = node.Next(_sentinel)) nodesToDel.Add(node);
                foreach (Node node in nodesToDel) RbDelete(node);
            }
            if (touched.Count > 0)
            {
                if (regionStart >= BlockCountNow())
                {
                    Node at = RbInsertRight(_root == _sentinel ? null : Righttest(_root), touched[0]);
                    for (int k = 1; k < touched.Count; k++) at = RbInsertRight(at, touched[k]);
                }
                else
                {
                    Node at = RbInsertLeft(SplitBefore(regionStart), touched[touched.Count - 1]);
                    for (int k = touched.Count - 2; k >= 0; k--) at = RbInsertLeft(at, touched[k]);
                }
            }
            // records the failed change appended stay in the change buffer (append-only) but no piece reads them
            _lastChangeBufferPos = change.Count == start ? lastChangeBufferPos : -1;
            _bookmarkCounts = null;
            _sequenceUses = null;
            Version = version;
            ComputeTotal();
            throw;
        }
        if (_bookmarkCounts is not null)
            foreach (var (_, name) in newBookmarks) _bookmarkCounts[name] = _bookmarkCounts.TryGetValue(name, out int n) ? n + 1 : 1;
        // the deleted original records' own facts go (a later edit never puts an original record back: undo appends anew)
        if (_ownOriginalFacts.Count > 0)
            foreach (Piece piece in removedOriginal)
                for (int i = piece.FirstAnchor; i < piece.FirstAnchor + piece.Sums.Anchors; i++) _ownOriginalFacts.Remove(_buffers[1].Anchors[i].Record);
        ComputeTotal();
        if (countersNow is not null) MoveNumbers(firstCount, oldCounts, newCounts.Count, countersBefore!, countersNow, first + added);
    }

    /// <summary>
    /// The texts of many blocks changed, nothing else of them (<see cref="DocxTextOnlyChanges"/>), or that change taken back
    /// (<paramref name="isUndone"/>): no record comes or goes, only lengths, heading texts and page break flags. One walk over the pieces.
    /// </summary>
    public void ChangeTexts(DocxTextOnlyChanges changes, bool isUndone)
    {
        int[] blocks = changes.Blocks;
        if (blocks.Length > 0 && (blocks[0] < 0 || blocks[blocks.Length - 1] >= BlockCount)) throw new ArgumentOutOfRangeException(nameof(changes));
        var bytes = new List<(int Record, int Delta)>[] { [], [] };
        var texts = new List<(int Record, int Delta)>[] { [], [] };
        var headings = new List<(int Buffer, int At, string Text)>();
        var pages = new List<(int Buffer, int At, bool IsAtStart)>();
        int at = 0, heading = 0, page = 0, blockBase = 0, sign = isUndone ? -1 : 1;
        for (Node node = _root == _sentinel ? _sentinel : Leftest(_root); node != _sentinel; node = node.Next(_sentinel))
        {
            Piece piece = node.Piece;
            int end = blockBase + piece.Count, toRecord = piece.Start - blockBase;
            RecordBuffer buffer = _buffers[piece.Buffer];
            for (; at < blocks.Length && blocks[at] < end; at++)
            {
                bytes[piece.Buffer].Add((blocks[at] + toRecord, sign * changes.ByteDeltas[at]));
                texts[piece.Buffer].Add((blocks[at] + toRecord, sign * changes.TextDeltas[at]));
            }
            for (; heading < changes.Headings.Length && changes.Headings[heading].Block < end; heading++)
            {
                DocxTextOnlyChanges.HeadingChange change = changes.Headings[heading];
                int item = buffer.HeadingsBefore(change.Block + toRecord);
                if (item >= buffer.Headings.Count || buffer.Headings[item].BlockIndex != change.Block + toRecord) throw new InvalidOperationException($"No heading at block {change.Block}.");
                headings.Add((piece.Buffer, item, isUndone ? change.Before : change.After));
            }
            for (; page < changes.Pages.Length && changes.Pages[page].Block < end; page++)
            {
                DocxTextOnlyChanges.PageChange change = changes.Pages[page];
                int item = buffer.PagesBefore(change.Block + toRecord) + change.Ordinal;
                if (item >= buffer.Pages.Count || buffer.Pages[item].BlockIndex != change.Block + toRecord) throw new InvalidOperationException($"No page break at block {change.Block}.");
                pages.Add((piece.Buffer, item, isUndone ? !change.IsAtBlockStartAfter : change.IsAtBlockStartAfter));
            }
            blockBase = end;
        }
        var made = new RecordBuffer[_buffers.Length];
        for (int i = 0; i < made.Length; i++)
        {
            bytes[i].Sort(static (a, b) => a.Record.CompareTo(b.Record));      // the change buffer's pieces stand in any order
            texts[i].Sort(static (a, b) => a.Record.CompareTo(b.Record));
            // the original buffer is shared: what changes in it is this tree's own copy
            made[i] = bytes[i].Count == 0 ? _buffers[i]
                : new RecordBuffer(_buffers[i], DocxRecordPrefix.Changed.Of(_buffers[i].TextBefore, texts[i]), DocxRecordPrefix.Changed.Of(_buffers[i].BytesBefore, bytes[i]),
                                   headings.Exists(h => h.Buffer == i) || pages.Exists(p => p.Buffer == i));
        }
        foreach ((int buffer, int item, string text) in headings) made[buffer].Headings[item] = made[buffer].Headings[item] with { Text = text };
        foreach ((int buffer, int item, bool isAtStart) in pages) made[buffer].Pages[item] = made[buffer].Pages[item] with { IsAtBlockStart = isAtStart };
        Version++;
        for (int i = 0; i < made.Length; i++) _buffers[i] = made[i];
        SumTextsAgain(_root);
        ComputeTotal();
    }

    /// <summary>The text and byte sums of every piece and left subtree from the buffers as they are now; returns the subtree's.</summary>
    private Metrics SumTextsAgain(Node node)
    {
        if (node == _sentinel) return default;
        Piece piece = node.Piece;
        RecordBuffer buffer = _buffers[piece.Buffer];
        int end = piece.Start + piece.Count;
        node.Piece = piece with { Sums = piece.Sums with { Text = buffer.TextBefore[end] - buffer.TextBefore[piece.Start], Bytes = buffer.BytesBefore[end] - buffer.BytesBefore[piece.Start] } };
        node.LeftMetrics = SumTextsAgain(node.Left);
        return node.LeftMetrics.Plus(node.Piece.Sums).Plus(SumTextsAgain(node.Right));
    }

    /// <summary>Where every block starts, in order (one walk over the pieces).</summary>
    public IEnumerable<long> BlockStarts()
    {
        long before = Origin;
        for (Node node = _root == _sentinel ? _sentinel : Leftest(_root); node != _sentinel; node = node.Next(_sentinel))
        {
            Piece piece = node.Piece;
            DocxRecordPrefix bytes = _buffers[piece.Buffer].BytesBefore;
            long first = bytes[piece.Start];
            for (int i = 0; i < piece.Count; i++) yield return before + bytes[piece.Start + i] - first;
            before += piece.Sums.Bytes;
        }
    }

    /// <summary>For tests: thrown into <see cref="Replace"/> after its delete / after its insert.</summary>
    internal Action? FailAfterDeleteForTest, FailAfterInsertForTest;


    /// <summary>
    /// VS Code pieceTreeBase.ts <c>AverageBufferSize</c> (65535), counted in records: an insert this large or larger gets a
    /// piece of its own instead of growing the last change piece (VS Code's <c>value.length &lt; AverageBufferSize</c> test).
    /// </summary>
    internal const int AverageBufferSize = 65535;

    /// <summary>The node whose last block is block <paramref name="block"/> - 1, or null when that block is inside a node.</summary>
    private Node? NodeEndingAt(int block)
    {
        var (node, remainder, _) = NodeAtBlock(block - 1);
        return remainder == node.Piece.Count - 1 ? node : null;
    }

    private int BlockCountNow()
    {
        int blocks = 0;
        for (Node x = _root; x != _sentinel; x = x.Right) blocks += x.LeftMetrics.Blocks + x.Piece.Count;
        return blocks;
    }

    /// <summary>
    /// The node that starts at <paramref name="block"/>, splitting the piece that holds it when the block lies inside it
    /// (VS Code <c>deleteNodeTail</c> + <c>rbInsertRight</c> of the rest); null past the last block.
    /// </summary>
    private Node? SplitBefore(int block)
    {
        if (block >= BlockCountNow()) return null;
        var (node, remainder, _) = NodeAtBlock(block);
        if (remainder == 0) return node;
        Piece old = node.Piece;
        Piece head = CreatePiece(old.Buffer, old.Start, remainder), tail = CreatePiece(old.Buffer, old.Start + remainder, old.Count - remainder);
        node.Piece = head;
        UpdateTreeMetadata(node, head.Sums.Minus(old.Sums));
        return RbInsertRight(node, tail);
    }

    #endregion

    #region list state

    /// <summary>The first anchor whose list state must be folded again, when it is at or before <paramref name="ordinal"/>: O(log n).</summary>
    public int? FirstInvalidListAnchor(int ordinal)
    {
        if (Total.InvalidAnchors == 0) return null;
        int first = FirstInvalidListAnchor();
        return first <= ordinal ? first : null;
    }

    /// <summary>
    /// The first anchor waiting to be folded again (VS Code <c>getFirstInvalidEndStateLineNumber</c>): a descent by the
    /// invalid counts, then the piece's first invalid anchor in its buffer's counts.
    /// </summary>
    private int FirstInvalidListAnchor()
    {
        var (node, _, before) = NodeAtItem(0, static m => m.InvalidAnchors);
        DocxFenwickCounts counts = _invalid[node.Piece.Buffer];
        int index = counts.IndexOfNext(counts.Prefix(node.Piece.FirstAnchor));
        return before.Anchors + index - node.Piece.FirstAnchor;
    }

    /// <summary>Whether any anchor's list state waits to be folded again (VS Code <c>allStatesValid</c>, negated).</summary>
    public bool HasInvalidListStates => Total.InvalidAnchors > 0;

    /// <summary>Invalid anchors among blocks [<paramref name="first"/>, <paramref name="end"/>).</summary>
    public int InvalidListAnchorsIn(int first, int end) => CountsBefore(end).InvalidAnchors - CountsBefore(first).InvalidAnchors;

    // An anchor of node's piece (buffer anchor index) became valid or invalid: the piece's sums and the left sums above it.
    private void CountInvalid(Node node, int bufferAnchor, int delta)
    {
        _invalid[node.Piece.Buffer].Add(bufferAnchor, delta);
        Piece old = node.Piece;
        node.Piece = old with { Sums = old.Sums with { InvalidAnchors = old.Sums.InvalidAnchors + delta } };
        UpdateTreeMetadata(node, default(Metrics) with { InvalidAnchors = delta });
        Total = Total with { InvalidAnchors = Total.InvalidAnchors + delta };
    }

    // Marks the anchor at block's start valid or invalid (its facts this tree's own).
    private void SetListStateInvalid(int block, bool invalid)
    {
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int record = node.Piece.Start + remainder, at = buffer.AnchorsBefore(record);
        if (at >= buffer.Anchors.Count || buffer.Anchors[at].Record != record) throw new InvalidOperationException($"No anchor at block {block}.");
        AnchorFacts facts = FactsOf(node.Piece.Buffer, buffer.Anchors[at], forChange: true);
        if (facts.ListStateInvalid == invalid) return;
        facts.ListStateInvalid = invalid;
        CountInvalid(node, at, invalid ? 1 : -1);
    }

    /// <summary>
    /// Marks the anchor at <paramref name="block"/> for folding again (VS Code <c>invalidateEndStateRange</c> /
    /// <c>acceptChange</c>), its present state kept as the old one. No version change: the records stay as they were.
    /// </summary>
    public void InvalidateListState(int block) => SetListStateInvalid(block, true);

    /// <summary>
    /// The anchor <paramref name="ordinal"/>'s list state, folded again from the span before it (by the caller, who reads its
    /// bytes): VS Code <c>TrackingTokenizationStateStore.setEndState</c>. The anchor becomes valid; when the state differs from
    /// the one before the edit, the next anchor is invalidated (its old state kept first), else folding stops here - every
    /// state after it is as it was. Returns whether it changed. No version change: a lazily kept fact, like the cache.
    /// </summary>
    public bool SetRefoldedListState(int ordinal, byte[] state)
    {
        (int block, AnchorFacts facts) = AnchorAt(ordinal, forChange: true);
        if (!facts.ListStateInvalid || ordinal == 0) throw new InvalidOperationException("Only an invalid anchor after the first is folded again.");
        if (FirstInvalidListAnchor(ordinal - 1) is not null) throw new InvalidOperationException("The states before it are folded first.");
        byte[]? old = facts.ListState;
        bool changed = old is null || !old.AsSpan().SequenceEqual(state);
        AnchorFacts? next = ordinal + 1 < Total.Anchors ? AnchorAt(ordinal + 1, forChange: true).Facts : null;
        // the next anchor's old state, while this one's old state still stands (its delta is from the old chain)
        if (next is { ListState: null, ListStateInvalid: false } && old is not null) next.ListState = DocxListCounter.ApplyDelta(old, next.ListStateDelta);
        facts.ListStateDelta = DocxListCounter.DeltaState(ListStateOf(ordinal - 1), state);
        facts.ListState = state;
        SetListStateInvalid(block, false);
        if (changed && next is not null) InvalidateListState(AnchorAt(ordinal + 1).Block);
        return changed;
    }

    /// <summary>
    /// The list state at anchor <paramref name="ordinal"/>, folded from the nearest anchor with a known state. Refused while an
    /// anchor at or before it waits to be folded again (<see cref="FirstInvalidListAnchor(int)"/>; the reader folds it first).
    /// </summary>
    public byte[] ListStateOf(int ordinal)
    {
        if (FirstInvalidListAnchor(ordinal) is { } invalid)
            throw new InvalidOperationException($"The list state at anchor {invalid} must be folded again first.");
        return ListStateBeforeEdit(ordinal)!;
    }

    /// <summary>
    /// The state the anchor had before the edits not yet folded: the stored chain as it stands (an invalid anchor's kept
    /// old state, else its delta over the state before it). Null when unknown (a new anchor). The state found is
    /// kept on the anchor - this tree's own facts (an original anchor's facts are copied first: the original buffer is
    /// shared and never written).
    /// </summary>
    public byte[]? ListStateBeforeEdit(int ordinal)
    {
        var chain = new List<int>();
        byte[] state = [];
        for (int i = ordinal; i >= 0; i--)
        {
            AnchorFacts facts = AnchorAt(i).Facts;
            if (facts.ListState is { } known) { state = known; break; }
            if (facts.ListStateInvalid) return null;      // a new anchor: no state before the edit
            chain.Add(i);
        }
        if (chain.Count == 0) return state;
        chain.Reverse();
        state = DocxListCounter.ApplyDeltas(state, chain.Select(i => AnchorAt(i).Facts.ListStateDelta));
        AnchorAt(ordinal, forChange: true).Facts.ListState = state;
        return state;
    }

    #endregion

    /// <summary>For tests: the pieces in the tree.</summary>
    internal int PieceCount
    {
        get
        {
            int count = 0;
            for (Node x = _root == _sentinel ? _sentinel : Leftest(_root); x != _sentinel; x = x.Next(_sentinel)) count++;
            return count;
        }
    }

    /// <summary>For tests: every node's cached left sums equal its left subtree's, and the red-black rules hold.</summary>
    internal string? Check()
    {
        if (_sentinel.Color != NodeColor.Black || !_sentinel.LeftMetrics.IsZero) return "sentinel";
        if (_root != _sentinel && _root.Color != NodeColor.Black) return "root not black";
        string? error = null;
        Metrics total = CheckNode(_root, ref error, out _);
        if (error is null && total != Total) error = $"total {Total}, tree {total}";
        return error;
    }

    private Metrics CheckNode(Node node, ref string? error, out int blackHeight)
    {
        blackHeight = 1;
        if (node == _sentinel) return default;
        Metrics left = CheckNode(node.Left, ref error, out int leftHeight), right = CheckNode(node.Right, ref error, out int rightHeight);
        if (error is null && node.LeftMetrics != left) error = $"left metrics {node.LeftMetrics}, subtree {left}";
        if (error is null && node.Piece.Sums != CreatePiece(node.Piece.Buffer, node.Piece.Start, node.Piece.Count).Sums) error = "piece sums out of step with its buffer";
        if (error is null && leftHeight != rightHeight) error = "black heights differ";
        if (error is null && node.Color == NodeColor.Red && (node.Left.Color == NodeColor.Red || node.Right.Color == NodeColor.Red)) error = "red node with a red child";
        blackHeight = leftHeight + (node.Color == NodeColor.Black ? 1 : 0);
        return left.Plus(node.Piece.Sums).Plus(right);
    }
}
