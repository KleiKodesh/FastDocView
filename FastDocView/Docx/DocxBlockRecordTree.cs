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
                                            int FootnoteReferences = 0,
                                            int Bookmarks = 0, int IndexEntries = 0, int Sections = 0, int OpenFields = 0, int Counts = 0, int ControlEdges = 0, int ControlStarts = 0)
        : IDocxTreeMetrics<Metrics>
    {
        public Metrics Plus(Metrics o) => new(Blocks + o.Blocks, Text + o.Text, Bytes + o.Bytes, Headings + o.Headings, Pages + o.Pages,
                                              Notes + o.Notes, Footnotes + o.Footnotes, Endnotes + o.Endnotes, Anchors + o.Anchors,
                                              FootnoteReferences + o.FootnoteReferences,
                                              Bookmarks + o.Bookmarks, IndexEntries + o.IndexEntries, Sections + o.Sections, OpenFields + o.OpenFields, Counts + o.Counts,
                                              ControlEdges + o.ControlEdges, ControlStarts + o.ControlStarts);
        public Metrics Minus(Metrics o) => new(Blocks - o.Blocks, Text - o.Text, Bytes - o.Bytes, Headings - o.Headings, Pages - o.Pages,
                                               Notes - o.Notes, Footnotes - o.Footnotes, Endnotes - o.Endnotes, Anchors - o.Anchors,
                                               FootnoteReferences - o.FootnoteReferences,
                                               Bookmarks - o.Bookmarks, IndexEntries - o.IndexEntries, Sections - o.Sections, OpenFields - o.OpenFields, Counts - o.Counts,
                                               ControlEdges - o.ControlEdges, ControlStarts - o.ControlStarts);
        public bool IsZero => this == default;
        /// <summary>Numbered references of <paramref name="kind"/>.</summary>
        public int Numbered(WordDocumentNoteKind kind) => kind == WordDocumentNoteKind.Footnote ? Footnotes : Endnotes;
    }

    /// <summary>A piece (VS Code <c>Piece</c>): records [Start, Start + Count) of one buffer, with its sums.</summary>
    internal readonly record struct Piece(int Buffer, int Start, int Count, Metrics Sums, int FirstHeading, int FirstPage, int FirstNote, int FirstAnchor,
                                          int FirstBookmark = 0, int FirstIndexEntry = 0, int FirstSection = 0, int FirstOpenField = 0, int FirstCount = 0, int FirstControlEdge = 0);

    /// <summary>
    /// A section break's record: the block whose paragraph ends the section (<see cref="Over"/> added: the index may name a
    /// last block past the body's last record), its layout and note numbering rules.
    /// </summary>
    internal readonly record struct SectionRecord(int Record, int Over, WordDocumentSection Layout, WordDocumentNoteNumberRule FootnoteRule, WordDocumentNoteNumberRule EndnoteRule);

    /// <summary>A note reference's record: its block (record ordinal), kind, note id, and whether it is numbered (no custom mark).</summary>
    internal readonly record struct NoteRecord(int Record, WordDocumentNoteKind Kind, int NoteId, bool Numbered);

    /// <summary>
    /// A span anchor's own facts (<see cref="DocxIndexAnchor"/> without its block and offsets, which are positions): its
    /// predecessor's kind and style, and what its span's paragraphs do to their lists (<see cref="DocxListRun"/>) as they were when the anchor was made (null:
    /// not read yet); from the first change of a list or an anchor on, <see cref="ListSpans"/> has them.
    /// </summary>
    /// <param name="FirstPreviousOffset">The previous-block offset the index pass recorded for an anchor at block 0 (no block before it).</param>
    internal sealed record AnchorFacts(WordDocumentBlockKind PreviousBlockKind, string? PreviousStyleId, byte[]? ListRun, long FirstPreviousOffset);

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
        // where the content controls round blocks of the body begin and end (WordDocumentBlockKind.ContentControlStart / End), and how many of the ones before each begin one
        public readonly List<(int Record, bool IsStart)> ControlEdges = [];
        public readonly List<int> ControlStartsBefore = [0];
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
            ControlEdges = source.ControlEdges;
            ControlStartsBefore = source.ControlStartsBefore;
        }

        public int BookmarksBefore(int record) => LowerBound(Bookmarks.Count, i => Bookmarks[i].Record, record);
        public int IndexEntriesBefore(int record) => LowerBound(IndexEntries.Count, i => IndexEntries[i].Record, record);
        public int SectionsBefore(int record) => LowerBound(Sections.Count, i => Sections[i].Record, record);
        public int OpenFieldsBefore(int record) => LowerBound(OpenFields.Count, i => OpenFields[i].Record, record);
        public int CountsBefore(int record) => LowerBound(Counts.Count, i => Counts[i].Record, record);
        public int ControlEdgesBefore(int record) => LowerBound(ControlEdges.Count, i => ControlEdges[i].Record, record);

        public void AddControlEdge(int record, bool isStart)
        {
            ControlEdges.Add((record, isStart));
            ControlStartsBefore.Add(ControlStartsBefore[ControlStartsBefore.Count - 1] + (isStart ? 1 : 0));
        }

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
                                              bool ListItems = false,      // ListItems: one of them, or of the blocks they replace, may be a list item
                                              IEnumerable<(int Block, Fields.WordFieldCount Count)>? Counts = null,
                                              IEnumerable<(int Block, bool IsStart)>? ControlEdges = null);

    private readonly RecordBuffer[] _buffers = [new RecordBuffer(), new RecordBuffer()];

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
                                                  IEnumerable<(int Block, Fields.WordFieldCount Count)>? counts = null, IEnumerable<(int Block, bool IsStart)>? controlEdges = null)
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
        AddItems(original, count, headings, pages, notes, anchors, bookmarks, indexEntries, sections, openFields, counts, controlEdges);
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
                                                           IEnumerable<(int Block, Fields.WordFieldCount Count)>? counts, IEnumerable<(int Block, bool IsStart)>? controlEdges)
    {
        int count = table.BlockCount;
        var original = new RecordBuffer
        {
            TextBefore = DocxRecordPrefix.OverSpans.Text(count, groupTotals, groupSize, table.BlockTextLengthOf),
            BytesBefore = DocxRecordPrefix.OverSpans.Bytes(count, table.BlockStartOffset, bodyEndOffset, groupSize),
        };
        AddItems(original, count, headings, pages, notes, anchors, bookmarks, indexEntries, sections, openFields, counts, controlEdges);
        return new OriginalRecords(original, count > 0 ? table.BlockStartOffset(0) : bodyEndOffset);
    }

    private static void AddItems(RecordBuffer original, int count, IReadOnlyList<WordDocumentHeading> headings, IReadOnlyList<WordDocumentPageAnchor> pages,
                                 IReadOnlyList<DocxNoteReference> notes, IReadOnlyList<DocxIndexAnchor> anchors,
                                 IEnumerable<(int Block, string Name)>? bookmarks, IEnumerable<(int Block, string Code)>? indexEntries,
                                 IEnumerable<SectionRecord>? sections, IEnumerable<(int Block, string Stack)>? openFields,
                                 IEnumerable<(int Block, Fields.WordFieldCount Count)>? counts, IEnumerable<(int Block, bool IsStart)>? controlEdges)
    {
        original.Headings.AddRange(headings);
        original.Pages.AddRange(pages);
        foreach (DocxNoteReference note in notes) original.AddNote(new NoteRecord(note.BlockIndex, note.Kind, note.NoteId, note.Number > 0));
        foreach (DocxIndexAnchor anchor in anchors)
        {
            if (anchor.FirstBlock >= count) throw new InvalidDataException("A span anchor is past the last block.");
            original.Anchors.Add(new AnchorRecord(anchor.FirstBlock,
                new AnchorFacts(anchor.PreviousBlockKind, anchor.PreviousStyleId, anchor.ListRun, anchor.PreviousBlockOffset)));
        }
        int Clamp(int block) => Math.Max(0, Math.Min(block, count - 1));
        if (count > 0)
        {
            if (bookmarks is not null) original.Bookmarks.AddRange(bookmarks.Select(b => (Clamp(b.Block), b.Name)).OrderBy(b => b.Item1));
            if (indexEntries is not null) original.IndexEntries.AddRange(indexEntries.Select(e => (Clamp(e.Block), e.Code)).OrderBy(e => e.Item1));
            if (sections is not null) original.Sections.AddRange(sections.Select(x => x with { Record = Clamp(x.Record), Over = x.Over + x.Record - Clamp(x.Record) }));
            if (openFields is not null) original.OpenFields.AddRange(openFields.Where(f => f.Block < count));
            if (counts is not null) original.Counts.AddRange(counts.Where(c => c.Block < count));
            if (controlEdges is not null) foreach ((int block, bool isStart) in controlEdges) original.AddControlEdge(block, isStart);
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
        int firstControlEdge = b.ControlEdgesBefore(start), endControlEdge = b.ControlEdgesBefore(end);
        if (endControlEdge > firstControlEdge) sums = sums with { ControlEdges = endControlEdge - firstControlEdge, ControlStarts = b.ControlStartsBefore[endControlEdge] - b.ControlStartsBefore[firstControlEdge] };
        return new Piece(bufferIndex, start, count, sums, firstHeading, firstPage, firstNote, firstAnchor, firstBookmark, firstIndexEntry, firstSection, firstOpenField, firstCount, firstControlEdge);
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

    /// <summary>
    /// <see cref="TextBefore"/> without a read of the file, for what needs no more than an estimate: exact at the start of each piece (what the edits made), inside one as
    /// <see cref="DocxRecordPrefix.Estimated"/> has it, never outside the piece's own text.
    /// </summary>
    public long EstimatedTextBefore(int block)
    {
        if (block <= 0) return 0;
        if (block >= BlockCount) return Total.Text;
        var (node, remainder, before) = NodeAtBlock(block);
        if (remainder == 0) return before.Text;
        DocxRecordPrefix starts = _buffers[node.Piece.Buffer].TextBefore;
        long inPiece = starts.Estimated(node.Piece.Start + remainder) - starts.Estimated(node.Piece.Start);
        return before.Text + Math.Max(0, Math.Min(inPiece, node.Piece.Sums.Text));
    }

    /// <summary>Where block <paramref name="block"/> starts in the body (<see cref="BlockCount"/>: where the last block ends).</summary>
    public long OffsetOf(int block)
    {
        if (block <= 0) return Origin;
        if (block >= BlockCount) return Origin + Total.Bytes;
        var (node, remainder, before) = NodeAtBlock(block);
        if (remainder == 0) return Origin + before.Bytes;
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

    private AnchorFacts FactsOf(int bufferIndex, AnchorRecord anchor) =>
        bufferIndex == 1 && _ownOriginalFacts.TryGetValue(anchor.Record, out AnchorFacts? own) ? own : anchor.Facts;

    /// <summary>The <paramref name="ordinal"/>-th anchor as the index lists it.</summary>
    public DocxIndexAnchor AnchorAt(int ordinal)
    {
        var (block, buffer, at) = PlaceOfAnchor(ordinal);
        return ToAnchor(block, buffer, at);
    }

    /// <summary>The block of the <paramref name="ordinal"/>-th anchor.</summary>
    public int BlockOfAnchor(int ordinal) => PlaceOfAnchor(ordinal).Block;

    // its block, and its place among its buffer's anchors
    private (int Block, int Buffer, int At) PlaceOfAnchor(int ordinal)
    {
        var (node, remainder, before) = NodeAtItem(ordinal, static m => m.Anchors);
        int at = node.Piece.FirstAnchor + remainder;
        return (before.Blocks + _buffers[node.Piece.Buffer].Anchors[at].Record - node.Piece.Start, node.Piece.Buffer, at);
    }

    // the place of the anchor at block's start among its buffer's anchors, or null
    private (int Buffer, int At)? AnchorPlaceAtBlock(int block)
    {
        if ((uint)block >= (uint)BlockCount) return null;
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int at = buffer.AnchorsBefore(node.Piece.Start + remainder);
        return at < buffer.Anchors.Count && buffer.Anchors[at].Record == node.Piece.Start + remainder ? (node.Piece.Buffer, at) : null;
    }

    /// <summary>The anchor at <paramref name="block"/>'s start, or null.</summary>
    public AnchorFacts? AnchorFactsAtBlock(int block) => AnchorPlaceAtBlock(block) is { } place ? FactsOf(place.Buffer, _buffers[place.Buffer].Anchors[place.At]) : null;

    /// <summary>Replaces the facts of the anchor at <paramref name="block"/>'s start (its record stays).</summary>
    public void SetAnchorFacts(int block, AnchorFacts facts)
    {
        (int buffer, int at) = AnchorPlaceAtBlock(block) ?? throw new InvalidOperationException($"No anchor at block {block}.");
        AnchorRecord anchor = _buffers[buffer].Anchors[at];
        if (buffer == 1) _ownOriginalFacts[anchor.Record] = facts;
        else _buffers[0].Anchors[at] = anchor with { Facts = facts };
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

    /// <summary>One block's heading text (null: none).</summary>
    public string? HeadingAt(int block)
    {
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int record = node.Piece.Start + remainder, heading = buffer.HeadingsBefore(record);
        return heading < buffer.Headings.Count && buffer.Headings[heading].BlockIndex == record ? buffer.Headings[heading].Text : null;
    }

    /// <summary>
    /// Each block's heading text (null: none) and of each saved page break in it whether it stands before all its text, for blocks asked in ascending order (Replace All's build, one call a changed block): the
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

    /// <summary>Whether a content control round blocks of the body begins (true) or ends (false) with <paramref name="block"/>; null: it is another block. O(log n).</summary>
    public bool? ControlEdgeAt(int block)
    {
        if ((uint)block >= (uint)BlockCount || Total.ControlEdges == 0) return null;
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int record = node.Piece.Start + remainder, at = buffer.ControlEdgesBefore(record);
        return at < buffer.ControlEdges.Count && buffer.ControlEdges[at].Record == record ? buffer.ControlEdges[at].IsStart : null;
    }

    /// <summary>How many content controls stand round the place before <paramref name="block"/>.</summary>
    public int ControlDepthBefore(int block)
    {
        if (Total.ControlEdges == 0) return 0;
        Metrics before = CountsBefore(block);
        return 2 * before.ControlStarts - before.ControlEdges;
    }

    /// <summary>Where content controls begin and end from the <paramref name="first"/>-th on, with their blocks: O(log n), then a step each.</summary>
    public IEnumerable<(int Block, bool IsStart)> ControlEdgesFrom(int first)
    {
        if (first >= Total.ControlEdges) yield break;
        var (node, remainder, before) = NodeAtItem(first, static m => m.ControlEdges);
        int blockBase = before.Blocks;
        for (; node != _sentinel; node = node.Next(_sentinel), remainder = 0)
        {
            Piece piece = node.Piece;
            var source = _buffers[piece.Buffer].ControlEdges;
            for (int i = piece.FirstControlEdge + remainder; i < piece.FirstControlEdge + piece.Sums.ControlEdges; i++) yield return (blockBase + source[i].Record - piece.Start, source[i].IsStart);
            blockBase += piece.Count;
        }
    }

    public int ControlEdgesBeforeBlock(int block) => Total.ControlEdges == 0 ? 0 : CountsBefore(block).ControlEdges;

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

    // SEQ name -> how many fields the body holds of it, and how many of them with \s; built at the first edit of a counted field (one walk of the records), then kept by Replace
    private Dictionary<string, (int All, int WithLevel)>? _sequenceUses;

    private void CountUse(Fields.WordFieldCount count, int delta)
    {
        if (count.Kind != Fields.WordFieldCount.CountKind.Sequence) return;
        _sequenceUses!.TryGetValue(count.Name, out var uses);
        _sequenceUses[count.Name] = (uses.All + delta, uses.WithLevel + (count.Level is null ? 0 : delta));
    }

    private void CountUses()
    {
        _sequenceUses = new Dictionary<string, (int, int)>(StringComparer.OrdinalIgnoreCase);
        foreach (var (_, count) in CountsFrom(0)) CountUse(count, 1);
    }

    /// <summary>Whether no field of SEQ <paramref name="name"/> has \s: a heading changes nothing for it, so the kept states may not know the last ones.</summary>
    public bool HasNoLevel(string name) => _sequenceUses is not null && (!_sequenceUses.TryGetValue(name, out var uses) || uses.WithLevel == 0);

    /// <summary>Whether SEQ <paramref name="name"/> (never AUTONUM or LISTNUM) is in no other field than the <paramref name="added"/> from <paramref name="at"/> on.</summary>
    public bool IsOnlyIn(int at, int added, string name)
        => _sequenceUses is not null && !Fields.WordFieldSequenceCounters.IsOwnName(name) && (!_sequenceUses.TryGetValue(name, out var uses) || uses.All == 0
           || uses.All <= added && CountsFrom(at).Take(added).Count(c => c.Count.Kind == Fields.WordFieldCount.CountKind.Sequence && string.Equals(c.Count.Name, name, StringComparison.OrdinalIgnoreCase)) == uses.All);

    private IEnumerable<Fields.WordFieldCount> CountsOf(Piece[] pieces) => pieces.SelectMany(piece => _buffers[piece.Buffer].Counts.GetRange(piece.FirstCount, piece.Sums.Counts)).Select(count => count.Count);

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
        return at < buffer.Sections.Count && buffer.Sections[at].Record == record ? SectionOf(node.Piece.Buffer, buffer.Sections[at]) : null;
    }

    /// <summary>Original sections (the buffer every edit session of the file shares) given another layout by this tree.</summary>
    private readonly Dictionary<int, WordDocumentSection> _ownOriginalLayouts = new();

    private SectionRecord SectionOf(int bufferIndex, SectionRecord section) =>
        bufferIndex == 1 && _ownOriginalLayouts.TryGetValue(section.Record, out WordDocumentSection own) ? section with { Layout = own } : section;

    /// <summary>The section ending at <paramref name="block"/> given another layout: what it takes from the section before it changed.</summary>
    public void SetSectionLayout(int block, WordDocumentSection layout)
    {
        var (node, remainder, _) = NodeAtBlock(block);
        RecordBuffer buffer = _buffers[node.Piece.Buffer];
        int record = node.Piece.Start + remainder, at = buffer.SectionsBefore(record);
        if (at >= buffer.Sections.Count || buffer.Sections[at].Record != record) throw new InvalidOperationException($"No section ends at block {block}.");
        if (node.Piece.Buffer == 1) _ownOriginalLayouts[record] = layout;
        else buffer.Sections[at] = buffer.Sections[at] with { Layout = layout };
        Version++;
    }

    /// <summary>Every section end in body order: its last block (the record's block plus its Over), layout and rules.</summary>
    public SectionRecord[] Sections()
    {
        var result = new List<SectionRecord>(Total.Sections);
        Walk(_root, Total.Sections, 0, static m => m.Sections, (piece, blockBase) =>
        {
            var source = _buffers[piece.Buffer].Sections;
            for (int i = piece.FirstSection; i < piece.FirstSection + piece.Sums.Sections; i++)
                result.Add(SectionOf(piece.Buffer, source[i]) with { Record = blockBase + source[i].Record - piece.Start + source[i].Over, Over = 0 });
        });
        return result.ToArray();
    }

    /// <summary>Every anchor in body order, as the index lists them (offsets from the byte lengths).</summary>
    public DocxIndexAnchor[] Anchors()
    {
        var places = new List<(int Block, int Buffer, int At)>(Total.Anchors);
        VisitAnchors((block, buffer, at) => places.Add((block, buffer, at)));
        return places.Select(place => ToAnchor(place.Block, place.Buffer, place.At)).ToArray();
    }

    private void VisitAnchors(Action<int, int, int> visit) =>
        Walk(_root, Total.Anchors, 0, static m => m.Anchors, (piece, blockBase) =>
        {
            List<AnchorRecord> source = _buffers[piece.Buffer].Anchors;
            for (int i = piece.FirstAnchor; i < piece.FirstAnchor + piece.Sums.Anchors; i++) visit(blockBase + source[i].Record - piece.Start, piece.Buffer, i);
        });

    private DocxIndexAnchor ToAnchor(int block, int buffer, int at)
    {
        AnchorFacts facts = FactsOf(buffer, _buffers[buffer].Anchors[at]);
        return new(block, OffsetOf(block), block > 0 ? OffsetOf(block - 1) : facts.FirstPreviousOffset, facts.PreviousBlockKind, facts.PreviousStyleId,
                   _listSpans is null ? facts.ListRun : _spans[buffer][at] is { IsUnread: false } span ? span.Run : null);
    }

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
    public void Replace(int first, int removed, NewBlocks blocks) => Replace(first, removed, blocks, null);

    private static readonly NewBlocks NoNewBlocks = new([], [], [], [], [], []);

    /// <param name="back">Records put back as the pieces that held them (nothing appended), in place of <paramref name="blocks"/>.</param>
    private void Replace(int first, int removed, NewBlocks blocks, TakenOut? back)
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
        var newControlEdges = blocks.ControlEdges?.ToList() ?? [];
        bool Outside(int block) => block < 0 || block >= added;
        if (newBookmarks.Any(b => Outside(b.Block)) || newIndexEntries.Any(e => Outside(e.Block)) || newSections.Any(x => Outside(x.Record)) || newOpenFields.Any(f => Outside(f.Block))
            || newCounts.Any(c => Outside(c.Block)) || newControlEdges.Any(e => Outside(e.Block)))
            throw new ArgumentException("A bookmark, index entry, section end, open field, counted field or content control's edge lies outside the new blocks.");
        if (newHeadings.Any(h => Outside(h.BlockIndex)) || newPages.Any(p => Outside(p.BlockIndex)) || newNotes.Any(n => Outside(n.Record))
            || newAnchors.Any(a => Outside(a.Block) || a.Block == 0))
            throw new ArgumentException("A heading, page break, note or anchor lies outside the new blocks (or an anchor on the first).");
        // the counted fields of the old and the new blocks: the numbers after them move only when both leave other counters
        if (back is not null) newCounts = CountsOf(HeldOf(back)!.Pieces).Select(count => (0, count)).ToList();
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
        }
        AnchorFacts? kept = removed > 0 && added > 0 ? AnchorFactsAtBlock(first) : null;
        if (kept is not null) newAnchors.Insert(0, (0, kept));

        ListSpanChange? listChange = BeginListSpanChange(first, removed, kept is not null || back is { StartsAtAnchor: true }, newAnchors.Count - (kept is null ? 0 : 1),
                                                         blocks.ListItems || back is { ListItems: true }, back);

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
            if (back is null) change.Counts.AddRange(newCounts.Select(c => (c.Block + start, c.Count)));      // body order as given
            foreach ((int block, bool isStart) in newControlEdges) change.AddControlEdge(block + start, isStart);       // body order as given
            foreach (var (block, facts) in newAnchors.OrderBy(a => a.Block)) change.Anchors.Add(new AnchorRecord(block + start, facts));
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
            if (back is not null)
            {
                // VS Code keeps the pieces of an undone delete's text nowhere (it inserts the text again); LibreOffice moves the nodes themselves back
                // (sw/source/core/undo/undobj.cxx SwUndoSaveContent::MoveFromUndoNds): so do the records, whose buffers only grow
                Node? next = SplitBefore(first);
                Node? at = null;
                foreach (Piece piece in HeldOf(back)!.Pieces)
                {
                    Piece now = CreatePiece(piece.Buffer, piece.Start, piece.Count);
                    at = at is not null ? RbInsertRight(at, now) : next is not null ? RbInsertLeft(next, now) : RbInsertRight(_root == _sentinel ? null : Righttest(_root), now);
                }
                FailAfterInsertForTest?.Invoke();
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
        // the deleted original records' own facts go (an undo that puts the records back brings them again: TakenOut.OwnFacts)
        if (_ownOriginalFacts.Count > 0)
            foreach (Piece piece in removedOriginal)
                for (int i = piece.FirstAnchor; i < piece.FirstAnchor + piece.Sums.Anchors; i++) _ownOriginalFacts.Remove(_buffers[1].Anchors[i].Record);
        if (back is not null)
        {
            HeldRecords held = HeldOf(back)!;
            foreach (Piece piece in held.Pieces) CountBookmarks(piece, 1);
            foreach (var (record, facts) in held.OwnFacts) _ownOriginalFacts[record] = facts;
        }
        ComputeTotal();
        if (countersNow is not null) _counterStates?.Replaced(firstCount, oldCounts, newCounts.Count, !countersBefore!.IsSameAs(countersNow, null, HasNoLevel));
        if (listChange is not null) EndListSpanChange(listChange, first, back is null ? added : back.Blocks, back is not null);
    }

    /// <summary>
    /// Records an edit takes out, as the pieces that hold them: its undo puts them back (<see cref="PutBack"/>) without reading a block. Only references
    /// (the buffers are this tree's and only grow), held by the tree for as long as the undo step holds this (<see cref="_taken"/>): an index made anew lets
    /// go of the old tree and of them, however many edits had cut the records into pieces.
    /// </summary>
    internal sealed class TakenOut(Piece[] pieces, int blocks)
    {
        public int Blocks { get; } = blocks;
        public long Bytes { get; } = pieces.Sum(piece => piece.Sums.Bytes);
        public int Notes { get; } = pieces.Sum(piece => piece.Sums.Notes);
        /// <summary>The numbered ones.</summary>
        public int Footnotes { get; } = pieces.Sum(piece => piece.Sums.Footnotes);
        public int Endnotes { get; } = pieces.Sum(piece => piece.Sums.Endnotes);
        /// <summary>Whether an anchor stood at the first of them (it stays when they go), and what an anchor right after the last knew of that one (null: none stood there).</summary>
        public bool StartsAtAnchor { get; init; }
        public (WordDocumentBlockKind Kind, string? StyleId)? LastBlock { get; init; }
        /// <summary>Whether one of them, or of the blocks that took their place, may be a list item.</summary>
        public bool ListItems { get; init; }
        public bool IsOf(DocxBlockRecordTree tree) => tree.HeldOf(this) is not null;
    }

    /// <summary>The pieces of a <see cref="TakenOut"/>, and the facts this tree held of its own for original anchors among them.</summary>
    private sealed record HeldRecords(Piece[] Pieces, List<(int Record, AnchorFacts Facts)> OwnFacts);

    /// <summary>Those of the steps still there: an entry goes with its step, all of them with the tree.</summary>
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<TakenOut, HeldRecords> _taken = new();

    private HeldRecords? HeldOf(TakenOut taken) => _taken.TryGetValue(taken, out HeldRecords? held) ? held : null;

    /// <summary>For tests: the pieces last taken out.</summary>
    internal static WeakReference? LastHeldForTest;

    /// <summary>The byte lengths of the first and the last block of <paramref name="taken"/>, records of this tree.</summary>
    public (long First, long Last) EndLengthsOf(TakenOut taken)
    {
        Piece[] pieces = HeldOf(taken)!.Pieces;
        Piece first = pieces[0], last = pieces[pieces.Length - 1];
        DocxRecordPrefix firsts = _buffers[first.Buffer].BytesBefore, lasts = _buffers[last.Buffer].BytesBefore;
        return (firsts[first.Start + 1] - firsts[first.Start], lasts[last.Start + last.Count] - lasts[last.Start + last.Count - 1]);
    }

    /// <summary>The records of blocks [<paramref name="first"/>, first + <paramref name="removed"/>) for <see cref="PutBack"/>, before an edit replaces them.</summary>
    public TakenOut Take(int first, int removed, bool listItems)
    {
        int end = first + removed;
        AnchorFacts? next = AnchorFactsAtBlock(end);
        var pieces = new List<Piece>();
        var own = new List<(int, AnchorFacts)>();
        var (node, remainder, _) = NodeAtBlock(first);
        for (int block = first - remainder; node != _sentinel && block < end; block += node.Piece.Count, node = node.Next(_sentinel))
        {
            Piece piece = node.Piece;
            int from = Math.Max(first, block) - block, to = Math.Min(end, block + piece.Count) - block;
            pieces.Add(from == 0 && to == piece.Count ? piece : CreatePiece(piece.Buffer, piece.Start + from, to - from));
            piece = pieces[pieces.Count - 1];
            if (piece.Buffer != 1 || _ownOriginalFacts.Count == 0) continue;
            for (int i = piece.FirstAnchor; i < piece.FirstAnchor + piece.Sums.Anchors; i++)
                if (_ownOriginalFacts.TryGetValue(_buffers[1].Anchors[i].Record, out AnchorFacts? facts)) own.Add((_buffers[1].Anchors[i].Record, facts));
        }
        var held = new HeldRecords(pieces.ToArray(), own);
        var taken = new TakenOut(held.Pieces, removed)
        {
            StartsAtAnchor = AnchorFactsAtBlock(first) is not null, LastBlock = next is null ? null : (next.PreviousBlockKind, next.PreviousStyleId), ListItems = listItems,
        };
        _taken.Add(taken, held);
        LastHeldForTest = new WeakReference(held.Pieces);
        return taken;
    }

    /// <summary>
    /// Blocks [<paramref name="first"/>, first + <paramref name="removed"/>) replaced by records taken out of there before; false (nothing changed) when they do not
    /// fit any more: the caller scans the blocks. The spans wholly among them come back with what they do to their lists; the one they start in and the one
    /// they end in are read again when something after them is asked for.
    /// </summary>
    public bool PutBack(int first, int removed, TakenOut taken)
    {
        if (!taken.IsOf(this) || taken.StartsAtAnchor != AnchorFactsAtBlock(first) is not null || AnchorsBefore(first + removed) != AnchorsBefore(first + 1)) return false;
        AnchorFacts? next = AnchorFactsAtBlock(first + removed), kept = AnchorFactsAtBlock(first);
        if (next is not null && taken.LastBlock is null) return false;
        Replace(first, removed, NoNewBlocks, taken);
        if (kept is not null) SetAnchorFacts(first, kept);
        if (next is not null) SetAnchorFacts(first + taken.Blocks, next with { PreviousBlockKind = taken.LastBlock!.Value.Kind, PreviousStyleId = taken.LastBlock.Value.StyleId });
        return true;
    }

    /// <summary>Whether nothing but the blocks themselves is counted or listed of blocks [<paramref name="first"/>, first + <paramref name="count"/>), no text of them, and no anchor stands at one or right after them.</summary>
    public bool AreBlank(int first, int count)
    {
        var (node, remainder, _) = NodeAtBlock(first);
        if (remainder + count < node.Piece.Count)
        {
            // all in one piece, the block after them too: the next of each kind from the first of them on is past them
            RecordBuffer b = _buffers[node.Piece.Buffer];
            int from = node.Piece.Start + remainder, to = from + count;
            return (b.AnchorsBefore(from) is var a && (a == b.Anchors.Count || b.Anchors[a].Record > to)) && (b.HeadingsBefore(from) is var h && (h == b.Headings.Count || b.Headings[h].BlockIndex >= to))
                && (b.PagesBefore(from) is var p && (p == b.Pages.Count || b.Pages[p].BlockIndex >= to)) && (b.NotesBefore(from) is var n && (n == b.Notes.Count || b.Notes[n].Record >= to))
                && (b.BookmarksBefore(from) is var m && (m == b.Bookmarks.Count || b.Bookmarks[m].Record >= to)) && (b.IndexEntriesBefore(from) is var x && (x == b.IndexEntries.Count || b.IndexEntries[x].Record >= to))
                && (b.SectionsBefore(from) is var s && (s == b.Sections.Count || b.Sections[s].Record >= to)) && (b.CountsBefore(from) is var c && (c == b.Counts.Count || b.Counts[c].Record >= to))
                && (b.ControlEdgesBefore(from) is var k && (k == b.ControlEdges.Count || b.ControlEdges[k].Record >= to));
        }
        Metrics before = CountsBefore(first), after = CountsBefore(first + count);
        // (their texts, which are not read here, are the caller's to know; the fields open over them stay so)
        return after with { Blocks = 0, Text = 0, Bytes = 0, OpenFields = 0 } == before with { Blocks = 0, Text = 0, Bytes = 0, OpenFields = 0 } && AnchorsBefore(first + count + 1) == after.Anchors;
    }

    /// <summary>What stands before some blocks: the text, and where they start; <paramref name="Length"/>: their bytes.</summary>
    internal readonly record struct SumsBefore(long Text, long Start, long Length);

    /// <summary><see cref="SplitBefore"/> where the text and bytes before <paramref name="block"/> are known: the buffer's own prefixes, for a file's read from its body, are not asked.</summary>
    private Node? SplitBefore(int block, long text, long bytes)
    {
        if (block >= BlockCountNow()) return null;
        var (node, remainder, before) = NodeAtBlock(block);
        if (remainder == 0) return node;
        Piece old = node.Piece, head = CountedPiece(old.Buffer, old.Start, remainder);
        Metrics of = head.Sums with { Text = text - before.Text, Bytes = bytes - before.Bytes };
        head = head with { Sums = of };
        // the rest begins where the head ends
        var tail = new Piece(old.Buffer, old.Start + remainder, old.Count - remainder, old.Sums.Minus(of), old.FirstHeading + of.Headings, old.FirstPage + of.Pages, old.FirstNote + of.Notes,
                             old.FirstAnchor + of.Anchors, old.FirstBookmark + of.Bookmarks, old.FirstIndexEntry + of.IndexEntries, old.FirstSection + of.Sections, old.FirstOpenField + of.OpenFields, old.FirstCount + of.Counts,
                             old.FirstControlEdge + of.ControlEdges);
        if (DocxWindowedDocument.VerifiesTreeBoundsForTest && (head != CreatePiece(head.Buffer, head.Start, head.Count) || tail != CreatePiece(tail.Buffer, tail.Start, tail.Count)))
            throw new InvalidOperationException($"The sums told before block {block} are not the records'.");
        node.Piece = head;
        UpdateTreeMetadata(node, head.Sums.Minus(old.Sums));
        return RbInsertRight(node, tail);
    }

    /// <summary>A piece ends before <paramref name="block"/> from here on, so that a <see cref="Replace"/> there asks for no text or bytes: those before it are told.</summary>
    public void CutBefore(int block, long text, long start) => SplitBefore(block, text, start - Origin);

    /// <summary>The records of <paramref name="blank"/> (<see cref="AreBlank"/>) go, in one walk; what comes back puts them there again. No other record changes.</summary>
    /// <param name="sums">What stands before each, when it is known.</param>
    /// <param name="factsOf">The kind and style of a block, by its place before they go: asked for where an anchor stands right after them.</param>
    public TakenOut TakeBlank(DocxReplacedRun.BlankOnes[] blank, SumsBefore[]? sums, Func<int, (WordDocumentBlockKind Kind, string? StyleId)> factsOf)
    {
        long goneBytes = Origin;
        int at = 0;
        var pieces = new List<Piece>(blank.Length);
        int gone = 0;
        foreach (DocxReplacedRun.BlankOnes these in blank)
        {
            int first = these.First - gone;
            Node node;
            if (sums is not null)
            {
                SumsBefore before = sums[at++];
                node = SplitBefore(first, before.Text, before.Start - goneBytes)!;
                SplitBefore(first + these.Count, before.Text, before.Start + before.Length - goneBytes);
                goneBytes += before.Length;
            }
            else
            {
                SplitBefore(first + these.Count);
                node = SplitBefore(first)!;
            }
            for (int left = these.Count; left > 0;)
            {
                Node next = node.Next(_sentinel);
                left -= node.Piece.Count;
                pieces.Add(node.Piece);
                RbDelete(node);
                node = next;
            }
            gone += these.Count;
        }
        Version++;
        ComputeTotal();
        gone = 0;
        foreach (DocxReplacedRun.BlankOnes these in blank)
        {
            if (these.ListItems) ListItemsChangedIn(these.First - gone - 1);
            FollowsNow(these.First - gone, these.First - 1, factsOf);
            gone += these.Count;
        }
        var held = new HeldRecords(pieces.ToArray(), []);
        var taken = new TakenOut(held.Pieces, gone);
        _taken.Add(taken, held);
        return taken;
    }

    /// <summary>The records <see cref="TakeBlank"/> took out, back where they were.</summary>
    public void PutBackBlank(DocxReplacedRun.BlankOnes[] blank, TakenOut taken, Func<int, (WordDocumentBlockKind Kind, string? StyleId)> factsOf)
    {
        Piece[] pieces = HeldOf(taken)!.Pieces;
        int piece = 0;
        foreach (DocxReplacedRun.BlankOnes these in blank)
        {
            Node? next = SplitBefore(these.First);
            for (int left = these.Count; left > 0; piece++)
            {
                left -= pieces[piece].Count;
                if (next is not null) RbInsertLeft(next, pieces[piece]); else RbInsertRight(Righttest(_root), pieces[piece]);
            }
        }
        Version++;
        ComputeTotal();
        foreach (DocxReplacedRun.BlankOnes these in blank)
        {
            if (these.ListItems) ListItemsChangedIn(these.First - 1);
            FollowsNow(these.First + these.Count, these.First + these.Count - 1, factsOf);
        }
    }

    /// <summary>The block before <paramref name="block"/> is another now (<paramref name="before"/>, as <paramref name="factsOf"/> counts them): an anchor there tells of it. (One stands there where another change put it.)</summary>
    private void FollowsNow(int block, int before, Func<int, (WordDocumentBlockKind Kind, string? StyleId)> factsOf)
    {
        if (block >= BlockCount || AnchorFactsAtBlock(block) is not { } facts) return;
        (WordDocumentBlockKind kind, string? styleId) = factsOf(before);
        SetAnchorFacts(block, facts with { PreviousBlockKind = kind, PreviousStyleId = styleId });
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
        var grown = new List<(Node Node, long Text, long Bytes)>();
        int at = 0, heading = 0, page = 0, blockBase = 0, sign = isUndone ? -1 : 1;
        for (Node node = _root == _sentinel ? _sentinel : Leftest(_root); node != _sentinel; node = node.Next(_sentinel))
        {
            Piece piece = node.Piece;
            int end = blockBase + piece.Count, toRecord = piece.Start - blockBase;
            RecordBuffer buffer = _buffers[piece.Buffer];
            long moreBytes = 0, moreText = 0;
            for (; at < blocks.Length && blocks[at] < end; at++)
            {
                moreBytes += sign * changes.ByteDeltas[at];
                moreText += sign * changes.TextDeltas[at];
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
            grown.Add((node, moreText, moreBytes));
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
        // by what the texts grew: nothing is read again of the buffers
        foreach ((Node node, long text, long more) in grown)
            if (text != 0 || more != 0) node.Piece = node.Piece with { Sums = node.Piece.Sums with { Text = node.Piece.Sums.Text + text, Bytes = node.Piece.Sums.Bytes + more } };
        SumPiecesAgain(_root);
        ComputeTotal();
    }

    /// <summary>
    /// One block's text and bytes grew, nothing else of it changed but how many of its saved page breaks stand before all its text (<paramref name="pagesAtStart"/> more
    /// than before: they are its first ones, and only those that change are put). The record last put into the change buffer grows where it stands (VS Code pieceTreeBase.ts <c>appendToNode</c>: typing on grows the last piece, and
    /// <c>updateTreeMetadata</c> the sums above it); any other is copied there first, with its notes, bookmarks, index entries and page breaks.
    /// </summary>
    public void ChangeBlock(int block, int textDelta, long byteDelta, int pagesAtStart)
    {
        if (block < 0 || block >= BlockCount) throw new ArgumentOutOfRangeException(nameof(block));
        var (node, remainder, _) = NodeAtBlock(block);
        Piece piece = node.Piece;
        RecordBuffer buffer = _buffers[piece.Buffer];
        int record = piece.Start + remainder, firstPage = buffer.PagesBefore(record), endPage = buffer.PagesBefore(record + 1);
        (int from, int to) = PagesToPut(buffer, record, pagesAtStart) ?? throw new InvalidOperationException($"Block {block} has no {pagesAtStart} more page breaks before its text.");
        if (piece.Buffer == 0 && record == buffer.Count - 1)
        {
            // (no records taken out hold it: what takes a block out puts one in after it)
            buffer.TextBefore.GrowLast(textDelta);
            buffer.BytesBefore.GrowLast(byteDelta);
            for (int page = from; page < to; page++) buffer.Pages[page] = buffer.Pages[page] with { IsAtBlockStart = pagesAtStart > 0 };
            var grown = new Metrics(0, textDelta, byteDelta, 0, 0, 0, 0, 0, 0);
            node.Piece = piece with { Sums = piece.Sums.Plus(grown) };
            UpdateTreeMetadata(node, grown);
            Version++;
            ComputeTotal();
            return;
        }
        Replace(block, 1, new NewBlocks([checked((int)(buffer.TextBefore[record + 1] - buffer.TextBefore[record] + textDelta))], [buffer.BytesBefore[record + 1] - buffer.BytesBefore[record] + byteDelta],
            Items(buffer.Headings, buffer.HeadingsBefore, heading => heading with { BlockIndex = 0 }),
            Enumerable.Range(firstPage, endPage - firstPage).Select(page => buffer.Pages[page] with { BlockIndex = 0, IsAtBlockStart = page >= from && page < to ? pagesAtStart > 0 : buffer.Pages[page].IsAtBlockStart }).ToArray(),
            Items(buffer.Notes, buffer.NotesBefore, note => note with { Record = 0 }), [],
            Items(buffer.Bookmarks, buffer.BookmarksBefore, bookmark => (0, bookmark.Name)), Items(buffer.IndexEntries, buffer.IndexEntriesBefore, entry => (0, entry.Code)),
            Items(buffer.Sections, buffer.SectionsBefore, section => section with { Record = 0 }), Items(buffer.OpenFields, buffer.OpenFieldsBefore, field => (0, field.Stack)),
            Counts: Items(buffer.Counts, buffer.CountsBefore, count => (0, count.Count)), ControlEdges: Items(buffer.ControlEdges, buffer.ControlEdgesBefore, edge => (0, edge.IsStart))));

        TItem[] Items<TSource, TItem>(List<TSource> source, Func<int, int> before, Func<TSource, TItem> select)
        {
            int first = before(record), count = before(record + 1) - first;
            return count == 0 ? [] : source.GetRange(first, count).Select(select).ToArray();
        }
    }

    /// <summary>Whether <see cref="ChangeBlock"/> can put these: asked before the body changes, which its index must then follow.</summary>
    public bool CanChangeBlock(int block, int pagesAtStart)
    {
        if (block < 0 || block >= BlockCount) return false;
        var (node, remainder, _) = NodeAtBlock(block);
        return PagesToPut(_buffers[node.Piece.Buffer], node.Piece.Start + remainder, pagesAtStart) is not null;
    }

    /// <summary>The page breaks of a record that stand before all its text now, or no more; null: it has not that many.</summary>
    private static (int From, int To)? PagesToPut(RecordBuffer buffer, int record, int pagesAtStart)
    {
        if (pagesAtStart == 0) return (0, 0);
        int first = buffer.PagesBefore(record), end = buffer.PagesBefore(record + 1), low = first, high = end;
        while (low < high) { int middle = (low + high) >>> 1; if (buffer.Pages[middle].IsAtBlockStart) low = middle + 1; else high = middle; }
        (int from, int to) = pagesAtStart > 0 ? (low, low + pagesAtStart) : (low + pagesAtStart, low);
        return from < first || to > end ? null : (from, to);
    }

    /// <summary>The sums of every left subtree from the pieces' own; returns the subtree's.</summary>
    private Metrics SumPiecesAgain(Node node)
    {
        if (node == _sentinel) return default;
        node.LeftMetrics = SumPiecesAgain(node.Left);
        return node.LeftMetrics.Plus(node.Piece.Sums).Plus(SumPiecesAgain(node.Right));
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

    #region list spans

    // The order of the anchors' spans with what each does to the lists (DocxListSpans), made from the anchors' facts at the first need and kept by every
    // change from then on. Per buffer, beside its Anchors: an anchor's span (null: no anchor of the tree reads it yet).
    private DocxListSpans? _listSpans;
    private readonly List<DocxListSpans.Span?>[] _spans = [[], []];

    /// <summary>What the anchors' spans do to the lists (from the anchors' facts once, O(anchors)).</summary>
    private DocxListSpans ListSpans
    {
        get
        {
            if (_listSpans is { } made) return made;
            var spans = new DocxListSpans();
            GrowSpans();
            DocxListSpans.Span? last = null;
            VisitAnchors((_, buffer, at) => _spans[buffer][at] = last = spans.Add(last, FactsOf(buffer, _buffers[buffer].Anchors[at]).ListRun));
            return _listSpans = spans;
        }
    }

    private void GrowSpans()
    {
        for (int buffer = 0; buffer < _buffers.Length; buffer++)
            while (_spans[buffer].Count < _buffers[buffer].Anchors.Count) _spans[buffer].Add(null);
    }

    private DocxListSpans.Span SpanOf(int ordinal)
    {
        _ = ListSpans;
        var (_, buffer, at) = PlaceOfAnchor(ordinal);
        return _spans[buffer][at]!;
    }

    /// <summary>What stands before anchor <paramref name="ordinal"/> in the lists; the spans before it are read first (<see cref="FirstUnreadListSpan"/>).</summary>
    public DocxHtml.IDocxListStart ListStartOf(int ordinal) => ListSpans.StartOf(SpanOf(ordinal));

    /// <summary>The first anchor before <paramref name="ordinal"/> (null: of all) whose span an edit changed and nobody read since; null: none.</summary>
    public int? FirstUnreadListSpan(int? ordinal) =>
        (ordinal is { } before ? ListSpans.FirstUnreadBefore(SpanOf(before)) : ListSpans.FirstUnread) is { } unread ? OrdinalOf(unread) : null;

    /// <summary>The first anchor after <paramref name="ordinal"/> by whose span's end every one of <paramref name="levels"/> of a list got a number of its own; null: none.</summary>
    public int? FirstListSpanSetting(int ordinal, int listId, int levels) =>
        ListSpans.FirstSetting(SpanOf(ordinal), listId, levels) is { } found ? OrdinalOf(found) : null;

    private int OrdinalOf(DocxListSpans.Span span)
    {
        int low = 0, high = Total.Anchors - 1;
        while (low < high)
        {
            int middle = (low + high) >>> 1;
            if (SpanOf(middle).Order < span.Order) low = middle + 1; else high = middle;
        }
        return low;
    }

    /// <summary>What the span of anchor <paramref name="ordinal"/>, read again, does to the lists. No version change: the records stay as they were.</summary>
    public void SetListRun(int ordinal, byte[] run) => ListSpans.SetRun(SpanOf(ordinal), run);

    /// <summary>Block <paramref name="block"/> counts otherwise now: its span is read again when something after it is asked for.</summary>
    public void ListItemsChangedIn(int block)
    {
        if (AnchorsBefore(block + 1) is var spans and > 0) ListSpans.SetUnread(SpanOf(spans - 1));
    }

    /// <summary>The spans a <see cref="Replace"/> changes: the one it starts in (null: before the first anchor), those that start in the blocks it takes out.</summary>
    private sealed record ListSpanChange(DocxListSpans.Span? At, List<DocxListSpans.Span> TakenOut, bool KeepsFirst, bool ListItems);

    /// <summary>Before the records change; null when no list item and no anchor comes or goes: every span does to the lists what it did.</summary>
    private ListSpanChange? BeginListSpanChange(int first, int removed, bool keepsFirst, int newAnchors, bool listItems, TakenOut? back)
    {
        int from = AnchorsBefore(keepsFirst ? first + 1 : first), end = AnchorsBefore(first + removed);
        if (Total.Anchors == 0 && newAnchors == 0) return null;
        bool comesBack = back is not null && HeldOf(back)!.Pieces.Sum(piece => piece.Sums.Anchors) > (keepsFirst ? 1 : 0);
        // the anchor that stays at the first block gets a new record: its span goes over to it
        if (!listItems && end <= from && newAnchors == 0 && !comesBack && !(keepsFirst && _listSpans is not null)) return null;
        _ = ListSpans;
        var taken = new List<DocxListSpans.Span>();
        for (int i = from; i < end; i++) taken.Add(SpanOf(i));
        return new ListSpanChange(from > 0 ? SpanOf(from - 1) : null, taken, keepsFirst, listItems);
    }

    /// <summary>
    /// After blocks [<paramref name="first"/>, first + <paramref name="count"/>) came in. Without list items among the blocks that went or came, the span the
    /// change starts in does what it and the spans taken out did, one after the other (<see cref="DocxListRun.Compose"/>); with new spans that is to be split
    /// between it and the last of them, which only reading tells. Two spans at most are left to read, whatever the size of the change.
    /// </summary>
    private void EndListSpanChange(ListSpanChange change, int first, int count, bool isBack)
    {
        DocxListSpans spans = _listSpans!;
        GrowSpans();
        DocxListSpans.Span? at = change.At;
        bool unread = change.ListItems || at is { IsUnread: true } || change.TakenOut.Exists(span => span.IsUnread);
        byte[] run = at?.Run ?? DocxListRun.Empty;
        foreach (DocxListSpans.Span span in change.TakenOut)
        {
            if (!unread) run = DocxListRun.Compose(run, span.Run);
            spans.Remove(span);
        }
        if (change.KeepsFirst && AnchorPlaceAtBlock(first) is { } kept) _spans[kept.Buffer][kept.At] = at;
        int from = AnchorsBefore(change.KeepsFirst ? first + 1 : first), end = AnchorsBefore(first + count);
        DocxListSpans.Span? last = at;
        for (int i = from; i < end; i++)
        {
            var (_, buffer, place) = PlaceOfAnchor(i);
            if (isBack && _spans[buffer][place] is { } held) spans.PutBack(held, last);
            else held = spans.Add(last, FactsOf(buffer, _buffers[buffer].Anchors[place]).ListRun);
            _spans[buffer][place] = last = held;
        }
        unread |= end > from && run.Length > 0;
        if (at is not null) { if (unread) spans.SetUnread(at); else spans.SetRun(at, run); }
        if (end > from && unread) spans.SetUnread(last!);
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
        return error ?? CheckListSpans();
    }

    private string? CheckListSpans()
    {
        if (_listSpans is not { } spans) return null;
        string? error = null;
        DocxListSpans.Span? last = null;
        VisitAnchors((block, buffer, at) =>
        {
            DocxListSpans.Span? span = _spans[buffer][at];
            if (span is not { IsLinked: true } || !ReferenceEquals(span.Previous, last)) error ??= $"the list span of the anchor at block {block}";
            last = span;
        });
        return error ?? (last?.Next is not null ? "a list span without an anchor" : spans.Check());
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
