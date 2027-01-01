using System.Xml;
using System.Net;
using System.Text;
using System.Xml.Linq;

namespace FastDocView.Odt;

/// <summary>
/// Streaming byte-level scan of an OpenDocument text body — content.xml of a package, or a whole
/// .fodt. No DOM: it tracks the element stack and records, per block, the byte range of the
/// element to render (a text:p / text:h — lists are flattened to one block per list paragraph —
/// or a whole table:table), its list depth and label (counted here with <see cref="OdtListNumbering"/>),
/// heading level + text, the note references inside it with their bodies' byte ranges, and a rough
/// text length. Before office:body it captures the root open tag (namespace declarations) and the
/// office:font-face-decls / office:styles / office:automatic-styles sections, which are handed to
/// the style cascade as they close and stored in the index. Fed in arbitrary chunks; text and tags
/// are skipped with vectorised span searches; a tag that lies whole inside a chunk is processed
/// in place, one crossing a chunk edge is assembled in a small buffer.
/// </summary>
internal sealed class OdtBodyBlockScanner
{
    private enum Frame : byte
    {
        Root, Skip, Capture, Body, Text, Transparent, Index, List, ListItem,
        Block, Inner, InnerNoText, Note, NoteCitation, NoteBody,
    }

    private enum Name : byte
    {
        Other, Paragraph, Heading, Table, List, ListItem, ListHeader, Section, SectionSource, IndexBody, IndexElement,
        SoftPageBreak, TrackedChanges, NumberedParagraph, Note, NoteCitation, NoteBody, OfficeBody, OfficeText,
        FontFaceDecls, Styles, AutomaticStyles, BinaryData, Annotation, Bookmark, Drawing,
        SequenceDecl, UserFieldDecl, Sequence, VariableSet,
    }

    /// <summary>
    /// Drawing objects that may stand between paragraphs (page-anchored frames and shapes: LibreOffice writes them as children of
    /// office:text, ODF 1.3 part 3 3.4 / 10.3): each is a block of its own, drawn where it stands in the flow (no page here).
    /// </summary>
    internal static readonly string[] BodyDrawingNames = ["draw:frame", "draw:custom-shape", "draw:rect", "draw:ellipse", "draw:circle", "draw:line", "draw:polygon", "draw:polyline", "draw:path", "draw:connector", "draw:measure", "draw:caption", "draw:regular-polygon", "draw:g", "draw:a", "draw:control"];

    private const int MaxTagBytes = 1 << 20;
    private const int MaxHeadingTextBytes = 600;
    private const int MaxCitationBytes = 64;
    private const long MaxCaptureBytes = 64L << 20;

    private readonly OdtStyleCascade _styles;
    private readonly OdtListNumbering _numbering;
    private readonly List<Frame> _frames = new();
    private (byte[] name, Name kind)[][] _namesByLength;      // the names of interest, bucketed by byte length

    // tokenizer state
    private enum State { Text, TagOpen, Tag, Comment, Declaration, ProcessingInstruction, CData }
    private State _state = State.Text;
    private long _offset;                       // absolute offset of the current chunk's first byte
    private long _tagStartOffset;
    private readonly MemoryStream _partialTag = new();
    private byte _quote;
    private int _markerMatched;
    private byte[] _chunk = [];
    private int _chunkCount;

    // capture of style sections (before the body)
    private MemoryStream? _capture;
    private byte[]? _captureCloseTag;
    private byte[] _captureTail = [];              // SkipToCaptureEnd: the last bytes of a chunk skipped whole              // "</office:styles" while a section is captured (SkipToCaptureEnd)
    private long _capturedUpTo;

    // block state
    private int _currentBlock = -1;
    private int _headingLevel;
    private readonly MemoryStream _headingText = new();
    private WordDocumentNoteKind _noteKind;
    private readonly MemoryStream _citationText = new();
    private string? _citationLabel;
    private long _noteBodyStart, _noteBodyEnd;
    private readonly int[] _noteCounts = new int[2];
    private int _footnotesBeforeChapter;          // footnotes counted before the current outline-level-1 heading (start-numbering-at="chapter")

    // fields: sequence / variable / user-field values (OdtFieldState), recorded at each block start
    private OdtFieldState _fieldState = OdtFieldState.Empty;
    private string? _pendingStringVariable;       // a string text:variable-set whose text is being read
    private int _pendingStringVariableDepth;
    private readonly MemoryStream _pendingStringVariableText = new();     // raw bytes: decoded once (an entity or a character may cross a chunk)

    /// <summary>Prefixes of the reference targets kept in <see cref="BookmarkNames"/> besides bookmarks: a sequence's text:ref-name and a note's text:id (no XML name holds U+0001).</summary>
    public const string SequenceTargetPrefix = "\u0001s:", NoteTargetPrefix = "\u0001n:";
    /// <summary>The field values at each block's start (after a heading's chapter restart) - shared snapshots, not copies.</summary>
    public List<OdtFieldState> BlockFieldStates { get; } = new();

    public string RootOpenTag { get; private set; } = "";
    public List<long> BlockStartOffsets { get; } = new();
    public List<long> BlockEndOffsets { get; } = new();
    public List<WordDocumentBlockKind> BlockKinds { get; } = new();
    public List<int> BlockTextLengths { get; } = new();
    public List<byte> BlockListLevels { get; } = new();          // 255 = not a list paragraph
    public List<int> BlockStyleIds { get; } = new();             // of StyleNames, a paragraph's; -1 = none
    public List<string> StyleNames { get; } = new();
    /// <summary>The blocks with an edge of a text:section or an index between them and the next one, ascending, each once.</summary>
    public List<int> BlocksBeforeSectionEdge { get; } = new();
    private readonly Dictionary<string, int> _styleIds = new(StringComparer.Ordinal);
    public List<int> BlockListLabelIds { get; } = new();         // -1 = no label
    public List<string> ListLabels { get; } = new();
    public List<string> ListLabelLayouts { get; } = new();       // per label: its level geometry (OdtListStyle.Level.Layout)
    public List<WordDocumentHeading> Headings { get; } = new();
    public List<OdtNoteReference> NoteReferences { get; } = new();
    /// <summary>Bookmarks and reference marks (text:bookmark / -start, text:reference-mark / -start: text:name) and the block each is in.</summary>
    public List<string> BookmarkNames { get; } = new();
    public List<int> BookmarkBlocks { get; } = new();
    /// <summary>The blocks holding a drawing object with an id (a shape a connector may be glued to), ascending, each once.</summary>
    public List<int> ConnectedShapeBlocks { get; } = new();
    /// <summary>
    /// Sections in block order (the first starts at block 0): a master page named by a block's style starts one on a new page
    /// (with style:page-number its page number restart); a text:section with its own columns, direction or indents starts a
    /// continuous one at its first block and the layout around it comes back, continuous, at the block after it. Only changes
    /// are listed (see <see cref="NoteBlockStart"/>).
    /// </summary>
    public List<WordDocumentSection> SectionStarts { get; } = new();

    /// <summary>
    /// The page starts LibreOffice saved (text:soft-page-break, ODF 1.3 part 3 5.6), in body order: one between blocks marks the
    /// next block's start, one inside a paragraph or a table (before a row, or in a split row's cell) marks that block. Each page's
    /// zero-based number counts the soft breaks and the hard page starts before it - LibreOffice writes no soft break on a page a
    /// hard break started (sw softpagebreak.cxx:41-42 not on the first page, :93 not after a page break attribute; flowfrm.cxx:1304-1351
    /// IsPageBreak: break-before page, the previous block's break-after page, or a page description = a master page).
    /// </summary>
    public List<WordDocumentPageAnchor> PageAnchors { get; } = new();
    public bool IsBodyComplete { get; private set; }

    /// <summary>
    /// An end tag that does not close the element open at that point (a mismatched or misnested end tag: XML 1.0 3 "Element
    /// Type Match", a fatal error). The scan stops there, as the XML parsers do at their first fatal error (LibreOffice's fast
    /// parser, sax/source/fastparser/fastparser.cxx parseStream: the error ends the import, the elements delivered before it
    /// stay); the index keeps the complete blocks before it (<see cref="KeepCompleteBlocks"/>). Only end tags of elements
    /// opened during this scan are checked (a span rescan seeded at an anchor does not know the names of the frames it starts in).
    /// </summary>
    public bool IsMalformed { get; private set; }

    /// <summary>True once office:text has opened: a body that then breaks off still has a place for the "could not be read" rest.</summary>
    public bool HasTextBodyStarted { get; private set; }

    private readonly List<int> _openNames = new();   // per frame: the hash of its element's qualified name (0 = unknown, a seeded frame)
    private int _tagNameHash;

    /// <summary>
    /// A body that ends before its closing tag (a truncated or malformed content.xml): keeps the blocks that
    /// were complete, the way a .docx part keeps what precedes its first error, and drops a block left open
    /// at the end with its headings and note references (every list keeps nothing past them). False when no block was complete.
    /// </summary>
    public bool KeepCompleteBlocks()
    {
        int complete = BlockEndOffsets.Count;
        while (complete > 0 && BlockEndOffsets[complete - 1] < 0) complete--;
        _languageLabel = null;        // its paragraph never closed: dropped below
        int extra = BlockEndOffsets.Count - complete;
        if (extra > 0)
        {
            // Labels are appended in block order: the dropped blocks' labels are the tail of ListLabels.
            int firstDroppedLabel = BlockListLabelIds.Skip(complete).Where(id => id >= 0).DefaultIfEmpty(ListLabels.Count).Min();
            ListLabels.RemoveRange(firstDroppedLabel, ListLabels.Count - firstDroppedLabel);
            ListLabelLayouts.RemoveRange(firstDroppedLabel, ListLabelLayouts.Count - firstDroppedLabel);
            BlockStartOffsets.RemoveRange(complete, extra);
            BlockEndOffsets.RemoveRange(complete, extra);
            BlockKinds.RemoveRange(complete, extra);
            BlockTextLengths.RemoveRange(complete, extra);
            BlockListLevels.RemoveRange(complete, extra);
            BlockStyleIds.RemoveRange(complete, extra);
            BlockListLabelIds.RemoveRange(complete, extra);
            BlockFieldStates.RemoveRange(complete, extra);
            Headings.RemoveAll(heading => heading.BlockIndex >= complete);
            NoteReferences.RemoveAll(reference => reference.BlockIndex >= complete);
            int keptBookmarks = BookmarkBlocks.FindIndex(block => block >= complete);
            if (keptBookmarks >= 0) { BookmarkNames.RemoveRange(keptBookmarks, BookmarkNames.Count - keptBookmarks); BookmarkBlocks.RemoveRange(keptBookmarks, BookmarkBlocks.Count - keptBookmarks); }
            ConnectedShapeBlocks.RemoveAll(block => block >= complete);
            BlocksBeforeSectionEdge.RemoveAll(block => block >= complete);
            SectionStarts.RemoveAll(section => section.FirstBlockIndex >= complete && section.FirstBlockIndex > 0);
            PageAnchors.RemoveAll(anchor => anchor.BlockIndex >= complete);
        }
        return complete > 0;
    }

    /// <summary>Block-level elements skipped because no rule handles them (element name → count) — for the audit.</summary>
    public Dictionary<string, int> SkippedBlockElements { get; } = new(StringComparer.Ordinal);

    /// <summary>
    /// Raised when a block's start tag is met, before its label is counted and before it is recorded: the block's index (the
    /// one about to be added) and its start offset. The compact index captures <see cref="ExportScanState"/> here.
    /// </summary>
    public event Action<int, long>? BlockStarting;

    /// <summary>The list styles that labelled a paragraph so far (see <see cref="OdtListNumbering.UsedListStyles"/>).</summary>
    public Dictionary<string, OdtListStyle> UsedListStyles => _numbering.UsedListStyles;

    /// <summary>
    /// What a rescan needs to continue from a block's start tag: the element frames open around it (bottom first) and
    /// the list-numbering state (<see cref="OdtListNumbering.ExportState"/>). Captured at <see cref="BlockStarting"/>,
    /// when the tokenizer is between tags; everything else (notes, headings, sections, bookmarks) is index-time data
    /// the rescan does not reproduce.
    /// </summary>
    public byte[] ExportScanState()
    {
        byte[] numbering = _numbering.ExportState();
        var bytes = new List<byte>(_frames.Count + numbering.Length + 8);
        IndexBinaryArrays.AppendVarint(bytes, (uint)_frames.Count);
        foreach (Frame frame in _frames) bytes.Add((byte)frame);
        var fields = new List<byte>();
        if (!_fieldState.IsEmpty) _fieldState.Write(fields);
        IndexBinaryArrays.AppendVarint(bytes, (uint)fields.Count);
        bytes.AddRange(fields);
        bytes.AddRange(numbering);
        return bytes.ToArray();
    }

    /// <summary>The frames + field values part of a scan state (what <see cref="DeltaScanState"/> keeps whole) and its numbering part.</summary>
    private static (byte[] frames, byte[] numbering) SplitScanState(byte[] state)
    {
        if (state.Length == 0) return ([], []);
        int position = 0;
        int count = (int)IndexBinaryArrays.ReadVarint(state, ref position);
        if (count < 0 || count > state.Length - position) throw new InvalidDataException("OpenDocument index: scan state damaged.");
        position += count;
        int fieldBytes = (int)IndexBinaryArrays.ReadVarint(state, ref position);
        if (fieldBytes < 0 || fieldBytes > state.Length - position) throw new InvalidDataException("OpenDocument index: scan state damaged.");
        position += fieldBytes;
        var frames = new byte[position];
        Buffer.BlockCopy(state, 0, frames, 0, frames.Length);
        var numbering = new byte[state.Length - frames.Length];
        Buffer.BlockCopy(state, frames.Length, numbering, 0, numbering.Length);
        return (frames, numbering);
    }

    /// <summary><paramref name="current"/> as a delta from <paramref name="previous"/>: the frames whole, the numbering as <see cref="OdtListNumbering.DeltaState"/>.</summary>
    public static byte[] DeltaScanState(byte[] previous, byte[] current)
    {
        (byte[] frames, byte[] numbering) = SplitScanState(current);
        (_, byte[] previousNumbering) = SplitScanState(previous);
        return frames.Concat(OdtListNumbering.DeltaState(previousNumbering, numbering)).ToArray();
    }

    public static byte[] ApplyScanStateDelta(byte[] previous, byte[] delta)
    {
        (byte[] frames, byte[] numberingDelta) = SplitScanState(delta);
        (_, byte[] previousNumbering) = SplitScanState(previous);
        return frames.Concat(OdtListNumbering.ApplyDelta(previousNumbering, numberingDelta)).ToArray();
    }

    /// <summary>
    /// Seats a fresh scanner at a block's start tag in the body (a span anchor of the compact index): the root open
    /// tag (element names are classified by its prefixes), the absolute offset the next fed byte has, and the frames +
    /// numbering state captured there. Blocks found from here on are numbered from 0 (span-local).
    /// </summary>
    public void SeedAt(string rootOpenTag, long offset, byte[] scanState)
    {
        RootOpenTag = rootOpenTag;
        _namesByLength = BuildNames(rootOpenTag);
        _offset = offset;
        _state = State.Text;
        _frames.Clear();
        _openNames.Clear();
        (byte[] frames, byte[] numbering) = SplitScanState(scanState);
        int position = 0;
        int count = frames.Length == 0 ? 0 : (int)IndexBinaryArrays.ReadVarint(frames, ref position);
        for (int i = 0; i < count; i++)
        {
            byte frame = frames[position++];
            if (frame > (byte)Frame.NoteBody) throw new InvalidDataException("OpenDocument index: scan state damaged.");
            _frames.Add((Frame)frame);
            _openNames.Add(0);
        }
        _fieldState = OdtFieldState.Empty;
        _pendingStringVariable = null;
        if (frames.Length > 0)
        {
            int fieldBytes = (int)IndexBinaryArrays.ReadVarint(frames, ref position);
            _fieldState = OdtFieldState.Read(frames.AsSpan(position, fieldBytes).ToArray());
        }
        _numbering.ImportState(numbering);
    }

    public OdtBodyBlockScanner(OdtStyleCascade styles)
    {
        _styles = styles;
        _numbering = new OdtListNumbering(styles);
        _namesByLength = BuildNames(null);
    }

    // ── tokenizer ─────────────────────────────────────────────────────────────────────

    public void Feed(byte[] chunk, int count)
    {
        _chunk = chunk;
        _chunkCount = count;
        var span = new ReadOnlySpan<byte>(chunk, 0, count);
        int position = 0;
        while (position < count && !IsMalformed)
        {
            switch (_state)
            {
                case State.Text:
                {
                    if (_captureCloseTag is not null && Top == Frame.Capture && SkipToCaptureEnd(span, ref position)) break;
                    int next = span.Slice(position).IndexOf((byte)'<');
                    int textLength = next < 0 ? count - position : next;
                    if (textLength > 0) OnText(span.Slice(position, textLength));
                    position += textLength;
                    if (next < 0) break;
                    _tagStartOffset = _offset + position;
                    int whole = WholeTagLength(span.Slice(position));
                    if (whole > 0)
                    {
                        OnTag(span.Slice(position, whole), _offset + position + whole);
                        position += whole;
                        break;
                    }
                    // the tag crosses the chunk edge, or is a comment / PI / CDATA
                    ReadOnlySpan<byte> rest = span.Slice(position);
                    if (rest.Length >= 2 && rest[1] == (byte)'!') { _state = State.Comment; _markerMatched = -1; position += 2; break; }
                    if (rest.Length >= 2 && rest[1] == (byte)'?') { _state = State.ProcessingInstruction; _markerMatched = 0; position += 2; break; }
                    if (rest.Length == 1) { _state = State.TagOpen; position++; break; }     // '<' is the chunk's last byte: the next byte decides
                    _partialTag.SetLength(0);
                    _quote = 0;
                    _state = State.Tag;
                    break;
                }

                case State.TagOpen:
                {
                    byte b = span[position];
                    if (b == (byte)'!') { _state = State.Comment; _markerMatched = -1; position++; break; }
                    if (b == (byte)'?') { _state = State.ProcessingInstruction; _markerMatched = 0; position++; break; }
                    _partialTag.SetLength(0);
                    _partialTag.WriteByte((byte)'<');
                    _quote = 0;
                    _state = State.Tag;
                    break;
                }

                case State.Declaration:
                {
                    // "<!DOCTYPE …>" and other declarations end at '>' (no internal subsets in ODF)
                    int close = span.Slice(position).IndexOf((byte)'>');
                    if (close < 0) { position = count; break; }
                    position += close + 1;
                    _state = State.Text;
                    break;
                }

                case State.Tag:
                {
                    // assemble the tag until a '>' outside quotes
                    int start = position;
                    while (position < count)
                    {
                        byte b = span[position++];
                        if (_quote != 0) { if (b == _quote) _quote = 0; }
                        else if (b is (byte)'"' or (byte)'\'') _quote = b;
                        else if (b == (byte)'>')
                        {
                            AppendPartial(chunk, start, position - start);
                            byte[] tag = _partialTag.ToArray();
                            _state = State.Text;
                            if (tag.Length >= 2 && tag[1] == (byte)'!') { }                                                // a short comment / declaration ended
                            else if (tag.Length >= 2 && tag[1] == (byte)'?') { }                                           // short PI ended
                            else OnTag(tag, _offset + position);
                            start = -1;
                            break;
                        }
                    }
                    if (start >= 0) AppendPartial(chunk, start, position - start);
                    break;
                }

                case State.Comment:
                {
                    // entered after "<!": "[" starts CDATA; a comment ends at "-->"
                    byte b = span[position++];
                    if (_markerMatched == -1)
                    {
                        if (b == (byte)'[') { _state = State.CData; _markerMatched = 0; break; }
                        if (b != (byte)'-') { _state = b == (byte)'>' ? State.Text : State.Declaration; break; }
                        _markerMatched = 0;
                    }
                    if (b == (byte)'-') _markerMatched = Math.Min(2, _markerMatched + 1);
                    else if (b == (byte)'>' && _markerMatched == 2) _state = State.Text;
                    else _markerMatched = 0;
                    break;
                }

                case State.CData:
                {
                    // CDATA does not occur in ODF bodies written by office suites; its text is not counted
                    byte b = span[position++];
                    if (b == (byte)']') _markerMatched = Math.Min(2, _markerMatched + 1);
                    else if (b == (byte)'>' && _markerMatched == 2) _state = State.Text;
                    else _markerMatched = 0;
                    break;
                }

                case State.ProcessingInstruction:
                {
                    byte b = span[position++];
                    if (b == (byte)'?') _markerMatched = 1;
                    else if (b == (byte)'>' && _markerMatched == 1) _state = State.Text;
                    else _markerMatched = 0;
                    break;
                }
            }
        }
        if (_capture is not null) CopyCaptured(_offset + count);
        _offset += count;
    }

    /// <summary>
    /// Inside a captured style section with no child open, nothing but the section's end matters to the scan (its bytes are
    /// captured by offset; its children are skipped frames): jump with a vectorised search to its closing tag instead of
    /// tokenising every tag in between. A LibreOffice .fodt of a converted Word file has 15 MB of styles before its body.
    /// True when the position moved; the tokenizer then goes on from there (the closing tag itself, or a chunk's tail that
    /// may hold its start).
    /// </summary>
    private bool SkipToCaptureEnd(ReadOnlySpan<byte> span, ref int position)
    {
        byte[] close = _captureCloseTag!;
        if (_captureTail.Length > 0)
        {
            // the previous chunk ended in the skipped bytes: its last bytes may begin the closing tag
            byte[] tail = _captureTail;
            _captureTail = [];
            if (position == 0)
            {
                int head = Math.Min(span.Length, close.Length);
                var joined = new byte[tail.Length + head];
                Buffer.BlockCopy(tail, 0, joined, 0, tail.Length);
                span.Slice(0, head).CopyTo(joined.AsSpan(tail.Length));
                int at = joined.AsSpan().IndexOf(close);
                if (at >= 0 && at < tail.Length)
                {
                    // the closing tag began in the previous chunk: read it as a tag crossing the chunk edge
                    _partialTag.SetLength(0);
                    _partialTag.Write(tail, at, tail.Length - at);
                    _quote = 0;
                    _tagStartOffset = _offset - (tail.Length - at);
                    _state = State.Tag;
                    return true;
                }
                if (at < 0 && span.Length < close.Length)
                {
                    // a chunk shorter than the tag: the held bytes grow over it
                    int keepJoined = Math.Min(close.Length - 1, joined.Length);
                    _captureTail = joined.AsSpan(joined.Length - keepJoined).ToArray();
                    position = span.Length;
                    return true;
                }
            }
        }
        int found = span.Slice(position).IndexOf(close);
        if (found == 0) return false;
        if (found > 0) { position += found; return true; }
        // not in this chunk: skip it all, keeping the bytes that may begin the closing tag for the next chunk
        int keep = Math.Min(close.Length - 1, span.Length - position);
        _captureTail = span.Slice(span.Length - keep).ToArray();
        position = span.Length;
        return true;
    }

    private void AppendPartial(byte[] chunk, int start, int length)
    {
        if (_partialTag.Length + length > MaxTagBytes) throw new InvalidDataException("OpenDocument: a tag longer than 1 MB.");
        _partialTag.Write(chunk, start, length);
    }

    /// <summary>Length of a complete element tag starting at '&lt;' in this chunk (balanced quotes), or 0.</summary>
    private static int WholeTagLength(ReadOnlySpan<byte> fromOpen)
    {
        if (fromOpen.Length < 2 || fromOpen[1] is (byte)'!' or (byte)'?') return 0;
        // jump from quote to quote with vectorised searches; a '>' inside a value is not the end
        int position = 1;
        while (true)
        {
            int next = fromOpen.Slice(position).IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (next < 0) return 0;
            position += next;
            byte found = fromOpen[position];
            if (found == (byte)'>') return position + 1;
            int close = fromOpen.Slice(position + 1).IndexOf(found);
            if (close < 0) return 0;
            position += close + 2;
        }
    }

    // ── element events ────────────────────────────────────────────────────────────────

    private void OnTag(ReadOnlySpan<byte> tag, long tagEndOffset)
    {
        bool isClosing = tag[1] == (byte)'/';
        bool isSelfClosing = !isClosing && tag[tag.Length - 2] == (byte)'/';
        int nameStart = isClosing ? 2 : 1;
        int nameEnd = nameStart;
        while (nameEnd < tag.Length && tag[nameEnd] is not ((byte)' ' or (byte)'>' or (byte)'/' or (byte)'\t' or (byte)'\r' or (byte)'\n')) nameEnd++;
        Name name = Classify(tag.Slice(nameStart, nameEnd - nameStart));
        _tagNameHash = NameHash(tag.Slice(nameStart, nameEnd - nameStart));

        if (isClosing) { OnClose(name, tagEndOffset); return; }
        OnOpen(name, tag, nameEnd, tagEndOffset, isSelfClosing);
        if (isSelfClosing) OnClose(name, tagEndOffset);
    }

    /// <summary>FNV-1a of a qualified name, never 0 (0 marks a frame whose name is unknown).</summary>
    private static int NameHash(ReadOnlySpan<byte> qualifiedName)
    {
        uint hash = 2166136261;
        foreach (byte b in qualifiedName) hash = (hash ^ b) * 16777619;
        return (int)(hash | 1);
    }

    private Name Classify(ReadOnlySpan<byte> qualifiedName)
    {
        if (qualifiedName.Length >= _namesByLength.Length) return Name.Other;
        foreach ((byte[] known, Name name) in _namesByLength[qualifiedName.Length])
            if (qualifiedName.SequenceEqual(known)) return name;
        return Name.Other;
    }

    private Frame Top => _frames.Count == 0 ? Frame.Root : _frames[_frames.Count - 1];

    private void OnOpen(Name name, ReadOnlySpan<byte> tag, int nameEnd, long tagEndOffset, bool isSelfClosing)
    {
        if (_frames.Count == 0)
        {
            RootOpenTag = Encoding.UTF8.GetString(tag.ToArray());
            if (RootOpenTag.EndsWith("/>", StringComparison.Ordinal)) RootOpenTag = RootOpenTag.Substring(0, RootOpenTag.Length - 2) + ">";
            _namesByLength = BuildNames(RootOpenTag);
            _frames.Add(Frame.Root);
            _openNames.Add(_tagNameHash);
            return;
        }

        Frame parent = Top;
        if (name is Name.SequenceDecl or Name.UserFieldDecl) Declare(name, tag, nameEnd);
        Frame frame;
        switch (parent)
        {
            case Frame.Skip: frame = Frame.Skip; break;
            case Frame.Capture: frame = Frame.Skip; break;
            case Frame.Root:
                if (name is Name.FontFaceDecls or Name.Styles or Name.AutomaticStyles) { frame = Frame.Capture; StartCapture(tag, tagEndOffset); }
                else frame = name == Name.OfficeBody ? Frame.Body : Frame.Skip;
                break;
            case Frame.Body:
                frame = name == Name.OfficeText ? Frame.Text : Frame.Skip;
                break;
            case Frame.Text or Frame.Transparent:
                frame = BlockLevel(name, tag, nameEnd, tagEndOffset, isListItemParagraph: false);
                break;
            case Frame.Index:
                frame = name == Name.IndexBody ? Frame.Transparent : Frame.Skip;      // *-source templates are not content
                break;
            case Frame.List:
                if (name is Name.ListItem or Name.ListHeader)
                {
                    int startValue = name == Name.ListItem ? OdtListStyle.ItemStartOf(Attribute(tag, nameEnd, "text:start-value")) : -1;
                    _numbering.OpenItem(name == Name.ListHeader, startValue);
                    frame = Frame.ListItem;
                }
                else frame = Frame.Skip;
                break;
            case Frame.ListItem:
                frame = BlockLevel(name, tag, nameEnd, tagEndOffset, isListItemParagraph: true);
                break;
            default:   // inside a block
                frame = InsideBlock(parent, name, tag, nameEnd);
                break;
        }
        _frames.Add(frame);
        _openNames.Add(_tagNameHash);
        if (frame == Frame.Text) HasTextBodyStarted = true;
        if (name is Name.Sequence or Name.VariableSet && _currentBlock >= 0 && frame is not (Frame.Skip or Frame.Capture)) FieldOpened(name, tag, nameEnd, isSelfClosing);
        // a drawing object with an id (draw:id / xml:id - LibreOffice writes one only on a shape something refers to, such as a connector's
        // draw:start-shape) - its block is read once the index is final to record the shape's geometry (OdtConnectedShapeTable)
        if (name == Name.Drawing && _currentBlock >= 0 && (ConnectedShapeBlocks.Count == 0 || ConnectedShapeBlocks[ConnectedShapeBlocks.Count - 1] != _currentBlock)
            && (Attribute(tag, nameEnd, "draw:id") is { Length: > 0 } || Attribute(tag, nameEnd, "xml:id") is { Length: > 0 }))
            ConnectedShapeBlocks.Add(_currentBlock);
    }

    private Frame BlockLevel(Name name, ReadOnlySpan<byte> tag, int nameEnd, long tagEndOffset, bool isListItemParagraph)
    {
        if (name is Name.Paragraph or Name.Heading or Name.Table or Name.Drawing) BlockStarting?.Invoke(BlockStartOffsets.Count, _tagStartOffset);
        switch (name)
        {
            case Name.Paragraph or Name.Heading:
            {
                string? label = isListItemParagraph ? _numbering.ParagraphStarted() : null;
                int headingLevel = 0;
                string? outlineLabel = null;
                if (name == Name.Heading)
                {
                    headingLevel = 1;                                            // txtparai.cxx: text:h defaults to outline level 1
                    if (Attribute(tag, nameEnd, "text:outline-level") is { } level && int.TryParse(level, out int parsed) && parsed >= 1) headingLevel = Math.Min(10, parsed);
                    _fieldState = _fieldState.HeadingStarted(headingLevel);
                    // heading numbering (text:outline-style): every text:h outside a list that is not a list header (probe 2026-11-17)
                    bool isCounted = !isListItemParagraph && !_numbering.IsInsideList && Attribute(tag, nameEnd, "text:is-list-header") != "true";
                    OdtListStyle? outline = _styles.ListStyle(OdtListStyle.OutlineStyleName);
                    int? startValue = OdtListStyle.HeadingStartOf(Attribute(tag, nameEnd, "text:start-value")) is { } start ? start
                                    : Attribute(tag, nameEnd, "text:restart-numbering") == "true" ? outline?.LevelAt(headingLevel - 1).StartValue : null;
                    _fieldState = _fieldState.HeadingNumbered(headingLevel, outline, startValue, isCounted, out outlineLabel);
                    if (outlineLabel is not null) _numbering.UsedListStyles[OdtListStyle.OutlineStyleName] = outline!;
                }
                StartBlock(WordDocumentBlockKind.Paragraph, isListItemParagraph || _numbering.IsInsideList ? (byte)_numbering.CurrentLevel : (byte)255, label ?? outlineLabel);
                if (label is null && outlineLabel is not null)
                    ListLabelLayouts[ListLabelLayouts.Count - 1] = _styles.ListStyle(OdtListStyle.OutlineStyleName)!.LevelAt(headingLevel - 1).Layout;
                // one pending label at a time: a list paragraph nested in one still waiting keeps the default language
                if (label is not null && _languageLabel is null && _numbering.LastLanguageDependent is { } dependent)
                    _languageLabel = new PendingLanguageLabel(_currentBlock, ListLabels.Count - 1, dependent.Style, dependent.Level, dependent.Counters, Attribute(tag, nameEnd, "text:style-name"));
                string? styleName = Attribute(tag, nameEnd, "text:style-name");
                if (styleName is not null) BlockStyleIds[_currentBlock] = StyleId(styleName);
                NoteBlockStart("paragraph", styleName, hasStyle: true);
                if (name == Name.Heading)
                {
                    _headingLevel = headingLevel;
                    if (_headingLevel == 1) _footnotesBeforeChapter = _noteCounts[(int)WordDocumentNoteKind.Footnote];
                }
                return Frame.Block;
            }
            case Name.Drawing:
                StartBlock(WordDocumentBlockKind.Paragraph, 255, null);
                NoteBlockStart("paragraph", null, hasStyle: false);
                return Frame.Block;
            case Name.Table:
                StartBlock(WordDocumentBlockKind.Table, 255, null);
                NoteBlockStart("table", Attribute(tag, nameEnd, "table:style-name"), hasStyle: true);
                return Frame.Block;
            case Name.List:
                _numbering.OpenList(Attribute(tag, nameEnd, "xml:id"), Attribute(tag, nameEnd, "text:style-name"),
                                    Attribute(tag, nameEnd, "text:continue-numbering"), Attribute(tag, nameEnd, "text:continue-list"));
                return Frame.List;
            case Name.Section:
                // a text:section is transparent (its blocks are body blocks); its own layout applies from its first block on
                _openSections.Add((_frames.Count, _styles.SectionLayoutOf(Attribute(tag, nameEnd, "text:style-name"))));
                _isLayoutChanged = true;
                NoteSectionEdge();
                return Frame.Transparent;
            case Name.NumberedParagraph: return Frame.Transparent;
            case Name.IndexElement: NoteSectionEdge(); return Frame.Index;
            case Name.SoftPageBreak:
                _pendingSoftPageBreaks++;              // the next block starts the saved page
                return Frame.Skip;
            case Name.SectionSource or Name.TrackedChanges: return Frame.Skip;
            default:
                string skipped = Encoding.UTF8.GetString(tag.Slice(1, nameEnd - 1).ToArray());
                SkippedBlockElements[skipped] = SkippedBlockElements.TryGetValue(skipped, out int count) ? count + 1 : 1;
                return Frame.Skip;
        }
    }

    private Frame InsideBlock(Frame parent, Name name, ReadOnlySpan<byte> tag, int nameEnd)
    {
        // a span opened before the paragraph's first character sets the language there (sw GetLang(0) reads the hints at 0)
        if (_languageLabel is { HasText: false } pending && pending.Block == _currentBlock && parent is Frame.Block or Frame.Inner && tag.Slice(1, nameEnd - 1).SequenceEqual(SpanTagName))
            pending.SpanStyle = Attribute(tag, nameEnd, "text:style-name") ?? pending.SpanStyle ?? "";     // the innermost styled span wins
        // ODF 1.3 part 3 6.2.1 / 6.2.2: text:bookmark, text:bookmark-start, text:reference-mark(-start) carry text:name; links
        // (text:a xlink:href "#name") and text:bookmark-ref / text:reference-ref (text:ref-name) point at them. One inside a
        // note body or a table cell marks the block that holds it.
        if (name == Name.Bookmark && _currentBlock >= 0
            && Attribute(tag, nameEnd, "text:name") is { Length: > 0 } bookmark)
        {
            BookmarkNames.Add(bookmark);
            BookmarkBlocks.Add(_currentBlock);
        }
        if (parent is Frame.InnerNoText) return Frame.InnerNoText;
        if (name is Name.BinaryData or Name.Annotation) return Frame.InnerNoText;
        // a saved page start inside the block: in a paragraph's text, before a table row or in a split row's cell (softpagebreak.cxx)
        if (name == Name.SoftPageBreak && _currentBlock >= 0 && parent is Frame.Block or Frame.Inner)
            PageAnchors.Add(new WordDocumentPageAnchor(_currentBlock, false, ++_pageIndex));
        if (name == Name.List) _numbering.NoteListStyle(Attribute(tag, nameEnd, "text:style-name"));     // a list in a text box / shape
        if (parent == Frame.Note)
        {
            if (name == Name.NoteCitation)
            {
                _citationText.SetLength(0);
                _citationLabel = Attribute(tag, nameEnd, "text:label");
                return Frame.NoteCitation;
            }
            if (name == Name.NoteBody) { _noteBodyStart = _tagStartOffset; return Frame.NoteBody; }
            return Frame.InnerNoText;
        }
        if (name == Name.Note && parent is Frame.Block or Frame.Inner)
        {
            _noteKind = Attribute(tag, nameEnd, "text:note-class") == "endnote" ? WordDocumentNoteKind.Endnote : WordDocumentNoteKind.Footnote;
            if (_currentBlock >= 0 && Attribute(tag, nameEnd, "text:id") is { Length: > 0 } noteId)
            {
                BookmarkNames.Add(NoteTargetPrefix + noteId);         // text:note-ref text:ref-name (ODF 1.3 part 3 7.7.7)
                BookmarkBlocks.Add(_currentBlock);
            }
            _citationText.SetLength(0);
            _citationLabel = null;
            _noteBodyStart = _noteBodyEnd = -1;
            return Frame.Note;
        }
        if (parent is Frame.NoteBody or Frame.NoteCitation) return Frame.InnerNoText;     // note content is not body text
        return Frame.Inner;
    }

    private void OnClose(Name name, long tagEndOffset)
    {
        if (_frames.Count == 0) return;
        int openName = _openNames[_openNames.Count - 1];
        if (openName != 0 && openName != _tagNameHash) { IsMalformed = true; return; }
        Frame frame = _frames[_frames.Count - 1];
        if (name is Name.Section or Name.IndexElement) NoteSectionEdge();
        _frames.RemoveAt(_frames.Count - 1);
        _openNames.RemoveAt(_openNames.Count - 1);
        if (_openSections.Count > 0 && _openSections[_openSections.Count - 1].Frame == _frames.Count)
        {
            _openSections.RemoveAt(_openSections.Count - 1);      // the layout around it comes back at the next block
            _isLayoutChanged = true;
        }
        if (_pendingStringVariable is not null && _frames.Count < _pendingStringVariableDepth)
        {
            _fieldState = _fieldState.SetVariable(_pendingStringVariable, "string", null, null, null, null,
                WebUtility.HtmlDecode(Encoding.UTF8.GetString(_pendingStringVariableText.GetBuffer(), 0, (int)_pendingStringVariableText.Length)), out _);
            _pendingStringVariable = null;
        }
        switch (frame)
        {
            case Frame.Capture: FinishCapture(tagEndOffset); break;
            case Frame.Text: IsBodyComplete = true; break;
            case Frame.List: _numbering.CloseList(); break;
            case Frame.ListItem: _numbering.CloseItem(); break;
            case Frame.Block: FinishBlock(tagEndOffset); break;
            case Frame.NoteBody: _noteBodyEnd = tagEndOffset; break;
            case Frame.Note: FinishNote(); break;
        }
    }

    private void OnText(ReadOnlySpan<byte> text)
    {
        if (_pendingStringVariable is not null) _pendingStringVariableText.Write(text.ToArray(), 0, text.Length);
        Frame top = Top;
        if (top is not (Frame.Block or Frame.Inner)) { if (top == Frame.NoteCitation) AppendBounded(_citationText, text, MaxCitationBytes); return; }
        if (_currentBlock < 0) return;
        BlockTextLengths[_currentBlock] += text.Length;
        if (_languageLabel is { } waiting && waiting.Block == _currentBlock)
        {
            waiting.HasText = true;     // a span opened after weak text does not cover the first character
            if (FirstStrongScript(text) is { } script) SettleLanguageLabel(script);
        }
        if (_headingLevel > 0) AppendBounded(_headingText, text, MaxHeadingTextBytes);
    }

    private static void AppendBounded(MemoryStream destination, ReadOnlySpan<byte> text, int limit)
    {
        int room = (int)Math.Min(text.Length, limit - destination.Length);
        for (int i = 0; i < room; i++) destination.WriteByte(text[i]);     // net48 MemoryStream has no span overload; bounded
    }

    // ── blocks and notes ──────────────────────────────────────────────────────────────

    // ── sections and saved page starts ──────────────────────────────────────────────

    private WordDocumentSection _pageLayout;                   // the current master page's layout
    private readonly List<(int Frame, OdtStyleCascade.OdtSectionLayout? Layout)> _openSections = new();   // text:section elements open, outermost first
    private bool _isLayoutChanged;                             // a text:section opened or closed since the last block
    private int _pendingSoftPageBreaks;                        // text:soft-page-break between blocks, waiting for the next block
    private int _pageIndex;                                    // zero-based number of the page the scan is on (saved + hard page starts)
    private bool _isPageBreakAfterPrevious;                    // the previous block's style breaks the page after it

    /// <summary>
    /// A block starts (its index is the last one recorded). The first block opens the default master page's section; a block
    /// whose style names a master page (style:master-page-name) opens one on a new page, its style:page-number restarting the
    /// page count (ODF 1.3 part 3 20.328: only with a master page); a text:section opened or closed since the previous block
    /// changes the layout from here on (continuous, when it differs). Then the saved page starts and the hard ones count the page.
    /// </summary>
    private void NoteBlockStart(string family, string? styleName, bool hasStyle)
    {
        int block = BlockStartOffsets.Count - 1;
        OdtPageSetup pageSetup = _styles.PageSetup;
        bool isFirst = SectionStarts.Count == 0;
        if (isFirst) _pageLayout = pageSetup.DefaultLayout;
        string? master = hasStyle ? _styles.MasterPageNameOf(family, styleName) : null;
        OdtStyleCascade.OdtBlockPagination pagination = hasStyle ? _styles.PaginationOf(family, styleName) : default;
        if (master is not null) _pageLayout = pageSetup.LayoutOfMasterPage(master) ?? pageSetup.DefaultLayout;
        if (isFirst || master is not null || _isLayoutChanged)
        {
            WordDocumentSection layout = LayoutWithOpenSections().At(block);
            layout = master is not null ? layout with { Start = WordDocumentSectionStart.NextPage, PageNumberStart = pagination.PageNumber }
                                        : layout with { Start = WordDocumentSectionStart.Continuous };
            if (isFirst) SectionStarts.Add(layout with { FirstBlockIndex = 0, Start = WordDocumentSectionStart.NextPage });
            else if (SectionStarts[SectionStarts.Count - 1].FirstBlockIndex == block) SectionStarts[SectionStarts.Count - 1] = layout;
            else if (master is not null || !IsSameLayout(SectionStarts[SectionStarts.Count - 1], layout)) SectionStarts.Add(layout);
            _isLayoutChanged = false;
        }
        bool isHardPageStart = block > 0 && (master is not null || pagination.BreakBefore == OdtStyleCascade.OdtBreak.Page || _isPageBreakAfterPrevious);
        if (isHardPageStart) _pageIndex++;
        for (int i = 0; i < _pendingSoftPageBreaks; i++)
        {
            if (i > 0 || !isHardPageStart) _pageIndex++;         // a hard start with a soft break too is one page
            PageAnchors.Add(new WordDocumentPageAnchor(block, true, _pageIndex));
        }
        _pendingSoftPageBreaks = 0;
        _isPageBreakAfterPrevious = pagination.BreakAfter == OdtStyleCascade.OdtBreak.Page;
    }

    /// <summary>
    /// The page layout with the open text:sections over it, outermost first: each section's indents narrow the text and move
    /// its start (fo:margin-left / -right, physical sides); the innermost section with more than one column gives the columns
    /// (a one-column section flows in the columns around it); a section's writing mode, unless "page", gives the direction.
    /// </summary>
    private WordDocumentSection LayoutWithOpenSections()
    {
        WordDocumentSection layout = _pageLayout;
        if (_openSections.Count == 0) return layout;
        int left = 0, right = 0;
        foreach ((_, OdtStyleCascade.OdtSectionLayout? section) in _openSections)
        {
            if (section is null) continue;
            left += section.MarginLeft;
            right += section.MarginRight;
            if (section.ColumnCount > 1)
                layout = layout with { ColumnCount = section.ColumnCount, ColumnSpacingTwips = section.ColumnSpacing, HasColumnSeparator = section.HasColumnSeparator,
                                       IsColumnBalanceOff = section.IsColumnBalanceOff };
            if (section.IsRightToLeft is { } isRightToLeft) layout = layout with { IsRightToLeft = isRightToLeft };
        }
        long width = (long)layout.TextWidthTwips - left - right;
        if ((left != 0 || right != 0) && width >= WordDocumentPageSetup.MinimumTextWidthTwips)
            layout = layout with { TextWidthTwips = (int)width, ColumnLeftTwips = layout.ColumnLeftTwips >= 0 ? Math.Max(0, layout.ColumnLeftTwips + left) : -1 };
        return layout;
    }

    /// <summary>Two sections with the same layout, wherever and however they start.</summary>
    private static bool IsSameLayout(WordDocumentSection first, WordDocumentSection second)
        => first with { FirstBlockIndex = 0, Start = WordDocumentSectionStart.Unknown, PageNumberStart = -1 }
           == second with { FirstBlockIndex = 0, Start = WordDocumentSectionStart.Unknown, PageNumberStart = -1 };

    // ── list labels in the paragraph's language ─────────────────────────────────────

    private enum ListScript : byte { Latin, Asian, Complex }

    /// <summary>A label whose numbers follow the paragraph's language, waiting for the paragraph's first strong character.</summary>
    private sealed class PendingLanguageLabel(int block, int labelIndex, OdtListStyle style, int level, int[] counters, string? paragraphStyle)
    {
        public readonly int Block = block, LabelIndex = labelIndex, Level = level;
        /// <summary>True once the owning paragraph has text (weak only so far); a span opened later no longer counts.</summary>
        public bool HasText;
        public readonly OdtListStyle Style = style;
        public readonly int[] Counters = counters;
        public readonly string? ParagraphStyle = paragraphStyle;
        /// <summary>The text:style-name of a span opened before any character ("" = a span without one); null = none.</summary>
        public string? SpanStyle;
    }

    private PendingLanguageLabel? _languageLabel;
    private static readonly byte[] SpanTagName = Encoding.ASCII.GetBytes("text:span");

    /// <summary>
    /// Writer draws a label with the language at the paragraph's first character (sw ndtxt.cxx:3405 GetLang(0)): the script of the
    /// first non-weak character (SwBreakIt::GetRealScriptOfText, breakit.cxx:85) picks the Western, Asian or complex language.
    /// </summary>
    private void SettleLanguageLabel(ListScript script)
    {
        if (_languageLabel is not { } pending) return;
        _languageLabel = null;
        OdtStyleCascade.OdtLanguages languages = _styles.LanguagesOf(pending.ParagraphStyle, pending.SpanStyle is { Length: > 0 } span ? span : null);
        string? language = script switch { ListScript.Asian => languages.Asian, ListScript.Complex => languages.Complex, _ => languages.Latin };
        ListLabels[pending.LabelIndex] = pending.Style.FormatLabel(pending.Level, pending.Counters, language);
    }

    /// <summary>The script of the first non-weak character of an XML text run, or null when it has none.</summary>
    private static ListScript? FirstStrongScript(ReadOnlySpan<byte> text)
    {
        int length = Math.Min(text.Length, 256);
        while (length < text.Length && (text[length] & 0xC0) == 0x80) length++;     // whole UTF-8 sequences
        string decoded = WebUtility.HtmlDecode(Encoding.UTF8.GetString(text.Slice(0, length).ToArray()));
        for (int i = 0; i < decoded.Length; i++)
        {
            int code = decoded[i];
            if (char.IsHighSurrogate(decoded[i]) && i + 1 < decoded.Length) { code = char.ConvertToUtf32(decoded[i], decoded[i + 1]); i++; }
            if (ScriptClassOf(code) is { } script) return script;
        }
        return null;
    }

    /// <summary>
    /// i18nutil scriptclass.cxx GetScriptClass by Unicode block (null = weak): Basic Latin to Spacing Modifiers, Greek to Armenian,
    /// Georgian, Cherokee to Runic, Latin Extended Additional to Greek Extended, Latin Extended C / D: Latin; Hebrew to Myanmar,
    /// Ethiopic, Khmer to Mongolian, Arabic presentation forms: complex; Hangul Jamo, CJK radicals to Hangul syllables, CJK
    /// compatibility, half / full width forms, the supplementary ideographs: Asian. Space, no-break space, U+0001 / U+0002,
    /// superscript 1-3 and Number Forms are weak; outside the listed blocks (UAX 24 there) a letter counts as Latin.
    /// </summary>
    private static ListScript? ScriptClassOf(int c)
    {
        if (c is 0x01 or 0x02 or 0x20 or 0xA0 or 0x2CA or 0x2CB or 0x2C7 or 0x2D9 or 0xB2 or 0xB3 or 0xB9) return null;
        if (c is 0x09 or 0x0A or 0x0D) return null;
        if (c is >= 0x2C80 and <= 0x2CE3) return ListScript.Latin;
        if (c <= 0x02FF || c is >= 0x0370 and <= 0x058F || c is >= 0x10A0 and <= 0x10FF || c is >= 0x13A0 and <= 0x16FF
            || c is >= 0x1E00 and <= 0x1FFF || c is >= 0x2C60 and <= 0x2C7F || c is >= 0xA720 and <= 0xA7FF) return ListScript.Latin;
        if (c is >= 0x0590 and <= 0x109F || c is >= 0x1200 and <= 0x137F || c is >= 0x1780 and <= 0x18AF
            || c is >= 0xFB50 and <= 0xFDFF || c is >= 0xFE70 and <= 0xFEFF) return ListScript.Complex;
        if (c is >= 0x1100 and <= 0x11FF || c is >= 0x2E80 and <= 0xD7AF || c is >= 0xF900 and <= 0xFAFF
            || c is >= 0xFE30 and <= 0xFE4F || c is >= 0xFF00 and <= 0xFFEF || c is >= 0x20000 and <= 0x2FA1F) return ListScript.Asian;
        if (c is >= 0x2150 and <= 0x218F) return null;
        return c <= 0xFFFF ? (char.IsLetter((char)c) ? ListScript.Latin : null) : ListScript.Latin;
    }

    /// <summary>text:sequence-decl / text:user-field-decl (ODF 1.3 part 3 7.4.13.1 / 7.4.7): read wherever they stand (office:text's decls).</summary>
    private void Declare(Name name, ReadOnlySpan<byte> tag, int nameEnd)
    {
        if (Attribute(tag, nameEnd, "text:name") is not { Length: > 0 } fieldName) return;
        _fieldState = name == Name.SequenceDecl
            ? _fieldState.Declare(fieldName, Attribute(tag, nameEnd, "text:display-outline-level"))
            : _fieldState.DeclareUserField(fieldName, Attribute(tag, nameEnd, "office:value-type"), Attribute(tag, nameEnd, "text:formula") ?? Attribute(tag, nameEnd, "office:formula"),
                                           Attribute(tag, nameEnd, "office:value"), Attribute(tag, nameEnd, "office:string-value"), Attribute(tag, nameEnd, "office:boolean-value"));
    }

    /// <summary>A text:sequence or text:variable-set inside a block: its new value (the renderer replays the same step, OdtFieldComputer).</summary>
    private void FieldOpened(Name name, ReadOnlySpan<byte> tag, int nameEnd, bool isSelfClosing)
    {
        if (Attribute(tag, nameEnd, "text:name") is not { Length: > 0 } fieldName) return;
        if (name == Name.Sequence)
        {
            _fieldState = _fieldState.Sequence(fieldName, Attribute(tag, nameEnd, "text:formula"), out _);
            if (Attribute(tag, nameEnd, "text:ref-name") is { Length: > 0 } refName)
            {
                BookmarkNames.Add(SequenceTargetPrefix + refName);     // text:sequence-ref text:ref-name (7.7.9)
                BookmarkBlocks.Add(_currentBlock);
            }
            return;
        }
        string? valueType = Attribute(tag, nameEnd, "office:value-type");
        string? stringValue = Attribute(tag, nameEnd, "office:string-value");
        if (valueType == "string" && stringValue is null && !isSelfClosing)
        {
            _pendingStringVariable = fieldName;            // its text is the value: applied when the element closes
            _pendingStringVariableDepth = _frames.Count;
            _pendingStringVariableText.SetLength(0);
            return;
        }
        _fieldState = _fieldState.SetVariable(fieldName, valueType, Attribute(tag, nameEnd, "text:formula"), Attribute(tag, nameEnd, "office:value"),
                                              stringValue, Attribute(tag, nameEnd, "office:boolean-value"), isSelfClosing && valueType == "string" ? "" : null, out _);
    }

    private void NoteSectionEdge()
    {
        int last = BlockStartOffsets.Count - 1;
        if (_currentBlock < 0 && last >= 0 && (BlocksBeforeSectionEdge.Count == 0 || BlocksBeforeSectionEdge[BlocksBeforeSectionEdge.Count - 1] != last)) BlocksBeforeSectionEdge.Add(last);
    }

    private int StyleId(string name)
    {
        if (!_styleIds.TryGetValue(name, out int id)) { _styleIds[name] = id = StyleNames.Count; StyleNames.Add(name); }
        return id;
    }

    private void StartBlock(WordDocumentBlockKind kind, byte listLevel, string? label)
    {
        BlockStartOffsets.Add(_tagStartOffset);
        BlockEndOffsets.Add(-1);
        BlockKinds.Add(kind);
        BlockTextLengths.Add(0);
        BlockListLevels.Add(listLevel);
        BlockStyleIds.Add(-1);
        BlockFieldStates.Add(_fieldState);
        if (label is not null) { BlockListLabelIds.Add(ListLabels.Count); ListLabels.Add(label); ListLabelLayouts.Add(_numbering.LastLayout); }
        else BlockListLabelIds.Add(-1);
        _currentBlock = BlockStartOffsets.Count - 1;
        _headingLevel = 0;
        _headingText.SetLength(0);
    }

    private void FinishBlock(long tagEndOffset)
    {
        if (_currentBlock < 0) return;
        if (_languageLabel?.Block == _currentBlock) SettleLanguageLabel(ListScript.Latin);     // no strong character: the application language's script (Latin here)
        BlockEndOffsets[_currentBlock] = tagEndOffset;
        if (_headingLevel > 0)
        {
            string text = WebUtility.HtmlDecode(Encoding.UTF8.GetString(_headingText.GetBuffer(), 0, (int)_headingText.Length)).Trim();
            if (text.Length > 0) Headings.Add(new WordDocumentHeading(_currentBlock, Math.Min(9, _headingLevel), text));
        }
        _headingLevel = 0;
        _currentBlock = -1;
    }

    /// <summary>
    /// A text:note closed: auto-numbered per class unless its citation has a text:label (custom mark,
    /// Number 0). The label shown is the citation text the producer wrote (LibreOffice writes the
    /// formatted number there), else the custom label, else the configured format.
    /// </summary>
    private void FinishNote()
    {
        if (_currentBlock < 0 || _noteBodyStart < 0 || _noteBodyEnd < 0) return;
        bool isCustom = !string.IsNullOrEmpty(_citationLabel);
        int number = isCustom ? 0 : ++_noteCounts[(int)_noteKind] + _styles.NotesConfiguration(_noteKind).StartOffset;
        string citation = WebUtility.HtmlDecode(Encoding.UTF8.GetString(_citationText.GetBuffer(), 0, (int)_citationText.Length)).Trim();
        string label = citation.Length > 0 ? citation : isCustom ? _citationLabel! : FormatNoteNumber(_noteKind, ShownNumber(_noteKind, number));
        NoteReferences.Add(new OdtNoteReference(_currentBlock, _noteKind, number, label, _noteBodyStart, _noteBodyEnd));
    }

    /// <summary>The number printed: the count restarts at each chapter when the footnote configuration says so.</summary>
    private int ShownNumber(WordDocumentNoteKind kind, int number)
        => kind == WordDocumentNoteKind.Footnote && _styles.NotesConfiguration(kind).RestartsAtChapter ? number - _footnotesBeforeChapter : number;

    private string FormatNoteNumber(WordDocumentNoteKind kind, int number)
    {
        OdtStyleCascade.OdtNotesConfiguration configuration = _styles.NotesConfiguration(kind);
        return configuration.Prefix + OdtListStyle.FormatNumber(number, configuration.NumberFormat) + configuration.Suffix;
    }

    // ── style sections ────────────────────────────────────────────────────────────────

    private void StartCapture(ReadOnlySpan<byte> openTag, long tagEndOffset)
    {
        _capture = new MemoryStream();
        _capture.Write(openTag.ToArray(), 0, openTag.Length);
        int nameEnd = 1;
        while (nameEnd < openTag.Length && openTag[nameEnd] is not ((byte)' ' or (byte)'>' or (byte)'/' or (byte)'\t' or (byte)'\r' or (byte)'\n')) nameEnd++;
        bool isSelfClosing = openTag.Length >= 2 && openTag[openTag.Length - 2] == (byte)'/';
        _captureCloseTag = isSelfClosing ? null : Encoding.UTF8.GetBytes("</" + Encoding.UTF8.GetString(openTag.Slice(1, nameEnd - 1).ToArray()));
        _capturedUpTo = tagEndOffset;
    }

    /// <summary>Copies the current chunk's bytes in [_capturedUpTo, until) into the capture.</summary>
    private void CopyCaptured(long until)
    {
        long from = Math.Max(_capturedUpTo, _offset);
        long to = Math.Min(until, _offset + _chunkCount);
        if (to > from)
        {
            if (_capture!.Length + (to - from) > MaxCaptureBytes) throw new NotSupportedException("OpenDocument: style section larger than 64 MB.");
            _capture.Write(_chunk, (int)(from - _offset), (int)(to - from));
        }
        _capturedUpTo = Math.Max(_capturedUpTo, to);
    }

    private void FinishCapture(long tagEndOffset)
    {
        CopyCaptured(tagEndOffset);
        MemoryStream capture = _capture!;
        _capture = null;
        _captureCloseTag = null;
        _captureTail = [];
        _styles.AddSection(ParseSectionWithoutListStyles(RootOpenTag, capture.GetBuffer(), (int)capture.Length));
    }

    /// <summary>
    /// A captured section as a tree, its text:list-style elements cut out and parsed from their bytes on the way
    /// (<see cref="OdtStylesListStyleFilterStream"/>, as styles.xml of a package is read) and handed to the cascade: a .fodt
    /// written by LibreOffice from a Word file holds thousands of list styles in office:styles (the sample: 13 MB), which as XML
    /// trees took a second of the first open. Malformed: the scan is malformed (the tags were not tokenised), and the plain parse
    /// (<see cref="ParseSection"/>) recovers what it can.
    /// </summary>
    private XElement ParseSectionWithoutListStyles(string rootOpenTag, byte[] section, int length)
    {
        string rootName = OdtXmlFragment.RootElementName(rootOpenTag);
        byte[] head = Encoding.UTF8.GetBytes(rootOpenTag), tail = Encoding.UTF8.GetBytes("</" + rootName + ">");
        var whole = new byte[head.Length + length + tail.Length];
        Buffer.BlockCopy(head, 0, whole, 0, head.Length);
        Buffer.BlockCopy(section, 0, whole, head.Length, length);
        Buffer.BlockCopy(tail, 0, whole, head.Length + length, tail.Length);
        var listStyles = new List<(string name, OdtListStyle style)>();
        try
        {
            using var view = new OdtStylesListStyleFilterStream(new MemoryStream(whole, writable: false), (name, style) => listStyles.Add((name, style)), _styles.AddUnparsedStyle);
            using XmlReader reader = WordDocumentXml.CreateReader(view, tolerateUndeclaredPrefixes: true, ignoreWhitespace: false);
            XElement parsed = XElement.Load(reader, LoadOptions.PreserveWhitespace).Elements().First();
            foreach ((string name, OdtListStyle style) in listStyles) _styles.AddListStyle(name, style);
            return parsed;
        }
        catch (Exception exception) when (exception is XmlException or InvalidOperationException)
        {
            // the section's tags were skipped, not tokenised (SkipToCaptureEnd): its XML error makes the scan malformed here,
            // as a mismatched tag seen by the tokenizer did
            IsMalformed = true;
            return ParseSection(rootOpenTag, Encoding.UTF8.GetString(section, 0, length));
        }
    }

    /// <summary>A captured section parsed inside the root tag (for its namespace declarations).</summary>
    public static XElement ParseSection(string rootOpenTag, string section)
    {
        string rootName = OdtXmlFragment.RootElementName(rootOpenTag);
        using var text = new StringReader(rootOpenTag + section + "</" + rootName + ">");
        try
        {
            // whitespace kept: a data style's number:text may be only blanks (the ", " and " " between a date's parts)
            using XmlReader reader = WordDocumentXml.CreateReader(text, tolerateUndeclaredPrefixes: true, ignoreWhitespace: false);
            return XElement.Load(reader, LoadOptions.PreserveWhitespace).Elements().First();
        }
        catch (XmlException)
        {
            // Malformed: keep what precedes the first error, as for .docx (only after the strict parse failed).
            using var again = new StringReader(rootOpenTag + section + "</" + rootName + ">");
            using XmlReader reader = WordDocumentXml.CreateReader(again, tolerateUndeclaredPrefixes: true, ignoreWhitespace: false);
            return WordDocumentXml.LoadUntilFirstError(reader)?.Elements().FirstOrDefault() ?? new XElement("empty");
        }
    }

    // ── attributes and names ──────────────────────────────────────────────────────────

    /// <summary>The value of a canonical-prefix attribute in an open tag (prefix mapped through the root's declarations).</summary>
    private string? Attribute(ReadOnlySpan<byte> tag, int nameEnd, string canonicalName)
    {
        string qualified = _prefixMap is null ? canonicalName : MapPrefix(canonicalName);
        string text = Encoding.UTF8.GetString(tag.Slice(nameEnd).ToArray());
        int at = 0;
        while (true)
        {
            at = text.IndexOf(qualified, at, StringComparison.Ordinal);
            if (at < 0) return null;
            bool startsAttribute = at > 0 && char.IsWhiteSpace(text[at - 1]);
            int equals = at + qualified.Length;
            while (equals < text.Length && char.IsWhiteSpace(text[equals])) equals++;
            if (startsAttribute && equals < text.Length && text[equals] == '=')
            {
                int quote = equals + 1;
                while (quote < text.Length && char.IsWhiteSpace(text[quote])) quote++;
                if (quote >= text.Length) return null;
                char quoteChar = text[quote];
                int close = text.IndexOf(quoteChar, quote + 1);
                return close < 0 ? null : WebUtility.HtmlDecode(text.Substring(quote + 1, close - quote - 1));
            }
            at += qualified.Length;
        }
    }

    private Dictionary<string, string>? _prefixMap;     // canonical prefix → the document's prefix

    private string MapPrefix(string canonicalName) => MapPrefix(_prefixMap!, canonicalName);

    private static readonly Dictionary<string, string> CanonicalNamespaces = new(StringComparer.Ordinal)
    {
        ["office"] = OdtStyleCascade.Office.NamespaceName, ["text"] = OdtStyleCascade.Text.NamespaceName,
        ["table"] = OdtStyleCascade.Table.NamespaceName, ["style"] = OdtStyleCascade.Style.NamespaceName,
    };

    /// <summary>
    /// The document's spelling of a canonical-prefix name ("text:p"): the prefix the root declares for that namespace
    /// (LibreOffice uses the canonical ones); before the root is known, the canonical name.
    /// </summary>
    internal static Func<string, string> QualifiedNameFunction(string? rootOpenTag)
    {
        if (rootOpenTag is null) return canonicalName => canonicalName;
        Dictionary<string, string> prefixMap = PrefixMapOf(rootOpenTag);
        return canonicalName => MapPrefix(prefixMap, canonicalName);
    }

    private static Dictionary<string, string> PrefixMapOf(string rootOpenTag)
    {
        var prefixMap = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> canonical in CanonicalNamespaces)
        {
            // the declaration must be "xmlns:prefix=\"uri\"" directly (a default xmlns=\"uri\" keeps the canonical prefix)
            int uri = rootOpenTag.IndexOf("=\"" + canonical.Value + "\"", StringComparison.Ordinal);
            if (uri < 0) continue;
            int nameStart = uri;
            while (nameStart > 0 && !char.IsWhiteSpace(rootOpenTag[nameStart - 1])) nameStart--;
            string attribute = rootOpenTag.Substring(nameStart, uri - nameStart);
            if (attribute.StartsWith("xmlns:", StringComparison.Ordinal)) prefixMap[canonical.Key] = attribute.Substring(6);
        }
        return prefixMap;
    }

    private static string MapPrefix(Dictionary<string, string> prefixMap, string canonicalName)
    {
        int colon = canonicalName.IndexOf(':');
        string prefix = canonicalName.Substring(0, colon);
        return prefixMap.TryGetValue(prefix, out string? actual) ? actual + canonicalName.Substring(colon) : canonicalName;
    }

    /// <summary>The index elements (ODF 1.3 part 3 8): only their text:index-body holds blocks.</summary>
    internal static readonly string[] IndexElementNames = ["text:table-of-content", "text:alphabetical-index", "text:illustration-index", "text:table-index",
                                                           "text:object-index", "text:user-index", "text:bibliography"];

    /// <summary>
    /// The frames of a scan state (an anchor's, captured at a block start tag) as the search scanner needs them, bottom
    /// first; null when one is inside a block (not a block start - the search reads per-block ranges then).
    /// </summary>
    internal static OdtSearchTextScanner.Frame[]? SearchFramesOf(byte[] scanState)
    {
        (byte[] frames, _) = SplitScanState(scanState);
        int position = 0;
        int count = frames.Length == 0 ? 0 : (int)IndexBinaryArrays.ReadVarint(frames, ref position);
        var result = new OdtSearchTextScanner.Frame[count];
        for (int i = 0; i < count; i++)
        {
            switch ((Frame)frames[position++])
            {
                case Frame.Root or Frame.Body or Frame.Capture: result[i] = OdtSearchTextScanner.Frame.Outer; break;
                case Frame.Text or Frame.Transparent: result[i] = OdtSearchTextScanner.Frame.Container; break;
                case Frame.Index: result[i] = OdtSearchTextScanner.Frame.Index; break;
                case Frame.List: result[i] = OdtSearchTextScanner.Frame.List; break;
                case Frame.ListItem: result[i] = OdtSearchTextScanner.Frame.ListItem; break;
                case Frame.Skip: result[i] = OdtSearchTextScanner.Frame.Skip; break;
                default: return null;
            }
        }
        return result;
    }

    /// <summary>The element names of interest, spelled with the prefixes the root declares (LibreOffice uses the canonical ones).</summary>
    private (byte[] name, Name kind)[][] BuildNames(string? rootOpenTag)
    {
        _prefixMap = rootOpenTag is null ? null : PrefixMapOf(rootOpenTag);
        string P(string canonicalName) => _prefixMap is null ? canonicalName : MapPrefix(_prefixMap, canonicalName);
        var names = new Dictionary<string, Name>(StringComparer.Ordinal)
        {
            [P("text:p")] = Name.Paragraph, [P("text:h")] = Name.Heading, [P("table:table")] = Name.Table,
            [P("text:list")] = Name.List, [P("text:list-item")] = Name.ListItem, [P("text:list-header")] = Name.ListHeader,
            [P("text:section")] = Name.Section, [P("text:section-source")] = Name.SectionSource, [P("text:index-body")] = Name.IndexBody,
            // an index's title inside its body: a section of its own (LibreOffice xmloff txtimp.cxx CreateTextChildContext, XML_INDEX_TITLE)
            [P("text:index-title")] = Name.Section,
            [P("text:soft-page-break")] = Name.SoftPageBreak, [P("text:tracked-changes")] = Name.TrackedChanges,
            [P("text:numbered-paragraph")] = Name.NumberedParagraph, [P("text:note")] = Name.Note,
            [P("text:note-citation")] = Name.NoteCitation, [P("text:note-body")] = Name.NoteBody,
            [P("office:body")] = Name.OfficeBody, [P("office:text")] = Name.OfficeText,
            [P("office:font-face-decls")] = Name.FontFaceDecls, [P("office:styles")] = Name.Styles,
            [P("office:automatic-styles")] = Name.AutomaticStyles, [P("office:binary-data")] = Name.BinaryData,
            [P("office:annotation")] = Name.Annotation,
            [P("text:bookmark")] = Name.Bookmark, [P("text:bookmark-start")] = Name.Bookmark,
            [P("text:reference-mark")] = Name.Bookmark, [P("text:reference-mark-start")] = Name.Bookmark,
            [P("text:sequence-decl")] = Name.SequenceDecl, [P("text:user-field-decl")] = Name.UserFieldDecl,
            [P("text:sequence")] = Name.Sequence, [P("text:variable-set")] = Name.VariableSet,
        };
        foreach (string index in IndexElementNames) names[P(index)] = Name.IndexElement;
        foreach (string drawing in BodyDrawingNames) names[P(drawing)] = Name.Drawing;
        int longest = names.Keys.Max(key => key.Length);
        var buckets = new List<(byte[], Name)>[longest + 1];
        for (int i = 0; i < buckets.Length; i++) buckets[i] = new List<(byte[], Name)>();
        foreach (KeyValuePair<string, Name> entry in names) buckets[entry.Key.Length].Add((Encoding.UTF8.GetBytes(entry.Key), entry.Value));
        return buckets.Select(bucket => bucket.ToArray()).ToArray();
    }
}

/// <summary>A note referenced inside a block: its class, number (0 = custom mark), label and its text:note-body byte range.</summary>
public readonly record struct OdtNoteReference(int BlockIndex, WordDocumentNoteKind Kind, int Number, string Label, long BodyStart, long BodyEnd);
