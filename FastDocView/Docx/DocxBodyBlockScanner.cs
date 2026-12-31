using System.Globalization;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Streaming byte-level scan of word/document.xml. It never builds a DOM: it tracks element depth
/// and records the uncompressed byte offset where each child of &lt;w:body&gt; starts, the body's
/// end, the root element's opening tag (its namespace declarations are needed to parse a block in
/// isolation), each paragraph's style id (for headings), its list label (counted here, because a
/// windowed renderer never sees the earlier items), heading text, note references and a rough
/// text length (for scroll-height estimates). Fed in arbitrary chunks; state carries across chunk
/// boundaries. Text and tag bodies are skipped with vectorised span searches, and tag names are
/// compared as bytes against the dozen names that matter — no string per tag.
/// </summary>
internal sealed class DocxBodyBlockScanner
{
    private enum State { Text, TagOpen, TagName, TagBody, TagQuote, Comment, ProcessingInstruction, CData, DocumentType }

    private enum KnownTag : byte { Other, Body, Paragraph, Table, ContentControl, Text, ParagraphProperties, ParagraphStyle, OutlineLevel, NumberingId, NumberingLevel, FootnoteReference, EndnoteReference, FieldCharacter, FieldInstruction, SimpleField, DeletedContent, SectionProperties, PageSize, PageMargins, RightToLeftGutter, BookmarkStart, FootnoteProperties, EndnoteProperties, NoteNumberFormat, NoteNumberStart, NoteNumberRestart,
                                  SectionColumns, SectionColumn, SectionType, SectionRightToLeft, SectionTitlePage, SectionVerticalAlignment, PageBorders, PageBorderSide, PageNumberType, LastRenderedPageBreak, TextBoxContent,
                                  HeaderReference, FooterReference, AlternativeChoice, AlternativeFallback, TableRow, TableRowProperties, TableCell, VerticalMerge, CustomXml }

    private const int MaxRootTagBytes = 1 << 16;
    private const int MaxHeadingTextBytes = 600;
    private const int MaxTagNameBytes = 64;


    private readonly DocxDocumentParts.DocxListLabeller? _listLabeller;
    private readonly Func<string, int>? _headingLevelOfStyle;

    // heading text of the current body-level paragraph, when its style is a heading
    private int _currentHeadingLevel;
    // the level the paragraph itself says (w:outlineLvl), when its style is no heading: listed, not counted (WordDocumentHeading)
    private int _currentOwnLevel;
    /// <summary>The last block's own outline level as a heading's (0: none, or its style is a heading), also when it holds no text.</summary>
    internal int LastOwnLevel { get; private set; }
    private readonly MemoryStream _headingText = new();

    // note references: running auto-number per kind (footnote, endnote)
    private readonly int[] _noteAutoNumbers = new int[2];

    private State _state = State.Text;
    private long _offset;                       // uncompressed offset of the next byte to be fed
    private long _tagStartOffset;
    private int _depth;
    private int _bodyDepth = -1;                // depth inside <w:body>; -1 before/after the body
    private bool _isClosingTag;
    private bool _previousWasSlash;
    private byte _quoteChar;
    private int _markerMatched;                 // progress through "-->" / "?>" / "]]>"
    private readonly DocxDocumentTypeDeclarationSkipper _documentType = new();
    private bool _isFirstByteAfterBang;          // the byte after "<!" decides comment / CDATA / DOCTYPE

    private readonly byte[] _tagName = new byte[MaxTagNameBytes];
    private int _tagNameLength;
    private KnownTag _tag;
    private bool _isTagNameComplete;
    private readonly MemoryStream _tagAttributes = new();
    private bool _isCapturingAttributes;        // only for pStyle / numId / ilvl / note references
    private readonly MemoryStream _rootOpenTag = new();
    private bool _isRootTagDone;
    private bool _isInsideTextRun;              // inside <w:t>…</w:t>
    private bool _isInsideFieldInstruction;     // inside <w:instrText>…</w:instrText>
    // mc:Fallback after an mc:Choice: the renderer and the search show the Choice, so fields, note references and bookmarks
    // in the Fallback (Word's VML copy of a text box: the same SEQ captions again) are not followed or counted
    private int _fallbackDepth;
    private int _closedChoiceDepth = -1;        // depth of the last mc:Choice closed (its mc:Fallback sibling opens at it)
    private int _rowDepth = -1, _rowPropertiesDepth = -1;       // the last w:tr begun, its w:trPr while open
    private int _deletedRowDepth = -1;          // the open w:tr whose deletion is tracked (w:trPr / w:del): not drawn, so its fields are not followed either (counts as deleted content)
    private bool _isMarkDeleted;                // the paragraph's mark is a tracked deletion (w:pPr / w:rPr / w:del): it is part of the next one
    private int _deletedContentDepth;           // open w:del / w:moveFrom elements: fields inside them are not shown, so not followed

    // complex fields (w:fldChar begin / separate / end) open at the current position: instruction bytes + whether separated
    /// <summary>Open fields: code so far, separated, and the letter a separated one is stored with ('S', 'L' locked, 'D' dirty: WordFieldStack.Restore).</summary>
    private readonly List<(MemoryStream instruction, bool isSeparated, char state)> _openFields = new();
    private readonly Stack<MemoryStream> _instructionPool = new();
    private readonly Dictionary<string, int> _openFieldStackLookup = new(StringComparer.Ordinal);

    /// <summary>Per block: index into <see cref="OpenFieldStacks"/> of the fields open where the block starts, -1 = none.</summary>
    public List<int> BlockOpenFieldIds { get; } = new();
    /// <summary>Distinct stacks of open fields, outermost first: each "S" or "I" (separated or still in its instruction) + the instruction, joined by U+0001.</summary>
    public List<string> OpenFieldStacks { get; } = new();

    // the current body-level paragraph's pPr, resolved into a label when </w:pPr> closes
    private string? _currentStyleId;
    private int _currentNumId = -1;
    private int _currentLevel;
    // the paragraph open now ends a section: counted in its list when something in it is met (CountOpenParagraph)
    private bool _isCountPutOff;
    private int _putOffRunDepth = -1;                 // depth of the w:r open now in such a paragraph; -1: none

    private DocxTextContent _putOffText;              // the w:t or w:delText open now in such a paragraph
    private bool _isInPutOffDeletedText;              // it is a w:delText (told until it closes)

    // the w:sectPr being read: a body-level paragraph's pPr child (ends the section at that paragraph)
    // or the body's last child (ends the last section); -1 outside one
    private int _sectionDepth = -1;
    private int _openParagraphPropertiesDepth = -1;   // depth of the w:pPr open now (a paragraph's, at any depth)
    private int _openTables;                          // w:tbl elements open now: a cell paragraph's w:sectPr is not a section break
    private int? _sectionPageWidth, _sectionLeftMargin, _sectionRightMargin, _sectionGutter, _sectionTopMargin, _sectionBottomMargin;
    private bool _sectionRightToLeftGutter;
    // the rest of the w:sectPr's page layout (WordDocumentSection): paper height and orientation, header / footer distance,
    // columns (w:cols num / space / sep / equalWidth and its w:col children), break type, direction, title page, page number start
    private int? _sectionPageHeight, _sectionHeaderDistance, _sectionFooterDistance, _sectionPageNumberStart;
    private bool _sectionIsLandscape, _sectionIsRightToLeft, _sectionHasTitlePage;
    private WordDocumentVerticalAlignment _sectionVerticalAlignment;   // w:vAlign (ST_VerticalJc; absent = top)
    private readonly WordDocumentPageBorderSide[] _sectionBorders = new WordDocumentPageBorderSide[4];   // w:pgBorders top, left, bottom, right
    private bool _sectionBordersFromPage;                                // w:pgBorders w:offsetFrom page
    private WordDocumentPageBorderDisplay _sectionBordersDisplay;        // w:pgBorders w:display
    private int _sectionColumnNumber, _sectionColumnSpacing, _sectionColumnChildren, _sectionColumnChildSpacing;
    private bool _sectionHasColumnSeparator, _sectionHasEqualColumns;
    private WordDocumentSectionStart _sectionStart;
    private readonly List<bool> _sectionLandscapes = new();   // per section in SectionLayouts: w:orient landscape (a continuous break turning it is a new page)
    private readonly int _compatibilityMode;
    private readonly bool _isColumnBalanceOff;
    private int _textBoxContentDepth;                 // open w:txbxContent elements: a saved page break inside a text box is not the body's
    // the w:sectPr's w:footnotePr / w:endnotePr: which one is open (0 / 1, -1 none) and the values read so far per kind
    private int _sectionNoteKind = -1;
    private readonly WordDocumentNoteNumberRule[] _sectionNoteRules = new WordDocumentNoteNumberRule[2];
    private readonly bool _isGutterAtTop;
    // the w:sectPr's w:headerReference / w:footerReference: per slot (WordDocumentHeaderFooterSet order) the story id, 0 = an
    // explicit reference to no readable part (blank), -1 = left out (linked to the previous section's)
    private readonly int[] _sectionStories = new int[6];
    private string? _sectionPageNumberFormat;
    private readonly Func<string, string?>? _headerFooterPartOf;
    private readonly Dictionary<string, int> _headerFooterStoryLookup = new(StringComparer.Ordinal);
    /// <summary>The header / footer stories referenced so far: story id i + 1 is the package part (or, without a part resolver, the r:id) at i - in order of first reference.</summary>
    public List<string> HeaderFooterParts { get; } = new();

    /// <summary>Per section, in order: its last block (inclusive) and its text width in twips.</summary>
    public List<int> SectionLastBlocks { get; } = new();
    public List<int> SectionTextWidths { get; } = new();
    /// <summary>Per section: where the text column starts on the page (left margin + gutter, twips).</summary>
    public List<int> SectionColumnLefts { get; } = new();
    /// <summary>Per section: the top margin (a top gutter included) and the bottom margin (twips; see <see cref="WordDocumentSection"/>).</summary>
    public List<int> SectionTopMargins { get; } = new();
    public List<int> SectionBottomMargins { get; } = new();
    /// <summary>Per section: its footnote / endnote numbering (w:footnotePr / w:endnotePr in the w:sectPr; see <see cref="WordDocumentNoteNumberRule"/>).</summary>
    public List<WordDocumentNoteNumberRule> SectionFootnoteRules { get; } = new();
    public List<WordDocumentNoteNumberRule> SectionEndnoteRules { get; } = new();
    /// <summary>Per section: its whole page layout (<see cref="WordDocumentSection"/>; FirstBlockIndex unused - see <see cref="SectionLastBlocks"/>).</summary>
    public List<WordDocumentSection> SectionLayouts { get; } = new();
    /// <summary>Every w:lastRenderedPageBreak of the body, in body order (inside tables and content controls too, not in text boxes).</summary>
    public List<WordDocumentPageAnchor> PageAnchors { get; } = new();

    public List<long> BlockStartOffsets { get; } = new();
    public List<WordDocumentBlockKind> BlockKinds { get; } = new();
    public List<int> BlockTextLengths { get; } = new();
    public List<short> BlockStyleIds { get; } = new();           // index into StyleIdTable, -1 = none
    public List<string> StyleIdTable { get; } = new();
    /// <summary>Every list a w:numId of the body names, in text boxes and tracked changes of properties too (0, "no list", not).</summary>
    public HashSet<int> NamedLists { get; } = new();
    private int _lastNamedList;
    /// <summary>Where each block's list items start in <see cref="ListLabels"/>: they are the ones up to the next block's start (<see cref="ListItemsEnd"/>).</summary>
    public List<int> BlockListStarts { get; } = new();
    internal int ListItemsEnd(int block) => block + 1 < BlockListStarts.Count ? BlockListStarts[block + 1] : ListLabels.End;
    public DocxListLabelTable ListLabels { get; }
    public List<WordDocumentHeading> Headings { get; } = new();
    public List<DocxNoteReference> NoteReferences { get; } = new();
    /// <summary><see cref="IDocxBlockTable.ListContextBefore"/> where this scan began at the body's start.</summary>
    internal string? ListContextBefore(int item, int? itemParagraph, int block, int? paragraph)
    {
        int end = ListItemsEnd(item), id = ListLabels.IdAt(BlockListStarts[item], end, itemParagraph ?? 0);
        return id == end ? null : ListLabels.ContextBefore(ListLabels, id, 0, ListLabels.IdAt(BlockListStarts[block], ListItemsEnd(block), paragraph ?? 0), before: null);
    }

    /// <summary>Bookmarks (w:bookmarkStart w:name) and the block each one is in - links, TOC entries and REF fields jump by them.</summary>
    public List<string> BookmarkNames { get; } = new();
    public List<int> BookmarkBlocks { get; } = new();
    public long BodyEndOffset { get; private set; } = -1;
    public string RootOpenTag => Encoding.UTF8.GetString(_rootOpenTag.ToArray());

    private readonly Dictionary<string, short> _styleIdLookup = new(StringComparer.Ordinal);

    /// <param name="compatibility">settings.xml: w:gutterAtTop (<see cref="WordDocumentPageSetup.GutterPlacement"/>), w:compat
    /// w:noColumnBalance and the compatibility mode (section break types).</param>
    /// <param name="headerFooterPartOf">document.xml.rels: a w:headerReference / w:footerReference r:id → its package part (null when the id
    /// names none). Without it a story is keyed by its r:id.</param>
    public DocxBodyBlockScanner(DocxDocumentParts.DocxListLabeller? listLabeller = null, Func<string, int>? headingLevelOfStyle = null, DocxHtml.DocxCompatibilitySettings? compatibility = null,
                                Func<string, string?>? headerFooterPartOf = null)
    {
        _headerFooterPartOf = headerFooterPartOf;
        _isGutterAtTop = compatibility?.IsGutterAtTop ?? false;
        _isColumnBalanceOff = compatibility?.IsColumnBalanceOff ?? false;
        _compatibilityMode = compatibility?.CompatibilityMode ?? 12;
        _listLabeller = listLabeller;
        ListLabels = new DocxListLabelTable(listLabeller);
        _headingLevelOfStyle = headingLevelOfStyle;
    }

    /// <summary>A w:tr of a body-level table itself: where it starts, with what opens around it (<see cref="DocxTableText.Row.Lead"/>), how many paragraphs of its block and what of <see cref="ListLabels"/> stand before it.</summary>
    internal readonly record struct RowMark(long Offset, int Paragraph, int ListItem);

    /// <summary>The rows of the body-level tables scanned; null: not kept.</summary>
    internal List<RowMark>? RowMarks { get; init; }
    private RowMark? _nextRow;                  // where the first content control or custom XML before the next row starts
    private int _nextRowDepth = -1;
    private int _outerRowDepth = -1;            // the open w:tr of the body-level table itself

    /// <summary>How many paragraphs of the last block were scanned (<see cref="DocxBlockListLabel.Paragraph"/>).</summary>
    internal int ParagraphsInBlock => _paragraphInBlock + 1;

    /// <summary>
    /// The table or content control that starts where this scan stands, between blocks, is not fed: what it holds is told. All that is asked of a scan it is passed in (a span's,
    /// <see cref="DocxCompactBlockTable"/>) and all that goes on after it: the block, its kind, its length of text, no style, and what it does to the lists.
    /// Nothing else of a block outlives it here but fields left open, which a span's scan does not know from before it either, and is not asked for.
    /// </summary>
    internal void PassTable(WordDocumentBlockKind kind, long length, int textLength, byte[] listRun)
    {
        if (_state != State.Text || _depth != _bodyDepth) throw new InvalidOperationException("A table or a control is passed where a block starts.");
        (_tag, _tagStartOffset, _closedChoiceDepth) = (kind == WordDocumentBlockKind.Table ? KnownTag.Table : KnownTag.ContentControl, _offset, -1);
        OnBodyChildStarted();
        BlockTextLengths[BlockTextLengths.Count - 1] = textLength;
        _listLabeller?.Pass(listRun);
        _offset += length;
    }

    /// <summary>Raised when a body child starts: its index in <see cref="BlockStartOffsets"/> and its offset (before its own content is seen).</summary>
    public event Action<int, long>? BlockStarted;

    /// <summary>
    /// Seeds a fresh scanner to continue at a body-level block start at <paramref name="offset"/> (the compact index
    /// rescans a span from its checkpoint's first block): the state is "between body children", the root tag is taken
    /// as already seen. Block indexes then count from 0 at that block.
    /// </summary>
    public void SeedAtBodyLevel(long offset)
    {
        if (BlockStartOffsets.Count > 0 || _offset != 0) throw new InvalidOperationException("Seed a scanner before feeding it.");
        _offset = offset;
        _depth = 1;
        _bodyDepth = 1;
        _isRootTagDone = true;
        _state = State.Text;
    }

    /// <summary>The stories known before this pass: a story's id is its place in <see cref="HeaderFooterParts"/>, and stays while the document is open.</summary>
    public void SeedStories(IEnumerable<string> parts)
    {
        foreach (string part in parts)
        {
            HeaderFooterParts.Add(part);
            _headerFooterStoryLookup[part] = HeaderFooterParts.Count;
        }
    }

    /// <summary>Call once after the last chunk: closes the last block's heading.</summary>
    public void Finish() => CloseHeading();

    public void Feed(byte[] chunk, int count)
    {
        var span = new ReadOnlySpan<byte>(chunk, 0, count);
        int position = 0;
        while (position < count)
        {
            switch (_state)
            {
                case State.Text:
                {
                    int next = span.Slice(position).IndexOf((byte)'<');
                    int textLength = next < 0 ? count - position : next;
                    if (textLength > 0) OnText(span.Slice(position, textLength));
                    position += textLength;
                    if (next < 0) break;
                    _tagStartOffset = _offset + position;
                    int consumed = TryProcessWholeTag(span.Slice(position + 1), chunk, position + 1);
                    if (consumed > 0) { position += 1 + consumed; break; }
                    _state = State.TagOpen;
                    if (!_isRootTagDone && _depth == 0) { _rootOpenTag.SetLength(0); _rootOpenTag.WriteByte((byte)'<'); }
                    position++;
                    break;
                }

                case State.TagOpen:
                {
                    byte b = span[position++];
                    CaptureRootTagByte(b);
                    _tagNameLength = 0;
                    _isTagNameComplete = false;
                    _isClosingTag = false;
                    _previousWasSlash = false;
                    _isCapturingAttributes = false;
                    _tagAttributes.SetLength(0);
                    if (b == (byte)'!') { _state = State.Comment; _markerMatched = 0; _isFirstByteAfterBang = true; }        // <!-- or <![CDATA[ (decided below)
                    else if (b == (byte)'?') { _state = State.ProcessingInstruction; _markerMatched = 0; }
                    else if (b == (byte)'/') { _isClosingTag = true; _state = State.TagName; }
                    else { _state = State.TagName; _tagName[_tagNameLength++] = b; }
                    break;
                }

                case State.TagName:
                {
                    ReadOnlySpan<byte> rest = span.Slice(position);
                    int end = IndexOfNameEnd(rest);
                    int take = end < 0 ? rest.Length : end;
                    int room = Math.Min(take, MaxTagNameBytes - _tagNameLength);
                    rest.Slice(0, room).CopyTo(_tagName.AsSpan(_tagNameLength));
                    _tagNameLength += room;
                    if (!_isRootTagDone && _depth == 0) _rootOpenTag.Write(chunk, position, take);
                    position += take;
                    if (end < 0) break;
                    OnTagNameComplete();
                    _state = State.TagBody;
                    break;
                }

                case State.TagBody:
                {
                    ReadOnlySpan<byte> rest = span.Slice(position);
                    int stop = rest.IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
                    int take = stop < 0 ? rest.Length : stop;
                    if (take > 0)
                    {
                        if (_isCapturingAttributes) _tagAttributes.Write(chunk, position, take);
                        if (!_isRootTagDone && _depth == 0) _rootOpenTag.Write(chunk, position, take);
                        _previousWasSlash = rest[take - 1] == (byte)'/';
                        position += take;
                    }
                    if (stop < 0) break;
                    byte b = span[position++];
                    if (b == (byte)'>')
                    {
                        CaptureRootTagByte(b);
                        OnTagEnd();
                        _state = State.Text;
                    }
                    else
                    {
                        if (_isCapturingAttributes) _tagAttributes.WriteByte(b);
                        CaptureRootTagByte(b);
                        _quoteChar = b;
                        _previousWasSlash = false;
                        _state = State.TagQuote;
                    }
                    break;
                }

                case State.TagQuote:
                {
                    ReadOnlySpan<byte> rest = span.Slice(position);
                    int close = rest.IndexOf(_quoteChar);
                    int take = close < 0 ? rest.Length : close + 1;
                    if (_isCapturingAttributes) _tagAttributes.Write(chunk, position, take);
                    if (!_isRootTagDone && _depth == 0) _rootOpenTag.Write(chunk, position, take);
                    position += take;
                    if (close >= 0) _state = State.TagBody;
                    break;
                }

                case State.Comment:
                {
                    // Entered on "<!": "<![CDATA[" ends with "]]>", "<!--" ends with "-->"; both end on '>'
                    // after their marker. The byte after '!' tells CDATA ("[") from a comment ("-") and
                    // from a <!DOCTYPE …> ("D"), whose internal subset may hold '>' and "-->".
                    byte b = span[position++];
                    bool isFirst = _isFirstByteAfterBang;
                    _isFirstByteAfterBang = false;
                    if (isFirst && b == (byte)'[') { _state = State.CData; _markerMatched = 0; break; }
                    if (isFirst && b == (byte)'D') { _state = State.DocumentType; _documentType.Reset(); break; }
                    if (b == (byte)'-') _markerMatched = Math.Min(2, _markerMatched + 1);
                    else if (b == (byte)'>' && _markerMatched == 2) _state = State.Text;
                    else _markerMatched = 0;
                    break;
                }

                case State.CData:
                {
                    byte b = span[position++];
                    if (b == (byte)']') _markerMatched = Math.Min(2, _markerMatched + 1);
                    else if (b == (byte)'>' && _markerMatched == 2) _state = State.Text;
                    else _markerMatched = 0;
                    break;
                }

                case State.DocumentType:
                    if (_documentType.Feed(span[position++])) _state = State.Text;
                    break;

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
        _offset += count;
    }

    /// <summary>
    /// The fast path: an element tag that lies whole in this chunk is handled with one search for
    /// '>' instead of a state-machine step per byte. Returns the bytes consumed after '<', or 0 to
    /// fall back to the state machine (tag crosses the chunk edge, is a comment / PI / CDATA, or has
    /// unbalanced quotes — a '>' inside an attribute value would otherwise be taken for the end).
    /// </summary>
    private int TryProcessWholeTag(ReadOnlySpan<byte> afterOpen, byte[] chunk, int chunkPosition)
    {
        int end = afterOpen.IndexOf((byte)'>');
        if (end <= 0) return 0;
        ReadOnlySpan<byte> tag = afterOpen.Slice(0, end);
        byte first = tag[0];
        if (first is (byte)'!' or (byte)'?') return 0;
        if (tag.IndexOfAny((byte)'"', (byte)0x27) >= 0)
        {
            int doubleQuotes = 0, singleQuotes = 0;
            foreach (byte b in tag) { if (b == (byte)'"') doubleQuotes++; else if (b == (byte)0x27) singleQuotes++; }
            if ((doubleQuotes & 1) != 0 || (singleQuotes & 1) != 0) return 0;
        }

        _isClosingTag = first == (byte)'/';
        int nameStart = _isClosingTag ? 1 : 0;
        int nameEndRelative = IndexOfNameEnd(tag.Slice(nameStart));
        int nameEnd = nameEndRelative < 0 ? tag.Length : nameStart + nameEndRelative;
        ReadOnlySpan<byte> name = tag.Slice(nameStart, nameEnd - nameStart);
        _tagNameLength = Math.Min(name.Length, MaxTagNameBytes);
        name.Slice(0, _tagNameLength).CopyTo(_tagName);
        _previousWasSlash = tag[tag.Length - 1] == (byte)'/';
        _isTagNameComplete = false;
        _isCapturingAttributes = false;
        OnTagNameComplete();

        if (!_isRootTagDone && _depth == 0)
        {
            _rootOpenTag.SetLength(0);
            _rootOpenTag.WriteByte((byte)'<');
            _rootOpenTag.Write(chunk, chunkPosition, Math.Min(end + 1, MaxRootTagBytes));
        }
        if (_isCapturingAttributes)
        {
            _tagAttributes.SetLength(0);
            _tagAttributes.Write(chunk, chunkPosition + nameEnd, tag.Length - nameEnd);
        }
        OnTagEnd();
        return end + 1;
    }

    private static int IndexOfNameEnd(ReadOnlySpan<byte> rest)
    {
        for (int i = 0; i < rest.Length; i++)
        {
            byte b = rest[i];
            if (b == (byte)'>' || b == (byte)'/' || b <= (byte)' ') return i;
        }
        return -1;
    }

    private void CaptureRootTagByte(byte b)
    {
        if (!_isRootTagDone && _depth == 0 && _rootOpenTag.Length < MaxRootTagBytes) _rootOpenTag.WriteByte(b);
    }

    private void OnText(ReadOnlySpan<byte> text)
    {
        if (_isInsideFieldInstruction && _fallbackDepth == 0 && _openFields.Count > 0 && !_openFields[_openFields.Count - 1].isSeparated)
            foreach (byte b in text) _openFields[_openFields.Count - 1].instruction.WriteByte(b);      // net48 MemoryStream has no span overload
        if (_isCountPutOff && (_isInsideTextRun || _isInPutOffDeletedText) && _putOffText.HoldsMore(text)) CountOpenParagraph();
        if (!_isInsideTextRun || BlockTextLengths.Count == 0) return;
        BlockTextLengths[BlockTextLengths.Count - 1] += text.Length;
        if ((_currentHeadingLevel | _currentOwnLevel) > 0 && _headingText.Length < MaxHeadingTextBytes)
        {
            ReadOnlySpan<byte> kept = text.Slice(0, (int)Math.Min(text.Length, MaxHeadingTextBytes - _headingText.Length));
            foreach (byte b in kept) _headingText.WriteByte(b);       // net48 MemoryStream has no span overload; ≤ 600 bytes
        }
    }

    private void OnTagNameComplete()
    {
        if (_isTagNameComplete) return;
        _isTagNameComplete = true;
        _tag = Classify(_tagName.AsSpan(0, _tagNameLength));
        if (_tag == KnownTag.Other && _sectionDepth >= 0) _tag = ClassifySectionChild(_tagName.AsSpan(0, _tagNameLength));
        if (_isClosingTag || _bodyDepth < 0) return;
        if (_isCountPutOff && _depth > _bodyDepth) LookForContent(_tagName.AsSpan(0, _tagNameLength));
        // The open paragraph's own pPr children: <w:pStyle> and <w:numPr>'s <w:numId>/<w:ilvl> (those of a w:pPrChange
        // stand deeper); and note references anywhere inside the body.
        _isCapturingAttributes = _tag switch
        {
            KnownTag.ParagraphStyle or KnownTag.NumberingId => _depth > _bodyDepth,      // all are named (DocxNamedIds); the paragraph's own count
            KnownTag.OutlineLevel => _headingLevelOfStyle is not null && _paragraphDepth == _bodyDepth && _depth == _bodyDepth + 2,      // as the style: a block's own paragraph
            KnownTag.NumberingLevel => _paragraphDepth >= 0 && _depth == _paragraphDepth + 3,
            KnownTag.VerticalMerge => _cellDepth >= 0 && _depth == _cellDepth + 2 && _mergedAwayDepth < 0,
            KnownTag.FootnoteReference or KnownTag.EndnoteReference or KnownTag.FieldCharacter or KnownTag.SimpleField => _depth > _bodyDepth,
            KnownTag.Text => _isCountPutOff && _depth > _bodyDepth,      // its xml:space (DocxTextContent)
            KnownTag.Other => _isInPutOffDeletedText,
            KnownTag.BookmarkStart => _depth >= _bodyDepth,      // also between paragraphs (a body child of its own)
            KnownTag.PageSize or KnownTag.PageMargins or KnownTag.RightToLeftGutter or KnownTag.SectionColumns or KnownTag.SectionType or KnownTag.SectionRightToLeft
                or KnownTag.SectionTitlePage or KnownTag.SectionVerticalAlignment or KnownTag.PageNumberType or KnownTag.HeaderReference or KnownTag.FooterReference => _sectionDepth >= 0 && _depth == _sectionDepth + 1,
            KnownTag.SectionColumn => _sectionDepth >= 0 && _depth == _sectionDepth + 2,
            KnownTag.PageBorders => _sectionDepth >= 0 && _depth == _sectionDepth + 1,
            KnownTag.PageBorderSide => _sectionDepth >= 0 && _depth == _sectionDepth + 2,
            KnownTag.FootnoteProperties or KnownTag.EndnoteProperties => _sectionDepth >= 0 && _depth == _sectionDepth + 1,
            KnownTag.NoteNumberFormat or KnownTag.NoteNumberStart or KnownTag.NoteNumberRestart => _sectionDepth >= 0 && _depth == _sectionDepth + 2 && _sectionNoteKind >= 0,
            _ => false,
        };
    }

    /// <summary>Tag name → known tag. Dispatch on the length first: one or two comparisons per tag (a linear scan of the table cost 0.5 µs per tag, most of the scan time).</summary>
    private static KnownTag Classify(ReadOnlySpan<byte> name)
    {
        // mc:Choice / mc:Fallback by local name (Markup Compatibility is the only vocabulary in document.xml with these names)
        if (name.EndsWith(":Choice"u8)) return KnownTag.AlternativeChoice;
        if (name.EndsWith(":Fallback"u8)) return KnownTag.AlternativeFallback;
        if (name.Length < 3 || name[0] != (byte)'w' || name[1] != (byte)':') return KnownTag.Other;
        switch (name.Length)
        {
            case 3: return name[2] == (byte)'p' ? KnownTag.Paragraph : name[2] == (byte)'t' ? KnownTag.Text : KnownTag.Other;
            case 4: return name.SequenceEqual("w:tr"u8) ? KnownTag.TableRow : name.SequenceEqual("w:tc"u8) ? KnownTag.TableCell : KnownTag.Other;
            case 5:
                if (name.SequenceEqual("w:pPr"u8)) return KnownTag.ParagraphProperties;
                if (name.SequenceEqual("w:tbl"u8)) return KnownTag.Table;
                if (name.SequenceEqual("w:sdt"u8)) return KnownTag.ContentControl;
                if (name.SequenceEqual("w:del"u8)) return KnownTag.DeletedContent;
                return KnownTag.Other;
            case 6:
                if (name.SequenceEqual("w:body"u8)) return KnownTag.Body;
                if (name.SequenceEqual("w:ilvl"u8)) return KnownTag.NumberingLevel;
                if (name.SequenceEqual("w:pgSz"u8)) return KnownTag.PageSize;
                if (name.SequenceEqual("w:trPr"u8)) return KnownTag.TableRowProperties;
                return KnownTag.Other;
            case 7:
                if (name.SequenceEqual("w:numId"u8)) return KnownTag.NumberingId;
                if (name.SequenceEqual("w:pgMar"u8)) return KnownTag.PageMargins;
                return KnownTag.Other;
            case 8:
                if (name.SequenceEqual("w:pStyle"u8)) return KnownTag.ParagraphStyle;
                if (name.SequenceEqual("w:sectPr"u8)) return KnownTag.SectionProperties;
                if (name.SequenceEqual("w:numFmt"u8)) return KnownTag.NoteNumberFormat;
                if (name.SequenceEqual("w:vMerge"u8)) return KnownTag.VerticalMerge;
                return KnownTag.Other;
            case 9: return name.SequenceEqual("w:fldChar"u8) ? KnownTag.FieldCharacter : KnownTag.Other;
            case 10: return name.SequenceEqual("w:moveFrom"u8) ? KnownTag.DeletedContent : name.SequenceEqual("w:numStart"u8) ? KnownTag.NoteNumberStart : KnownTag.Other;
            case 11: return name.SequenceEqual("w:customXml"u8) ? KnownTag.CustomXml : name.SequenceEqual("w:instrText"u8) ? KnownTag.FieldInstruction : name.SequenceEqual("w:fldSimple"u8) ? KnownTag.SimpleField
                          : name.SequenceEqual("w:rtlGutter"u8) ? KnownTag.RightToLeftGutter : name.SequenceEqual("w:endnotePr"u8) ? KnownTag.EndnoteProperties : KnownTag.Other;
            case 12: return name.SequenceEqual("w:footnotePr"u8) ? KnownTag.FootnoteProperties : name.SequenceEqual("w:numRestart"u8) ? KnownTag.NoteNumberRestart
                          : name.SequenceEqual("w:outlineLvl"u8) ? KnownTag.OutlineLevel : KnownTag.Other;
            case 13: return name.SequenceEqual("w:txbxContent"u8) ? KnownTag.TextBoxContent : KnownTag.Other;
            case 15: return name.SequenceEqual("w:bookmarkStart"u8) ? KnownTag.BookmarkStart : KnownTag.Other;
            case 23: return name.SequenceEqual("w:lastRenderedPageBreak"u8) ? KnownTag.LastRenderedPageBreak : KnownTag.Other;
            case 18: return name.SequenceEqual("w:endnoteReference"u8) ? KnownTag.EndnoteReference : KnownTag.Other;
            case 19: return name.SequenceEqual("w:footnoteReference"u8) ? KnownTag.FootnoteReference : KnownTag.Other;
            default: return KnownTag.Other;
        }
    }

    /// <summary>The w:sectPr children, looked for only inside one (w:bidi is also a frequent pPr child).</summary>
    private static KnownTag ClassifySectionChild(ReadOnlySpan<byte> name)
    {
        if (name.SequenceEqual("w:cols"u8)) return KnownTag.SectionColumns;
        if (name.SequenceEqual("w:col"u8)) return KnownTag.SectionColumn;
        if (name.SequenceEqual("w:type"u8)) return KnownTag.SectionType;
        if (name.SequenceEqual("w:bidi"u8)) return KnownTag.SectionRightToLeft;
        if (name.SequenceEqual("w:titlePg"u8)) return KnownTag.SectionTitlePage;
        if (name.SequenceEqual("w:vAlign"u8)) return KnownTag.SectionVerticalAlignment;
        if (name.SequenceEqual("w:pgBorders"u8)) return KnownTag.PageBorders;
        if (name.SequenceEqual("w:top"u8) || name.SequenceEqual("w:left"u8) || name.SequenceEqual("w:bottom"u8) || name.SequenceEqual("w:right"u8)
            || name.SequenceEqual("w:start"u8) || name.SequenceEqual("w:end"u8)) return KnownTag.PageBorderSide;
        if (name.SequenceEqual("w:pgNumType"u8)) return KnownTag.PageNumberType;
        if (name.SequenceEqual("w:headerReference"u8)) return KnownTag.HeaderReference;
        if (name.SequenceEqual("w:footerReference"u8)) return KnownTag.FooterReference;
        return KnownTag.Other;
    }

    private void OnTagEnd()
    {
        bool isSelfClosing = _previousWasSlash;

        if (_isClosingTag)
        {
            if (_tag == KnownTag.Text) _isInsideTextRun = false;
            _isInPutOffDeletedText = false;
            if (_tag == KnownTag.FieldInstruction) _isInsideFieldInstruction = false;
            if (_tag == KnownTag.DeletedContent && _deletedContentDepth > 0) _deletedContentDepth--;
            if (_tag == KnownTag.TextBoxContent && _textBoxContentDepth > 0) _textBoxContentDepth--;
            if (_tag == KnownTag.AlternativeFallback && _fallbackDepth > 0) _fallbackDepth--;
            _depth--;
            if (_depth == _putOffRunDepth) _putOffRunDepth = -1;
            if (_outerRowDepth < 0) { if (_depth == _nextRowDepth) (_nextRow, _nextRowDepth) = (null, -1); }
            else if (_tag == KnownTag.TableRow && _depth == _outerRowDepth) _outerRowDepth = -1;
            if (_tag == KnownTag.AlternativeChoice) _closedChoiceDepth = _depth;
            if (_tag == KnownTag.Body && _bodyDepth >= 0) { CloseHeading(); BodyEndOffset = _tagStartOffset; _bodyDepth = -1; }
            else if (_tag == KnownTag.ParagraphProperties && _paragraphDepth >= 0 && _depth == _paragraphDepth + 1)
            {
                // a heading counts before its own fields, a deleted one not at all (Word 16, word-automation-probe run 51491980241, cases
                // seq-in-heading and seq-after-deleted-heading)
                if (_depth == _bodyDepth + 1 && _currentHeadingLevel > 0 && !_isMarkDeleted) AddCount(Fields.WordFieldCount.OfHeading(_currentHeadingLevel));
                OnParagraphPropertiesClosed();
            }
            else if (_tag == KnownTag.Paragraph && _depth == _paragraphDepth) { _paragraphDepth = -1; _isCountPutOff = false; }
            else if (_tag == KnownTag.TableCell && _depth == _mergedAwayDepth) _mergedAwayDepth = -1;
            else if (_tag == KnownTag.TableRowProperties && _depth == _rowPropertiesDepth) _rowPropertiesDepth = -1;
            else if (_tag == KnownTag.TableRow && _depth == _deletedRowDepth) { _deletedRowDepth = -1; _deletedContentDepth--; }
            else if (_tag == KnownTag.SectionProperties && _sectionDepth >= 0 && _depth == _sectionDepth) OnSectionPropertiesClosed();
            if (_tag == KnownTag.ParagraphProperties && _depth == _openParagraphPropertiesDepth) _openParagraphPropertiesDepth = -1;
            if (_tag == KnownTag.Table && _bodyDepth >= 0 && _openTables > 0) _openTables--;
            return;
        }

        if (_depth == 0) _isRootTagDone = true;
        if (isSelfClosing && _depth == _putOffRunDepth) _putOffRunDepth = -1;       // <w:r/>
        if (isSelfClosing) _isInPutOffDeletedText = false;                          // <w:delText/>

        if (_bodyDepth >= 0 && _depth == _bodyDepth)
        {
            OnBodyChildStarted();
            // a bookmark between paragraphs is a body child: its block exists now, its name is read the same way
            if (_isCapturingAttributes && _tag == KnownTag.BookmarkStart) OnCapturedAttributes();
        }
        else if (_isCapturingAttributes) OnCapturedAttributes();

        // A document with several w:body elements (Apache POI's MultipleBodyBug.docx; POI's
        // TestXWPFWordExtractor.testMultipleBodyBug reads all of them): every body's children are
        // blocks, and the body ends at the last </w:body>.
        if (_tag == KnownTag.Body && _bodyDepth < 0) { _bodyDepth = _depth + 1; BodyEndOffset = -1; }
        // w:sectPr as the body's own child (the last section) or in a paragraph's pPr outside tables - a
        // body-level paragraph or one in a body-level content control (sdt > sdtContent > p > pPr).
        // A w:sectPrChange's older w:sectPr is not a pPr child and is not read.
        if (_tag == KnownTag.Paragraph && _bodyDepth >= 0 && _paragraphDepth < 0 && _textBoxContentDepth == 0 && _fallbackDepth == 0) OnParagraphStarted(isSelfClosing);
        if (RowMarks is not null && !isSelfClosing && _tag is KnownTag.ContentControl or KnownTag.CustomXml && _openTables == 1 && _outerRowDepth < 0 && _nextRow is null) (_nextRow, _nextRowDepth) = (new RowMark(_tagStartOffset, ParagraphsInBlock, ListLabels.End), _depth);
        if (_bodyDepth >= 0 && !isSelfClosing)
        {
            if (_tag == KnownTag.ParagraphProperties) _openParagraphPropertiesDepth = _depth;
            else if (_tag == KnownTag.Table) _openTables++;
            else if (_tag == KnownTag.TableRow)
            {
                _rowDepth = _depth;
                if (RowMarks is { } marks && _openTables == 1 && _outerRowDepth < 0)
                {
                    marks.Add(_nextRow ?? new RowMark(_tagStartOffset, ParagraphsInBlock, ListLabels.End));
                    (_nextRow, _nextRowDepth, _outerRowDepth) = (null, -1, _depth);
                }
            }
            else if (_tag == KnownTag.TableCell && _textBoxContentDepth == 0) _cellDepth = _depth;
            else if (_tag == KnownTag.TableRowProperties && _depth == _rowDepth + 1) _rowPropertiesDepth = _depth;
        }
        if (_tag == KnownTag.DeletedContent && _bodyDepth >= 0)
        {
            // Word 16 counts nothing in a deleted row (word-automation-probe run 51491980241, case seq-in-deleted-row, the changes shown)
            if (_rowPropertiesDepth >= 0 && _depth == _rowPropertiesDepth + 1 && _deletedRowDepth < 0) { _deletedRowDepth = _rowDepth; _deletedContentDepth++; }
            else if (_openParagraphPropertiesDepth == _bodyDepth + 1 && _depth == _bodyDepth + 3) _isMarkDeleted = true;
        }
        if (_tag == KnownTag.SectionProperties && _bodyDepth >= 0 && _sectionDepth < 0
            && (_depth == _bodyDepth || (_openTables == 0 && _openParagraphPropertiesDepth >= 0 && _depth == _openParagraphPropertiesDepth + 1)))
        {
            _sectionDepth = _depth;
            _sectionPageWidth = _sectionLeftMargin = _sectionRightMargin = _sectionGutter = _sectionTopMargin = _sectionBottomMargin = null;
            _sectionRightToLeftGutter = false;
            _sectionPageHeight = _sectionHeaderDistance = _sectionFooterDistance = _sectionPageNumberStart = null;
            _sectionIsLandscape = _sectionIsRightToLeft = _sectionHasTitlePage = _sectionHasColumnSeparator = _sectionHasEqualColumns = false;
            _sectionVerticalAlignment = WordDocumentVerticalAlignment.Top;
            Array.Clear(_sectionBorders, 0, 4);
            _sectionBordersFromPage = false;
            _sectionBordersDisplay = WordDocumentPageBorderDisplay.AllPages;
            _sectionColumnNumber = 1;
            _sectionColumnSpacing = -1;
            _sectionColumnChildren = _sectionColumnChildSpacing = 0;
            _sectionStart = WordDocumentSectionStart.NextPage;       // ST_SectionMark's default (PropertyMap.cxx:1663-1664)
            _sectionNoteKind = -1;
            for (int slot = 0; slot < _sectionStories.Length; slot++) _sectionStories[slot] = -1;
            _sectionPageNumberFormat = null;
            _sectionNoteRules[0] = WordDocumentNoteNumberRule.FootnoteDefault;
            _sectionNoteRules[1] = WordDocumentNoteNumberRule.EndnoteDefault;
            if (isSelfClosing) OnSectionPropertiesClosed();
        }
        if (_tag == KnownTag.Text && !isSelfClosing) _isInsideTextRun = true;
        if (_tag == KnownTag.FieldInstruction && !isSelfClosing && _bodyDepth >= 0) _isInsideFieldInstruction = true;
        if (_tag == KnownTag.DeletedContent && !isSelfClosing && _bodyDepth >= 0) _deletedContentDepth++;
        if (_tag == KnownTag.TextBoxContent && !isSelfClosing && _bodyDepth >= 0) _textBoxContentDepth++;
        if (_tag == KnownTag.LastRenderedPageBreak && _bodyDepth >= 0 && _depth > _bodyDepth && _textBoxContentDepth == 0 && _fallbackDepth == 0 && BlockStartOffsets.Count > 0)
        {
            // ECMA-376 17.3.3.13: where the producer's last layout started a page. It starts the page after the saved breaks
            // before it (the first page has none); at the block's start when none of the block's text came before it.
            int block = BlockStartOffsets.Count - 1;
            PageAnchors.Add(new WordDocumentPageAnchor(block, BlockTextLengths[block] == 0, PageAnchors.Count + 1));
        }
        if (_tag == KnownTag.AlternativeFallback && !isSelfClosing && _bodyDepth >= 0 && (_fallbackDepth > 0 || _closedChoiceDepth == _depth)) _fallbackDepth++;
        if (_tag == KnownTag.AlternativeChoice || _tag == KnownTag.AlternativeFallback) { } else if (_depth <= _closedChoiceDepth) _closedChoiceDepth = -1;
        if (!isSelfClosing) _depth++;
        _isCapturingAttributes = false;
    }

    private void OnBodyChildStarted()
    {
        CloseHeading();
        BlockStartOffsets.Add(_tagStartOffset);
        BlockKinds.Add(_tag switch
        {
            KnownTag.Paragraph => WordDocumentBlockKind.Paragraph,
            KnownTag.Table => WordDocumentBlockKind.Table,
            KnownTag.ContentControl => WordDocumentBlockKind.ContentControl,
            _ => WordDocumentBlockKind.Other,
        });
        BlockTextLengths.Add(0);
        BlockStyleIds.Add(-1);
        BlockListStarts.Add(ListLabels.End);
        BlockOpenFieldIds.Add(OpenFieldStackId());
        _currentHeadingLevel = _currentOwnLevel = LastOwnLevel = 0;
        _isMarkDeleted = false;
        _paragraphInBlock = -1;
        _paragraphDepth = _cellDepth = _mergedAwayDepth = -1;
        ForgetListPlace();
        BlockStarted?.Invoke(BlockStartOffsets.Count - 1, _tagStartOffset);
    }

    /// <summary>
    /// The captured tag's attributes, as bytes: the frequent ones (a paragraph's style, numId and ilvl — every paragraph of
    /// the body) are read without a string per tag; the style id is interned from its bytes. The rarer ones go through a
    /// string as before.
    /// </summary>
    private void OnCapturedAttributes()
    {
        var attributes = new ReadOnlySpan<byte>(_tagAttributes.GetBuffer(), 0, (int)_tagAttributes.Length);
        switch (_tag)
        {
            case KnownTag.ParagraphStyle:
            {
                if (BlockStyleIds.Count == 0 || !TryAttributeValue(attributes, "w:val="u8, out ReadOnlySpan<byte> value)) return;
                short tableIndex = InternStyleId(value);
                if (_paragraphDepth < 0 || _depth != _paragraphDepth + 2) return;
                _currentStyleId = StyleIdTable[tableIndex];
                if (_depth != _bodyDepth + 2) return;            // in a cell or a control: the block has no style of its own
                _currentHeadingLevel = _headingLevelOfStyle?.Invoke(_currentStyleId) ?? 0;
                BlockStyleIds[BlockStyleIds.Count - 1] = tableIndex;
                return;
            }
            case KnownTag.OutlineLevel:
                // w:pStyle stands before it (CT_PPrBase); a heading style's level stays, whatever the paragraph says; 9 is body text
                if (_currentHeadingLevel == 0 && TryAttributeValue(attributes, "w:val="u8, out ReadOnlySpan<byte> outlineText) && TryParseInteger(outlineText, out int outline) && outline is >= 0 and <= 8)
                    _currentOwnLevel = LastOwnLevel = outline + 1;
                return;
            case KnownTag.NumberingId:
                if (BlockStyleIds.Count > 0 && TryAttributeValue(attributes, "w:val="u8, out ReadOnlySpan<byte> numIdText) && TryParseInteger(numIdText, out int numId))
                {
                    if (numId > 0 && numId != _lastNamedList) NamedLists.Add(_lastNamedList = numId);
                    if (_paragraphDepth >= 0 && _depth == _paragraphDepth + 3) _currentNumId = numId;
                }
                return;
            case KnownTag.NumberingLevel:
                if (BlockStyleIds.Count > 0 && TryAttributeValue(attributes, "w:val="u8, out ReadOnlySpan<byte> levelText) && TryParseInteger(levelText, out int level)) _currentLevel = level;
                return;
            case KnownTag.VerticalMerge:
                if (!TryAttributeValue(attributes, "w:val="u8, out ReadOnlySpan<byte> merge) || merge.SequenceEqual("continue"u8)) _mergedAwayDepth = _cellDepth;
                return;
            case KnownTag.Text or KnownTag.Other:
                _putOffText = new DocxTextContent(attributes);
                return;
            default:
                OnCapturedAttribute(Encoding.ASCII.GetString(_tagAttributes.GetBuffer(), 0, (int)_tagAttributes.Length));
                return;
        }
    }

    /// <summary>The value bytes of an attribute (up to the closing quote); false when absent or unterminated.</summary>
    internal static bool TryAttributeValue(ReadOnlySpan<byte> attributes, ReadOnlySpan<byte> attributeWithEquals, out ReadOnlySpan<byte> value)
    {
        value = default;
        int valueStart = attributes.IndexOf(attributeWithEquals);
        if (valueStart < 0) return false;
        valueStart += attributeWithEquals.Length + 1;                                  // past the opening quote
        if (valueStart > attributes.Length) return false;
        int valueEnd = attributes.Slice(valueStart).IndexOfAny((byte)'"', (byte)0x27);
        if (valueEnd < 0) return false;
        value = attributes.Slice(valueStart, valueEnd);
        return true;
    }

    /// <summary>int.TryParse (NumberStyles.Integer) over ASCII bytes: surrounding white space and a leading sign allowed, nothing else.</summary>
    internal static bool TryParseInteger(ReadOnlySpan<byte> text, out int value)
    {
        value = 0;
        int start = 0, end = text.Length;
        while (start < end && IsWhiteSpace(text[start])) start++;
        while (end > start && IsWhiteSpace(text[end - 1])) end--;
        if (start == end) return false;
        bool negative = false;
        if (text[start] == (byte)'-') { negative = true; start++; }
        else if (text[start] == (byte)'+') start++;
        if (start == end) return false;
        long result = 0;
        for (int i = start; i < end; i++)
        {
            int digit = text[i] - '0';
            if ((uint)digit > 9) return false;
            result = result * 10 + digit;
            if (result > (long)int.MaxValue + 1) return false;
        }
        if (negative) result = -result;
        if (result > int.MaxValue || result < int.MinValue) return false;
        value = (int)result;
        return true;
    }

    private static bool IsWhiteSpace(byte b) => b is (byte)' ' or (byte)0x09 or (byte)0x0A or (byte)0x0D;

    // style ids interned from their bytes: a lookup by the bytes' hash, the string made once per distinct id (ASCII-decoded, as before)
    private readonly Dictionary<int, List<(byte[] bytes, short index)>> _styleIdByBytes = new();

    private short InternStyleId(ReadOnlySpan<byte> bytes)
    {
        int hash = 17;
        foreach (byte b in bytes) hash = unchecked(hash * 31 + b);
        if (_styleIdByBytes.TryGetValue(hash, out List<(byte[] bytes, short index)>? candidates))
        {
            foreach ((byte[] known, short index) in candidates) if (bytes.SequenceEqual(known)) return index;
        }
        else _styleIdByBytes[hash] = candidates = new List<(byte[], short)>(1);
        string value = Encoding.ASCII.GetString(bytes.ToArray());
        if (!_styleIdLookup.TryGetValue(value, out short tableIndex))
        {
            tableIndex = (short)StyleIdTable.Count;
            StyleIdTable.Add(value);
            _styleIdLookup[value] = tableIndex;
        }
        candidates.Add((bytes.ToArray(), tableIndex));
        return tableIndex;
    }

    private void OnCapturedAttribute(string attributes)
    {
        if (_fallbackDepth > 0) return;     // the shown mc:Choice holds the same content
        if (_tag == KnownTag.BookmarkStart)
        {
            // The block the bookmark is in. One between paragraphs is a body child, scanned as an (empty) block of its own
            // right before the paragraph it marks, so a jump to it lands there. _GoBack is Word's "last edit position", not a
            // target. Names are attribute text: entities decoded.
            string? name = AttributeValue(attributes, "w:name=");
            if (string.IsNullOrEmpty(name) || name!.StartsWith("_GoBack", StringComparison.Ordinal)) return;
            BookmarkNames.Add(System.Net.WebUtility.HtmlDecode(name));
            BookmarkBlocks.Add(Math.Max(0, BlockStartOffsets.Count - 1));
            return;
        }
        if (BlockStyleIds.Count == 0) return;
        if (_tag == KnownTag.SimpleField)
        {
            // a w:fldSimple SEQ / AUTONUM / LISTNUM counts like a complex one (the renderer and the search count it)
            if (_deletedContentDepth > 0) return;
            foreach ((_, bool isSeparated, _) in _openFields) if (!isSeparated) return;
            var parsed = Fields.WordFieldInstruction.Parse(System.Net.WebUtility.HtmlDecode(AttributeValue(attributes, "w:instr=") ?? ""));
            if (Fields.WordFieldCount.Of(parsed) is { } simple) AddCount(simple);
            return;
        }
        if (_tag == KnownTag.FieldCharacter)
        {
            if (_deletedContentDepth > 0) return;                // the renderer skips deleted runs: their field characters do not count
            switch (AttributeValue(attributes, "w:fldCharType="))
            {
                case "begin":
                    MemoryStream instruction = _instructionPool.Count > 0 ? _instructionPool.Pop() : new MemoryStream();
                    instruction.SetLength(0);
                    _openFields.Add((instruction, false, FieldStateLetter(AttributeValue(attributes, "w:fldLock="), AttributeValue(attributes, "w:dirty="))));
                    if (_replacedResults.Count < _openFields.Count) _replacedResults.Add(false); else _replacedResults[_openFields.Count - 1] = false;
                    break;
                case "separate" when _openFields.Count > 0:
                    CountField(_openFields[_openFields.Count - 1].instruction);
                    _openFields[_openFields.Count - 1] = (_openFields[_openFields.Count - 1].instruction, true, _openFields[_openFields.Count - 1].state);
                    _replacedResults[_openFields.Count - 1] = ReplacesResult(_openFields.Count - 1);
                    break;
                case "end" when _openFields.Count > 0:
                    if (!_openFields[_openFields.Count - 1].isSeparated) CountField(_openFields[_openFields.Count - 1].instruction);
                    _instructionPool.Push(_openFields[_openFields.Count - 1].instruction);    // its text was read by now: reused by the next field
                    _openFields.RemoveAt(_openFields.Count - 1);
                    break;
            }
            return;
        }
        if (_tag == KnownTag.PageSize)
        {
            // w / h are the paper as laid out: a landscape page stores its turned size, w:orient is only a flag (LibreOffice
            // DomainMapper.cxx:822-838 reads w / h as they are and w:orient into IsLandscape alone, 2864-2882).
            _sectionPageWidth = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:w="));
            _sectionPageHeight = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:h="));
            _sectionIsLandscape = AttributeValue(attributes, "w:orient=") == "landscape";
            return;
        }
        if (_tag == KnownTag.SectionColumns)
        {
            // ECMA-376 17.6.4 cols; LibreOffice SectionColumnHandler.cxx:45-56 (num, space, sep, equalWidth)
            if (int.TryParse(AttributeValue(attributes, "w:num="), NumberStyles.Integer, CultureInfo.InvariantCulture, out int number)) _sectionColumnNumber = number;
            if (WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:space=")) is >= 0 and <= 31680 and var space) _sectionColumnSpacing = space;
            _sectionHasColumnSeparator = IsOnAttribute(AttributeValue(attributes, "w:sep="), absentIsOn: false);
            _sectionHasEqualColumns = IsOnAttribute(AttributeValue(attributes, "w:equalWidth="), absentIsOn: false);
            return;
        }
        if (_tag == KnownTag.SectionColumn)
        {
            // an unequal-width column (w:col w:w / w:space): counted, its spacing averaged (WordDocumentSection keeps one spacing)
            _sectionColumnChildren++;
            if (WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:space=")) is > 0 and <= 31680 and var columnSpace) _sectionColumnChildSpacing += columnSpace;
            return;
        }
        if (_tag == KnownTag.SectionType)
        {
            // ST_SectionMark (17.18.77); an unknown value keeps the default (nextPage)
            _sectionStart = AttributeValue(attributes, "w:val=") switch
            {
                "continuous" => WordDocumentSectionStart.Continuous,
                "evenPage" => WordDocumentSectionStart.EvenPage,
                "oddPage" => WordDocumentSectionStart.OddPage,
                "nextColumn" => WordDocumentSectionStart.NextColumn,
                _ => WordDocumentSectionStart.NextPage,
            };
            return;
        }
        if (_tag == KnownTag.SectionRightToLeft) { _sectionIsRightToLeft = IsOnAttribute(AttributeValue(attributes, "w:val="), absentIsOn: true); return; }
        if (_tag == KnownTag.SectionTitlePage) { _sectionHasTitlePage = IsOnAttribute(AttributeValue(attributes, "w:val="), absentIsOn: true); return; }
        if (_tag == KnownTag.SectionVerticalAlignment)
        {
            // ST_VerticalJc (LibreOffice DomainMapper.cxx:3340-3360): center, both (justified), bottom; anything else is top
            _sectionVerticalAlignment = AttributeValue(attributes, "w:val=") switch
            {
                "center" => WordDocumentVerticalAlignment.Center,
                "both" => WordDocumentVerticalAlignment.Justified,
                "bottom" => WordDocumentVerticalAlignment.Bottom,
                _ => WordDocumentVerticalAlignment.Top,
            };
            return;
        }
        if (_tag == KnownTag.PageNumberType)
        {
            if (int.TryParse(AttributeValue(attributes, "w:start="), NumberStyles.Integer, CultureInfo.InvariantCulture, out int start) && start >= 0) _sectionPageNumberStart = start;
            // w:fmt (ST_NumberFormat) as written; Word's default when absent is decimal ([MS-OI29500] 2.1.219 c), kept as null
            string? format = AttributeValue(attributes, "w:fmt=");
            _sectionPageNumberFormat = string.IsNullOrEmpty(format) || format == "decimal" ? null : format;
            return;
        }
        if (_tag is KnownTag.HeaderReference or KnownTag.FooterReference)
        {
            OnHeaderFooterReference(_tag == KnownTag.FooterReference, AttributeValue(attributes, "w:type="), AttributeValue(attributes, "r:id="));
            return;
        }
        if (_tag == KnownTag.PageBorders)
        {
            _sectionBordersFromPage = AttributeValue(attributes, "w:offsetFrom=") == "page";
            _sectionBordersDisplay = AttributeValue(attributes, "w:display=") switch
            {
                "firstPage" => WordDocumentPageBorderDisplay.FirstPage,
                "notFirstPage" => WordDocumentPageBorderDisplay.NotFirstPage,
                _ => WordDocumentPageBorderDisplay.AllPages,
            };
            return;
        }
        if (_tag == KnownTag.PageBorderSide)
        {
            // ECMA-376 17.6.10 pgBorders: w:val (ST_Border), w:sz (eighths of a point), w:color, w:space (points)
            int side = _tagName.AsSpan(0, _tagNameLength) switch
            {
                var n when n.SequenceEqual("w:top"u8) => 0,
                var n when n.SequenceEqual("w:left"u8) || n.SequenceEqual("w:start"u8) => 1,
                var n when n.SequenceEqual("w:bottom"u8) => 2,
                _ => 3,
            };
            int.TryParse(AttributeValue(attributes, "w:sz="), NumberStyles.Integer, CultureInfo.InvariantCulture, out int size);
            int.TryParse(AttributeValue(attributes, "w:space="), NumberStyles.Integer, CultureInfo.InvariantCulture, out int space);
            string? color = AttributeValue(attributes, "w:color=");
            // a side with no line is no side; a style the index does not list is kept as single (DocxRandomAccessIndex.BorderStyles)
            var read = new WordDocumentPageBorderSide(AttributeValue(attributes, "w:val="), Math.Min(Math.Max(size, 0), 96),
                                                      color is { Length: 6 } && color != "auto" ? color.ToUpperInvariant() : null, Math.Min(Math.Max(space, 0), 31));
            _sectionBorders[side] = !read.IsShown ? default : DocxRandomAccessIndex.IsStoredBorderStyle(read.Style!) ? read : read with { Style = "single" };
            return;
        }
        if (_tag == KnownTag.PageMargins)
        {
            // ECMA-376 17.6.11 pgMar: w:left / w:right (w:start / w:end in some producers), w:gutter.
            _sectionLeftMargin = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:left=") ?? AttributeValue(attributes, "w:start="));
            _sectionRightMargin = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:right=") ?? AttributeValue(attributes, "w:end="));
            _sectionGutter = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:gutter="));
            // w:top / w:bottom are ST_SignedTwipsMeasure: negative = the header / footer may not push the text, same distance.
            _sectionTopMargin = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:top="));
            _sectionBottomMargin = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:bottom="));
            _sectionHeaderDistance = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:header="));
            _sectionFooterDistance = WordDocumentPageSetup.ParseTwips(AttributeValue(attributes, "w:footer="));
            return;
        }
        if (_tag == KnownTag.RightToLeftGutter)
        {
            // CT_OnOff: present = on unless w:val is false / 0 / off
            _sectionRightToLeftGutter = AttributeValue(attributes, "w:val=") is not ("0" or "false" or "off");
            return;
        }
        if (_tag is KnownTag.FootnoteProperties or KnownTag.EndnoteProperties)
        {
            _sectionNoteKind = _tag == KnownTag.FootnoteProperties ? 0 : 1;
            return;
        }
        if (_tag is KnownTag.NoteNumberFormat or KnownTag.NoteNumberStart or KnownTag.NoteNumberRestart)
        {
            OnSectionNoteProperty(AttributeValue(attributes, "w:val="));
            return;
        }
        if (_tag is KnownTag.FootnoteReference or KnownTag.EndnoteReference)
        {
            // a note reference in a field's code is a placeholder in that code, as the renderer and the search route it
            // (WordFieldStack.Route): WordFieldInstruction reads it for Word's field-type rule (a broken keyword: no type)
            for (int i = _openFields.Count - 1; i >= 0; i--)
            {
                if (!_openFields[i].isSeparated) { foreach (byte b in NoteMarkPlaceholderUtf8) _openFields[i].instruction.WriteByte(b); break; }
                // the result of a no-type field inside a code adds nothing to that code (WordFieldStack.Route: Suppressed)
                MemoryStream code = _openFields[i].instruction;
                if (Fields.WordFieldInstruction.Parse(System.Net.WebUtility.HtmlDecode(Encoding.UTF8.GetString(code.GetBuffer(), 0, (int)code.Length))).Name == Fields.WordFieldInstruction.NoTypeName) break;
            }
            if (IsInReplacedResult()) return;   // gone with the replaced result: not numbered, not listed (as the renderer drops its mark)
            OnNoteReference(_tag == KnownTag.FootnoteReference ? WordDocumentNoteKind.Footnote : WordDocumentNoteKind.Endnote, attributes);
        }
    }

    /// <summary>Per open field: its saved result is replaced (WordFieldStack.ReplacesSavedResult), set at its separator.</summary>
    private readonly List<bool> _replacedResults = new();

    /// <summary>Whether a top-level separated field's saved result is replaced (as WordFieldStack routes it: Suppressed).</summary>
    private bool ReplacesResult(int index)
    {
        for (int i = 0; i < index; i++) if (!_openFields[i].isSeparated) return false;   // inside another field's code: part of that code
        MemoryStream code = _openFields[index].instruction;
        char state = _openFields[index].state;
        return Fields.WordFieldStack.ReplacesSavedResult(System.Net.WebUtility.HtmlDecode(Encoding.UTF8.GetString(code.GetBuffer(), 0, (int)code.Length)),
                                                         state == 'D', state == 'L');
    }

    /// <summary>Inside the result of a field whose saved result is replaced (any open separated field, not in a code).</summary>
    private bool IsInReplacedResult()
    {
        for (int i = 0; i < _openFields.Count; i++)
        {
            if (!_openFields[i].isSeparated) return false;
            if (_replacedResults[i]) return true;
        }
        return false;
    }

    private static readonly byte[] NoteMarkPlaceholderUtf8 = Encoding.UTF8.GetBytes(Fields.WordFieldRuby.NoteMarkPlaceholderText);

    /// <summary>
    /// Word numbers notes in reference order, separately per kind; a reference with
    /// w:customMarkFollows shows the run text after it instead of a number (Number 0).
    /// </summary>
    private void OnNoteReference(WordDocumentNoteKind kind, string attributes)
    {
        if (!int.TryParse(AttributeValue(attributes, "w:id="), out int id)) return;
        string? customMark = AttributeValue(attributes, "w:customMarkFollows=");
        bool isCustomMark = DocxOnOff.IsOn(customMark);
        int number = isCustomMark ? 0 : ++_noteAutoNumbers[(int)kind];
        NoteReferences.Add(new DocxNoteReference(BlockStartOffsets.Count - 1, kind, id, number));
    }

    /// <summary>
    /// The fields open where a block starts (a HYPERLINK field result can run across paragraphs; a renderer that starts at
    /// this block needs it), interned: a table of contents field open over thousands of blocks is one string.
    /// </summary>
    /// <summary>
    /// The counted fields (SEQ, AUTONUM, LISTNUM; their results cached or not) and the headings (they start SEQ \s over; an empty one too), in
    /// order: the block each is in, and what it does. A field counts where its code ends, a block's heading after the fields in it.
    /// </summary>
    public List<int> CountBlocks { get; } = new();
    public List<Fields.WordFieldCount> Counts { get; } = new();
    private readonly Dictionary<Fields.WordFieldCount, Fields.WordFieldCount> _distinctCounts = new();

    private void AddCount(Fields.WordFieldCount count)
    {
        if (_distinctCounts.TryGetValue(count, out Fields.WordFieldCount? known)) count = known; else _distinctCounts[count] = count;
        CountBlocks.Add(Math.Max(0, BlockStartOffsets.Count - 1));
        Counts.Add(count);
    }

    private DocxCounterStates? _counterStates;

    /// <summary>The counters and the open fields where a block starts (one started already), as the index gives them.</summary>
    internal string? OpenFieldsAt(int block)
        => DocxCounterStates.Joined((_counterStates ??= new DocxCounterStates(new DocxCountList(CountBlocks, Counts))).TextAt(block),
                                    BlockOpenFieldIds[block] is var id and >= 0 ? OpenFieldStacks[id] : null);

    /// <summary>The headings in blocks [<paramref name="first"/>, <paramref name="end"/>) (<see cref="DocxCounterStates.HeadingsIn"/>).</summary>
    internal IEnumerable<(int Block, int Level)> HeadingsIn(int first, int end) => (_counterStates ??= new DocxCounterStates(new DocxCountList(CountBlocks, Counts))).HeadingsIn(first, end);

    private void CountField(MemoryStream instruction)
    {
        for (int i = 0; i < _openFields.Count - 1; i++) if (!_openFields[i].isSeparated) return;   // inside another field's code: part of that code
        string code = System.Net.WebUtility.HtmlDecode(Encoding.UTF8.GetString(instruction.GetBuffer(), 0, (int)instruction.Length));
        var parsed = Fields.WordFieldInstruction.Parse(code);
        if (Fields.WordFieldCount.Of(parsed) is { } count) AddCount(count);
        if (parsed.Name is "XE" or "TA") IndexEntries.Add(Math.Max(0, BlockStartOffsets.Count - 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + "\u0001" + code);
    }

    /// <summary>Whether a field is still open where the scan ends: blocks after these see it.</summary>
    public bool LeavesFieldState => _openFields.Count > 0;

    /// <summary>XE / TA field codes and their blocks ("block U+0001 code"): an INDEX / TOA Word saved without a result is built from them.</summary>
    public List<string> IndexEntries { get; } = new();

    /// <summary>The letter a separated field is stored with: 'L' locked (w:fldLock wins: Word keeps its result), 'D' dirty, else 'S'.</summary>
    private static char FieldStateLetter(string? locked, string? dirty)
        => IsOnValue(locked) ? 'L' : IsOnValue(dirty) ? 'D' : 'S';

    private static bool IsOnValue(string? value) => value is "1" or "true" or "on";

    private int OpenFieldStackId()
    {
        if (_openFields.Count == 0) return -1;
        var stack = new StringBuilder();
        foreach ((MemoryStream instruction, bool isSeparated, char state) in _openFields)
        {
            if (stack.Length > 0) stack.Append('\u0001');
            stack.Append(isSeparated ? state : 'I')
                 .Append(System.Net.WebUtility.HtmlDecode(Encoding.UTF8.GetString(instruction.GetBuffer(), 0, (int)instruction.Length)));
        }
        string key = stack.ToString();
        if (!_openFieldStackLookup.TryGetValue(key, out int id))
        {
            id = OpenFieldStacks.Count;
            OpenFieldStacks.Add(key);
            _openFieldStackLookup[key] = id;
        }
        return id;
    }

    private void CloseHeading()
    {
        if ((_currentHeadingLevel | _currentOwnLevel) > 0 && BlockStartOffsets.Count > 0)
        {
            string text = System.Net.WebUtility.HtmlDecode(Encoding.UTF8.GetString(_headingText.GetBuffer(), 0, (int)_headingText.Length)).Trim();
            if (text.Length > 0) Headings.Add(new WordDocumentHeading(BlockStartOffsets.Count - 1, _currentHeadingLevel | _currentOwnLevel, text, _currentHeadingLevel == 0));
        }
        _currentHeadingLevel = _currentOwnLevel = 0;
        _headingText.SetLength(0);
    }

    /// <summary>
    /// The list and level the last paragraph itself names (-1: no list of its own): two lists over one definition number alike
    /// when each is scanned alone, so their labels do not tell them apart.
    /// </summary>
    internal (int NumId, int Level) LastListPlace => (_currentNumId, _currentLevel);

    // Every paragraph of the body counts in its list where it stands, in cells and content controls too, in one count through the document
    // (Word: scripts/word-cell-lists-probe.ps1; LibreOffice: SwNodeNum.cxx SwNodeNum::LessThan, by the place in the nodes array). Not those in
    // a text box: a story of its own in Word. Not those in a cell merged away (w:vMerge without "restart"): LibreOffice takes them out of the
    // count on import (unotbl.cxx SwXCell::setPropertyValue "VerticalMerge" -> SwTextNode::SetCountedInList(false)); Word counts the ones with text.
    private int _paragraphDepth = -1;       // the open paragraph's w:p
    private int _paragraphInBlock = -1;     // which of its block's paragraphs it is
    private bool _endsSection;              // its pPr holds a w:sectPr
    private int _cellDepth = -1;            // the innermost w:tc begun last
    private int _mergedAwayDepth = -1;      // the outermost open w:tc that is merged away

    private void OnParagraphStarted(bool isSelfClosing)
    {
        _paragraphInBlock++;
        ForgetListPlace();
        if (!isSelfClosing) _paragraphDepth = _depth;
    }

    private void ForgetListPlace()
    {
        _currentStyleId = null;
        _currentNumId = -1;
        _currentLevel = 0;
        _isCountPutOff = false;
        _endsSection = false;
    }

    private void OnParagraphPropertiesClosed()
    {
        if (_listLabeller is null || _mergedAwayDepth >= 0) return;
        if (_endsSection) { _isCountPutOff = true; _putOffRunDepth = -1; }
        else CountOpenParagraph();
    }

    /// <summary>
    /// A paragraph that holds nothing but the end of its section is no item of its list: not counted, no label. A .docx's numbers
    /// are Word's (scripts/word-section-mark-probe.ps1, runs 51504212731, 51682135614, 51682902882, 51683550771). Counted: anything in a
    /// run but its properties, a link, a simple field and a content control whatever is in them, an equation with something in it. Not
    /// counted: bookmarks, a comment's range, a run with nothing in it, a tracked change of the paragraph mark, a smart tag, custom XML
    /// and a tracked change with none of the former in them, white space without xml:space="preserve" (<see cref="DocxTextContent"/>).
    /// LibreOffice mostly agrees: it takes the paragraph out on import, or keeps it without its numbering when it is its section's only one (writerfilter
    /// DomainMapper.cxx lcl_utext, bRemove and bNoNumbering). Where it does not: NOTES.md, the section on such a paragraph.
    /// </summary>
    private void LookForContent(ReadOnlySpan<byte> name)
    {
        if (name.SequenceEqual("w:r"u8)) { _putOffRunDepth = _depth; return; }
        // w:t and w:delText count by their text (OnText, DocxTextContent)
        _isInPutOffDeletedText = name.SequenceEqual("w:delText"u8);
        bool isInRun = _putOffRunDepth >= 0 && _depth == _putOffRunDepth + 1 && _tag is not (KnownTag.Text or KnownTag.LastRenderedPageBreak) && !_isInPutOffDeletedText
                       && !name.SequenceEqual("w:rPr"u8);
        // an equation counts by what is in it: the m:oMath, m:oMathPara and the latter's alignment alone are nothing
        bool isInEquation = name.StartsWith("m:"u8) && !name.StartsWith("m:oMath"u8) && !name.SequenceEqual("m:jc"u8);
        if (isInRun || isInEquation || _tag is KnownTag.SimpleField or KnownTag.ContentControl || name.SequenceEqual("w:hyperlink"u8)) CountOpenParagraph();
    }

    private void CountOpenParagraph()
    {
        _isCountPutOff = false;
        int numId = _currentNumId, level = _currentLevel;
        if (_listLabeller.Count(_currentStyleId, ref numId, ref level) is { } counters)
            ListLabels.Add(numId, level, counters, _paragraphInBlock);
    }

    /// <summary>Sizes the per-block lists for <paramref name="blocks"/> blocks (a span's count is known): no growth copies.</summary>
    internal void ReserveBlocks(int blocks)
    {
        // capped: a list of 16k longs is 128 KB, past it the arrays would land on the large-object heap (85 KB+ ones do
        // anyway for the longs; the cap keeps a huge span from reserving megabytes it may never scan)
        blocks = Math.Min(blocks, 16 * 1024);
        if (blocks <= 0) return;
        BlockStartOffsets.Capacity = Math.Max(BlockStartOffsets.Capacity, blocks);
        BlockKinds.Capacity = Math.Max(BlockKinds.Capacity, blocks);
        BlockTextLengths.Capacity = Math.Max(BlockTextLengths.Capacity, blocks);
        BlockStyleIds.Capacity = Math.Max(BlockStyleIds.Capacity, blocks);
        BlockListStarts.Capacity = Math.Max(BlockListStarts.Capacity, blocks);
        BlockOpenFieldIds.Capacity = Math.Max(BlockOpenFieldIds.Capacity, blocks);
    }

    /// <summary>
    /// A section ends at the paragraph whose pPr holds the w:sectPr, or - for the body's own w:sectPr -
    /// at the last block. Missing values take LibreOffice's Word-import defaults (Letter, 1 in margins).
    /// </summary>
    /// <summary>
    /// A w:sectPr's w:footnotePr / w:endnotePr child (ECMA-376 17.11.11 numFmt, 17.11.20 numStart, 17.11.19 numRestart).
    /// LibreOffice reads the same three into its one document-wide setting (sw/source/writerfilter/dmapper/DomainMapper.cxx:3170-3215,
    /// last section wins, eachSect as per chapter); Word numbers each section by its own (WordDocumentNoteNumberRule), which we follow.
    /// </summary>
    private void OnSectionNoteProperty(string? value)
    {
        if (value is null) return;
        WordDocumentNoteNumberRule rule = _sectionNoteRules[_sectionNoteKind];
        if (_tag == KnownTag.NoteNumberFormat) rule = rule with { Format = value };
        else if (_tag == KnownTag.NoteNumberStart) { if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int start) && start >= 0) rule = rule with { Start = start }; }
        else rule = rule with { Restart = value switch { "eachSect" => WordDocumentNoteRestart.EachSection, "eachPage" => WordDocumentNoteRestart.EachPage, _ => WordDocumentNoteRestart.Continuous } };
        _sectionNoteRules[_sectionNoteKind] = rule;
    }

    /// <summary>
    /// A w:headerReference / w:footerReference (ECMA-376 17.10.5 / 17.10.2): w:type default / first / even picks the slot. A
    /// missing or unknown type is ignored, as LibreOffice's tokenizer does (ooxml/Handler.cxx:175-230 keeps type 0, which
    /// OOXMLDocumentImpl.cxx:440-484 resolveHeader / resolveFooter skip). The r:id names the part through document.xml.rels
    /// (LibreOffice getSubStream by id alone); an id naming no part is a blank story that still breaks the link to the previous
    /// section (DomainMapper_Impl.cxx:4535-4548 clears link-to-previous once a reference is read).
    /// </summary>
    private void OnHeaderFooterReference(bool isFooter, string? type, string? relationshipId)
    {
        int slot = type switch { "default" => 0, "first" => 1, "even" => 2, _ => -1 };
        if (slot < 0) return;
        if (isFooter) slot += 3;
        string? key = relationshipId is null ? null : _headerFooterPartOf is null ? relationshipId : _headerFooterPartOf(System.Net.WebUtility.HtmlDecode(relationshipId));
        if (key is null) { _sectionStories[slot] = 0; return; }
        if (!_headerFooterStoryLookup.TryGetValue(key, out int story))
        {
            HeaderFooterParts.Add(key);
            story = HeaderFooterParts.Count;
            _headerFooterStoryLookup[key] = story;
        }
        _sectionStories[slot] = story;
    }

    /// <summary>
    /// The section's stories with linked-to-previous resolved: a type the section leaves out is the previous section's of the
    /// same type, and none in the first section ([MS-OI29500] 2.1.294 b, 2.1.295 b, 2.1.298 b, 2.1.299 b: Word inherits each
    /// type - odd from odd, first from first (even without w:titlePg) - from the previous section; ECMA-376 17.10.5 / 17.10.2:
    /// a blank one in the first section). LibreOffice copies the same per type (PropertyMap.cxx:1033-1147 copyHeaderFooter /
    /// CopyLastHeaderFooter; a first / even one only where its page style shows it, which the per-page choice does here).
    /// </summary>
    private WordDocumentHeaderFooterSet SectionStories(WordDocumentHeaderFooterSet previous)
    {
        int Slot(int slot, int inherited) => _sectionStories[slot] >= 0 ? _sectionStories[slot] : inherited;
        return new WordDocumentHeaderFooterSet(Slot(0, previous.HeaderDefault), Slot(1, previous.HeaderFirst), Slot(2, previous.HeaderEven),
                                               Slot(3, previous.FooterDefault), Slot(4, previous.FooterFirst), Slot(5, previous.FooterEven));
    }

    private void OnSectionPropertiesClosed()
    {
        bool isBodyLevel = _sectionDepth == _bodyDepth;
        _endsSection = !isBodyLevel;
        _sectionDepth = -1;
        if (BlockStartOffsets.Count == 0) return;
        var gutter = WordDocumentPageSetup.GutterPlacement(_sectionGutter ?? 0, _sectionRightToLeftGutter, _isGutterAtTop);
        int width = WordDocumentPageSetup.TextWidth(
            _sectionPageWidth ?? WordDocumentPageSetup.LetterPageWidthTwips,
            _sectionLeftMargin ?? WordDocumentPageSetup.DefaultMarginTwips,
            _sectionRightMargin ?? WordDocumentPageSetup.DefaultMarginTwips,
            gutter.WidthGutter);
        int columnLeft = WordDocumentPageSetup.ColumnLeft(_sectionLeftMargin ?? WordDocumentPageSetup.DefaultMarginTwips, gutter.LeftGutter);
        int topMargin = WordDocumentPageSetup.VerticalMargin(_sectionTopMargin ?? WordDocumentPageSetup.DefaultMarginTwips);
        if (topMargin >= 0) topMargin += WordDocumentPageSetup.TopGutter(_sectionGutter ?? 0, _isGutterAtTop);
        int bottomMargin = WordDocumentPageSetup.VerticalMargin(_sectionBottomMargin ?? WordDocumentPageSetup.DefaultMarginTwips);
        // The body-level w:sectPr is itself a block (kind Other) at the end: it closes the last section.
        int lastBlock = BlockStartOffsets.Count - 1;
        bool replacesLast = SectionLastBlocks.Count > 0 && SectionLastBlocks[SectionLastBlocks.Count - 1] >= lastBlock;
        if (replacesLast && isBodyLevel) return;
        int previousIndex = SectionLayouts.Count - (replacesLast ? 2 : 1);
        WordDocumentSection? previous = previousIndex >= 0 ? SectionLayouts[previousIndex] : null;
        WordDocumentSection layout = SectionLayout(width, columnLeft, topMargin, bottomMargin, previous, previousIndex >= 0 && _sectionLandscapes[previousIndex], isBodyLevel);
        if (replacesLast)
        {
            SectionTextWidths[SectionTextWidths.Count - 1] = width; SectionColumnLefts[SectionColumnLefts.Count - 1] = columnLeft;
            SectionTopMargins[SectionTopMargins.Count - 1] = topMargin; SectionBottomMargins[SectionBottomMargins.Count - 1] = bottomMargin;
            SectionFootnoteRules[SectionFootnoteRules.Count - 1] = _sectionNoteRules[0]; SectionEndnoteRules[SectionEndnoteRules.Count - 1] = _sectionNoteRules[1];
            SectionLayouts[SectionLayouts.Count - 1] = layout;
            _sectionLandscapes[_sectionLandscapes.Count - 1] = _sectionIsLandscape;
        }
        else
        {
            SectionLastBlocks.Add(lastBlock);
            SectionTextWidths.Add(width);
            SectionColumnLefts.Add(columnLeft);
            SectionTopMargins.Add(topMargin);
            SectionBottomMargins.Add(bottomMargin);
            SectionFootnoteRules.Add(_sectionNoteRules[0]);
            SectionEndnoteRules.Add(_sectionNoteRules[1]);
            SectionLayouts.Add(layout);
            _sectionLandscapes.Add(_sectionIsLandscape);
        }
    }

    /// <summary>
    /// The closing w:sectPr's page layout, read as LibreOffice's writerfilter does: paper size from w:pgSz w / h (Letter when
    /// absent: DomainMapper.cxx:2864-2869), w:pgMar header / footer (852-857), columns (2912-2950: equal width → w:num columns
    /// w:space apart; unequal → one per w:col, whose spacings we average; num 1 = none), w:type with its default and Word's
    /// rules (PropertyMap.cxx:1663-1696: none → nextPage; nextColumn acts as nextPage in compatibility mode 15+, in the first
    /// section, without columns or with another column count than the previous section; continuous acts as nextPage when
    /// the orientation changes), w:bidi (DomainMapper.cxx:2208-2213), w:titlePg (2558-2563), w:pgNumType w:start (1447-1449) and w:fmt (1451-1457),
    /// w:headerReference / w:footerReference (<see cref="OnHeaderFooterReference"/>, <see cref="SectionStories"/>).
    /// Columns are not balanced with w:compat w:noColumnBalance (SettingsTable.cxx:418) nor in the last section
    /// (PropertyMap.cxx:903: GetNoColumnBalance() || GetIsLastSectionGroup()).
    /// </summary>
    private WordDocumentSection SectionLayout(int width, int columnLeft, int topMargin, int bottomMargin, WordDocumentSection? previous, bool isPreviousLandscape, bool isLast)
    {
        int columns = Math.Max(1, _sectionColumnNumber), spacing = _sectionColumnSpacing;
        if (!_sectionHasEqualColumns && _sectionColumnChildren > 0)
        {
            columns = _sectionColumnChildren;
            if (columns > 1 && _sectionColumnChildSpacing > 0) spacing = _sectionColumnChildSpacing / (columns - 1);
        }
        WordDocumentSectionStart start = _sectionStart;
        if (start == WordDocumentSectionStart.NextColumn && (_compatibilityMode > 14 || previous is null || columns < 2 || columns != previous.Value.ColumnCount))
            start = WordDocumentSectionStart.NextPage;
        else if (start == WordDocumentSectionStart.Continuous && previous is not null && _sectionIsLandscape != isPreviousLandscape)
            start = WordDocumentSectionStart.NextPage;
        static int Distance(int? twips) => twips is >= 0 and <= 31680 ? twips.Value : -1;
        return new WordDocumentSection(0, width, columnLeft, topMargin, bottomMargin,
            PageWidthTwips: _sectionPageWidth is > 0 and <= 31680 * 2 ? _sectionPageWidth.Value : WordDocumentPageSetup.LetterPageWidthTwips,
            PageHeightTwips: _sectionPageHeight is > 0 and <= 31680 * 2 ? _sectionPageHeight.Value : WordDocumentPageSetup.LetterPageHeightTwips,
            ColumnCount: columns, ColumnSpacingTwips: columns > 1 ? spacing : -1, HasColumnSeparator: columns > 1 && _sectionHasColumnSeparator,
            Start: start, IsRightToLeft: _sectionIsRightToLeft, HasTitlePage: _sectionHasTitlePage, VerticalAlignment: _sectionVerticalAlignment,
            PageBorders: new WordDocumentPageBorders(_sectionBorders[0], _sectionBorders[1], _sectionBorders[2], _sectionBorders[3], _sectionBordersFromPage, _sectionBordersDisplay),
            IsColumnBalanceOff: columns > 1 && (_isColumnBalanceOff || isLast),
            HeaderDistanceTwips: Distance(_sectionHeaderDistance), FooterDistanceTwips: Distance(_sectionFooterDistance),
            PageNumberStart: _sectionPageNumberStart ?? -1, PageNumberFormat: _sectionPageNumberFormat,
            Headers: SectionStories(previous?.Headers ?? default));
    }

    /// <summary>ST_OnOff: on unless false / 0 / off; an absent attribute is on for an element's w:val (CT_OnOff), off for an optional flag attribute.</summary>
    private static bool IsOnAttribute(string? value, bool absentIsOn) => value is null ? absentIsOn : value is not ("0" or "false" or "off");

    private static string? AttributeValue(string attributes, string attributeWithEquals)
    {
        int valueStart = attributes.IndexOf(attributeWithEquals, StringComparison.Ordinal);
        if (valueStart < 0) return null;
        valueStart += attributeWithEquals.Length + 1;                                  // past the opening quote
        int valueEnd = attributes.IndexOfAny(['"', '\''], valueStart);
        return valueEnd < 0 ? null : attributes.Substring(valueStart, valueEnd - valueStart);
    }
}
