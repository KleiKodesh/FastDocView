using FastDocView.Html;

namespace FastDocView.DocBinary;

/// <summary>
/// The block state machine of a .doc's main text: fed the text's characters in CP order, it ends a paragraph at every
/// paragraph / cell / page mark, looks the paragraph's PAPX up once to tell table paragraphs and row ends apart, and
/// emits a block per paragraph or per whole table row (the rows a cell merged down ties are one: <see cref="WordMergedRows"/>), with its kind, list label (counted here,
/// <see cref="DocBinaryListCounter"/>) and heading. The index pass runs it over the whole text; the compact block
/// table runs the very same machine over one span (from an anchor's CP with the anchor's list state), so every value
/// it recovers equals the one the pass found.
/// </summary>
internal sealed class DocBinaryBlockScanner
{
    private const int MaxHeadingTextLength = 300;

    private readonly DocBinaryParagraphHtmlRenderer _renderer;
    private readonly DocBinaryStyleSheet _styles;
    private readonly DocBinaryListCounter _listCounter;
    private readonly Dictionary<string, int> _listLabelIds = new(StringComparer.Ordinal);
    private int _paragraphStart;
    private int _rowStart = -1;                     // first CP of the table row being collected, -1 outside a row
    private int _heldStart = -1;                    // first CP of the finished rows whose merged cells the next row may go on in: not a block yet
    private readonly WordMergedRows _mergedRows = new();

    public List<int> BlockStartCps { get; } = new();
    public List<WordDocumentBlockKind> BlockKinds { get; } = new();
    /// <summary>Per block: an index into <see cref="ListLabels"/>, -1 when the block is not a list item.</summary>
    public List<int> BlockListLabelIds { get; } = new();
    public List<string> ListLabels { get; } = new();
    /// <summary>Per block: an index into <see cref="ListContexts"/> (REF \w \r), -1 when the block is not a list item.</summary>
    public List<int> BlockListContextIds { get; } = new();
    public List<string> ListContexts { get; } = new();
    private readonly Dictionary<string, int> _listContextIds = new();
    public List<WordDocumentHeading> Headings { get; } = new();
    public int BlockCount => BlockStartCps.Count;
    /// <summary>
    /// Where the blocks added so far end: the first CP of the rows held or of the row being collected, else the next paragraph's
    /// start. The on-demand index pass stops its partial index here.
    /// </summary>
    public int AddedBlocksEndCp => _heldStart >= 0 ? _heldStart : _rowStart >= 0 ? _rowStart : _paragraphStart;

    /// <summary>Raised after a block is added, with its index and start CP and whether the list state captured by <see cref="PendingAnchorState"/> is for it.</summary>
    public event Action<int, int>? BlockAdded;

    /// <summary>
    /// The index pass asks for the list state at the start of the next block past a CP (an anchor): the scanner captures it
    /// at the next paragraph start outside a table row, before that paragraph's counter advances, and hands it over with the
    /// block that starts there.
    /// </summary>
    public int CaptureStateAtOrAfterCp { get; set; } = int.MaxValue;
    /// <summary>False for the search's scan: only block boundaries are needed, so no heading text is read.</summary>
    public bool CollectsHeadings { get; init; } = true;
    private (int cp, byte[] state)? _pendingState;
    public byte[]? StateOfLastBlock { get; private set; }

    public DocBinaryBlockScanner(DocBinaryParagraphHtmlRenderer renderer, DocBinaryStyleSheet styles, DocBinaryListDefinitions lists, int startCp = 0)
    {
        _renderer = renderer;
        _styles = styles;
        _listCounter = new DocBinaryListCounter(lists);
        _paragraphStart = startCp;
    }

    /// <summary>Restores the list-numbering state an anchor recorded (what the span's blocks count on from).</summary>
    public void ImportListState(byte[] state) => _listCounter.ImportState(state);

    /// <summary>Feeds one chunk of main-text characters starting at <paramref name="chunkCp"/>.</summary>
    public void Feed(char[] characters, int count, int chunkCp)
    {
        // 0x0C ends a paragraph only as a section mark (the last CP of a section); as a page break it is a character of its
        // paragraph: Word's hon-yosef.doc holds a heading's page break and text in one paragraph (word-pdf.yml paragraphInfo para 3,
        // its text on the next page), and LibreOffice reads it so (ww8par.cxx: a page break is inserted in the running paragraph)
        for (int i = 0; i < count; i++)
            if (characters[i] is '\r' or '\u0007' || characters[i] == '\u000C' && Array.BinarySearch(_renderer.SectionBoundaryCps, chunkCp + i + 1) >= 0)
                OnParagraphEnd(chunkCp + i + 1, characters[i]);
    }

    /// <summary>At the main text's end: closes an unfinished row or paragraph; a text with no mark at all is one block.</summary>
    public void Finish(int mainTextCharacterCount)
    {
        CloseOpenRow();
        if (_paragraphStart < mainTextCharacterCount) AddBlock(_paragraphStart, WordDocumentBlockKind.Paragraph);
        if (BlockStartCps.Count == 0) AddBlock(0, WordDocumentBlockKind.Paragraph);
    }

    /// <summary>
    /// Closes a row that has no row-end mark the way the pass does when the next non-table paragraph starts: an inner span's
    /// rescan stops at the next anchor (that paragraph's start) without seeing it, so the table calls this at the span's end.
    /// </summary>
    public void CloseOpenRow()
    {
        AddHeldRows();
        if (_rowStart >= 0) { AddBlock(_rowStart, WordDocumentBlockKind.TableRow); _rowStart = -1; }
    }

    private void AddHeldRows()
    {
        if (_heldStart >= 0) AddBlock(_heldStart, WordDocumentBlockKind.TableRow);
        _heldStart = -1;
        _mergedRows.Clear();
    }

    /// <summary>A row has ended: it joins the rows held, or is a block; one with cells merged down is held until the next row tells whether it goes on in them.</summary>
    private void EndRow(in DocBinaryParagraphHtmlRenderer.TableParagraphInfo row)
    {
        int start = _rowStart;
        _rowStart = -1;
        if (_heldStart < 0 && row.Cells?.Any(cell => cell.IsVerticalRestart) != true) { AddBlock(start, WordDocumentBlockKind.TableRow); return; }      // (nearly every row)
        if (_mergedRows.Follow(DocBinaryParagraphHtmlRenderer.CellsOf(row) ?? []))
        {
            start = _heldStart;
            if (_pendingState is { } pending && pending.cp > start) _pendingState = null;         // (no block begins there)
        }
        else if (_heldStart >= 0) AddBlock(_heldStart, WordDocumentBlockKind.TableRow);
        _heldStart = _mergedRows.IsOpen ? start : -1;
        if (_heldStart < 0) AddBlock(start, WordDocumentBlockKind.TableRow);
    }

    private void AddBlock(int start, WordDocumentBlockKind kind)
    {
        BlockStartCps.Add(start);
        BlockKinds.Add(kind);
        BlockListLabelIds.Add(-1);
        BlockListContextIds.Add(-1);
        StateOfLastBlock = _pendingState is { } pending && pending.cp == start ? pending.state : null;
        if (StateOfLastBlock is not null) _pendingState = null;
        BlockAdded?.Invoke(BlockStartCps.Count - 1, start);
    }

    private void SetListLabel(string label)
    {
        if (!_listLabelIds.TryGetValue(label, out int id)) { id = ListLabels.Count; ListLabels.Add(label); _listLabelIds[label] = id; }
        BlockListLabelIds[BlockListLabelIds.Count - 1] = id;
    }

    private void SetListContext(string context)
    {
        if (!_listContextIds.TryGetValue(context, out int id)) { id = ListContexts.Count; ListContexts.Add(context); _listContextIds[context] = id; }
        BlockListContextIds[BlockListContextIds.Count - 1] = id;
    }

    private void OnParagraphEnd(int end, char mark)
    {
        int start = _paragraphStart;
        _paragraphStart = end;
        if (_rowStart < 0 && start >= CaptureStateAtOrAfterCp && _pendingState is null) _pendingState = (start, _listCounter.ExportState());
        DocBinaryParagraphHtmlRenderer.TableParagraphInfo table = _renderer.ReadTableInfo(start, end);
        (WordParagraphFormatting formatting, int styleIndex) = _renderer.ResolveParagraph(start, end);
        // Every list paragraph advances its counter, cell paragraphs included — a list that runs through a table keeps counting.
        // One that holds nothing but the end of its section does not (Word: scripts/word-section-mark-probe.ps1, run 51504212731; LibreOffice
        // takes its numbering off, ww8par.cxx SwWW8ImplReader::HandlePageBreakChar).
        bool isCounted = mark != '\u000C' || end - start > 1;
        string? label = isCounted && formatting.NumberingId > 0 ? _listCounter.Next(formatting.NumberingId, formatting.NumberingLevel) : null;
        if (_renderer.IsWord6 && isCounted)
            label = _listCounter.NextWord6(formatting.Word6NumberingLevel, formatting.Word6Numbering, _renderer.Word6OutlineAt?.Invoke(start), _styles.Fonts);
        string? context = label is { Length: > 0 } ? _listCounter.ContextOf(formatting.NumberingId, formatting.NumberingLevel) : null;
        if (table.IsInTable || mark == '\u0007')
        {
            if (_rowStart < 0) _rowStart = start;
            if (table.IsRowEnd) EndRow(table);
            return;                                    // a row is one block: its cell paragraphs' labels are not shown yet
        }
        AddHeldRows();
        if (_rowStart >= 0) { AddBlock(_rowStart, WordDocumentBlockKind.TableRow); _rowStart = -1; }   // a row without its end mark
        AddBlock(start, WordDocumentBlockKind.Paragraph);
        if (label is { Length: > 0 }) SetListLabel(label);
        if (context is not null) SetListContext(context);
        if (!CollectsHeadings) return;
        int level = _styles.HeadingLevelOf(styleIndex);
        bool hasOwnLevel = level == 0 && formatting.OutlineLevel is >= 0 and <= 8;      // a heading style's level stays, whatever the paragraph says
        if (hasOwnLevel) level = formatting.OutlineLevel + 1;
        if (level > 0)
        {
            string text = _renderer.PlainText(start, Math.Min(end, start + MaxHeadingTextLength));
            if (text.Length > 0) Headings.Add(new WordDocumentHeading(BlockStartCps.Count - 1, level, text, hasOwnLevel));
        }
    }
}
