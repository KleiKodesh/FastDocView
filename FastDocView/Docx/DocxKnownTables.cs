namespace FastDocView.Docx;

/// <summary>What a scan of the body takes from a table or a content control, known without reading it (<see cref="DocxBodyBlockScanner.PassTable"/>).</summary>
internal interface IDocxKnownTable
{
    int Block { get; }
    WordDocumentBlockKind Kind { get; }
    long Bytes { get; }
    /// <summary>As a scan counts it (<see cref="DocxBodyBlockScanner.BlockTextLengths"/>).</summary>
    int ScannedTextLength { get; }
    /// <summary>What it does to its lists (<see cref="DocxHtml.DocxListRun"/>).</summary>
    byte[] ItemsRun { get; }
}

/// <summary>
/// The tables and content controls longer than a span is meant to be (<see cref="DocxRandomAccessIndex.AnchorSpanBytes"/>) that a scan of the edited body read: four numbers and what each does
/// to its lists, so that an edit of the paragraph beside one does not read it again. Nothing of its rows, paragraphs, items or labels. An edit lets go of those in its range; the others move with their blocks.
/// </summary>
internal sealed class DocxKnownTables
{
    private sealed record Known(int Block, WordDocumentBlockKind Kind, long Bytes, int ScannedTextLength, byte[] ItemsRun) : IDocxKnownTable;

    private readonly List<Known> _tables = [];

    public void Add(int block, WordDocumentBlockKind kind, long bytes, int scannedTextLength, byte[] itemsRun)
    {
        _tables.RemoveAll(table => table.Block == block);
        _tables.Add(new Known(block, kind, bytes, scannedTextLength, itemsRun));
    }

    /// <summary>The longest of blocks [<paramref name="first"/>, <paramref name="end"/>); null: none known.</summary>
    public IDocxKnownTable? LongestIn(int first, int end)
    {
        Known? longest = null;
        foreach (Known table in _tables) if (table.Block >= first && table.Block < end && !(table.Bytes <= longest?.Bytes)) longest = table;
        return longest;
    }

    /// <summary><paramref name="removed"/> blocks from <paramref name="first"/> on became <paramref name="added"/>.</summary>
    public void Changed(int first, int removed, int added)
    {
        _tables.RemoveAll(table => table.Block >= first && table.Block < first + removed);
        for (int i = 0; i < _tables.Count && added != removed; i++) if (_tables[i].Block >= first) _tables[i] = _tables[i] with { Block = _tables[i].Block + added - removed };
    }

    /// <summary>For tests: the bytes held.</summary>
    internal long BytesForTest => _tables.Sum(table => 16L + 8 + 8 + 4 + 4 + 4 + 8 + 24 + table.ItemsRun.Length);
    internal int CountForTest => _tables.Count;
}
