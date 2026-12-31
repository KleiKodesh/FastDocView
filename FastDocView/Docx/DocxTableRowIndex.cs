using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Where the rows of one table stand in its bytes and in its text (<see cref="DocxTableText"/>), so a letter in a cell reads its row and not the table. Numbers only:
/// per row its bytes (up to the next row) and its text, summed in groups of <see cref="GroupSize"/>; no text, no XML. Rows are the block's own w:tr: a table nested in a
/// cell is part of its row. What opens before a row (a content control, custom XML) is its, what closes after it too; what stands
/// around several rows is held once (<see cref="Around"/>), and a row read without the others gets those tags (<see cref="OpenOf"/>, <see cref="CloseOf"/>). An edit changes its rows' entries and their groups' sums. VS Code finds a place by the sums in its tree and changes those on the way up
/// (pieceTreeBase.ts <c>nodeAt</c>, <c>deleteNodeTail</c> calling <c>updateTreeMetadata</c>), with nothing read of the text beside it; here one level of sums stands in for the tree.
/// What a scan of the body takes from the table (<see cref="DocxBodyBlockScanner.PassTable"/>) is held as well: its text's length, how many paragraphs each row has, and what the
/// rows with list items do to their lists (<see cref="DocxTableRowItems"/>; a table without items holds none).
/// </summary>
internal sealed class DocxTableRowIndex : IDocxKnownTable
{
    internal const int GroupSize = 64;

    [Flags]
    internal enum RowFlags : byte { None = 0, HasText = 1, HasPageBreak = 2 }

    /// <param name="Bytes">From the row's start to the next row's (the last: to the block's end).</param>
    /// <param name="Text">Characters of its drawn paragraphs, one more for each (the mark after it; after the table's last paragraph there is none).</param>
    /// <param name="Paragraphs">As a scan counts them (<see cref="DocxBlockListLabel.Paragraph"/>).</param>
    /// <param name="Items">What it does to its lists (<see cref="DocxHtml.DocxListRun"/>); null: it holds no item.</param>
    internal readonly record struct Row(int Bytes, int Text, RowFlags Flags, int Paragraphs = 0, byte[]? Items = null);

    /// <summary>A content control or custom XML around rows <paramref name="First"/>..<paramref name="Last"/>, more than one: its opening tags, its closing ones, and the one around it (-1: none).</summary>
    internal readonly record struct Around(int First, int Last, string Open, string Close, int Outer);

    private const int ParagraphsShift = 2, Many = byte.MaxValue >> ParagraphsShift;

    private int[] _bytes, _text;
    /// <summary>A row's <see cref="RowFlags"/>, and above them its paragraphs; <see cref="Many"/>: as many or more, in <see cref="_many"/>.</summary>
    private byte[] _flags;
    private int[] _groupBytes, _groupText, _groupParagraphs;
    /// <summary>The rows of <see cref="Many"/> paragraphs or more, in order.</summary>
    private readonly List<(int Row, int Paragraphs)> _many = [];
    /// <summary>In document order, one around another before it.</summary>
    private readonly List<Around> _around = [];
    private DocxTableRowItems? _items;

    /// <summary>Moves when blocks before the table come or go.</summary>
    public int Block { get; set; }
    public WordDocumentBlockKind Kind => WordDocumentBlockKind.Table;
    /// <summary>Whether a scan finds in the table what is held of it here: rows that start where these do, and no paragraph before the first. Else a scan reads it.</summary>
    public bool IsKnownToScan { get; private set; }
    /// <summary>False: made for an edit that puts another table in this one's place, which asks where its texts are and nothing of a scan.</summary>
    public bool IsScanned { get; }
    public int ScannedTextLength { get; private set; }
    public byte[] ItemsRun => _items?.Run ?? DocxHtml.DocxListRun.Empty;
    /// <summary>The prefix of the table's tags ("w:").</summary>
    public string Prefix { get; }
    /// <summary>The bytes before the first row: the table's tag, properties and grid.</summary>
    public int HeadBytes { get; }
    /// <summary>Whether text stands in them, in an element that holds no rows.</summary>
    private readonly bool _headHasText;
    public int RowCount => _bytes.Length;
    public long Bytes => HeadBytes + Sum(_groupBytes);

    /// <summary>For tests: what is held for each row.</summary>
    internal double BytesPerRowForTest => RowCount == 0 ? 0 : (_bytes.Length * 4.0 + _text.Length * 4.0 + _flags.Length + _groupBytes.Length * 12.0 + _many.Count * 8.0 + _around.Sum(one => 40.0 + 2 * one.Open.Length) + (_items?.BytesForTest() ?? 0)) / RowCount;

    /// <summary>The index of a table just read. Throws what its text is refused for (<see cref="DocxTableText.Text"/>).</summary>
    /// <param name="scan">The table scanned on its own from offset 0, its rows marked (<see cref="DocxBodyBlockScanner.RowMarks"/>); null: only its texts' places are asked for (<see cref="IsScanned"/>).</param>
    public DocxTableRowIndex(int block, DocxTableText table, DocxBodyBlockScanner? scan)
    {
        Block = block;
        Prefix = table.Prefix;
        Row[] rows = RowsOf(table);
        string head = rows.Length == 0 ? table.Xml : table.Xml.Substring(0, table.Root.Rows[0].Lead);
        HeadBytes = Encoding.UTF8.GetByteCount(head);
        _headHasText = HoldsText(head);
        (_bytes, _text, _flags, _groupBytes, _groupText, _groupParagraphs) = ([], [], [], [], [], []);
        IsScanned = scan is not null;
        IsKnownToScan = scan is not null && TakeScanned(rows, scan, HeadBytes);
        Replace(0, 0, rows, scan is { BlockTextLengths.Count: > 0 } ? scan.BlockTextLengths[0] : 0, IsKnownToScan);
        var open = new Stack<int>();
        foreach (DocxTableText.Wrapper one in table.Root.Wrappers)
        {
            while (open.Count > 0 && _around[open.Peek()].Last < one.FirstRow) open.Pop();
            _around.Add(new Around(one.FirstRow, one.LastRow, table.Xml.Substring(one.Start, one.ContentStart - one.Start), (one.Name == "sdt" ? $"</{Prefix}sdtContent>" : "") + $"</{Prefix}{one.Name}>", open.Count == 0 ? -1 : open.Peek()));
            open.Push(_around.Count - 1);
        }
    }

    /// <summary>Puts what a scan of a table with these rows found in each into it. False: the scan did not find these rows, or found paragraphs before them.</summary>
    /// <param name="firstRow">Where the first starts in what was scanned.</param>
    /// <param name="openBytes">How many bytes of tags stand before it there that are not its own (<see cref="OpenOf"/>).</param>
    public static bool TakeScanned(Row[] rows, DocxBodyBlockScanner scan, long firstRow, int openBytes = 0)
    {
        List<DocxBodyBlockScanner.RowMark> marks = scan.RowMarks!;
        if (rows.Length == 0 || marks.Count != rows.Length || scan.BlockStartOffsets.Count != 1 || scan.BlockKinds[0] != WordDocumentBlockKind.Table || marks[0].Paragraph != 0) return false;
        long start = firstRow;
        for (int i = 0; i < rows.Length; start += rows[i].Bytes, i++)
        {
            if (marks[i].Offset != (i == 0 ? start : start + openBytes)) return false;
            (int endParagraph, int endItem) = i + 1 < rows.Length ? (marks[i + 1].Paragraph, marks[i + 1].ListItem) : (scan.ParagraphsInBlock, scan.ListLabels.End);
            rows[i] = rows[i] with { Paragraphs = endParagraph - marks[i].Paragraph, Items = endItem == marks[i].ListItem ? null : scan.ListLabels.RunOf(marks[i].ListItem, endItem) };
        }
        return true;
    }

    /// <summary>The entries of a read table's rows.</summary>
    /// <param name="openBytes">As <see cref="TakeScanned"/>'s: they are not counted.</param>
    public static Row[] RowsOf(DocxTableText table, int openBytes = 0)
    {
        _ = table.Text;       // each paragraph's length
        List<DocxTableText.Row> read = table.Root.Rows;
        var rows = new Row[read.Count];
        int paragraph = 0;
        for (int i = 0; i < rows.Length; i++)
        {
            int start = read[i].Lead, end = i + 1 < rows.Length ? read[i + 1].Lead : table.Xml.Length, text = 0;
            for (; paragraph < table.Paragraphs.Count && table.Paragraphs[paragraph].Start < end; paragraph++) text += table.Paragraphs[paragraph].TextLength + 1;
            string xml = table.Xml.Substring(start, end - start);
            rows[i] = new Row(Encoding.UTF8.GetByteCount(xml) - (i == 0 ? openBytes : 0), text, (HoldsText(xml) ? RowFlags.HasText : 0) | (xml.IndexOf("<w:lastRenderedPageBreak", StringComparison.Ordinal) >= 0 ? RowFlags.HasPageBreak : 0));
        }
        return rows;
    }

    /// <summary>Whether a w:t holds something, as the index pass counts a block's text (<see cref="DocxBodyBlockScanner"/> OnText).</summary>
    private static bool HoldsText(string xml)
    {
        for (int at = 0; (at = xml.IndexOf("<w:t", at, StringComparison.Ordinal)) >= 0;)
        {
            at += 4;
            if (at >= xml.Length || xml[at] is not ('>' or ' ' or '\t' or '\r' or '\n')) continue;
            int close = xml.IndexOf('>', at);
            if (close < 0) return false;
            if (xml[close - 1] != '/' && close + 1 < xml.Length && xml[close + 1] != '<') return true;
            at = close;
        }
        return false;
    }

    public RowFlags FlagsOf(int row) => (RowFlags)_flags[row] & (RowFlags.HasText | RowFlags.HasPageBreak);
    public int BytesOf(int row) => _bytes[row];

    /// <summary>Whether the table holds text before <paramref name="row"/>. (Flags are looked at up to the first row that does.)</summary>
    public bool HasTextBefore(int row)
    {
        if (_headHasText) return true;
        for (int i = 0; i < row; i++) if ((FlagsOf(i) & RowFlags.HasText) != 0) return true;
        return false;
    }

    /// <summary>The row holding <paramref name="offset"/> of the table's text (a place before a mark is the end of the row before it), and where the row's text starts.</summary>
    public (int Row, int TextStart) AtText(int offset)
    {
        long total = TextTotal;
        if (total == 0) throw new DocxEditRefusedException("The table has no text to edit.");
        if (offset < 0 || offset >= total) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the table's {total - 1} characters.");
        (int row, long start) = Find(offset, _groupText, _text);
        return (row, (int)start);
    }

    /// <summary>The characters of its drawn paragraphs with a mark after each: 0 for a table that draws none, else one more than the table's text has.</summary>
    public long TextTotal => Sum(_groupText);

    /// <summary>Where a row's text starts in the table's.</summary>
    public int TextStartOf(int row) => (int)SumBefore(row, _groupText, _text);

    /// <summary>The row holding byte <paramref name="at"/> of the block; -1: before the first row, or past the block.</summary>
    public int AtByte(long at) => at < HeadBytes || at >= Bytes ? -1 : Find(at - HeadBytes, _groupBytes, _bytes).Row;

    /// <summary>Where a row's bytes start in the block (the row count: the block's end).</summary>
    public long StartOf(int row) => HeadBytes + SumBefore(row, _groupBytes, _bytes);

    /// <summary>The row holding paragraph <paramref name="paragraph"/> of the table (the row count: past the last), and which of them its first is.</summary>
    public (int Row, int FirstParagraph) AtParagraph(int paragraph)
    {
        int group = 0, start = 0;
        while (group < _groupParagraphs.Length && paragraph - start >= _groupParagraphs[group]) start += _groupParagraphs[group++];
        int row = Math.Min(group * GroupSize, RowCount);
        while (row < RowCount && paragraph - start >= ParagraphsOf(row)) start += ParagraphsOf(row++);
        return (row, start);
    }

    /// <summary>Which of the table's paragraphs is the first of a row's.</summary>
    public int ParagraphStartOf(int row)
    {
        int sum = 0, group = row / GroupSize;
        for (int i = 0; i < group; i++) sum += _groupParagraphs[i];
        for (int i = group * GroupSize; i < row; i++) sum += ParagraphsOf(i);
        return sum;
    }

    /// <summary>The opening tags of what stands around row <paramref name="row"/> and began before it, the outermost first.</summary>
    public string OpenOf(int row)
    {
        string open = "";
        for (int at = AroundAt(row); at >= 0; at = _around[at].Outer) if (_around[at].Last >= row) open = _around[at].Open + open;
        return open;
    }

    /// <summary>The closing tags of what stands around row <paramref name="row"/> and goes on after it, the innermost first.</summary>
    public string CloseOf(int row)
    {
        string close = "";
        for (int at = AroundAt(row + 1); at >= 0; at = _around[at].Outer) if (_around[at].Last > row) close += _around[at].Close;
        return close;
    }

    /// <summary>The last of <see cref="_around"/> that begins before <paramref name="row"/> (-1: none): those that go on to it are it and what stands around it.</summary>
    private int AroundAt(int row)
    {
        int low = 0, high = _around.Count;
        while (low < high)
        {
            int middle = (low + high) >>> 1;
            if (_around[middle].First < row) low = middle + 1; else high = middle;
        }
        return low - 1;
    }

    private int ParagraphsOf(int row) => _flags[row] >> ParagraphsShift is var held && held < Many ? held : _many[ManyFrom(row)].Paragraphs;

    /// <summary>The first of <see cref="_many"/> at <paramref name="row"/> or after it.</summary>
    private int ManyFrom(int row)
    {
        int low = 0, high = _many.Count;
        while (low < high)
        {
            int middle = (low + high) >>> 1;
            if (_many[middle].Row < row) low = middle + 1; else high = middle;
        }
        return low;
    }

    /// <summary>What the rows before <paramref name="row"/> do to their lists.</summary>
    public byte[] ItemsRunBefore(int row) => _items?.RunBefore(row) ?? DocxHtml.DocxListRun.Empty;

    /// <summary>The first row from <paramref name="row"/> on that holds a list item; -1: none.</summary>
    public int NextWithItem(int row) => _items?.NextWithItem(row) ?? -1;

    private static long Sum(int[] groups)
    {
        long sum = 0;
        foreach (int group in groups) sum += group;
        return sum;
    }

    private static long SumBefore(int row, int[] groups, int[] rows)
    {
        long sum = 0;
        int group = row / GroupSize;
        for (int i = 0; i < group; i++) sum += groups[i];
        for (int i = group * GroupSize; i < row; i++) sum += rows[i];
        return sum;
    }

    private static (int Row, long Start) Find(long at, int[] groups, int[] rows)
    {
        long start = 0;
        int group = 0;
        while (at - start >= groups[group]) start += groups[group++];
        int row = group * GroupSize;
        while (at - start >= rows[row]) start += rows[row++];
        return (row, start);
    }

    /// <summary>
    /// <paramref name="count"/> rows from <paramref name="first"/> on become <paramref name="rows"/>. As many as before: their entries and their groups' sums. Else the numbers of
    /// the rows after them move too (four and four bytes and a flag a row, no row read) and the sums from their group on are made again.
    /// </summary>
    /// <param name="scannedTextDelta">How much longer <see cref="ScannedTextLength"/> is with them.</param>
    /// <param name="areScanned">Whether <see cref="TakeScanned"/> found them.</param>
    public void Replace(int first, int count, Row[] rows, int scannedTextDelta, bool areScanned)
    {
        ScannedTextLength += scannedTextDelta;
        IsKnownToScan &= areScanned;
        if (!IsKnownToScan) _items = null;
        else if (_items is not null || Array.Exists(rows, row => row.Items is not null))
        {
            if (_items is null) (_items = new DocxTableRowItems()).Replace(0, 0, new byte[]?[RowCount]);
            _items.Replace(first, count, Array.ConvertAll(rows, row => row.Items));
            if (_items.Run.Length == 0) _items = null;
        }
        int many = ManyFrom(first);
        _many.RemoveRange(many, ManyFrom(first + count) - many);
        for (int i = many; i < _many.Count && count != rows.Length; i++) _many[i] = (_many[i].Row + rows.Length - count, _many[i].Paragraphs);
        for (int i = rows.Length - 1; i >= 0; i--) if (rows[i].Paragraphs >= Many) _many.Insert(many, (first + i, rows[i].Paragraphs));
        // (rows with something around them, or beside such, do not come or go: the commands refuse them)
        for (int i = 0, more = rows.Length - count; i < _around.Count && more != 0; i++)
            if (_around[i].Last >= first + count) _around[i] = _around[i] with { First = _around[i].First >= first + count ? _around[i].First + more : _around[i].First, Last = _around[i].Last + more };
        if (count == rows.Length)
        {
            for (int i = 0; i < rows.Length; i++)
            {
                int row = first + i, group = row / GroupSize;
                _groupBytes[group] += rows[i].Bytes - _bytes[row];
                _groupText[group] += rows[i].Text - _text[row];
                (_bytes[row], _text[row], _flags[row]) = (rows[i].Bytes, rows[i].Text, Packed(rows[i]));
            }
            for (int group = first / GroupSize; group * GroupSize < first + rows.Length; group++) SumParagraphs(group);
            return;
        }
        _bytes = Moved(_bytes, row => row.Bytes);
        _text = Moved(_text, row => row.Text);
        _flags = Moved(_flags, Packed);
        int from = first / GroupSize;
        Array.Resize(ref _groupBytes, (_bytes.Length + GroupSize - 1) / GroupSize);
        Array.Resize(ref _groupText, _groupBytes.Length);
        Array.Resize(ref _groupParagraphs, _groupBytes.Length);
        Array.Clear(_groupBytes, from, _groupBytes.Length - from);
        Array.Clear(_groupText, from, _groupText.Length - from);
        for (int row = from * GroupSize; row < _bytes.Length; row++)
        {
            _groupBytes[row / GroupSize] += _bytes[row];
            _groupText[row / GroupSize] += _text[row];
        }
        for (int group = from; group < _groupParagraphs.Length; group++) SumParagraphs(group);

        static byte Packed(Row row) => (byte)((int)row.Flags | Math.Min(row.Paragraphs, Many) << ParagraphsShift);

        void SumParagraphs(int group)
        {
            int sum = 0;
            for (int row = group * GroupSize, end = Math.Min(row + GroupSize, RowCount); row < end; row++) sum += ParagraphsOf(row);
            _groupParagraphs[group] = sum;
        }

        T[] Moved<T>(T[] held, Func<Row, T> of)
        {
            var moved = new T[held.Length - count + rows.Length];
            Array.Copy(held, 0, moved, 0, first);
            for (int i = 0; i < rows.Length; i++) moved[first + i] = of(rows[i]);
            Array.Copy(held, first + count, moved, first + rows.Length, held.Length - first - count);
            return moved;
        }
    }

    /// <summary>For tests: whether two indexes hold the same.</summary>
    internal bool IsSameAs(DocxTableRowIndex other) =>
        Block == other.Block && Prefix == other.Prefix && HeadBytes == other.HeadBytes && _headHasText == other._headHasText && _bytes.SequenceEqual(other._bytes) && _around.SequenceEqual(other._around) && _text.SequenceEqual(other._text)
        && Enumerable.Range(0, RowCount).All(row => FlagsOf(row) == other.FlagsOf(row)) && _groupBytes.SequenceEqual(other._groupBytes) && _groupText.SequenceEqual(other._groupText)
        && IsKnownToScan == other.IsKnownToScan
        // what a scan found in the rows is used, and right, only in a table it can pass over
        && (!IsKnownToScan || _flags.SequenceEqual(other._flags) && _groupParagraphs.SequenceEqual(other._groupParagraphs) && _many.SequenceEqual(other._many)
                              && ScannedTextLength == other.ScannedTextLength && HasSameItems(other));

    private bool HasSameItems(DocxTableRowIndex other)
    {
        if (_items is null || other._items is null) return ReferenceEquals(_items, other._items);
        List<byte[]?> mine = _items.RowsForTest(out bool isSummed), fresh = other._items.RowsForTest(out bool isFreshSummed);
        return isSummed && isFreshSummed && mine.Count == RowCount && ItemsRun.AsSpan().SequenceEqual(other.ItemsRun)
               && mine.Zip(fresh, (one, two) => one is null ? two is null : two is not null && one.AsSpan().SequenceEqual(two)).All(same => same);
    }
}
