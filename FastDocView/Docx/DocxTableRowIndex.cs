using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Where the rows of one table stand in its bytes and in its text (<see cref="DocxTableText"/>), so a letter in a cell reads its row and not the table. Numbers only:
/// per row its bytes (up to the next row) and its text, summed in groups of <see cref="GroupSize"/>; no text, no XML. Rows are the block's own w:tr: a table nested in a
/// cell is part of its row. An edit changes its rows' entries and their groups' sums. VS Code finds a place by the sums in its tree and changes those on the way up
/// (pieceTreeBase.ts <c>nodeAt</c>, <c>deleteNodeTail</c> calling <c>updateTreeMetadata</c>), with nothing read of the text beside it; here one level of sums stands in for the tree.
/// </summary>
internal sealed class DocxTableRowIndex
{
    internal const int GroupSize = 64;

    [Flags]
    internal enum RowFlags : byte { None = 0, HasText = 1, HasPageBreak = 2 }

    /// <param name="Bytes">From the row's start to the next row's (the last: to the block's end).</param>
    /// <param name="Text">Characters of its drawn paragraphs, one more for each (the mark after it; after the table's last paragraph there is none).</param>
    internal readonly record struct Row(int Bytes, int Text, RowFlags Flags);

    private int[] _bytes, _text;
    private RowFlags[] _flags;
    private long[] _groupBytes, _groupText;

    public int Block { get; }
    /// <summary>The prefix of the table's tags ("w:").</summary>
    public string Prefix { get; }
    /// <summary>The bytes before the first row: the table's tag, properties and grid.</summary>
    public int HeadBytes { get; }
    /// <summary>Whether text stands in them: rows in a content control at the table's top are no rows of its own.</summary>
    private readonly bool _headHasText;
    public int RowCount => _bytes.Length;
    public long Bytes { get { long sum = HeadBytes; foreach (long group in _groupBytes) sum += group; return sum; } }

    /// <summary>For tests: what is held for each row.</summary>
    internal double BytesPerRowForTest => RowCount == 0 ? 0 : (_bytes.Length * 4.0 + _text.Length * 4.0 + _flags.Length + (_groupBytes.Length + _groupText.Length) * 8.0) / RowCount;

    /// <summary>The index of a table just read. Throws what its text is refused for (<see cref="DocxTableText.Text"/>).</summary>
    public DocxTableRowIndex(int block, DocxTableText table)
    {
        Block = block;
        Prefix = table.Prefix;
        Row[] rows = RowsOf(table);
        string head = rows.Length == 0 ? table.Xml : table.Xml.Substring(0, table.Root.Rows[0].Start);
        HeadBytes = Encoding.UTF8.GetByteCount(head);
        _headHasText = HoldsText(head);
        (_bytes, _text, _flags, _groupBytes, _groupText) = ([], [], [], [], []);
        Replace(0, 0, rows);
    }

    /// <summary>The entries of a read table's rows.</summary>
    public static Row[] RowsOf(DocxTableText table)
    {
        _ = table.Text;       // each paragraph's length
        List<DocxTableText.Row> read = table.Root.Rows;
        var rows = new Row[read.Count];
        int paragraph = 0;
        for (int i = 0; i < rows.Length; i++)
        {
            int start = read[i].Start, end = i + 1 < rows.Length ? read[i + 1].Start : table.Xml.Length, text = 0;
            for (; paragraph < table.Paragraphs.Count && table.Paragraphs[paragraph].Start < end; paragraph++) text += table.Paragraphs[paragraph].TextLength + 1;
            string xml = table.Xml.Substring(start, end - start);
            rows[i] = new Row(Encoding.UTF8.GetByteCount(xml), text, (HoldsText(xml) ? RowFlags.HasText : 0) | (xml.IndexOf("<w:lastRenderedPageBreak", StringComparison.Ordinal) >= 0 ? RowFlags.HasPageBreak : 0));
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

    public RowFlags FlagsOf(int row) => _flags[row];
    public int BytesOf(int row) => _bytes[row];

    /// <summary>Whether the table holds text before <paramref name="row"/>. (Flags are looked at up to the first row that does.)</summary>
    public bool HasTextBefore(int row)
    {
        if (_headHasText) return true;
        for (int i = 0; i < row; i++) if ((_flags[i] & RowFlags.HasText) != 0) return true;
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
    public long TextTotal { get { long sum = 0; foreach (long group in _groupText) sum += group; return sum; } }

    /// <summary>Where a row's text starts in the table's.</summary>
    public int TextStartOf(int row) => (int)SumBefore(row, _groupText, _text);

    /// <summary>The row holding byte <paramref name="at"/> of the block; -1: before the first row, or past the block.</summary>
    public int AtByte(long at) => at < HeadBytes || at >= Bytes ? -1 : Find(at - HeadBytes, _groupBytes, _bytes).Row;

    /// <summary>Where a row's bytes start in the block (the row count: the block's end).</summary>
    public long StartOf(int row) => HeadBytes + SumBefore(row, _groupBytes, _bytes);

    private static long SumBefore(int row, long[] groups, int[] rows)
    {
        long sum = 0;
        int group = row / GroupSize;
        for (int i = 0; i < group; i++) sum += groups[i];
        for (int i = group * GroupSize; i < row; i++) sum += rows[i];
        return sum;
    }

    private static (int Row, long Start) Find(long at, long[] groups, int[] rows)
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
    public void Replace(int first, int count, Row[] rows)
    {
        if (count == rows.Length)
        {
            for (int i = 0; i < rows.Length; i++)
            {
                int row = first + i, group = row / GroupSize;
                _groupBytes[group] += rows[i].Bytes - _bytes[row];
                _groupText[group] += rows[i].Text - _text[row];
                (_bytes[row], _text[row], _flags[row]) = (rows[i].Bytes, rows[i].Text, rows[i].Flags);
            }
            return;
        }
        _bytes = Moved(_bytes, row => row.Bytes);
        _text = Moved(_text, row => row.Text);
        _flags = Moved(_flags, row => row.Flags);
        int from = first / GroupSize;
        Array.Resize(ref _groupBytes, (_bytes.Length + GroupSize - 1) / GroupSize);
        Array.Resize(ref _groupText, _groupBytes.Length);
        Array.Clear(_groupBytes, from, _groupBytes.Length - from);
        Array.Clear(_groupText, from, _groupText.Length - from);
        for (int row = from * GroupSize; row < _bytes.Length; row++)
        {
            _groupBytes[row / GroupSize] += _bytes[row];
            _groupText[row / GroupSize] += _text[row];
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
        Block == other.Block && Prefix == other.Prefix && HeadBytes == other.HeadBytes && _headHasText == other._headHasText && _bytes.SequenceEqual(other._bytes) && _text.SequenceEqual(other._text) && _flags.SequenceEqual(other._flags)
        && _groupBytes.SequenceEqual(other._groupBytes) && _groupText.SequenceEqual(other._groupText);
}
