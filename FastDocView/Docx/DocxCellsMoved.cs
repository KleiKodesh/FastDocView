namespace FastDocView.Docx;

/// <summary>How many table cells with a text of their own a change put in and how many it took out, each counted for itself, never one against the other. Both none: every cell is where it was among its
/// table's, whatever its text. Only one: the others keep their order and their text. Both: which cell is where is not told by this.</summary>
public readonly record struct DocxCellsMoved(int Added, int Removed)
{
    internal static readonly DocxCellsMoved None = default;

    internal DocxCellsMoved Inverted => new(Removed, Added);

    /// <summary>One change after another; null: not known, and so is what holds it.</summary>
    internal static DocxCellsMoved? Together(DocxCellsMoved? one, DocxCellsMoved? next) =>
        one is { } a && next is { } b ? new(a.Added + b.Added, a.Removed + b.Removed) : null;

    /// <summary>What an edit may do to cells, by its kind.</summary>
    internal enum Kind : byte
    {
        /// <summary>It surely says nothing of them.</summary>
        NotKnown,
        /// <summary>Text, looks, notes: no cell comes or goes.</summary>
        Kept,
        /// <summary>Text or blocks put in the place of text: whole tables may go, others come.</summary>
        Content,
        /// <summary>Copied tables or cells put in a table or between blocks: a table they take the place of may look like them.</summary>
        Paste,
        /// <summary>The same over several blocks.</summary>
        PasteOver,
        /// <summary>A command on rows, columns or cells: a row it leaves has the cells it had, in their order, beside those that came or went.</summary>
        Command,
    }

    internal static Kind KindOf(int block, DocxParagraphEdit edit) => edit switch
    {
        DocxParagraphReplaceText or DocxParagraphSplit or DocxParagraphReplaceFound or DocxParagraphReplaceSpans or DocxParagraphReplaceEach or DocxParagraphReplacePlain
            or DocxParagraphFormatRange or DocxParagraphSetStyle or DocxParagraphCreateStyle or DocxParagraphUpdateStyle or DocxRenameStyle or DocxDeleteStyle or DocxParagraphSetFormat
            or DocxParagraphInsertNote or DocxParagraphDeleteNote or DocxParagraphSetNoteText or DocxParagraphEditNote or DocxSetNoteProperties
            or DocxEditHeaderFooter or DocxSwitchHeaderFooter or DocxLinkHeaderFooter => Kind.Kept,
        DocxTableEdit or DocxSplitCell => Kind.Command,
        DocxPasteBlocks paste when paste.EndBlock != block => Kind.PasteOver,
        DocxPasteTable paste when paste.EndBlock != block => Kind.PasteOver,
        DocxPasteBlocks or DocxPasteTable => Kind.Paste,
        DocxParagraphEnter or DocxParagraphJoinNext or DocxParagraphReplaceRange or DocxParagraphReplaceRangeFormatted or DocxInsertTable or DocxInsertField or DocxParagraphRemoveField => Kind.Content,
        _ => Kind.NotKnown,
    };

    /// <summary>
    /// What came and went between two readings of the same rows or blocks, by the rows alone (a cell's text is not looked at): the rows both begin and end with are kept, and of those between,
    /// all are new, or all gone, or each is the row in its place with cells more or fewer. A command's may be more rows too, each old one in its order among them. Else all of them went and came.
    /// Null: not known: a table that a paste may have put another in the place of, or cells that came or went by an edit that may have changed the text of one it left (any but a command).
    /// </summary>
    internal static DocxCellsMoved? Between(ReadOnlySpan<byte> before, ReadOnlySpan<byte> after, Kind kind)
    {
        List<Row> old = RowsIn(before), now = RowsIn(after);
        bool keepsTexts = kind == Kind.Command || old.Count == 0 || now.Count == 0;
        return Counted(old, now, kind) is { } moved && (keepsTexts || moved == None) ? moved : null;
    }

    private static DocxCellsMoved? Counted(List<Row> old, List<Row> now, Kind kind)
    {
        if (kind == Kind.Paste && old.Exists(row => row.Depth > 0) || kind == Kind.PasteOver && old.Count > 0) return null;
        int first = 0, last = 0, shorter = Math.Min(old.Count, now.Count);
        while (first < shorter && old[first].IsAs(now[first])) first++;
        while (last < shorter - first && old[old.Count - 1 - last].IsAs(now[now.Count - 1 - last])) last++;
        old = old.GetRange(first, old.Count - first - last);
        now = now.GetRange(first, now.Count - first - last);
        if (old.Count == now.Count)
        {
            var moved = None;
            for (int i = 0; i < old.Count; i++)
            {
                if (old[i].Depth != now[i].Depth) return All();
                moved = Together(moved, now[i].Since(old[i]))!.Value;
            }
            return moved;
        }
        if (old.Count == 0 || now.Count == 0) return All();
        if (kind != Kind.Command) return All();
        return old.Count < now.Count ? Held(old, now) is { } came ? new(came, 0) : All() : Held(now, old) is { } went ? new(0, went) : All();

        DocxCellsMoved All() => new(now.Sum(row => row.Drawn), old.Sum(row => row.Drawn));
    }

    /// <summary>How many cells <paramref name="many"/> have beside those of <paramref name="few"/>, each row of these held by one of those, in order; null: they are not.</summary>
    private static int? Held(List<Row> few, List<Row> many)
    {
        int at = 0, more = 0;
        foreach (Row row in many)
        {
            if (at < few.Count && few[at].Depth == row.Depth && row.Since(few[at]) is { Removed: 0 } since) { more += since.Added; at++; }
            else more += row.Drawn;
        }
        return at == few.Count ? more : null;
    }

    /// <summary>A w:tr: how many tables it is in, and of each cell of its own whether it has a text of its own (not one a cell above is merged down over: w:vMerge, not "restart").</summary>
    private sealed class Row(int depth)
    {
        public readonly int Depth = depth;
        public readonly List<bool> Cells = [];
        public int Drawn => Cells.Count(isDrawn => isDrawn);

        public bool IsAs(Row other) => Depth == other.Depth && Cells.SequenceEqual(other.Cells);

        /// <summary>The cells that came and went when <paramref name="old"/> became this: with as many cells each is the one in its place; else those between what both begin and end with.</summary>
        public DocxCellsMoved Since(Row old)
        {
            int first = 0, last = 0, shorter = Math.Min(old.Cells.Count, Cells.Count), added = 0, removed = 0;
            if (old.Cells.Count == Cells.Count)
            {
                for (int i = 0; i < shorter; i++)
                    if (Cells[i] && !old.Cells[i]) added++;
                    else if (old.Cells[i] && !Cells[i]) removed++;
                return new(added, removed);
            }
            while (first < shorter && old.Cells[first] == Cells[first]) first++;
            while (last < shorter - first && old.Cells[old.Cells.Count - 1 - last] == Cells[Cells.Count - 1 - last]) last++;
            for (int i = first; i < Cells.Count - last; i++) if (Cells[i]) added++;
            for (int i = first; i < old.Cells.Count - last; i++) if (old.Cells[i]) removed++;
            return new(added, removed);
        }
    }

    /// <summary>The rows of whole rows or blocks in the order they begin, whatever the namespace's prefix.</summary>
    private static List<Row> RowsIn(ReadOnlySpan<byte> bytes)
    {
        var rows = new List<Row>();
        var open = new Stack<Row>();
        bool isInOldProperties = false;
        for (int at; (at = bytes.IndexOf((byte)'<')) >= 0;)
        {
            bytes = bytes.Slice(at + 1);
            if (bytes.StartsWith("!--"u8))
            {
                int over = bytes.IndexOf("-->"u8);
                if (over < 0) break;
                bytes = bytes.Slice(over + 3);
                continue;
            }
            int end = 0;
            for (byte quote = 0; end < bytes.Length && (quote != 0 || bytes[end] != '>'); end++)
                if (quote != 0) { if (bytes[end] == quote) quote = 0; }
                else if (bytes[end] is (byte)'"' or (byte)'\'') quote = bytes[end];
            if (end == bytes.Length) break;
            ReadOnlySpan<byte> tag = bytes.Slice(0, end);
            bytes = bytes.Slice(end + 1);
            bool isEnd = tag.Length > 0 && tag[0] == '/', isEmpty = tag.Length > 0 && tag[tag.Length - 1] == '/';
            if (isEnd) tag = tag.Slice(1);
            ReadOnlySpan<byte> name = tag.IndexOfAny(" \t\r\n/"u8) is >= 0 and var past ? tag.Slice(0, past) : tag;
            if (name.IndexOf((byte)':') is >= 0 and var colon) name = name.Slice(colon + 1);
            if (name.SequenceEqual("tcPrChange"u8)) isInOldProperties = !isEnd && !isEmpty;
            else if (isInOldProperties || isEmpty && !name.SequenceEqual("vMerge"u8)) continue;
            else if (name.SequenceEqual("tr"u8))
            {
                if (isEnd) { if (open.Count > 0) open.Pop(); continue; }
                open.Push(new Row(open.Count));
                rows.Add(open.Peek());
            }
            else if (isEnd || open.Count == 0) continue;
            else if (name.SequenceEqual("tc"u8)) open.Peek().Cells.Add(true);
            else if (name.SequenceEqual("vMerge"u8) && tag.IndexOf("restart"u8) < 0 && open.Peek().Cells is { Count: > 0 } cells) cells[cells.Count - 1] = false;
        }
        return rows;
    }
}
