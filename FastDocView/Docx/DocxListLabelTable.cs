namespace FastDocView.Docx;

/// <summary>
/// The list labels one scan met, each kept as what it is made of - its list, its level and the list's counters at that
/// paragraph, a few bytes - and made into a <see cref="DocxListLabel"/> when one is asked for: a window shows forty, the scan
/// passes hundreds of thousands, and in a numbered list no two are alike. As LibreOffice keeps numbers on its nodes and builds
/// the string on request (sw/source/core/SwNumberTree/SwNumberTree.cxx SwNumberTreeNode::GetNumberVector,
/// sw/source/core/doc/number.cxx SwNumRule::MakeNumString, called by ndtxt.cxx SwTextNode::GetNumString).
/// Not safe for concurrent use, like the scanner that fills it.
/// </summary>
public sealed class DocxListLabelTable
{
    private readonly DocxDocumentParts.DocxListLabeller? _labeller;
    private readonly int[] _counters = new int[DocxHtml.DocxListCounter.MaxLevels];
    private byte[] _records = [];
    private int _length;

    internal DocxListLabelTable(DocxDocumentParts.DocxListLabeller? labeller) => _labeller = labeller;

    /// <summary>How many list paragraphs were counted.</summary>
    public int Count { get; private set; }

    /// <summary>
    /// Keeps a counted paragraph (<see cref="DocxDocumentParts.DocxListLabeller.Count"/>) and returns its id for the indexer: where
    /// its record starts. The record is varints: numId, level, how many counters follow (twice; plus 1 when the paragraph is not its
    /// block's first), which paragraph of its block it is (left out for the first, as every body paragraph is), the counters (zigzag:
    /// a list that starts at 0 counts from -1) up to the last that is not 0.
    /// </summary>
    internal int Add(int numId, int level, int[] counters, int paragraph)
    {
        const int mostBytes = 5 * (4 + DocxHtml.DocxListCounter.MaxLevels);
        if (_length + mostBytes > _records.Length) Array.Resize(ref _records, Math.Max(256, checked(_records.Length * 2)));
        int id = _length, used = counters.Length;
        while (used > 0 && counters[used - 1] == 0) used--;
        Append((uint)numId);
        Append((uint)((level << 1) ^ (level >> 31)));      // as the paragraph names it: the labeller brings it into range
        Append((uint)(used << 1 | (paragraph > 0 ? 1 : 0)));
        if (paragraph > 0) Append((uint)paragraph);
        for (int i = 0; i < used; i++) Append((uint)((counters[i] << 1) ^ (counters[i] >> 31)));
        Count++;
        return id;
    }

    /// <summary>Whether both tables counted the same list places in the same order (scanned alone: the lists after them then count on alike).</summary>
    internal bool CountsAs(DocxListLabelTable other) => _records.AsSpan(0, _length).SequenceEqual(other._records.AsSpan(0, other._length));

    /// <summary>The label of the paragraph <see cref="Add"/> gave this id.</summary>
    public DocxListLabel this[int id]
    {
        get
        {
            int position = id;
            ReadHead(ref position, out int numId, out int level, out int used, out _);
            for (int i = 0; i < _counters.Length; i++) _counters[i] = i < used ? Unzigzag(Read(ref position)) : 0;
            return _labeller!.LabelOf(numId, level, _counters);
        }
    }

    /// <summary>The id the next paragraph gets.</summary>
    internal int End => _length;

    /// <summary>The id after <paramref name="id"/>.</summary>
    internal int After(int id)
    {
        int position = id;
        ReadPlace(ref position, out _, out _);
        return position;
    }

    /// <summary>The list (w:abstractNum) of the paragraph with this id.</summary>
    internal int? ListOf(int id)
    {
        ReadPlace(ref id, out int numId, out _);
        return _labeller!.ListOf(numId);
    }

    /// <summary>The levels (a bit each) of list <paramref name="listId"/> the paragraph with this id gives a number of its own: the deeper ones it restarts.</summary>
    internal int LevelsSetBy(int id, int listId)
    {
        ReadPlace(ref id, out int numId, out int level);
        return _labeller!.ListOf(numId) == listId ? _labeller.LevelsRestartedBy(numId, level) : 0;
    }

    private void ReadPlace(ref int position, out int numId, out int level)
    {
        ReadHead(ref position, out numId, out level, out int used, out _);
        for (; used > 0; used--) Read(ref position);
    }

    private void ReadHead(ref int position, out int numId, out int level, out int used, out int paragraph)
    {
        numId = (int)Read(ref position);
        level = Unzigzag(Read(ref position));
        used = (int)Read(ref position);
        paragraph = (used & 1) != 0 ? (int)Read(ref position) : 0;
        used >>= 1;
    }

    /// <summary>The labels of the paragraphs with ids [<paramref name="from"/>, <paramref name="end"/>), one block's, each with which of its paragraphs it is: those from
    /// <paramref name="firstParagraph"/> to before <paramref name="endParagraph"/>, no label made for the others.</summary>
    internal DocxBlockListLabel[] LabelsOf(int from, int end, int firstParagraph = 0, int endParagraph = int.MaxValue)
    {
        if (from == end) return [];
        var labels = new List<DocxBlockListLabel>();
        for (int id = from; id < end; id = After(id))
        {
            int position = id;
            ReadHead(ref position, out _, out _, out _, out int paragraph);
            if (paragraph >= endParagraph) break;
            if (paragraph >= firstParagraph) labels.Add(new DocxBlockListLabel(paragraph, this[id]));
        }
        return labels.ToArray();
    }

    /// <summary>The first id from <paramref name="from"/> on that is at paragraph <paramref name="paragraph"/> of its block or after it; <paramref name="end"/>: none.</summary>
    internal int IdAt(int from, int end, int paragraph)
    {
        for (int id = from; id < end; id = After(id))
        {
            int position = id;
            ReadHead(ref position, out _, out _, out _, out int at);
            if (at >= paragraph) return id;
        }
        return end;
    }

    /// <summary>
    /// The number (<see cref="DocxListLabel.Context"/>) the item with id <paramref name="item"/> of <paramref name="table"/> would show had it the counters its list has after the last of its items
    /// among the ids [<paramref name="from"/>, <paramref name="end"/>); none of them there: <paramref name="before"/>, the counters before the first of them; null: the list was not used yet.
    /// </summary>
    internal string? ContextBefore(DocxListLabelTable table, int item, int from, int end, Func<int, int[]?>? before)
    {
        table.ReadPlace(ref item, out int numId, out int level);
        if (_labeller!.ListOf(numId) is not { } list) return null;
        int last = -1;
        for (int id = from; id < end; id = After(id)) if (ListOf(id) == list) last = id;
        int[]? counters = before is null || last >= 0 ? null : before(list);
        if (last >= 0)
        {
            ReadHead(ref last, out _, out _, out int used, out _);
            counters = new int[DocxHtml.DocxListCounter.MaxLevels];
            for (int i = 0; i < used; i++) counters[i] = Unzigzag(Read(ref last));
        }
        return counters is null ? null : _labeller.LabelOf(numId, level, counters).Context;
    }

    /// <summary>What the paragraphs with ids [<paramref name="from"/>, <paramref name="end"/>) do to their lists, wherever they stand (<see cref="DocxHtml.DocxListRun"/>).</summary>
    internal byte[] RunOf(int from, int end)
    {
        if (from == end) return DocxHtml.DocxListRun.Empty;
        DocxHtml.DocxListRun.Builder run = _labeller!.NewRun();
        for (int position = from; position < end;)
        {
            ReadPlace(ref position, out int numId, out int level);
            run.Count(numId, level);
        }
        return run.ToRun();
    }

    private void Append(uint value)
    {
        for (; value >= 0x80; value >>= 7) _records[_length++] = (byte)(value | 0x80);
        _records[_length++] = (byte)value;
    }

    private uint Read(ref int position) => (uint)IndexBinaryArrays.ReadVarint(_records, ref position);

    private static int Unzigzag(uint value) => (int)(value >> 1) ^ -(int)(value & 1);
}

/// <summary>The label of a list item in a block.</summary>
/// <param name="Paragraph">Which of the block's paragraphs it is, in document order from 0: those in cells and content controls count, those in text boxes do not.</param>
public readonly record struct DocxBlockListLabel(int Paragraph, DocxListLabel Label);
