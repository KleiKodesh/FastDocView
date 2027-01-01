namespace FastDocView.Rtf;

/// <summary>
/// One search batch fed from the span rescan itself (<see cref="RtfRandomAccessIndexBuilder.Search"/>): the parse that finds
/// the block bounds also hands its text and separators here, so a block is parsed once. The text rules are
/// <see cref="RtfSearchTextSink"/>'s (the per-block reference): paragraph / cell / row / line ends and note bounds are
/// separators, \listtext labels are skipped, footnote text is skipped (the block shows only its mark), a tab is a space.
/// </summary>
internal sealed class RtfSpanSearch(WordDocumentSearchMatcher matcher)
{
    private readonly List<int> _hits = new(), _counts = new();

    public List<int> Hits => _hits;
    public List<int> Counts => _counts;

    /// <summary>Blocks whose fields read the partial index (the rendered block's IsProvisional): searched again once it is complete.</summary>
    public SortedSet<int> Provisional { get; } = new();

    /// <summary>The document block index of the span's local block 0 (set per span).</summary>
    public int SpanFirstBlock { get; set; }

    /// <summary>The fields' context: its current block follows the scan (REF / NOTEREF \p).</summary>
    public Fields.WordFieldContext? FieldContext { get; init; }

    public void Text(ReadOnlySpan<char> text, RtfParser parser)
    {
        if (parser.IsInListText || parser.IsInFootnote) return;
        foreach (char c in text)
        {
            if (c == '\t') matcher.Feed(' ');
            else if (c is '\r' or '\n') matcher.Separator();
            else matcher.Feed(c);
        }
    }

    public void Separator() => matcher.Separator();

    /// <summary>What was fed is of a block that is not searched.</summary>
    public void Forget() => matcher.Reset();

    /// <summary>Forgets what was found from <paramref name="block"/> on: it is searched again when it is asked for.</summary>
    public void DropFrom(int block)
    {
        while (_hits.Count > 0 && _hits[_hits.Count - 1] >= block) { _hits.RemoveAt(_hits.Count - 1); _counts.RemoveAt(_counts.Count - 1); }
        Provisional.RemoveWhere(one => one >= block);
    }

    /// <summary>The block that ended last goes on with the row just read (a cell merged down ties them): its matches are counted to it.</summary>
    public void BlockGrew(int localIndex)
    {
        int before = _hits.Count > 0 && _hits[_hits.Count - 1] == SpanFirstBlock + localIndex ? _counts[_counts.Count - 1] : 0;
        if (before > 0) { _hits.RemoveAt(_hits.Count - 1); _counts.RemoveAt(_counts.Count - 1); }
        BlockEnded(localIndex, before);
    }

    /// <summary>Span-local block <paramref name="localIndex"/> ended: its matches are counted and the matcher starts afresh.</summary>
    public void BlockEnded(int localIndex, int before = 0)
    {
        if (FieldContext is not null)
        {
            if (FieldContext.UsedIncompleteIndex) { Provisional.Add(SpanFirstBlock + localIndex); FieldContext.UsedIncompleteIndex = false; }
            FieldContext.CurrentBlock = SpanFirstBlock + localIndex + 1;
        }
        if (matcher.CountWith(before) is > 0 and var count) { _hits.Add(SpanFirstBlock + localIndex); _counts.Add(count); }
        matcher.Reset();
    }
}
