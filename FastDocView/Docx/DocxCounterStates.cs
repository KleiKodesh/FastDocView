using FastDocView.Fields;

namespace FastDocView.Docx;

/// <summary>The counted fields and headings of a body in order (<see cref="WordFieldCount"/>), each with its block.</summary>
internal interface IDocxCounts
{
    /// <summary>How many are in the blocks before <paramref name="block"/>.</summary>
    int CountsBeforeBlock(int block);

    /// <summary>Those from the <paramref name="first"/>-th on, with their blocks.</summary>
    IEnumerable<(int Block, WordFieldCount Count)> CountsFrom(int first);
}

/// <summary>
/// The SEQ / AUTONUM / LISTNUM counters where a block starts, worked out from the counted fields before it. LibreOffice does the same walk over
/// the document's number fields alone (sw/source/core/doc/DocumentFieldsManager.cxx DocumentFieldsManager::UpdateExpFields over its sorted
/// list; SwSetExpFieldType::SetSeqFormat numbers one label's), all of them at every update. Here only up to the block asked for: the
/// counters are kept every <see cref="Span"/> fields and an edit drops the kept ones after it (VS Code's TokenizationStateStore keeps a state
/// a line and drops those after an edit).
/// </summary>
internal sealed class DocxCounterStates(IDocxCounts counts)
{
    internal const int Span = 256;

    private readonly List<WordFieldSequenceCounters> _kept = [new WordFieldSequenceCounters()];     // [i]: before field i * Span
    private (int At, WordFieldSequenceCounters State, string Text)? _last;      // the state asked for last: a window's blocks ask for the same or the next

    /// <summary>For tests: fields walked.</summary>
    internal static long WalkedForTest;

    /// <summary>The counters before the <paramref name="at"/>-th counted field; not to be changed by the caller.</summary>
    public WordFieldSequenceCounters Before(int at) => Find(at).State;

    /// <summary>The counters where <paramref name="block"/> starts, as the open-field text holds them (<see cref="WordFieldStack.CountersEntryPrefix"/>); null: nothing counted yet.</summary>
    public string? TextAt(int block)
    {
        var (_, state, text) = Find(counts.CountsBeforeBlock(block));
        return state.IsEmpty ? null : text;
    }

    private (int At, WordFieldSequenceCounters State, string Text) Find(int at)
    {
        if (_last is { } last && last.At == at) return last;
        int from = Math.Min(at / Span, _kept.Count - 1) * Span;
        WordFieldSequenceCounters state;
        if (_last is { } near && near.At < at && near.At >= from) { from = near.At; state = near.State.Clone(); }
        else state = _kept[from / Span].Clone();
        if (from < at)
            foreach (var (_, count) in counts.CountsFrom(from))
            {
                state.Apply(count);
                WalkedForTest++;
                if (++from % Span == 0 && from / Span == _kept.Count) _kept.Add(state.Clone());
                if (from == at) break;
            }
        if (from != at) throw new InvalidOperationException($"The counted fields end at {from}, before {at}.");
        var found = (at, state, WordFieldStack.CountersEntryPrefix + state.Serialize());
        _last = found;
        return found;
    }

    /// <summary>The counted fields from the <paramref name="first"/>-th on are others now.</summary>
    public void ChangedFrom(int first)
    {
        int keep = first / Span + 1;
        if (_kept.Count > keep) _kept.RemoveRange(keep, _kept.Count - keep);
        if (_last is { } last && last.At > first) _last = null;
    }

    /// <summary>The counters and the open fields where a block starts as one text (<see cref="WordFieldStack.Restore"/>).</summary>
    public static string? Joined(string? counters, string? openFields) => counters is null ? openFields : openFields is null ? counters : counters + '\u0001' + openFields;
}

/// <summary>Counted fields held as lists in body order: a scan's, or an index's.</summary>
internal sealed class DocxCountList(IReadOnlyList<int> blocks, IReadOnlyList<WordFieldCount> fields) : IDocxCounts
{
    public int CountsBeforeBlock(int block)
    {
        int low = 0, high = blocks.Count;
        while (low < high)
        {
            int middle = (low + high) >> 1;
            if (blocks[middle] < block) low = middle + 1; else high = middle;
        }
        return low;
    }

    public IEnumerable<(int Block, WordFieldCount Count)> CountsFrom(int first)
    {
        for (int i = first; i < blocks.Count; i++) yield return (blocks[i], fields[i]);
    }
}
