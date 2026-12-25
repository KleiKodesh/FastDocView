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
/// list), all of them at every update. Here only up to the block asked for: a state is kept every <see cref="Span"/> fields (VS Code's
/// TokenizationStateStore keeps one a line). An edit that leaves the counters after it as they were shifts the kept ones; one that moves them
/// drops those after it: asked there, the fields are walked from the last state that holds, a step a counted field, never the text.
/// Not safe for two threads: the document asks under its _readLock.
/// </summary>
internal sealed class DocxCounterStates(IDocxCounts counts)
{
    internal const int Span = 256;

    private readonly List<(int At, WordFieldSequenceCounters State)> _kept = [(0, new WordFieldSequenceCounters())];     // in order; State: before field At
    private (int At, WordFieldSequenceCounters State, string Text)? _last;      // the state asked for last: a window's blocks ask for the same or the next

    /// <summary>For tests: fields walked.</summary>
    internal static long WalkedForTest;

    /// <summary>The counters before the <paramref name="at"/>-th counted field; not to be changed by the caller.</summary>
    public WordFieldSequenceCounters Before(int at) => Find(at).State;

    /// <summary>The headings in blocks [<paramref name="first"/>, <paramref name="end"/>), in order: a search that runs on over blocks tells its counters of each.</summary>
    public IEnumerable<(int Block, int Level)> HeadingsIn(int first, int end)
    {
        foreach (var (block, count) in counts.CountsFrom(counts.CountsBeforeBlock(first)))
        {
            if (block >= end) yield break;
            if (count.Kind == WordFieldCount.CountKind.Heading) yield return (block, count.Level!.Value);
        }
    }

    /// <summary>The counters where <paramref name="block"/> starts - a heading's own fields count after it (Word 16, word-automation-probe run 51491980241, case seq-in-heading; LibreOffice's SwNode::FindOutlineNodeOfLevel, sw/source/core/docnode/node.cxx, finds the paragraph itself too) -, as the open-field text holds them (<see cref="WordFieldStack.CountersEntryPrefix"/>); null: nothing counted yet.</summary>
    public string? TextAt(int block)
    {
        int at = counts.CountsBeforeBlock(block);
        foreach (var (own, count) in counts.CountsFrom(at))
        {
            if (own == block && count.Kind == WordFieldCount.CountKind.Heading) at++;
            break;
        }
        var (_, state, text) = Find(at);
        return state.IsEmpty ? null : text;
    }

    private (int At, WordFieldSequenceCounters State, string Text) Find(int at)
    {
        if (_last is { } last && last.At == at) return last;
        int place = IndexAfter(_kept, at) - 1;
        var (from, state) = _kept[place];
        if (_last is { } near && near.At < at && near.At > from) (from, state) = (near.At, near.State);
        state = state.Clone();
        if (from < at)
            foreach (var (_, count) in counts.CountsFrom(from))
            {
                state.Apply(count);
                WalkedForTest++;
                if (++from - _kept[place].At >= Span) _kept.Insert(++place, (from, state.Clone()));
                if (from == at) break;
            }
        if (from != at) throw new InvalidOperationException($"The counted fields end at {from}, before {at}.");
        var found = (at, state, WordFieldStack.CountersEntryPrefix + state.Serialize());
        _last = found;
        return found;
    }

    /// <summary>The index of the first state past field <paramref name="at"/>.</summary>
    private static int IndexAfter(List<(int At, WordFieldSequenceCounters State)> states, int at)
    {
        int low = 0, high = states.Count;
        while (low < high)
        {
            int middle = (low + high) >> 1;
            if (states[middle].At <= at) low = middle + 1; else high = middle;
        }
        return low;
    }

    /// <summary>Counted fields [<paramref name="at"/>, at + <paramref name="removed"/>) became <paramref name="added"/> others; <paramref name="isMoved"/>: the counters after them are not what they were.</summary>
    public void Replaced(int at, int removed, int added, bool isMoved)
    {
        if (_last is { } last && last.At > at) _last = null;
        int first = IndexAfter(_kept, at), after = isMoved ? _kept.Count : Math.Max(first, IndexAfter(_kept, at + removed - 1));
        _kept.RemoveRange(first, after - first);
        for (int i = first; i < _kept.Count; i++) _kept[i] = (_kept[i].At + added - removed, _kept[i].State);
    }

    /// <summary>
    /// The fields from <paramref name="block"/> on that show another number now that the counters there are not <paramref name="shown"/> any more: the block of the first one, and the block
    /// after the last. Looked for in the next <see cref="MostLookedAt"/> fields, up to where both count alike again (a heading before SEQ \s, a SEQ \r); not found there:
    /// to the document's end. Null: none.
    /// </summary>
    /// <param name="unused">A SEQ name in no field from here on.</param>
    /// <param name="withoutLevel">A SEQ name no field of which has \s.</param>
    /// <param name="isMoved">Whether the counters differ at all (one shown at a bookmark, SEQ name bookmark, counts nothing and may stand anywhere, though no field from here on has the name).</param>
    public (int First, int End)? Moved(int block, WordFieldSequenceCounters shown, Predicate<string>? unused, Predicate<string>? withoutLevel, out bool isMoved)
    {
        int at = counts.CountsBeforeBlock(block), looked = 0;
        WordFieldSequenceCounters now = Before(at);
        isMoved = !shown.IsSameAs(now, null, withoutLevel);
        if (!isMoved || shown.IsSameAs(now, unused, withoutLevel)) return null;
        (shown, now) = (shown.Clone(), now.Clone());
        (int First, int End)? moved = null;
        foreach (var (own, count) in counts.CountsFrom(at))
        {
            if (looked++ == MostLookedAt) return (moved?.First ?? own, int.MaxValue);
            bool isOther = shown.Apply(count) != now.Apply(count) && count.ShowsNumber;
            if (isOther) moved = (moved?.First ?? own, own + 1);
            else if (shown.IsSameAs(now, unused, withoutLevel)) break;
        }
        return moved;
    }

    internal const int MostLookedAt = 2 * Span;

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
