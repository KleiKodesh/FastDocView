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
/// sets those after it aside until the idle count finds where all is as before again (<see cref="AsBeforeFrom"/>). Asked before that, the
/// fields are walked from the last state that holds: a step a counted field, never the text.
/// Not safe for two threads: the document asks under its _readLock.
/// </summary>
internal sealed class DocxCounterStates(IDocxCounts counts)
{
    internal const int Span = 256;

    private readonly List<(int At, WordFieldSequenceCounters State)> _kept = [(0, new WordFieldSequenceCounters())];     // in order; State: before field At
    private readonly List<(int At, WordFieldSequenceCounters State)> _aside = [];       // after an edit that moved the counters: as they were, shifted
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
        int first = IndexAfter(_kept, at), after = Math.Max(first, IndexAfter(_kept, at + removed - 1));
        var later = _kept.GetRange(after, _kept.Count - after);
        _kept.RemoveRange(first, _kept.Count - first);
        void Shift(List<(int At, WordFieldSequenceCounters State)> states)
        {
            for (int i = 0; i < states.Count; i++) states[i] = (states[i].At + added - removed, states[i].State);
        }
        Shift(later);
        if (!isMoved)
        {
            _kept.AddRange(later);
            // those set aside before stay where their fields are now
            _aside.RemoveAll(state => state.At > at && state.At < at + removed);
            for (int i = 0; i < _aside.Count; i++) if (_aside[i].At >= at + removed && _aside[i].At > at) _aside[i] = (_aside[i].At + added - removed, _aside[i].State);
            return;
        }
        bool isFirst = _aside.Count == 0;
        _aside.Clear();             // two moves at once: the older states tell nothing any more
        if (isFirst) _aside.AddRange(later);
    }

    /// <summary>The state before field <paramref name="at"/>, found by a walk of the caller's.</summary>
    public void Keep(int at, WordFieldSequenceCounters state)
    {
        int place = IndexAfter(_kept, at);
        if (at - _kept[place - 1].At >= Span) _kept.Insert(place, (at, state.Clone()));
    }

    /// <summary>From field <paramref name="at"/> on the counters are as they were before the last edit: the states set aside hold again.</summary>
    public void AsBeforeFrom(int at)
    {
        int keptUntil = _kept[_kept.Count - 1].At;
        foreach (var state in _aside) if (state.At >= at && state.At > keptUntil) _kept.Add(state);
        _aside.Clear();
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
