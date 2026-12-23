using FastDocView.Fields;

namespace FastDocView.Docx;

/// <summary>The numbers of counted fields (SEQ, AUTONUM, LISTNUM) after an edit: told to the host when idle, only those that changed.</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// Counts on from the last edit for about <paramref name="milliseconds"/> and adds the blocks whose counted fields show another number now to
    /// the ranges the host draws again, those next to the edit first; ends where the counters are as they were. LibreOffice updates its
    /// number fields when idle too: an edit only sets a flag, when the changed paragraphs hold a field or are headings
    /// (sw/source/core/doc/DocumentFieldsManager.cxx DocumentFieldsManager::SetFieldsDirty), and DocumentTimerManager.cxx
    /// DocumentTimerManager::DoIdleJobs then counts every one (DocumentFieldsManager::UpdateExpFields). Returns whether more remain.
    /// </summary>
    private bool CountOnLocked(double milliseconds, DocxCompactBlockTable table)
    {
        if (_index?.Records is not { NumbersToTell: { } waiting } records) return false;
        var (from, shown, now) = waiting;
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        // the states the edit left out of step come back where the count is as it was, and new ones are kept on the way
        DocxCounterStates states = records.CounterStates;
        var changed = new List<(int, int)>();
        int last = -1, done = 0;
        bool isAlike = false;
        foreach (var (block, count) in records.CountsFrom(from))
        {
            if (done > 0 && done % 64 == 0 && (System.Diagnostics.Stopwatch.GetTimestamp() - began) * 1000.0 / System.Diagnostics.Stopwatch.Frequency > milliseconds) break;
            done++;
            int number = now.Apply(count);
            if ((from + done) % DocxCounterStates.Span == 0) states.Keep(from + done, now);
            bool isSame = shown is not null && shown.Apply(count) == number;
            if (!isSame && !count.IsHidden && count.Kind != WordFieldCount.CountKind.Heading && block != last) changed.Add((last = block, 1));
            if (isSame && shown!.IsSameAs(now)) { isAlike = true; states.AsBeforeFrom(from + done); break; }
        }
        table.AddPendingChanged(changed);
        from += done;
        records.NumbersToTell = isAlike || from >= records.Total.Counts ? null : (from, shown, now);
        if (records.NumbersToTell is null) states.AsBeforeFrom(int.MaxValue);        // counted through: nothing waits any more
        return records.NumbersToTell is not null;
    }

    private int _wholeRescans;

    /// <summary>
    /// Makes an edit and says from which block on the counted fields may show other numbers (<see cref="DocxEditOutcome.RenumbersFrom"/>), so the host
    /// reads the shown ones again at once; the others are right when they are read. O(1) beside the edit.
    /// </summary>
    private DocxEditOutcome ToldNumbersLocked(int block, Func<DocxEditOutcome> edit)
    {
        if (_index?.Records is { } before) before.CountersMovedFrom = null;
        int rescans = _wholeRescans;
        DocxEditOutcome outcome = edit();
        if (!outcome.Changed) return outcome;
        int? from = _index?.Records?.CountersMovedFrom;
        // scanned whole: the counters before the edit are gone, any field may have moved
        if (from is null && _wholeRescans != rescans && _index is { } index && (index.Records?.Total.Counts ?? index.Counts.Length) > 0) from = block + 1;
        return from is { } moved && moved < _blocks.BlockCount ? outcome with { RenumbersFrom = moved } : outcome;
    }
}
