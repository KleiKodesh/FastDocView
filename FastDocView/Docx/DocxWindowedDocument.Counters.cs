using FastDocView.Fields;

namespace FastDocView.Docx;

/// <summary>The numbers of counted fields (SEQ, AUTONUM, LISTNUM) after an edit: told to the host when idle, only those that changed.</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// Counts on from the last edit for about <paramref name="milliseconds"/> and adds the blocks whose counted fields show another number now to
    /// the ranges the host draws again, those next to the edit first; ends where the counters are as they were. LibreOffice updates its
    /// number fields when idle too (sw/source/core/doc/DocumentTimerManager.cxx DocumentTimerManager::DoIdleJobs, DocumentFieldsManager::UpdateExpFields). Returns whether more remain.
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
            if (!isSame && count.Kind != WordFieldCount.CountKind.Heading && block != last) changed.Add((last = block, 1));
            if (isSame && shown!.IsSameAs(now)) { isAlike = true; states.AsBeforeFrom(from + done); break; }
        }
        table.AddPendingChanged(changed);
        from += done;
        records.NumbersToTell = isAlike || from >= records.Total.Counts ? null : (from, shown, now);
        if (records.NumbersToTell is null) states.AsBeforeFrom(int.MaxValue);        // counted through: nothing waits any more
        return records.NumbersToTell is not null;
    }
}
