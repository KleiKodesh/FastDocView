using System.Globalization;

namespace FastDocView.Docx;

/// <summary>
/// The original kept beside the journal while edits are unsaved. The journal holds only the edits, so they can be made again
/// only on the version of the file they were made on: when another program changes the file after a crash, that version is
/// gone from the disk. This copy brings the edited version back (<see cref="RescueEdits"/>) as a file of its own. Deleted
/// with the journal's records: on a save, or when the edits are given up (<see cref="DocxEditJournal.Reset"/>).
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>Set on an open kept original: the document it was, and that document's last-write time then (a FAT disk rounds the copy's own).</summary>
    private (string Path, long LastWriteTicksUtc)? _originalOf;

    /// <summary>
    /// Keeps the file as it was opened, once there are unsaved edits (one copy until they are saved or given up). For idle
    /// moments, as <see cref="FlushJournalToDisk"/>: it copies the file. Does nothing when the file changed since it was opened.
    /// A host that serializes calls on the document copies outside that (<see cref="PlanOriginalCopy"/>, <see cref="CopyOriginal"/>,
    /// <see cref="CompleteOriginalCopy"/>): the copy reads only the file on disk, which edits never write.
    /// </summary>
    public void KeepOriginal()
    {
        if (PlanOriginalCopy() is not { } plan) return;
        try
        {
            CopyOriginal(plan);
            CompleteOriginalCopy(plan);
        }
        finally { DropOriginalCopy(plan); }
    }

    /// <summary>An original's copy to make: from <see cref="Source"/> into <see cref="Partial"/>, then moved to <see cref="Kept"/>.</summary>
    /// <remarks>
    /// The file is taken as unchanged while its length and last-write time are (<see cref="CompleteOriginalCopy"/>), with no content
    /// check: it is the same test the open document makes on every read (<c>CurrentStamp</c>, the file "changed outside"), so a
    /// change it missed would already break the reads. Saving programs (Word, ours) write a new file and set the time; NTFS keeps
    /// it to 100 ns. A content check would read the file twice more for a case the document's own reads do not guard either.
    /// </remarks>
    public sealed record OriginalCopyPlan(string Source, string Partial, string Kept, long Length, long LastWriteTicksUtc, string JournalPath);

    /// <summary>The copy <see cref="KeepOriginal"/> would make now, or null when none is needed (or the file changed since it was opened).</summary>
    public OriginalCopyPlan? PlanOriginalCopy()
    {
        lock (_readLock)
        {
            if (_journal is null || _savedOver || !HasEdits || _originalOf is not null) return null;
            DocxRandomAccessIndex opened = _openedIndex ?? _index!;
            (long Length, long Ticks) stamp = (opened.SourceFileLength, opened.SourceLastWriteTicksUtc);
            string kept = DocxEditJournal.OriginalPathFor(_journal.JournalPath, stamp.Ticks);
            if (File.Exists(kept) && new FileInfo(kept).Length == stamp.Length) return null;
            DocxEditJournal.DeleteOriginals(_journal.JournalPath);
            if (CurrentStamp() != stamp) return null;
            // one copy at a time (the plans of two flushes would write the same partial file)
            if (Interlocked.CompareExchange(ref _copyingOriginal, 1, 0) != 0) return null;
            return new OriginalCopyPlan(FilePath, kept + ".part", kept, stamp.Length, stamp.Ticks, _journal.JournalPath);
        }
    }

    /// <summary>Copies the file into the plan's partial copy (flushed to the disk). Takes no lock of the document: the file on disk is read only.</summary>
    public static void CopyOriginal(OriginalCopyPlan plan)
    {
        using FileStream source = WordDocumentFileStream.OpenShared(plan.Source);
        using var target = new FileStream(plan.Partial, FileMode.Create, FileAccess.Write, FileShare.None);
        source.CopyTo(target);
        target.Flush(flushToDisk: true);
    }

    /// <summary>The partial copy becomes the kept original, when the file is still the one opened and the edits are still unsaved.</summary>
    public void CompleteOriginalCopy(OriginalCopyPlan plan)
    {
        lock (_readLock)
        {
            // the same journal (not one attached since, whose originals have their own names) and the file as planned
            if (_journal is null || _journal.JournalPath != plan.JournalPath || _savedOver || !HasEdits || CurrentStamp() != (plan.Length, plan.LastWriteTicksUtc)) return;
            if (!File.Exists(plan.Partial) || new FileInfo(plan.Partial).Length != plan.Length) return;
            if (File.Exists(plan.Kept)) File.Delete(plan.Kept);
            File.Move(plan.Partial, plan.Kept);
        }
    }

    /// <summary>Ends a plan (always, after <see cref="PlanOriginalCopy"/> gave one): deletes its partial copy if it is still there (the copy failed, or was not taken).</summary>
    public void DropOriginalCopy(OriginalCopyPlan plan)
    {
        try { if (File.Exists(plan.Partial)) File.Delete(plan.Partial); }
        finally { Interlocked.Exchange(ref _copyingOriginal, 0); }
    }

    /// <summary>1 while a plan's copy is under way (<see cref="PlanOriginalCopy"/> to <see cref="DropOriginalCopy"/>).</summary>
    private int _copyingOriginal;

    /// <summary>
    /// Unsaved edits of an earlier session whose file was changed outside since: the edited version, made again from the
    /// kept original, is given to <paramref name="writeCopy"/> (which saves it: <see cref="SaveEditsAsCopy"/>); the journal and
    /// the original are then deleted. False when there is nothing to rescue: no journal, no kept original, or the file
    /// is still the one the edits were made on (<see cref="AttachJournal"/> replays them). When the copy cannot be written the
    /// error goes to the caller and everything is kept for the next try. <see cref="InvalidDataException"/>: the edits cannot be
    /// made again on the original. Called while no open copy has the journal attached.
    /// </summary>
    public static bool RescueEdits(string journalFolder, string documentPath, Action<DocxWindowedDocument> writeCopy, WordIndexPolicy? policy = null)
    {
        string fullPath = Path.GetFullPath(documentPath);
        string journalPath = DocxEditJournal.PathFor(journalFolder, fullPath);
        if (!File.Exists(journalPath) || DocxEditJournal.IsOfOtherVersion(journalPath)) return false;       // AttachJournal puts another version's beside, and says so
        DocxSetAside.PutBack(fullPath);      // a document missing after a save cut short is no document changed outside
        List<(string Path, long LastWriteTicksUtc)> originals = DocxEditJournal.FindOriginals(journalPath);
        var now = new FileInfo(fullPath);
        if (now.Exists && originals.Exists(one => now.LastWriteTimeUtc.Ticks == one.LastWriteTicksUtc && now.Length == new FileInfo(one.Path).Length)) return false;
        policy ??= WordIndexPolicy.Default;
        foreach ((string Path, long LastWriteTicksUtc) original in originals)
        {
            string indexPath = policy.IndexPathFor(original.Path);
            using (DocxWindowedDocument document = Open(original.Path, policy))
            {
                while (!document.IsIndexComplete) document.ScanAhead(4096);
                document._originalOf = (fullPath, original.LastWriteTicksUtc);
                DocxEditJournalState state = document.AttachJournal(journalFolder);
                // a replay whose first record does not apply discards the journal
                if (!File.Exists(journalPath)) throw new InvalidDataException("None of the unsaved edits could be made again on the kept original.");
                // an original left from before a save: the edits were made on another one
                if (state != DocxEditJournalState.Recoverable) continue;
                if (!document.HasEdits) return false;
                writeCopy(document);
            }
            File.Delete(journalPath);
            DocxEditJournal.DeleteOriginals(journalPath);
            if (File.Exists(indexPath)) File.Delete(indexPath);
            return true;
        }
        return false;
    }
}

public sealed partial class DocxEditJournal
{
    private const string OriginalExtension = ".original.docx";

    /// <summary>The kept original of the document whose journal is <paramref name="journalPath"/>; its name carries the document's last-write time.</summary>
    internal static string OriginalPathFor(string journalPath, long lastWriteTicksUtc) =>
        Path.ChangeExtension(journalPath, null) + "." + lastWriteTicksUtc.ToString(CultureInfo.InvariantCulture) + OriginalExtension;

    /// <param name="ending">After the extension: "*" takes in a copy a crash left half written.</param>
    private static string[] OriginalsOf(string journalPath, string ending = "")
    {
        string folder = Path.GetDirectoryName(journalPath)!;
        return Directory.Exists(folder) ? Directory.GetFiles(folder, Path.GetFileNameWithoutExtension(journalPath) + ".*" + OriginalExtension + ending) : [];
    }

    internal static List<(string Path, long LastWriteTicksUtc)> FindOriginals(string journalPath)
    {
        var found = new List<(string Path, long LastWriteTicksUtc)>();
        int start = Path.GetFileNameWithoutExtension(journalPath).Length + 1;
        foreach (string path in OriginalsOf(journalPath))
        {
            string name = Path.GetFileName(path);
            if (long.TryParse(name.Substring(start, name.Length - start - OriginalExtension.Length), NumberStyles.None, CultureInfo.InvariantCulture, out long ticks))
                found.Add((path, ticks));
        }
        return found;
    }

    /// <summary>One another program holds is left: it is of an earlier version, so no later journal fits it, and the next delete takes it.</summary>
    internal static void DeleteOriginals(string journalPath)
    {
        foreach (string path in OriginalsOf(journalPath, "*"))
        {
            try { File.Delete(path); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
        }
    }
}
