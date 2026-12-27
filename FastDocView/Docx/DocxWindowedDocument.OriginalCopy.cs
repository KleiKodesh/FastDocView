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

    /// <summary>How long <see cref="KeepOriginal"/>'s steps took: looking for one kept already, the copy, the move to its name.</summary>
    public readonly record struct OriginalTimes(double LookMs, double CopyMs, double MoveMs);

    /// <summary>The original to keep, as it was read under the lock: the journal it belongs to and the file as it was opened.</summary>
    private readonly record struct OriginalToKeep(DocxEditJournal Journal, int Generation, long Length, long LastWriteTicksUtc);

    /// <summary>
    /// Keeps the file as it was opened, once there are unsaved edits (one copy until they are saved or given up). For idle moments, as
    /// <see cref="FlushJournalToDisk"/>, and outside <see cref="WordWindowedDocumentSet.Use{T}"/>: a slow disk holds up this call alone, never a
    /// read or an edit. The document's lock is held only to read its own values, for no file step. Does nothing when the file changed since it
    /// was opened.
    /// </summary>
    /// <remarks>
    /// VS Code writes a backup so: a queue per backup (workingCopyBackupService.ts ioOperationQueues.queueFor), what is wanted asked again once its
    /// turn comes (model.has), a temporary file moved over the backup, the temporary one deleted when that fails. Its delete (doDiscardBackup) waits
    /// in the same queue; here a save or a discard does not wait for a copy: it deletes what is there (<see cref="DocxEditJournal.Reset"/>), and
    /// this call, asking again after the move, deletes what it moved in too late. Another copy for the same journal cannot be under way then.
    /// The file is taken as unchanged while its length and last-write time are, with no content check: the test the open document makes on every
    /// read (<c>CurrentStamp</c>), so a change it missed would already break the reads. Saving programs (Word, ours) write a new file and set the
    /// time; NTFS keeps it to 100 ns. A content check would read the file twice more for a case the document's own reads do not guard either.
    /// </remarks>
    /// <returns>The steps' times; all 0 when there is nothing to keep, or the same copy is being made by another call: that one is enough.</returns>
    public OriginalTimes KeepOriginal()
    {
        for (int triesAway = 0; OriginalWanted() is { } wanted && OriginalsUnderWay.TryAdd(wanted, 0);)
        {
            OriginalTimes times;
            bool isDropped;
            try
            {
                times = KeepOriginal(wanted, out isDropped, out bool isAway);
                // no later flush may come, when the typing has stopped: looked for again here, as long as another program's save may take;
                // one that stayed away so long (a stick pulled out) is looked for once a flush, until it is seen again
                bool looksAgain = isAway && !_staysAway && ++triesAway <= TriesForAFileAway;
                if (!looksAgain) _staysAway = isAway;
                if (looksAgain)
                {
                    BeforeOriginalStepForTest?.Invoke("away");
                    Thread.Sleep(100);
                    isDropped = true;
                }
            }
            finally
            {
                BeforeOriginalStepForTest?.Invoke("end");
                OriginalsUnderWay.TryRemove(wanted, out _);
            }
            // the edits were taken back while it was copied, and new ones made since: a call for those may have found this one still under way
            if (!isDropped || !IsStillWanted(wanted)) return times;
        }
        return default;
    }

    private const int TriesForAFileAway = 10;
    private volatile bool _staysAway;

    /// <summary>The copies being made or waiting for their turn (<see cref="OriginalGateOf"/>).</summary>
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<OriginalToKeep, byte> OriginalsUnderWay = new();

    /// <param name="isDropped">Not kept: the edits it was asked for were saved or given up by then.</param>
    /// <param name="isAway">Not kept: the document's file is not there.</param>
    private OriginalTimes KeepOriginal(OriginalToKeep wanted, out bool isDropped, out bool isAway)
    {
        isDropped = true;
        isAway = false;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        double looked = 0, copied = 0;
        string journalPath = wanted.Journal.JournalPath, kept = DocxEditJournal.OriginalPathFor(journalPath, wanted.LastWriteTicksUtc), partial = kept + ".part";
        lock (OriginalGateOf(journalPath))
        {
            BeforeOriginalStepForTest?.Invoke("look");
            if (!IsStillWanted(wanted)) return default;         // saved or given up while another copy was under way
            isDropped = false;
            try
            {
                // the file first: a call that comes late, for a document whose file was saved by another since, would delete the newer original
                bool isCopied = CurrentStamp() == (wanted.Length, wanted.LastWriteTicksUtc) && !(File.Exists(kept) && new FileInfo(kept).Length == wanted.Length);
                if (isCopied) DocxEditJournal.DeleteOriginals(journalPath);
                looked = clock.Elapsed.TotalMilliseconds;
                if (!isCopied) return new OriginalTimes(looked, 0, 0);
                bool isWhole;
                using (var target = new FileStream(partial, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    // the document's file is let go before the disk has the copy: whoever wants it for himself (a delete) waits for the reading alone
                    using (FileStream source = WordDocumentFileStream.OpenShared(FilePath)) isWhole = CopyWhileWanted(source, target, wanted);
                    BeforeOriginalStepForTest?.Invoke("read");
                    if (isWhole) target.Flush(flushToDisk: true);
                }
                copied = clock.Elapsed.TotalMilliseconds;
                if (isWhole && IsStillWanted(wanted) && CurrentStamp() == (wanted.Length, wanted.LastWriteTicksUtc) && new FileInfo(partial).Length == wanted.Length)
                {
                    BeforeOriginalStepForTest?.Invoke("move");
                    if (File.Exists(kept)) File.Delete(kept);
                    File.Move(partial, kept);
                    BeforeOriginalStepForTest?.Invoke("moved");
                    isDropped = !IsStillWanted(wanted);
                    if (isDropped) File.Delete(kept);
                }
                else isDropped = !isWhole || !IsStillWanted(wanted);      // stopped: edits made since are to be kept by another round
            }
            // away for a moment (a program that saves by deleting and renaming; our own save, which set it aside: DocxSetAside), or with its folder or drive: no error of the copy's
            catch (Exception exception) when (exception is FileNotFoundException || (exception is DirectoryNotFoundException or DriveNotFoundException && !File.Exists(FilePath)))
            {
                isAway = true;
                isDropped = !IsStillWanted(wanted);
            }
            // a save or a discard meanwhile deleted the copy, or put another file in the document's place: nothing is to be kept any more
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException && !IsStillWanted(wanted)) { isDropped = true; }
            finally { if (File.Exists(partial)) File.Delete(partial); }
        }
        return new OriginalTimes(looked, copied == 0 ? 0 : copied - looked, copied == 0 ? 0 : clock.Elapsed.TotalMilliseconds - copied);
    }

    /// <summary>False: stopped, as the edits were saved or given up. Asked before each megabyte: seldom enough for the document's lock, and a notebook whose edits
    /// were all undone can be deleted at once (a host's delete wants the file for itself).</summary>
    private bool CopyWhileWanted(FileStream source, FileStream target, OriginalToKeep wanted)
    {
        BeforeOriginalStepForTest?.Invoke("copy");
        var piece = new byte[Math.Min(1 << 20, Math.Max(1, source.Length))];
        while (IsStillWanted(wanted))
        {
            int read = source.Read(piece, 0, piece.Length);
            if (read == 0) return true;
            target.Write(piece, 0, read);
            BeforeOriginalStepForTest?.Invoke("piece");
        }
        return false;
    }

    /// <summary>What there is to keep now, from the document's own values; null: nothing.</summary>
    private OriginalToKeep? OriginalWanted()
    {
        lock (_readLock)
        {
            if (_journal is not { } journal || _savedOver || !HasEdits || _originalOf is not null) return null;
            DocxRandomAccessIndex opened = _openedIndex ?? _index!;
            return new OriginalToKeep(journal, journal.Generation, opened.SourceFileLength, opened.SourceLastWriteTicksUtc);
        }
    }

    /// <summary>
    /// Whether the edits it was asked for are still unsaved. A document closed with them leaves its journal for the next opening, which needs the
    /// original once another program changes the file: the copy goes on. When the journal is gone from the disk, that opening saved them or gave them up.
    /// </summary>
    private bool IsStillWanted(OriginalToKeep wanted) => OriginalWanted() == wanted && (!wanted.Journal.IsClosed || File.Exists(wanted.Journal.JournalPath));

    /// <summary>One original is worked on at a time per journal; two journals that share a gate only wait for each other's copy.</summary>
    private static object OriginalGateOf(string journalPath) => OriginalGates[(uint)StringComparer.OrdinalIgnoreCase.GetHashCode(journalPath) % OriginalGates.Length];
    private static readonly object[] OriginalGates = Enumerable.Range(0, 64).Select(_ => new object()).ToArray();

    /// <summary>Test hook: runs before a file step of <see cref="KeepOriginal"/> (look, copy: both files are open, piece: one is copied, read: the document's file is let go, move, moved; away: the file is not there, before it is looked for again; end: before another call for the same may begin) and holds it up.</summary>
    internal Action<string>? BeforeOriginalStepForTest;

    /// <summary>
    /// Unsaved edits of an earlier session whose file was changed outside since: the edited version, made again from the
    /// kept original, is given to <paramref name="writeCopy"/> (which saves it: <see cref="SaveEditsAsCopy"/>); the journal and
    /// the original are then deleted. False when there is nothing to rescue: no journal, one of another version, no kept original, or the file
    /// is still the one the edits were made on (<see cref="AttachJournal"/> replays them). When the copy cannot be written the
    /// error goes to the caller and everything is kept for the next try. <see cref="InvalidDataException"/>: the edits cannot be
    /// made again on the original. Called while no open copy has the journal attached.
    /// </summary>
    public static bool RescueEdits(string journalFolder, string documentPath, Action<DocxWindowedDocument> writeCopy, WordIndexPolicy? policy = null)
    {
        string fullPath = Path.GetFullPath(documentPath);
        string journalPath = DocxEditJournal.PathFor(journalFolder, fullPath);
        if (!File.Exists(journalPath) || DocxEditJournal.IsOfAnotherVersion(journalPath)) return false;       // AttachJournal puts another version's beside, and says so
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
