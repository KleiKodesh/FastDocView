#nullable enable
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace FastDocView.Docx
{
    /// <summary>
    /// The files a save has beside a document while it puts the new version in its place (<c>DocxPackageSave.Swap</c>), and what becomes of them when
    /// it is cut short. For a document "name":
    ///   ~fdv(mark).(random).tmp   the new version being written, held by its writer; one nobody holds is swept by the document's next swap;
    ///   ~fdv(mark).fdvold, .2.fdvold, .3.fdvold   the original while the new version moves in (the next name while one is held: the highest is the newest);
    ///   ~fdv(mark).fdvnew         the new version, when neither it nor the original could move in;
    ///   ~fdv(mark).fdvdue         the whole new version of a save cut short whose original was put back, until the edit journal has made its edits again;
    ///   ~fdv(mark).fdvlock        held while a save swaps the document or somebody puts it back: other processes wait;
    ///   (name) (kept (time) (mark)).docx  a version that is not put back by itself any more: kept for the user, who is told. A document Windows opens, and
    ///                             one of the user's like any other to a search or a backup; the mark tells whose version it is, until the user renames it.
    /// The mark is a checksum of the file name: short, so it fits wherever the document's own name does (255 bytes a name on Linux and most network
    /// disks, 260 characters a path on .NET Framework), and the same in whatever folder. The document's name cannot be told from it: who looks for a
    /// document's files knows the document.
    /// This file has no other dependency: the host application compiles it too (it deletes notebooks and has no FastDocView).
    /// </summary>
    public static class DocxSetAside
    {
        private const string Prefix = "~fdv", CopyPrefix = "~fdvcopy", TempExtension = ".tmp";
        private const string NewExtension = ".fdvnew", DueExtension = ".fdvdue", LockExtension = ".fdvlock";
        private static readonly string[] OriginalExtensions = { ".fdvold", ".2.fdvold", ".3.fdvold" };
        private static readonly Regex OwnName = new Regex("^~fdv(?<mark>[0-9a-f]{16})\\.|" + KeptName, RegexOptions.CultureInvariant);
        private const string KeptName = "\\(kept [0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}\\.[0-9]{2}\\.[0-9]{2} (?<mark>[0-9a-f]{16})\\)(\\.[^.]*)?$";

        /// <summary>
        /// One gate a document: held while a save swaps it, and by who acts on it being missing (an opening takes it only when something lies beside the
        /// document). A long move to another disk holds up that document alone. <see cref="LockFile"/>: the same between processes.
        /// </summary>
        private sealed class Gate { public FileStream? LockFile; }

        private sealed class Entered : IDisposable
        {
            private readonly Gate _gate;
            private readonly bool _isOwner;
            public Entered(Gate gate, bool isOwner) { _gate = gate; _isOwner = isOwner; }
            public void Dispose()
            {
                if (_isOwner) { _gate.LockFile!.Dispose(); _gate.LockFile = null; }
                Monitor.Exit(_gate);
            }
        }

        private static readonly ConcurrentDictionary<string, Gate> Gates = new ConcurrentDictionary<string, Gate>(StringComparer.OrdinalIgnoreCase);

        /// <summary>The document's gate, taken again by who has it already. An <see cref="IOException"/> "in use" when another process keeps it.</summary>
        private static Entered Enter(string folder, string mark, bool amongProcesses)
        {
            Gate gate = Gates.GetOrAdd(Path.Combine(folder, mark), _ => new Gate());
            Monitor.Enter(gate);
            try
            {
                bool isOwner = amongProcesses && gate.LockFile is null && (gate.LockFile = HoldLockFile(Path.Combine(folder, Prefix + mark + LockExtension))) != null;
                return new Entered(gate, isOwner);
            }
            catch { Monitor.Exit(gate); throw; }
        }

        private static Entered Enter(string fullPath, bool amongProcesses) => Enter(FolderOf(fullPath), MarkOf(fullPath), amongProcesses);

        /// <summary>How long another process's swap is waited for.</summary>
        internal static int LockWaitMilliseconds = 3000;

        /// <summary>
        /// A file only one can have open, gone when it is closed or its process ends. Null: none can be made here (no such folder, no right to
        /// write), so nobody can swap here either.
        /// </summary>
        private static FileStream? HoldLockFile(string path)
        {
            for (int waited = 0; ; waited += 50)
            {
                try { return new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose); }
                catch (IOException exception) when (IsHeld(exception)) { if (waited >= LockWaitMilliseconds) throw Busy(path); }
                catch (IOException) { return null; }
                // Windows says so of a file being deleted, too: gone in a moment
                catch (UnauthorizedAccessException) { if (waited >= 500) return null; }
                Thread.Sleep(50);
            }
        }

        /// <summary>32 ERROR_SHARING_VIOLATION, 33 ERROR_LOCK_VIOLATION; 11 EWOULDBLOCK where .NET locks with flock.</summary>
        private static bool IsHeld(IOException exception) => (exception.HResult & 0xFFFF) is 32 or 33 || exception.HResult == 11;

        /// <summary>Replaced originals that could not be deleted after a good save (path; its length and write time): deleted later, not kept.</summary>
        private static readonly ConcurrentDictionary<string, (long Length, long Ticks)> Replaced = new ConcurrentDictionary<string, (long, long)>(StringComparer.OrdinalIgnoreCase);

        /// <summary>For tests: told of a document's files about to move to another folder.</summary>
        internal static Action<string>? BeforeMoveForTest = null;

        /// <summary>For tests: throws as the delete of a replaced original does while another program holds it.</summary>
        internal static Action? BeforeDeleteForTest = null;       // set: this file is compiled into projects without the tests

        public static string OriginalPathFor(string documentPath) => PathFor(documentPath, OriginalExtensions[0]);
        private static string[] OriginalPathsFor(string documentPath) => Array.ConvertAll(OriginalExtensions, extension => PathFor(documentPath, extension));
        public static string NewPathFor(string documentPath) => PathFor(documentPath, NewExtension);
        private static string DuePathFor(string documentPath) => PathFor(documentPath, DueExtension);
        public static string TempPathFor(string documentPath) => PathFor(documentPath, "." + Guid.NewGuid().ToString("N").Substring(0, 12) + TempExtension);
        /// <summary>For a copy under a new name: nothing is missing when it is cut short.</summary>
        public static string CopyTempPathIn(string folder) => Path.Combine(folder, CopyPrefix + Guid.NewGuid().ToString("N").Substring(0, 12) + TempExtension);

        private static string PathFor(string documentPath, string ending)
        {
            string fullPath = Path.GetFullPath(documentPath);
            return Path.Combine(FolderOf(fullPath), Prefix + MarkOf(fullPath) + ending);
        }

        private static string FolderOf(string fullPath) => Path.GetDirectoryName(fullPath) ?? throw new ArgumentException("The document has no folder.", nameof(fullPath));

        private static string MarkOf(string fullPath)
        {
            // Windows names compare without case
            using (SHA256 sha = SHA256.Create())
                return string.Concat(sha.ComputeHash(Encoding.UTF8.GetBytes(Path.GetFileName(fullPath).ToUpperInvariant())).Take(8).Select(b => b.ToString("x2")));
        }

        /// <summary>
        /// Puts back a document missing under its name because a save was cut short: the original, unchanged, so the edit journal still fits it; without
        /// one, the new version. Not one the user deleted or renamed after a save that finished (<see cref="ClaimantOf"/>): what lies beside it is kept
        /// under another name. A document that stands under its name ends the claim of what lies beside it too. Done by every opening. True: put back now.
        /// </summary>
        public static bool PutBack(string documentPath)
        {
            string fullPath = Path.GetFullPath(documentPath);
            if (!ClaimsOf(fullPath).Any(File.Exists) && (File.Exists(fullPath) || !File.Exists(DuePathFor(fullPath)))) return false;
            Entered entered;
            try { entered = Enter(fullPath, amongProcesses: true); }
            catch (IOException) when (File.Exists(fullPath)) { return false; }      // another process still at it, the document there: nothing to mend
            using (entered)
            {
                bool isPutBack = false;
                if (!File.Exists(fullPath))
                {
                    string? claimant = ClaimantOf(fullPath);
                    if (claimant is null) EndDue(fullPath, madeAgain: null);
                    else
                        try
                        {
                            File.Move(claimant, fullPath);
                            isPutBack = true;
                            if (claimant != NewPathFor(fullPath)) SetDue(fullPath);
                        }
                        catch (IOException) when (File.Exists(fullPath)) { }      // somebody else put it back
                }
                EndClaims(fullPath);      // of the others also: once this one is deleted, none of them is to stand up
                return isPutBack;
            }
        }

        /// <summary>
        /// The original is put back, its edits still to come from the journal: the new version, which holds them, waits for that. It is whole: a swap
        /// begins once it is written and on the disk, and sweeps every other. After the original: a program ending here leaves the document standing.
        /// </summary>
        private static void SetDue(string fullPath)
        {
            try
            {
                string made = NewPathFor(fullPath);
                string? whole = File.Exists(made) ? made : TempFilesOf(fullPath).OrderByDescending(File.GetLastWriteTimeUtc).FirstOrDefault();
                if (whole is null) return;
                EndDue(fullPath, madeAgain: null);
                File.Move(whole, DuePathFor(fullPath));
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }
        }

        /// <summary>
        /// The new version of a save cut short is not needed when the edits were made again on the original (the journal, or the document that still
        /// held them saves again); else it is all there is of them: kept for the user.
        /// </summary>
        /// <param name="madeAgain">Length and write time (a rename keeps both) of the new version whose edits the caller has; null: it has none. Another one is another
        /// program's, of edits only that one has.</param>
        internal static void EndDue(string documentPath, (long Length, long Ticks)? madeAgain)
        {
            string fullPath = Path.GetFullPath(documentPath), due = DuePathFor(fullPath);
            if (!File.Exists(due)) return;
            try
            {
                using (Enter(fullPath, amongProcesses: true))
                {
                    var file = new FileInfo(due);
                    if (!file.Exists) return;
                    if (madeAgain is { } own && own == (file.Length, file.LastWriteTimeUtc.Ticks)) file.Delete();
                    else file.MoveTo(NewKeptPathFor(fullPath));
                }
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }      // held: the next swap keeps it
        }

        private static string[] TempFilesOf(string fullPath) => Directory.GetFiles(FolderOf(fullPath), Prefix + MarkOf(fullPath) + ".*" + TempExtension);

        private static string[] ClaimsOf(string fullPath) => OriginalPathsFor(fullPath).Concat(new[] { NewPathFor(fullPath) }).ToArray();

        /// <summary>
        /// What stands for a missing document; null: it is missing because it was deleted or renamed. The disk tells the two apart: until the new
        /// version is under the document's name it lies beside it (its .tmp, or .fdvnew when nothing could move in), also between the two steps of
        /// ReplaceFileW (its error 1177). Neither there: the swap had finished. No older .tmp misleads: a swap sweeps them first (<see cref="SweepTempFiles"/>).
        /// One a cleaning program took costs no text: the original is kept, and the user told.
        /// </summary>
        private static string? ClaimantOf(string fullPath)
        {
            string made = NewPathFor(fullPath);
            string? original = OriginalPathsFor(fullPath).LastOrDefault(path => File.Exists(path) && !IsReplaced(path));
            if (original is null) return File.Exists(made) ? made : null;
            return File.Exists(made) || TempFilesOf(fullPath).Length > 0 ? original : null;
        }

        private static bool IsReplaced(string aside)
        {
            var file = new FileInfo(aside);
            return file.Exists && Replaced.TryGetValue(aside, out var replaced) && replaced == (file.Length, file.LastWriteTimeUtc.Ticks);
        }

        /// <summary>Whether the document is there, or is missing only until its next opening (a save cut short; one of this process is waited for).</summary>
        public static bool IsThereOrComesBack(string documentPath)
        {
            string fullPath = Path.GetFullPath(documentPath);
            if (File.Exists(fullPath)) return true;
            if (!Directory.Exists(FolderOf(fullPath))) return false;
            // the name asked last: another process's save may end in between
            using (Enter(fullPath, amongProcesses: false)) return ClaimantOf(fullPath) != null || File.Exists(fullPath);
        }

        /// <summary>
        /// <paramref name="action"/>, with the document put back first if a save cut short took it away, and no save of this process swapping it
        /// meanwhile: for who makes a missing document anew.
        /// </summary>
        public static T InPlace<T>(string documentPath, Func<T> action)
        {
            using (Enter(Path.GetFullPath(documentPath), amongProcesses: false))
            {
                PutBack(documentPath);
                return action();
            }
        }

        /// <summary>What lies beside a document is no longer put back by itself. One that is held stays for the next time.</summary>
        private static void EndClaims(string fullPath)
        {
            foreach (string aside in ClaimsOf(fullPath))
                try
                {
                    if (!File.Exists(aside)) continue;
                    if (IsReplaced(aside)) { BeforeDeleteForTest?.Invoke(); File.Delete(aside); }
                    else File.Move(aside, NewKeptPathFor(fullPath));
                    Replaced.TryRemove(aside, out _);
                }
                catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }
        }

        /// <summary>The versions kept beside the document, newest first, for the host to tell its user. Lists the folder.</summary>
        public static string[] KeptFilesOf(string documentPath)
        {
            string fullPath = Path.GetFullPath(documentPath), folder = FolderOf(fullPath);
            return !Directory.Exists(folder) ? new string[0] : KeptFiles(folder, MarkOf(fullPath)).OrderByDescending(TimeOf, StringComparer.Ordinal).ToArray();
        }

        private static string TimeOf(string kept)
        {
            string name = Path.GetFileName(kept);
            return name.Substring(name.LastIndexOf("(kept ", StringComparison.Ordinal));
        }

        private static string[] KeptFiles(string folder, string mark) => Directory.GetFiles(folder, "*(kept * " + mark + ")*").Where(IsKept).ToArray();

        /// <summary>A free path for a version kept beside the document (<see cref="KeptFilesOf"/>): the document's own name, the time and the mark: cut, between characters, to 255 bytes a name and 259 characters a path.</summary>
        /// <param name="isTextOnly">It holds the document's text without its formatting: its name says so.</param>
        public static string NewKeptPathFor(string fullPath, bool isTextOnly = false)
        {
            string folder = FolderOf(fullPath), name = Path.GetFileNameWithoutExtension(fullPath);
            for (DateTime time = DateTime.Now; ; time = time.AddSeconds(1))
            {
                string ending = (isTextOnly ? " (text only)" : "") + " (kept " + time.ToString("yyyy-MM-dd HH.mm.ss", CultureInfo.InvariantCulture) + " " + MarkOf(fullPath) + ")" + Path.GetExtension(fullPath);
                int length = 0, bytes = Encoding.UTF8.GetByteCount(ending);
                while (length < name.Length)
                {
                    int unit = char.IsHighSurrogate(name[length]) && length + 1 < name.Length ? 2 : 1;
                    bytes += Encoding.UTF8.GetByteCount(name.Substring(length, unit));
                    if (bytes > 255 || folder.Length + 1 + length + unit + ending.Length > 259) break;
                    length += unit;
                }
                string kept = Path.Combine(folder, (name.Substring(0, length) + ending).TrimStart());
                if (!File.Exists(kept)) return kept;      // two in one second
            }
        }

        /// <summary>Puts <paramref name="newFile"/> under the document's name while <paramref name="replace"/> and the renames run undisturbed.</summary>
        /// <param name="original">The length and write time of the document the new version was made from.</param>
        /// <param name="verify">Throws when the document is no longer that one: asked again here, where no other save of it runs.</param>
        /// <param name="replace">ReplaceFileW: (new file, document, name for the original).</param>
        /// <param name="step">For tests: told "aside" and "in" between the renames.</param>
        /// <param name="madeAgain">The new version of a save cut short whose edits <paramref name="newFile"/> has (<see cref="EndDue"/>): it goes once that one stands, not before.</param>
        /// <param name="isBegun">Set before the first file is touched.</param>
        internal static void Swap(string newFile, string fullPath, (long Length, long Ticks) original, Action verify, Action<string, string, string> replace, Action<string>? step, (long Length, long Ticks)? madeAgain, ref bool isBegun)
        {
            using (Enter(fullPath, amongProcesses: true))
            {
                if (!File.Exists(fullPath)) throw ClaimantOf(fullPath) is null ? new FileNotFoundException("The document is no longer there.", fullPath) : Busy(fullPath);
                verify();
                if (!File.Exists(newFile)) throw Busy(fullPath);      // swept by another process's save while this one waited for it
                EndClaims(fullPath);
                SweepTempFiles(fullPath, newFile);
                string aside = NextOriginalPath(fullPath) ?? throw Busy(fullPath);
                isBegun = true;
                try { replace(newFile, fullPath, aside); }
                catch (IOException exception) when ((exception.HResult & 0xFFFF) == 1175) { throw Busy(fullPath); }       // both files keep their names
                // whatever it answered: the user deleted the document at that moment (1176, 1177 are its own ways to leave the name empty)
                catch (Exception exception) when (!((exception.HResult & 0xFFFF) is 1176 or 1177) && IsDeletedMeanwhile(newFile, fullPath, aside))
                {
                    isBegun = false;      // the new version goes: kept, it would bring the document back
                    throw new FileNotFoundException("The document is no longer there.", fullPath, exception);
                }
                catch (Exception exception) when (GoesOnByMoves(exception, fullPath, aside))
                {
                    if (File.Exists(fullPath))
                    {
                        // a rename does not ask for it; ReplaceFileW does, and refuses
                        if ((File.GetAttributes(fullPath) & FileAttributes.ReadOnly) != 0) throw new UnauthorizedAccessException("The document is read-only: " + fullPath);
                        File.Move(fullPath, aside);
                    }
                    step?.Invoke("aside");
                    MoveIn(newFile, fullPath, aside);
                }
                step?.Invoke("in");
                EndDue(fullPath, madeAgain);
                DeleteReplaced(aside, fullPath, original);
            }
        }

        /// <summary>
        /// Only the folder can say so: a drive or share that went away in the middle has no file either, and there the new version is all that may be left.
        /// One listing, the new version in it: asked file by file, a share coming back in between would answer half and half.
        /// </summary>
        private static bool IsDeletedMeanwhile(string newFile, string fullPath, string aside)
        {
            if (File.Exists(fullPath) || File.Exists(aside)) return false;
            try
            {
                var there = new HashSet<string>(Directory.GetFileSystemEntries(FolderOf(fullPath)).Select(Path.GetFileName)!, StringComparer.OrdinalIgnoreCase);
                return there.Contains(Path.GetFileName(newFile)) && !there.Contains(Path.GetFileName(fullPath)) && !there.Contains(Path.GetFileName(aside));
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { return false; }
        }

        /// <summary>After every one taken, so that the highest is always the newest; null: the last is taken.</summary>
        private static string? NextOriginalPath(string fullPath)
        {
            string[] paths = OriginalPathsFor(fullPath);
            int taken = Array.FindLastIndex(paths, path => File.Exists(path) || Directory.Exists(path));
            return taken + 1 < paths.Length ? paths[taken + 1] : null;
        }

        /// <summary>
        /// The new versions earlier saves of this document did not finish writing. One being written is held by its writer (opened with
        /// <see cref="FileShare.None"/>: Windows then lets nobody delete it, and this asks for it the same way) and stays.
        /// </summary>
        private static void SweepTempFiles(string fullPath, string newFile)
        {
            foreach (string path in TempFilesOf(fullPath))
                if (!string.Equals(path, newFile, StringComparison.OrdinalIgnoreCase))
                    try { new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose).Dispose(); }
                    catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }
        }

        /// <summary>ERROR_SHARING_VIOLATION, as when the document itself is held: the caller tries again.</summary>
        private static IOException Busy(string fullPath) => new IOException("The files beside the document are in use: " + fullPath, unchecked((int)0x80070020));

        /// <summary>
        /// Which failures of ReplaceFileW the renames take over (learn.microsoft.com, ReplaceFileW, Return value). With a name given for the original:
        /// 1176 ERROR_UNABLE_TO_MOVE_REPLACEMENT - both files keep their names; 1177 ERROR_UNABLE_TO_MOVE_REPLACEMENT_2 - the original is under that name,
        /// nothing under the document's; any other - both keep their names. 50 ERROR_NOT_SUPPORTED and 87 ERROR_INVALID_PARAMETER are taken as "this
        /// volume has no ReplaceFileW"; the page names neither them nor any volume, and which volumes answer so was not checked.
        /// Without a name, 1176 means the original "no longer exists": never call it so. Whatever the number: nothing under the document's name and the
        /// original beside it is the same case. A document in use (32, 5) is the caller's: tried again later.
        /// </summary>
        private static bool GoesOnByMoves(Exception exception, string fullPath, string aside)
        {
            if (exception is PlatformNotSupportedException) return true;
            int error = exception.HResult & 0xFFFF;
            if (File.Exists(fullPath)) return exception is IOException && (error == 50 || error == 87 || error == 1176);
            return File.Exists(aside) || exception is IOException && (error == 1176 || error == 1177);
        }

        private static void MoveIn(string newFile, string fullPath, string aside)
        {
            try { File.Move(newFile, fullPath); }
            catch (Exception exception)
            {
                if (File.Exists(fullPath)) throw Busy(fullPath);      // somebody made it anew: the next try sees what it is
                if (File.Exists(aside))
                    try { File.Move(aside, fullPath); }
                    catch (Exception inner) when (inner is IOException || inner is UnauthorizedAccessException) { }     // put back by the next opening
                if (exception is FileNotFoundException && File.Exists(fullPath)) throw Busy(fullPath);      // the new version gone: written again by the next try
                throw;
            }
        }

        /// <summary>
        /// The original after a good swap. The document is saved: one that cannot be deleted now (a virus scanner reads it) is no failure. One that is
        /// not the file the new version was made from (another program saved between our last look and the swap) holds its work: kept.
        /// </summary>
        private static void DeleteReplaced(string aside, string fullPath, (long Length, long Ticks) original)
        {
            try
            {
                var file = new FileInfo(aside);
                if (!file.Exists) return;
                (long, long) found = (file.Length, file.LastWriteTimeUtc.Ticks);
                if (found != original) { File.Move(aside, NewKeptPathFor(fullPath)); return; }
                Replaced[aside] = found;
                BeforeDeleteForTest?.Invoke();
                File.Delete(aside);
                Replaced.TryRemove(aside, out _);
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }
        }

        /// <summary>
        /// A new version whose swap failed: deleted while a document stands under the name (the original, the edits still held); else kept, for
        /// <see cref="PutBack"/>.
        /// </summary>
        internal static void DropOrKeep(string newFile, string fullPath, bool isSwapBegun)
        {
            if (!File.Exists(newFile)) return;
            using (Enter(fullPath, amongProcesses: false))
                try
                {
                    if (!isSwapBegun || File.Exists(fullPath)) File.Delete(newFile);
                    else File.Move(newFile, NewPathFor(fullPath));
                }
                catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }     // stays under its own name; the error of the save itself is the one told
        }

        /// <summary>Unfinished copies of any document in the folder, older than an hour (a copy still written in another process is younger).</summary>
        internal static void DeleteLeftoverCopies(string folder)
        {
            try
            {
                DateTime before = DateTime.UtcNow - TimeSpan.FromHours(1);
                foreach (string path in Directory.GetFiles(folder, CopyPrefix + "*" + TempExtension))
                    try { if (File.GetLastWriteTimeUtc(path) < before) File.Delete(path); }
                    catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }      // held, read-only: left
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }                  // the save itself reports real trouble
        }

        /// <summary>Every file of the document's, but itself: for who deletes the document (after it: until then they may be needed).</summary>
        public static string[] FilesOf(string documentPath)
        {
            string fullPath = Path.GetFullPath(documentPath), folder = FolderOf(fullPath), mark = MarkOf(fullPath);
            if (!Directory.Exists(folder)) return new string[0];
            return Directory.GetFiles(folder, Prefix + mark + "*").Where(path => !IsLock(path)).Concat(KeptFiles(folder, mark)).ToArray();
        }

        /// <summary>Whether the file is a version kept for the user (<see cref="KeptFilesOf"/>), by its name.</summary>
        public static bool IsKept(string path) => Regex.IsMatch(Path.GetFileName(path), KeptName, RegexOptions.CultureInvariant);

        private static bool IsLock(string path) => path.EndsWith(LockExtension, StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// After the documents under <paramref name="from"/> moved to the same places under <paramref name="to"/>: the files beside those that moved, or are
        /// missing, go along (a missing document is put back there); beside one that stayed, they stay. A document's files go together or not at
        /// all: what one of them means depends on the others. Returned: those that could not be moved.
        /// </summary>
        public static List<string> MoveAll(string from, string to)
        {
            var left = new List<string>();
            foreach (string folder in new[] { from }.Concat(Directory.GetDirectories(from, "*", SearchOption.AllDirectories)))
            {
                string target = Path.Combine(to, folder.Substring(from.Length).TrimStart('\\', '/'));
                ILookup<string, string> files = ByMark(folder, out HashSet<string> stayed);
                foreach (IGrouping<string, string> group in files)
                {
                    string mark = group.Key;
                    if (mark.Length == 0 || stayed.Contains(mark)) continue;
                    BeforeMoveForTest?.Invoke(folder);
                    try
                    {
                        Directory.CreateDirectory(target);
                        // both ends, in one order whoever moves; then looked at again: a save may have ended, or the document been put back, meanwhile
                        bool isFirst = string.CompareOrdinal(folder, target) < 0;
                        using (Enter(isFirst ? folder : target, mark, amongProcesses: true))
                        using (Enter(isFirst ? target : folder, mark, amongProcesses: true))
                        {
                            string[] now = ByMark(folder, out stayed)[mark].OrderBy(file => file, StringComparer.Ordinal).ToArray();
                            if (!stayed.Contains(mark) && !MoveTogether(now, target)) left.AddRange(now);
                        }
                    }
                    catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { left.AddRange(group); }
                }
            }
            return left;
        }

        /// <summary>The folder's files by the mark in their name ("": documents), and the marks of the documents there.</summary>
        private static ILookup<string, string> ByMark(string folder, out HashSet<string> standing)
        {
            ILookup<string, string> files = Directory.GetFiles(folder).Where(file => !IsLock(file)).ToLookup(file => OwnName.Match(Path.GetFileName(file)).Groups["mark"].Value);
            standing = new HashSet<string>(files[""].Select(MarkOf));
            return files;
        }

        private static bool MoveTogether(IEnumerable<string> files, string folder)
        {
            var moved = new List<(string From, string To)>();
            try
            {
                foreach (string file in files)
                {
                    string target = Path.Combine(folder, Path.GetFileName(file));
                    File.Move(file, target);        // fails when one is there already
                    moved.Add((file, target));
                }
                return true;
            }
            catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException)
            {
                foreach ((string at, string now) in moved)
                    try { File.Move(now, at); }
                    catch (Exception inner) when (inner is IOException || inner is UnauthorizedAccessException) { }
                return false;
            }
        }
    }
}
