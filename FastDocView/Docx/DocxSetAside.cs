#nullable enable
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx
{
    /// <summary>
    /// The files a save has beside a document while it puts the new version in its place (<c>DocxPackageSave.Swap</c>), and what becomes of them when
    /// it is cut short. For a document "name":
    ///   ~fdv(mark).(random).tmp   the new version being written; swept an hour later by the next save of the same document only;
    ///   ~fdv(mark).fdvold, .2.fdvold   the original while the new version moves in (the second name while the first is held);
    ///   ~fdv(mark).fdvnew         the new version, when neither it nor the original could move in;
    ///   (name).(mark).(time).fdvkept  a version that is not put back by itself any more: kept for the user, who is told.
    /// The mark is a checksum of the file name: short, so it fits wherever the document's own name does (255 bytes a name on Linux and most network
    /// disks, 260 characters a path on .NET Framework), and the same in whatever folder. The document's name cannot be told from it: who looks for a
    /// document's files knows the document.
    /// This file has no other dependency: the host application compiles it too (it deletes notebooks and has no FastDocView).
    /// </summary>
    public static class DocxSetAside
    {
        private const string Prefix = "~fdv", CopyPrefix = "~fdvcopy", TempExtension = ".tmp";
        private const string NewExtension = ".fdvnew", KeptExtension = ".fdvkept";
        private static readonly string[] OriginalExtensions = { ".fdvold", ".2.fdvold" };
        private static readonly Regex OwnName = new Regex("^~fdv(?<mark>[0-9a-f]{16})\\.|\\.(?<mark>[0-9a-f]{16})\\.[0-9a-f]+\\.fdvkept$", RegexOptions.CultureInvariant);

        /// <summary>
        /// One gate a document: held while a save swaps it, and by who acts on it being missing (an opening takes it only when the document is missing
        /// or has something beside it). A long move to another disk holds up that document alone.
        /// </summary>
        private static readonly ConcurrentDictionary<string, object> Gates = new ConcurrentDictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        private static object GateOf(string folder, string mark) => Gates.GetOrAdd(Path.Combine(folder, mark), _ => new object());
        private static object GateOf(string fullPath) => GateOf(FolderOf(fullPath), MarkOf(fullPath));

        /// <summary>Replaced originals that could not be deleted after a good save (path; its length and write time): deleted later, not kept.</summary>
        private static readonly ConcurrentDictionary<string, (long Length, long Ticks)> Replaced = new ConcurrentDictionary<string, (long, long)>(StringComparer.OrdinalIgnoreCase);

        /// <summary>For tests: throws as the delete of a replaced original does while another program holds it.</summary>
        internal static Action? BeforeDeleteForTest = null;       // set: this file is compiled into projects without the tests

        public static string OriginalPathFor(string documentPath) => PathFor(documentPath, OriginalExtensions[0]);
        private static string[] OriginalPathsFor(string documentPath) => Array.ConvertAll(OriginalExtensions, extension => PathFor(documentPath, extension));
        public static string NewPathFor(string documentPath) => PathFor(documentPath, NewExtension);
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
            if (!ClaimsOf(fullPath).Any(File.Exists)) return false;
            lock (GateOf(fullPath))
            {
                bool isPutBack = false;
                if (!File.Exists(fullPath) && ClaimantOf(fullPath) is string claimant)
                    try { File.Move(claimant, fullPath); isPutBack = true; }
                    catch (IOException) when (File.Exists(fullPath)) { }      // another process put it back
                EndClaims(fullPath);      // of the others also: once this one is deleted, none of them is to stand up
                return isPutBack;
            }
        }

        private static string[] ClaimsOf(string fullPath) => OriginalPathsFor(fullPath).Concat(new[] { NewPathFor(fullPath) }).ToArray();

        /// <summary>
        /// What stands for a missing document; null: it is missing because it was deleted or renamed. The disk tells the two apart: until the new
        /// version is under the document's name it lies beside it (its .tmp, or .fdvnew when nothing could move in), also between the two steps of
        /// ReplaceFileW (its error 1177). Neither there: the swap had finished. An old .tmp nobody swept errs to the side of putting back. No .tmp is
        /// swept while its document is missing (<see cref="DeleteLeftoverTempFiles"/>); one a cleaning program took costs no text: the original is kept.
        /// </summary>
        private static string? ClaimantOf(string fullPath)
        {
            string made = NewPathFor(fullPath);
            string? original = OriginalPathsFor(fullPath).Where(path => File.Exists(path) && !IsReplaced(path)).OrderByDescending(File.GetLastWriteTimeUtc).FirstOrDefault();
            if (original is null) return File.Exists(made) ? made : null;
            return File.Exists(made) || Directory.GetFiles(FolderOf(fullPath), Prefix + MarkOf(fullPath) + ".*" + TempExtension).Length > 0 ? original : null;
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
            lock (GateOf(fullPath)) return ClaimantOf(fullPath) != null || File.Exists(fullPath);
        }

        /// <summary>
        /// <paramref name="action"/>, with the document put back first if a save cut short took it away, and no save of this process swapping it
        /// meanwhile: for who makes a missing document anew.
        /// </summary>
        public static T InPlace<T>(string documentPath, Func<T> action)
        {
            lock (GateOf(Path.GetFullPath(documentPath)))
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
                    else File.Move(aside, KeptPathFor(fullPath));
                    Replaced.TryRemove(aside, out _);
                }
                catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }
        }

        /// <summary>The newest version kept beside the document, for the host to tell its user; null: none. Lists the folder.</summary>
        public static string? KeptOf(string documentPath)
        {
            string fullPath = Path.GetFullPath(documentPath), folder = FolderOf(fullPath);
            return !Directory.Exists(folder) ? null : KeptFiles(folder, MarkOf(fullPath)).OrderByDescending(file => Path.GetFileNameWithoutExtension(file).Split('.').Last(), StringComparer.Ordinal).FirstOrDefault();
        }

        private static string[] KeptFiles(string folder, string mark) => Directory.GetFiles(folder, "*" + mark + ".*" + KeptExtension);

        private static string KeptPathFor(string fullPath)
        {
            // a name to recognize it by, for the user: cut by bytes, between characters
            string name = Path.GetFileName(fullPath);
            int length = 0, bytes = 0;
            while (length < name.Length)
            {
                int unit = char.IsHighSurrogate(name[length]) && length + 1 < name.Length ? 2 : 1;
                bytes += Encoding.UTF8.GetByteCount(name.Substring(length, unit));
                if (bytes > 180) break;
                length += unit;
            }
            string ending = MarkOf(fullPath) + "." + DateTime.UtcNow.Ticks.ToString("x") + KeptExtension;
            string kept = Path.Combine(FolderOf(fullPath), name.Substring(0, length) + "." + ending);
            return kept.Length < 260 ? kept : Path.Combine(FolderOf(fullPath), Prefix + ending);
        }

        /// <summary>Puts <paramref name="newFile"/> under the document's name while <paramref name="replace"/> and the renames run undisturbed.</summary>
        /// <param name="original">The length and write time of the document the new version was made from.</param>
        /// <param name="replace">ReplaceFileW: (new file, document, name for the original).</param>
        /// <param name="step">For tests: told "aside" and "in" between the renames.</param>
        /// <param name="isBegun">Set before the first file is touched.</param>
        internal static void Swap(string newFile, string fullPath, (long Length, long Ticks) original, Action<string, string, string> replace, Action<string>? step, ref bool isBegun)
        {
            lock (GateOf(fullPath))
            {
                // another process's save between its two renames: its files are not ours to take or to rename
                if (!File.Exists(fullPath)) throw ClaimantOf(fullPath) is null ? new FileNotFoundException("The document is no longer there.", fullPath) : Busy(fullPath);
                EndClaims(fullPath);
                string aside = OriginalPathsFor(fullPath).FirstOrDefault(path => !File.Exists(path) && !Directory.Exists(path)) ?? throw Busy(fullPath);
                isBegun = true;
                try { replace(newFile, fullPath, aside); }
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
                DeleteReplaced(aside, fullPath, original);
            }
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
            catch
            {
                // there already: an opening in another process put the original back
                if (!File.Exists(fullPath) && File.Exists(aside))
                    try { File.Move(aside, fullPath); }
                    catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }     // put back by the next opening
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
                if (found != original) { File.Move(aside, KeptPathFor(fullPath)); return; }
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
            lock (GateOf(fullPath))
                try
                {
                    if (!isSwapBegun || File.Exists(fullPath)) File.Delete(newFile);
                    else File.Move(newFile, NewPathFor(fullPath));
                }
                catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }     // stays under its own name; the error of the save itself is the one told
        }

        /// <summary>
        /// Files a crashed save of this very document left, and unfinished copies, older than an hour (a save running in another process keeps its own).
        /// Another document's stay: it may be missing, and they may be all there is of it.
        /// </summary>
        internal static void DeleteLeftoverTempFiles(string fullPath)
        {
            string folder = FolderOf(fullPath);
            try
            {
                if (!File.Exists(fullPath)) return;
                DateTime before = DateTime.UtcNow - TimeSpan.FromHours(1);
                foreach (string pattern in new[] { Prefix + MarkOf(fullPath) + ".*" + TempExtension, CopyPrefix + "*" + TempExtension })
                    foreach (string path in Directory.GetFiles(folder, pattern))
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
            return Directory.GetFiles(folder, Prefix + mark + "*").Concat(KeptFiles(folder, mark)).Distinct().ToArray();
        }

        /// <summary>Whether the file is one kept for the user (<see cref="KeptOf"/>), not one a save works with.</summary>
        public static bool IsKept(string path) => path.EndsWith(KeptExtension, StringComparison.OrdinalIgnoreCase);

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
                ILookup<string, string> files = Directory.GetFiles(folder).ToLookup(file => OwnName.Match(Path.GetFileName(file)).Groups["mark"].Value);
                var stayed = new HashSet<string>(files[""].Select(MarkOf));
                string target = Path.Combine(to, folder.Substring(from.Length).TrimStart('\\', '/'));
                foreach (IGrouping<string, string> group in files)
                {
                    if (group.Key.Length == 0 || stayed.Contains(group.Key)) continue;
                    lock (GateOf(target, group.Key))
                        if (!MoveTogether(group.OrderBy(file => file, StringComparer.Ordinal), target)) left.AddRange(group);
                }
            }
            return left;
        }

        private static bool MoveTogether(IEnumerable<string> files, string folder)
        {
            var moved = new List<(string From, string To)>();
            try
            {
                Directory.CreateDirectory(folder);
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
