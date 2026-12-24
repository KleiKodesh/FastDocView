#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace FastDocView.Docx
{
    /// <summary>
    /// The files a save has beside a document while it puts the new version in its place (<c>DocxPackageSave.Swap</c>), and what becomes of them when
    /// it is cut short. For a document "name":
    ///   ~fdv(mark).(random).tmp   the new version being written; swept an hour later by the next save of the same document only;
    ///   ~fdv(mark).fdvold         the original while the new version moves in: put back when nothing stands under the document's name;
    ///   ~fdv(mark).fdvnew         the new version, when the move failed and nothing stands under the name: put there when there is no original;
    ///   (name).(mark).(time).fdvkept  one of the two that a document standing under the name has taken the place of: kept, never put back by itself.
    /// The mark is a checksum of the file name: short, so it fits wherever the document's own name does (255 bytes a name on Linux and most network
    /// disks, 260 characters a path on .NET Framework), and the same in whatever folder. The document's name cannot be told from it: who looks for a
    /// document's files knows the document.
    /// This file has no other dependency: the host application compiles it too (it deletes notebooks and has no FastDocView).
    /// </summary>
    public static class DocxSetAside
    {
        private const string Prefix = "~fdv", CopyPrefix = "~fdvcopy", TempExtension = ".tmp";
        private const string OriginalExtension = ".fdvold", NewExtension = ".fdvnew", KeptExtension = ".fdvkept";

        /// <summary>
        /// Held while a save swaps a document, and by who acts on a document being missing. One for all documents: a swap is two renames; an opening
        /// takes it only when the document is missing or has something beside it.
        /// </summary>
        private static readonly object Gate = new object();

        /// <summary>Replaced originals that could not be deleted after a good save (path; its length and write time): deleted later, not kept.</summary>
        private static readonly Dictionary<string, (long Length, long Ticks)> Replaced = new Dictionary<string, (long, long)>(StringComparer.OrdinalIgnoreCase);

        public static string OriginalPathFor(string documentPath) => PathFor(documentPath, OriginalExtension);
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
        /// one, the new version. A document that stands under its name ends the claim of what lies beside it: another program wrote it since, or our save
        /// did - when the user deletes it later, nothing old comes back. Done by every opening. True: put back now.
        /// </summary>
        public static bool PutBack(string documentPath)
        {
            string fullPath = Path.GetFullPath(documentPath), original = OriginalPathFor(fullPath), made = NewPathFor(fullPath);
            if (File.Exists(fullPath) && !File.Exists(original) && !File.Exists(made)) return false;
            lock (Gate)
            {
                if (File.Exists(fullPath))
                {
                    EndClaims(fullPath);
                    return false;
                }
                foreach (string aside in new[] { original, made })
                {
                    if (!File.Exists(aside)) continue;
                    try { File.Move(aside, fullPath); }
                    catch (IOException) when (File.Exists(fullPath)) { return false; }      // another process put it back
                    return true;
                }
                return false;
            }
        }

        /// <summary>
        /// <paramref name="action"/>, with the document put back first if a save cut short took it away, and no save of this process swapping
        /// meanwhile: for who makes a missing document anew.
        /// </summary>
        public static T InPlace<T>(string documentPath, Func<T> action)
        {
            lock (Gate)
            {
                PutBack(documentPath);
                return action();
            }
        }

        /// <summary>What lies beside a document that stands under its name is no longer put back by itself. One that is held stays for the next time.</summary>
        internal static void EndClaims(string fullPath)
        {
            lock (Gate)
                foreach (string aside in new[] { OriginalPathFor(fullPath), NewPathFor(fullPath) })
                {
                    try
                    {
                        var file = new FileInfo(aside);
                        if (!file.Exists) continue;
                        if (Replaced.TryGetValue(aside, out var replaced) && replaced == (file.Length, file.LastWriteTimeUtc.Ticks)) File.Delete(aside);
                        else File.Move(aside, KeptPathFor(fullPath));
                        Replaced.Remove(aside);
                    }
                    catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { }
                }
        }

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
        /// <param name="replace">ReplaceFileW: (new file, document, name for the original).</param>
        /// <param name="step">For tests: told "aside" and "in" between the renames.</param>
        internal static void Swap(string newFile, string fullPath, Action<string, string, string> replace, Action<string>? step)
        {
            lock (Gate)
            {
                EndClaims(fullPath);
                string aside = OriginalPathFor(fullPath);
                try { replace(newFile, fullPath, aside); }
                catch (Exception exception) when (GoesOnByMoves(exception, fullPath, aside))
                {
                    if (File.Exists(fullPath)) File.Move(fullPath, aside);
                    step?.Invoke("aside");
                    MoveIn(newFile, fullPath, aside);
                }
                step?.Invoke("in");
                DeleteReplaced(aside);
            }
        }

        /// <summary>
        /// Which failures of ReplaceFileW the renames take over (learn.microsoft.com, ReplaceFileW, Return value). With a name given for the original:
        /// 1176 ERROR_UNABLE_TO_MOVE_REPLACEMENT - both files keep their names; 1177 ERROR_UNABLE_TO_MOVE_REPLACEMENT_2 - the original is under that name,
        /// nothing under the document's; any other (50 ERROR_NOT_SUPPORTED, 87 ERROR_INVALID_PARAMETER: FAT, exFAT, some network disks) - both keep their
        /// names. Without a name, 1176 means the original "no longer exists": never call it so. Whatever the number: nothing under the document's name and
        /// the original beside it is the same case. A document in use (32, 5) is the caller's: tried again later.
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

        /// <summary>The original after a good swap. The document is saved: one that cannot be deleted now (a virus scanner reads it) is no failure.</summary>
        private static void DeleteReplaced(string aside)
        {
            try
            {
                var file = new FileInfo(aside);
                if (!file.Exists) return;
                Replaced[aside] = (file.Length, file.LastWriteTimeUtc.Ticks);
                File.Delete(aside);
                Replaced.Remove(aside);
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
            lock (Gate)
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
            return Directory.GetFiles(folder, Prefix + mark + "*").Concat(Directory.GetFiles(folder, "*." + mark + ".*" + KeptExtension)).Distinct().ToArray();
        }

        /// <summary>
        /// The files lying beside documents under <paramref name="from"/> go to the same places under <paramref name="to"/>, as the documents did: a
        /// missing document is put back there. Returned: those that could not be moved.
        /// </summary>
        public static List<string> MoveAll(string from, string to)
        {
            var left = new List<string>();
            lock (Gate)
                foreach (string extension in new[] { OriginalExtension, NewExtension, KeptExtension })
                    foreach (string file in Directory.GetFiles(from, "*" + extension, SearchOption.AllDirectories))
                    {
                        string target = Path.Combine(to, file.Substring(from.Length).TrimStart('\\', '/'));
                        try
                        {
                            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                            File.Move(file, target);        // fails when one is there already
                        }
                        catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) { left.Add(file); }
                    }
            return left;
        }
    }
}
