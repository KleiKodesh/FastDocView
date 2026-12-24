namespace FastDocView.Docx;

/// <summary>
/// Saves an edited .docx the safe way (docs/EDITING-PLAN.md): the new package is written to a temp
/// file in the document's own folder, flushed to disk, and only then swapped in with
/// <see cref="File.Replace(string, string, string)"/> (ReplaceFileW: keeps the file's ACLs and
/// attributes). A crash before the swap leaves the original untouched; the document is never edited
/// in place.
///
/// The source is read through <see cref="WordDocumentFileStream.OpenShared"/>, so the save never
/// gets in Word's way while reading. A document changed on disk since it was opened (size or write
/// time differ from the caller's stamp) is refused with <see cref="WordDocumentSourceChangedException"/>:
/// never merged. A document Word holds open fails the swap with the OS sharing error (an
/// <see cref="IOException"/>); the caller keeps its edits and retries.
/// </summary>
public static class DocxPackageSave
{
    internal const string TempFilePrefix = "~fdv";
    internal const string TempFileExtension = ".tmp";
    /// <summary>Of an original set aside while the new file takes its place (<see cref="Swap"/>); never swept as a temp file is.</summary>
    internal const string SetAsideExtension = ".fdvold";

    /// <summary>For tests: <see cref="File.Replace(string, string, string)"/> fails as on a volume without it (ERROR_NOT_SUPPORTED).</summary>
    internal static bool FailReplaceForTest;
    /// <summary>For tests: told in the swap by moves once the original is "aside", and once the new file is "in".</summary>
    internal static Action<string>? SwapStepForTest;

    /// <summary>
    /// Writes <paramref name="documentPath"/> again with <paramref name="replacedParts"/> (see
    /// <see cref="DocxPackageWriter.Write"/>). <paramref name="expectedLength"/> and
    /// <paramref name="expectedLastWriteTicksUtc"/> are the file's stamp when it was opened.
    /// Returns the saved file's new stamp.
    /// </summary>
    public static (long Length, long LastWriteTicksUtc) Save(string documentPath, IReadOnlyDictionary<string, Stream> replacedParts,
                                                              long expectedLength, long expectedLastWriteTicksUtc,
                                                              IReadOnlyDictionary<string, Stream>? addedParts = null)
    {
        string fullPath = Path.GetFullPath(documentPath);
        string folder = Path.GetDirectoryName(fullPath) ?? throw new ArgumentException("The document has no folder.", nameof(documentPath));
        DeleteLeftoverTempFiles(folder);
        DeleteReplacedOriginals(fullPath, folder);
        string tempPath = Path.Combine(folder, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileExtension);
        try
        {
            using (FileStream source = WordDocumentFileStream.OpenShared(fullPath))
            {
                ThrowIfChanged(fullPath, source.Length, expectedLength, expectedLastWriteTicksUtc);
                using var target = new FileStream(tempPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                DocxPackageWriter.Write(source, target, replacedParts, addedParts);
                target.Flush(flushToDisk: true);
            }
            // The check again right before the swap: Word may have saved while the package was written.
            ThrowIfChanged(fullPath, new FileInfo(fullPath).Length, expectedLength, expectedLastWriteTicksUtc);
            Swap(tempPath, fullPath, folder);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
        var saved = new FileInfo(fullPath);
        return (saved.Length, saved.LastWriteTimeUtc.Ticks);
    }

    /// <summary>
    /// Writes <paramref name="documentPath"/> with <paramref name="replacedParts"/> to the new file <paramref name="copyPath"/>
    /// (a temp file in its folder, flushed, then moved in; an existing file there is never overwritten). The document
    /// itself is only read; its stamp is checked as in <see cref="Save"/>.
    /// </summary>
    public static void SaveCopy(string documentPath, string copyPath, IReadOnlyDictionary<string, Stream> replacedParts,
                                long expectedLength, long expectedLastWriteTicksUtc, IReadOnlyDictionary<string, Stream>? addedParts = null)
    {
        string fullPath = Path.GetFullPath(documentPath);
        string targetPath = Path.GetFullPath(copyPath);
        string folder = Path.GetDirectoryName(targetPath) ?? throw new ArgumentException("The copy has no folder.", nameof(copyPath));
        Directory.CreateDirectory(folder);
        string tempPath = Path.Combine(folder, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileExtension);
        try
        {
            using (FileStream source = WordDocumentFileStream.OpenShared(fullPath))
            {
                ThrowIfChanged(fullPath, source.Length, expectedLength, expectedLastWriteTicksUtc);
                using var target = new FileStream(tempPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                DocxPackageWriter.Write(source, target, replacedParts, addedParts);
                target.Flush(flushToDisk: true);
            }
            ThrowIfChanged(fullPath, new FileInfo(fullPath).Length, expectedLength, expectedLastWriteTicksUtc);
            File.Move(tempPath, targetPath);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    /// <summary>
    /// <see cref="File.Replace(string, string, string)"/>; where the volume has no ReplaceFileW (FAT, exFAT, some network
    /// shares: ERROR_INVALID_PARAMETER, ERROR_NOT_SUPPORTED, ERROR_UNABLE_TO_MOVE_REPLACEMENT) the original is moved
    /// aside, the new file moved in, and the original deleted; a failure in between moves the original back. The program ending in
    /// between leaves the original set aside under a name of its own: <see cref="PutBackSetAside"/> brings it back at the next opening.
    /// (LibreOffice the same way round: SfxMedium::TransactedTransferForFS_Impl, sfx2/source/doc/docfile.cxx, makes a backup when
    /// osl::File::replace fails, and UseBackupToRestore_Impl puts it back.)
    /// A sharing violation (Word holds the file) is not such a failure: it goes to the caller, who retries.
    /// </summary>
    private static void Swap(string tempPath, string fullPath, string folder)
    {
        try
        {
            if (FailReplaceForTest) throw new IOException("Test: this volume has no replace.", unchecked((int)0x80070032));
            File.Replace(tempPath, fullPath, destinationBackupFileName: null);
            return;
        }
        catch (PlatformNotSupportedException) { }
        catch (IOException exception) when ((exception.HResult & 0xFFFF) is 50 or 87 or 1176) { }      // the original untouched
        catch (IOException exception) when ((exception.HResult & 0xFFFF) is 1177 && !File.Exists(fullPath))
        {
            // ERROR_UNABLE_TO_MOVE_REPLACEMENT_2: the original was moved away already; the new file takes its place
            File.Move(tempPath, fullPath);
            return;
        }
        string aside = Path.Combine(folder, SetAsideName(fullPath, StampOf(tempPath)));
        File.Move(fullPath, aside);
        SwapStepForTest?.Invoke("aside");
        try { File.Move(tempPath, fullPath); }
        catch
        {
            if (!File.Exists(fullPath)) File.Move(aside, fullPath);     // there already: an opening meanwhile put it back
            throw;
        }
        SwapStepForTest?.Invoke("in");
        File.Delete(aside);
    }

    /// <summary>
    /// Brings back a document missing from its place because the program ended while a save was swapping it (<see cref="Swap"/>): the
    /// original goes back under its name, unchanged, so the edit journal still fits it. False when the document is there, or nothing
    /// was set aside for it. Done by every opening; a host that makes a missing document anew calls it first.
    /// </summary>
    public static bool PutBackSetAside(string documentPath)
    {
        string fullPath = Path.GetFullPath(documentPath);
        if (Path.GetDirectoryName(fullPath) is not { } folder || !Directory.Exists(folder)) return false;
        if (File.Exists(fullPath))
        {
            // the program ended after both moves: the replaced original goes now, before the document can be changed by another program and
            // later deleted by the user - it must not come back then
            DeleteReplacedOriginals(fullPath, folder);
            return false;
        }
        string? aside;
        try { aside = SetAsideFor(fullPath, folder).OrderByDescending(File.GetLastWriteTimeUtc).FirstOrDefault(); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { return false; }     // a folder that cannot be listed: the document is missing, as before
        if (aside is null) return false;
        try { File.Move(aside, fullPath); }
        catch (IOException) when (File.Exists(fullPath)) { return false; }      // another opening put it back, or the save went on
        return true;
    }

    private static IEnumerable<string> SetAsideFor(string fullPath, string folder)
    {
        string start = SetAsideName(fullPath, "");
        start = start.Substring(0, start.Length - SetAsideExtension.Length);
        // the stamp has no dot: a document named as this one and more ("a.docx" and "a.docx.b.docx") is told apart
        return Directory.EnumerateFiles(folder, "*" + SetAsideExtension).Where(file =>
        {
            string name = Path.GetFileName(file);
            return name.StartsWith(start, StringComparison.OrdinalIgnoreCase) && name.EndsWith(SetAsideExtension, StringComparison.OrdinalIgnoreCase)
                   && name.IndexOf('.', start.Length) == name.Length - SetAsideExtension.Length;
        });
    }

    /// <summary>
    /// The name an original is set aside under: the document's, then the stamp of the file taking its place. A long name is cut and
    /// told from others cut alike by its checksum, so that the whole stays within the 255 characters a file system allows.
    /// </summary>
    private static string SetAsideName(string fullPath, string newFileStamp)
    {
        string name = Path.GetFileName(fullPath);
        if (name.Length > 180)
        {
            byte[] bytes = System.Text.Encoding.UTF8.GetBytes(name.ToUpperInvariant());
            DocxPackageCrc32 crc = DocxPackageCrc32.Start();
            crc.Append(bytes, 0, bytes.Length);
            name = name.Substring(0, 160) + "~" + crc.Value.ToString("x8");
        }
        return name + "." + newFileStamp + SetAsideExtension;
    }

    private static string StampOf(string path)
    {
        var file = new FileInfo(path);
        return file.Length.ToString("x") + "-" + file.LastWriteTimeUtc.Ticks.ToString("x");
    }

    /// <summary>
    /// The original left when the program ended after the new file was in place and before the original was deleted: the document is the
    /// very file it was set aside for. Any other one set aside stays: it may be the only copy of what it holds.
    /// </summary>
    private static void DeleteReplacedOriginals(string fullPath, string folder)
    {
        if (!File.Exists(fullPath)) return;
        string aside = Path.Combine(folder, SetAsideName(fullPath, StampOf(fullPath)));
        try { if (File.Exists(aside)) File.Delete(aside); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }     // held or read-only: left
    }

    /// <summary>
    /// Temp files a crashed save left beside documents of this folder (the name is ours); only ones older than an hour,
    /// so a save running now in another process keeps its own. A file that cannot be deleted stays (held, read-only).
    /// </summary>
    private static void DeleteLeftoverTempFiles(string folder)
    {
        DateTime before = DateTime.UtcNow.AddHours(-1);
        try
        {
            foreach (string path in Directory.EnumerateFiles(folder, TempFilePrefix + "*" + TempFileExtension))
            {
                try
                {
                    if (File.GetLastWriteTimeUtc(path) < before) File.Delete(path);
                }
                catch (IOException) { }                       // held by another program: tried again at the next save
                catch (UnauthorizedAccessException) { }       // read-only or not ours to delete: left alone
            }
        }
        catch (IOException) { }                               // the folder cannot be listed: the save itself reports real trouble
        catch (UnauthorizedAccessException) { }
    }

    internal static void ThrowIfChanged(string path, long length, long expectedLength, long expectedLastWriteTicksUtc)
    {
        if (length != expectedLength || File.GetLastWriteTimeUtc(path).Ticks != expectedLastWriteTicksUtc)
            throw new WordDocumentSourceChangedException(path);
    }
}
