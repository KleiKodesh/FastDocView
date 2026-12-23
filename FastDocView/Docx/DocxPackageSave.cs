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

    /// <summary>
    /// Writes <paramref name="documentPath"/> again with <paramref name="replacedParts"/> (see
    /// <see cref="DocxPackageWriter.Write"/>). <paramref name="expectedLength"/> and
    /// <paramref name="expectedLastWriteTicksUtc"/> are the file's stamp when it was opened.
    /// Returns the saved file's new stamp.
    /// </summary>
    public static (long Length, long LastWriteTicksUtc) Save(string documentPath, IReadOnlyDictionary<string, Stream> replacedParts,
                                                              long expectedLength, long expectedLastWriteTicksUtc,
                                                              IReadOnlyDictionary<string, Stream>? addedParts = null, IReadOnlyCollection<string>? removedParts = null)
    {
        string fullPath = Path.GetFullPath(documentPath);
        string folder = Path.GetDirectoryName(fullPath) ?? throw new ArgumentException("The document has no folder.", nameof(documentPath));
        DeleteLeftoverTempFiles(folder);
        string tempPath = Path.Combine(folder, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileExtension);
        try
        {
            using (FileStream source = WordDocumentFileStream.OpenShared(fullPath))
            {
                ThrowIfChanged(fullPath, source.Length, expectedLength, expectedLastWriteTicksUtc);
                using var target = new FileStream(tempPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                DocxPackageWriter.Write(source, target, replacedParts, addedParts, removedParts);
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
                                long expectedLength, long expectedLastWriteTicksUtc, IReadOnlyDictionary<string, Stream>? addedParts = null, IReadOnlyCollection<string>? removedParts = null)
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
                DocxPackageWriter.Write(source, target, replacedParts, addedParts, removedParts);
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
    /// aside, the new file moved in, and the original deleted; a failure in between moves the original back.
    /// A sharing violation (Word holds the file) is not such a failure: it goes to the caller, who retries.
    /// </summary>
    private static void Swap(string tempPath, string fullPath, string folder)
    {
        try
        {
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
        string aside = Path.Combine(folder, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileExtension);
        File.Move(fullPath, aside);
        try { File.Move(tempPath, fullPath); }
        catch
        {
            File.Move(aside, fullPath);
            throw;
        }
        File.Delete(aside);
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
