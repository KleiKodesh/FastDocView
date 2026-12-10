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
    private const string TempFilePrefix = "~fdv";
    private const string TempFileExtension = ".tmp";

    /// <summary>
    /// Writes <paramref name="documentPath"/> again with <paramref name="replacedParts"/> (see
    /// <see cref="DocxPackageWriter.Write"/>). <paramref name="expectedLength"/> and
    /// <paramref name="expectedLastWriteTicksUtc"/> are the file's stamp when it was opened.
    /// Returns the saved file's new stamp.
    /// </summary>
    public static (long Length, long LastWriteTicksUtc) Save(string documentPath, IReadOnlyDictionary<string, Stream> replacedParts,
                                                              long expectedLength, long expectedLastWriteTicksUtc)
    {
        string fullPath = Path.GetFullPath(documentPath);
        string folder = Path.GetDirectoryName(fullPath) ?? throw new ArgumentException("The document has no folder.", nameof(documentPath));
        string tempPath = Path.Combine(folder, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileExtension);
        try
        {
            using (FileStream source = WordDocumentFileStream.OpenShared(fullPath))
            {
                ThrowIfChanged(fullPath, source.Length, expectedLength, expectedLastWriteTicksUtc);
                using var target = new FileStream(tempPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                DocxPackageWriter.Write(source, target, replacedParts);
                target.Flush(flushToDisk: true);
            }
            // The check again right before the swap: Word may have saved while the package was written.
            ThrowIfChanged(fullPath, new FileInfo(fullPath).Length, expectedLength, expectedLastWriteTicksUtc);
            File.Replace(tempPath, fullPath, destinationBackupFileName: null);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
        var saved = new FileInfo(fullPath);
        return (saved.Length, saved.LastWriteTimeUtc.Ticks);
    }

    private static void ThrowIfChanged(string path, long length, long expectedLength, long expectedLastWriteTicksUtc)
    {
        if (length != expectedLength || File.GetLastWriteTimeUtc(path).Ticks != expectedLastWriteTicksUtc)
            throw new WordDocumentSourceChangedException(path);
    }
}
