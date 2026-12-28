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
    /// <summary>For tests: in place of <see cref="File.Replace(string, string, string)"/> (new file, document, name for the original): fails as a volume without it does, or as ReplaceFileW may.</summary>
    internal static Action<string, string, string>? ReplaceForTest;
    /// <summary>For tests: told in the swap once the original is "aside" (the swap by renames), and once the new file is "in".</summary>
    internal static Action<string>? SwapStepForTest;

    /// <summary>
    /// Writes <paramref name="documentPath"/> again with <paramref name="replacedParts"/> (see
    /// <see cref="DocxPackageWriter.Write"/>). <paramref name="expectedLength"/> and
    /// <paramref name="expectedLastWriteTicksUtc"/> are the file's stamp when it was opened.
    /// Returns the saved file's new stamp.
    /// </summary>
    /// <param name="madeAgain">The new version of a save cut short before (<see cref="PutBackUnfinished"/>), when it is the caller's: this one has its edits too.</param>
    public static (long Length, long LastWriteTicksUtc) Save(string documentPath, IReadOnlyDictionary<string, Stream> replacedParts,
                                                              long expectedLength, long expectedLastWriteTicksUtc,
                                                              IReadOnlyDictionary<string, Stream>? addedParts = null, IReadOnlyCollection<string>? removedParts = null, Action<(long Length, long LastWriteTicksUtc)>? written = null,
                                                              (long Length, long LastWriteTicksUtc)? madeAgain = null)
    {
        string fullPath = Path.GetFullPath(documentPath);
        DocxSetAside.DeleteLeftoverCopies(Path.GetDirectoryName(fullPath)!);
        string tempPath = DocxSetAside.TempPathFor(fullPath);
        bool isSwapBegun = false;
        try
        {
            using (FileStream source = WordDocumentFileStream.OpenShared(fullPath))
            {
                ThrowIfChanged(fullPath, source.Length, expectedLength, expectedLastWriteTicksUtc);
                using var target = new FileStream(tempPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                DocxPackageWriter.Write(source, target, replacedParts, addedParts, removedParts);
                target.Flush(flushToDisk: true);
            }
            var made = new FileInfo(tempPath);
            written?.Invoke((made.Length, made.LastWriteTimeUtc.Ticks));
            // The check again right before the swap (in it): Word may have saved while the package was written.
            Swap(tempPath, fullPath, (expectedLength, expectedLastWriteTicksUtc), madeAgain, ref isSwapBegun);
        }
        finally { DocxSetAside.DropOrKeep(tempPath, fullPath, isSwapBegun); }
        var saved = new FileInfo(fullPath);
        return (saved.Length, saved.LastWriteTimeUtc.Ticks);
    }

    /// <summary>
    /// Before a save: one before it lost its disk halfway (a network drive gone, back since), the document is missing. Its original is put back (true); the
    /// new version stays beside it until the next one stands (<see cref="DocxSetAside.Swap"/>).
    /// </summary>
    internal static bool PutBackUnfinished(string fullPath, long expectedLength, long expectedLastWriteTicksUtc)
    {
        if (!DocxSetAside.PutBack(fullPath)) return false;
        ThrowIfChanged(fullPath, new FileInfo(fullPath).Length, expectedLength, expectedLastWriteTicksUtc);
        return true;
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
        string tempPath = DocxSetAside.CopyTempPathIn(folder);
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
    /// The new file takes the document's place: <see cref="File.Replace(string, string, string)"/> with a name for the original, so that whatever
    /// happens it is known where the original is; where the volume refuses it, two renames, the original
    /// set aside under the same name. At every moment one whole version is on the disk under a name <see cref="DocxSetAside.PutBack"/> finds.
    /// A document in use (Word holds the file) is the caller's to try again.
    /// LibreOffice does otherwise when osl::File::replace fails (sfx2/source/doc/docfile.cxx SfxMedium::TransactedTransferForFS_Impl): it copies the
    /// original to a backup (DoInternalBackup_Impl), writes the new contents over the original in place, and copies the backup back when that
    /// fails (UseBackupToRestore_Impl) - within that same save only. Renames here: a program ending while it writes over the original leaves
    /// half a document under its name, and nobody after it knows; between two renames the name is empty, which the next opening sees and mends.
    /// </summary>
    private static void Swap(string tempPath, string fullPath, (long Length, long Ticks) original, (long Length, long Ticks)? madeAgain, ref bool isBegun) => 
        DocxSetAside.Swap(tempPath, fullPath, original, () => ThrowIfChanged(fullPath, new FileInfo(fullPath).Length, original.Length, original.Ticks), ReplaceForTest ?? File.Replace, SwapStepForTest, madeAgain, ref isBegun);

    internal static void ThrowIfChanged(string path, long length, long expectedLength, long expectedLastWriteTicksUtc)
    {
        if (length != expectedLength || File.GetLastWriteTimeUtc(path).Ticks != expectedLastWriteTicksUtc)
            throw new WordDocumentSourceChangedException(path);
    }
}
