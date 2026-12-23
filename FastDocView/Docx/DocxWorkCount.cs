namespace FastDocView.Docx;

/// <summary>
/// How much of the document one action went through, counted where the work is done: what the check "an edit's work does not
/// grow with the document" (FastDocView.Tests DocxEditWorkTest) reads. Counts, not times, so the check says the same on every
/// machine. Off in the app: each place then costs one test of a static field. For one document on one thread at a time.
/// </summary>
internal static class DocxWorkCount
{
    internal static bool IsOn;

    /// <summary>Bytes of body XML the block scanner went through (<see cref="DocxBodyBlockScanner.Feed"/>).</summary>
    internal static long BytesScanned;
    /// <summary>Bytes read out of the edited body (<see cref="DocxPieceTree.Read(long, Span{byte})"/>, <see cref="DocxPieceRun.ForEachChunk(Func{byte[], int, bool})"/>).</summary>
    internal static long BytesRead;
    /// <summary>Bytes put into the added buffers, which are never taken out again (<see cref="DocxAddedBuffer.Append"/>).</summary>
    internal static long BytesAdded;
    /// <summary>Descents of the block records' tree from its root (one block, note or anchor looked up).</summary>
    internal static long Lookups;
    /// <summary>Items of lists made whole or walked through: headings, notes, sections, bookmarks, block starts, a walk block by block.</summary>
    internal static long ItemsListed;
    /// <summary>Pieces and undo steps copied (a snapshot of the body and its history).</summary>
    internal static long PiecesCopied;
    /// <summary>Notes and header / footer stories rendered from their XML.</summary>
    internal static long StoriesRendered;

    internal static void Reset() => BytesScanned = BytesRead = BytesAdded = Lookups = ItemsListed = PiecesCopied = StoriesRendered = 0;

    /// <summary>A list made whole, counted by its length.</summary>
    internal static T[] Listed<T>(T[] items)
    {
        if (IsOn) ItemsListed += items.Length;
        return items;
    }
}
