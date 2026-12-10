using System.Text;

namespace FastDocView;

/// <summary>
/// Plain text of a document, read through the in-document search's own text path (no rendering of the body, no second
/// extractor): the block scan of <see cref="IWordWindowedDocument.Search"/> and the notes scan of
/// <see cref="IWordWindowedDocument.SearchNotes"/> run with a capturing matcher
/// (<see cref="WordDocumentSearchMatcher.ForTextCapture"/>), so the text is exactly what the search reads - and what the
/// renderer shows. Blocks are read in bounded batches (the search's own windowed reads); only the result string grows.
/// <para>
/// Output: one line per paragraph / cell / line break as the search separates them; a block or note with no text is
/// left out. Footnotes and endnotes are one list in body order, as the notes pane and the notes search show them.
/// <see cref="GetTextWithNotes(string, CancellationToken)"/> puts a blank line between the body and the notes.
/// Hebrew marks and quote glyphs are kept as written (the search folds them only when it compares). No positions,
/// structure or metadata.
/// </para>
/// </summary>
public static class WordDocumentText
{
    private const int BlocksPerBatch = 1000;
    private const int NotesPerBatch = 200;

    /// <summary>The body text only (every format <see cref="WordWindowedDocumentOpener"/> opens).</summary>
    public static string GetText(string filePath, CancellationToken cancellation = default)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(filePath, cancellation: cancellation);
        return GetText(document, cancellation);
    }

    /// <summary>The footnotes and endnotes only, in body order.</summary>
    public static string GetNotes(string filePath, CancellationToken cancellation = default)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(filePath, cancellation: cancellation);
        return GetNotes(document, cancellation);
    }

    /// <summary>The body text, then a blank line, then the notes (only the body when there are no notes).</summary>
    public static string GetTextWithNotes(string filePath, CancellationToken cancellation = default)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(filePath, cancellation: cancellation);
        return GetTextWithNotes(document, cancellation);
    }

    /// <summary><see cref="GetText(string, CancellationToken)"/> of an open document.</summary>
    public static string GetText(IWordWindowedDocument document, CancellationToken cancellation = default)
    {
        // ONE text path with the search: blocks are read only through the search's own scan (IWordDocumentSearchScan) -
        // never add a second extractor here; upgrade the scan and both follow.
        if (document is not IWordDocumentSearchScan scanner) throw new NotSupportedException($"No text reader for {document.GetType().Name}.");
        return Collect(scanner.ScanBlocks, BlocksPerBatch, cancellation);
    }

    /// <summary><see cref="GetNotes(string, CancellationToken)"/> of an open document.</summary>
    public static string GetNotes(IWordWindowedDocument document, CancellationToken cancellation = default)
    {
        // the notes are known only as far as the index reaches: finish it first (positions only, nothing rendered)
        while (!document.IsIndexComplete)
        {
            cancellation.ThrowIfCancellationRequested();
            document.ScanAhead(BlocksPerBatch);
        }
        // the notes search's own scan (WordDocumentNoteSearch) - the same one path as SearchNotes
        return Collect((matcher, from, count) => WordDocumentNoteSearch.Search(document, matcher, from, count), NotesPerBatch, cancellation);
    }

    /// <summary><see cref="GetTextWithNotes(string, CancellationToken)"/> of an open document.</summary>
    public static string GetTextWithNotes(IWordWindowedDocument document, CancellationToken cancellation = default)
    {
        string body = GetText(document, cancellation);
        string notes = GetNotes(document, cancellation);
        return notes.Length == 0 ? body : body.Length == 0 ? notes : body + "\n\n" + notes;
    }

    /// <summary>
    /// The text of blocks [fromBlock, fromBlock + maxBlocks) one entry per block with text, by block index (the index
    /// <see cref="IWordWindowedDocument.RenderBlocks"/> uses) - the same scan and text as <see cref="GetText(IWordWindowedDocument, CancellationToken)"/>:
    /// as written (Hebrew marks and quote glyphs kept), paragraphs / cells / lines split by line breaks. Continue from
    /// <see cref="WordDocumentTextBatch.Next"/> until <see cref="WordDocumentTextBatch.ReachedEnd"/>. <paramref name="maxBlocks"/>
    /// below 1 reads one block. Like <see cref="IWordWindowedDocument.Search"/>, it extends an on-demand index as far as it reads;
    /// while the index is not complete, blocks whose text needs the final index (fields reading it) are listed in
    /// <see cref="WordDocumentTextBatch.ProvisionalIndexes"/> - a caller that keeps the text completes the index first
    /// (<see cref="IWordWindowedDocument.ScanAhead"/> until <see cref="IWordWindowedDocument.IsIndexComplete"/>).
    /// Every format <see cref="WordWindowedDocumentOpener"/> opens supports it; another <see cref="IWordWindowedDocument"/>
    /// implementation throws <see cref="NotSupportedException"/>.
    /// </summary>
    public static WordDocumentTextBatch ReadBlocks(IWordWindowedDocument document, int fromBlock, int maxBlocks)
    {
        if (document is not IWordDocumentSearchScan scanner) throw new NotSupportedException($"No text reader for {document.GetType().Name}.");
        return Read(scanner.ScanBlocks, fromBlock, maxBlocks);
    }

    /// <summary>
    /// The text of notes [fromNote, fromNote + maxNotes) of <see cref="IWordWindowedDocument.NoteReferences"/> (body order, the
    /// notes pane's index), one entry per note with text - the notes pane's text as written, as <see cref="GetNotes(IWordWindowedDocument, CancellationToken)"/>
    /// reads it. Works on any <see cref="IWordWindowedDocument"/>. Covers only the notes known so far and never extends the index:
    /// while it builds, <see cref="WordDocumentTextBatch.ReachedEnd"/> stays false and notes drawn with what only the final index
    /// knows are listed in <see cref="WordDocumentTextBatch.ProvisionalIndexes"/> - complete the index first for every note's final
    /// text. <paramref name="maxNotes"/> below 1 reads one note.
    /// </summary>
    public static WordDocumentTextBatch ReadNotes(IWordWindowedDocument document, int fromNote, int maxNotes)
        => Read((matcher, from, count) => WordDocumentNoteSearch.Search(document, matcher, from, count), fromNote, maxNotes);

    /// <summary>The text of one note already rendered for display (<see cref="WordWindowedDocumentHostExtensions.RenderNotesForDisplay"/>),
    /// exactly as <see cref="ReadNotes"/> reads it - for a host that also needs the note's <see cref="WordDocumentNoteHtml.Label"/>.</summary>
    public static string NoteText(WordDocumentNoteHtml note)
    {
        WordDocumentSearchMatcher matcher = WordDocumentSearchMatcher.ForTextCapture();
        matcher.FeedHtml(note.Html, separatesParagraphs: true);
        return matcher.Count > 0 ? matcher.CapturedText(matcher.Count) : "";
    }

    /// <summary>
    /// The text of notes [fromNote, fromNote + maxNotes) read DIRECTLY from the note's content (no HTML render), one entry per
    /// note with text - the same text as <see cref="ReadNotes"/> (the rendered note, its label included), from the format's own
    /// search scanner; what <see cref="WordDocumentIndexing.IndexWithText"/> indexes. A format without a direct note reader
    /// reads the rendered note (<see cref="ReadNotes"/>).
    /// </summary>
    public static WordDocumentTextBatch ReadNoteTexts(IWordWindowedDocument document, int fromNote, int maxNotes)
        => document is IWordDocumentNoteTextScan notes ? Read(notes.ScanNotes, fromNote, maxNotes) : ReadNotes(document, fromNote, maxNotes);

    /// <summary>One note's direct text (<see cref="ReadNoteTexts"/>; "" when it has none) - a snippet of an indexed note.</summary>
    public static string ReadNoteText(IWordWindowedDocument document, int noteIndex)
    {
        WordDocumentTextBatch batch = ReadNoteTexts(document, noteIndex, 1);
        return batch.Entries.Count == 1 && batch.Entries[0].Index == noteIndex ? batch.Entries[0].Text : "";
    }

    /// <summary>Text whose paragraphs are line-break separated into a matcher: each line break a separator.</summary>
    internal static void FeedLines(WordDocumentSearchMatcher matcher, string text)
    {
        int start = 0;
        for (int i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] != '\n') continue;
            if (i > start) matcher.Feed(text.AsSpan(start, i - start));
            if (i < text.Length) matcher.Separator();
            start = i + 1;
        }
    }

    /// <summary>One block's text as <see cref="ReadBlocks"/> reads it ("" when it has none).</summary>
    public static string ReadBlockText(IWordWindowedDocument document, int blockIndex)
    {
        WordDocumentTextBatch batch = ReadBlocks(document, blockIndex, 1);
        return batch.Entries.Count == 1 && batch.Entries[0].Index == blockIndex ? batch.Entries[0].Text : "";
    }

    /// <summary>
    /// A block's or note's text as one line for a full-text index (<see cref="WordDocumentIndexing.IndexWithText"/>): its
    /// paragraphs / cells / lines (line-break separated) each trimmed, empty ones dropped, joined by one space.
    /// </summary>
    public static string ToIndexLine(string text)
    {
        if (text.IndexOf('\n') < 0) return text.Trim();
        var line = new StringBuilder(text.Length);
        foreach (string part in text.Split('\n'))
        {
            string trimmed = part.Trim();
            if (trimmed.Length == 0) continue;
            if (line.Length > 0) line.Append(' ');
            line.Append(trimmed);
        }
        return line.ToString();
    }

    private static WordDocumentTextBatch Read(Func<WordDocumentSearchMatcher, int, int, WordDocumentSearchBatch> scan, int from, int max)
    {
        WordDocumentSearchMatcher matcher = WordDocumentSearchMatcher.ForTextCapture();
        WordDocumentSearchBatch batch = scan(matcher, from, Math.Max(1, max));
        var entries = new List<WordDocumentEntryText>(batch.HitBlocks.Length);
        for (int i = 0; i < batch.HitBlocks.Length; i++)
        {
            string text = matcher.CapturedText(batch.HitCounts[i]);
            if (text.Length > 0) entries.Add(new WordDocumentEntryText(batch.HitBlocks[i], text));
        }
        return new WordDocumentTextBatch(entries, batch.NextBlock, batch.ReachedEnd, batch.ProvisionalBlocks);
    }

    /// <summary>Runs a search scan batch by batch with a capturing matcher; each hit's count names its text entry.</summary>
    private static string Collect(Func<WordDocumentSearchMatcher, int, int, WordDocumentSearchBatch> scan, int batchSize, CancellationToken cancellation)
    {
        var text = new StringBuilder();
        int from = 0;
        while (true)
        {
            cancellation.ThrowIfCancellationRequested();
            WordDocumentSearchMatcher matcher = WordDocumentSearchMatcher.ForTextCapture();   // per batch: entries are dropped once copied
            WordDocumentSearchBatch batch = scan(matcher, from, batchSize);
            foreach (int count in batch.HitCounts)
            {
                string entry = matcher.CapturedText(count);
                if (entry.Length == 0) continue;
                if (text.Length > 0) text.Append('\n');
                text.Append(entry);
            }
            if (batch.ReachedEnd || batch.NextBlock < 0) break;
            from = batch.NextBlock;
        }
        return text.ToString();
    }
}

/// <summary>One block's or note's text (<see cref="WordDocumentText.ReadBlocks"/> / <see cref="WordDocumentText.ReadNotes"/>).</summary>
public readonly record struct WordDocumentEntryText(int Index, string Text);

/// <summary>A bounded text read: the entries, where to continue (-1 at the end), whether the end was reached, and the indexes in
/// the read range (ascending) whose text is provisional - it needs the final index, which was still building (always empty once
/// the index is complete).</summary>
public sealed record WordDocumentTextBatch(IReadOnlyList<WordDocumentEntryText> Entries, int Next, bool ReachedEnd, int[] ProvisionalIndexes);
