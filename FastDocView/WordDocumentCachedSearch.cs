namespace FastDocView;

/// <summary>
/// An open document's search, made fast for the second query on: the first search reads each block through the format's
/// one block-text path (<see cref="IWordDocumentSearchScan.ScanBlocks"/>, the inflate and XML scan that cost seconds on a big
/// file) and keeps the blocks' SEARCH text (<see cref="WordDocumentSearchMatcher.ForSearchTextCapture"/>: already normalised,
/// separators marked) in a file in the host's cache directory; later searches match that text alone - no inflate, no XML.
/// Nothing is held in memory but a start and length per block: the text is on disk, read a bounded piece at a time. Blocks
/// are kept in whatever order the searches reach them (a temporary file); once every block is in, the text is saved per
/// file version beside the index (<c>hash.searchtext</c>: the PDF view's page text store, the same idea - text kept beside
/// the app, keyed by path, size and last write time), so a reopen (another window, a restart) searches from it at once.
/// The folder keeps the most recent <see cref="SavedFiles"/> / <see cref="SavedBytes"/> of them.
/// Used only over a complete index and only for blocks read with no provisional fact (<see cref="WordDocumentSearchBatch.ProvisionalBlocks"/>);
/// anything else searches the document as before. Not thread safe: the host calls it under the document's lock.
/// </summary>
public sealed class WordDocumentCachedSearch : IDisposable
{
    /// <summary>Chars read from the cache file at a time (2 MB): bounds the buffer whatever the batch size.</summary>
    private const int ReadPieceChars = 1 << 20;

    private readonly IWordWindowedDocument _document;
    private readonly string _directory;
    private FileStream? _file;
    private long[] _starts = [];      // per block: its text's char offset in the file; -1 = not cached yet
    private int[] _lengths = [];
    private long _fileChars;
    private bool _isDisabled;
    private byte[] _bytes = [];
    private char[] _chars = [];
    private long _textOffsetBytes;     // where the text starts in _file (the saved file has a header and the block lengths first)
    private int _cachedBlocks;
    private bool _isSaved;
    private bool _triedLoad;
    private readonly (long length, long ticks)? _openedAs;   // the file's version when the document opened

    private const string SavedExtension = ".searchtext";
    private const string CapturingExtension = ".searchtext-capture";   // the temporary file (deleted on close; one left by a killed process goes after a day)
    private const int SavedFormatVersion = 1;
    private const int SavedFiles = 50;
    private const long SavedBytes = 1L << 30;
    private const int SavedHeaderBytes = 4 + 4 + 8 + 8 + 4;   // "FDST", version, source length, source ticks, block count

    internal WordDocumentCachedSearch(IWordWindowedDocument document, string directory)
    {
        _document = document;
        _directory = directory;
        _isDisabled = document is not IWordDocumentSearchScan;
        _openedAs = VersionOf(document.FilePath);
    }

    private static (long length, long ticks)? VersionOf(string path)
    {
        try
        {
            var file = new FileInfo(path);
            return file.Exists ? (file.Length, file.LastWriteTimeUtc.Ticks) : null;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) { return null; }
    }

    private string SavedPath => Path.Combine(_directory, Path.GetFileNameWithoutExtension(WordDocumentIndexCacheLocation.IndexPathFor(_document.FilePath, _directory)) + SavedExtension);

    /// <summary>The saved search text of this file version, if there is one (any problem: none - the text is captured again).</summary>
    private void TryLoad()
    {
        _triedLoad = true;
        if (_openedAs is not { } version || VersionOf(_document.FilePath) != version) return;
        string path = SavedPath;
        if (!File.Exists(path)) return;
        FileStream? file = null;
        try
        {
            try { File.SetLastWriteTimeUtc(path, DateTime.UtcNow); } catch (IOException) { }   // the most recently used are kept
            file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete, 1 << 16);
            var reader = new BinaryReader(file);
            int count = _document.BlockCount;
            if (reader.ReadInt32() != 0x54534446 || reader.ReadInt32() != SavedFormatVersion || reader.ReadInt64() != version.length
                || reader.ReadInt64() != version.ticks || reader.ReadInt32() != count) { file.Dispose(); return; }
            var lengths = new int[count];
            var starts = new long[count];
            long at = 0;
            for (int i = 0; i < count; i++) { lengths[i] = reader.ReadInt32(); starts[i] = at; at += lengths[i]; }
            if (file.Length != SavedHeaderBytes + 4L * count + at * 2) { file.Dispose(); return; }
            _file?.Dispose();
            _file = file;
            _starts = starts;
            _lengths = lengths;
            _textOffsetBytes = SavedHeaderBytes + 4L * count;
            _fileChars = at;
            _cachedBlocks = count;
            _isSaved = true;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            file?.Dispose();
        }
    }

    /// <summary>Every block is in the temporary file: saved in block order for this file version, then searched from there.</summary>
    private void Save()
    {
        _isSaved = true;     // tried once: a failure keeps the temporary file
        if (_openedAs is not { } version || VersionOf(_document.FilePath) != version) return;
        string path = SavedPath;
        string temporary = path + "." + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp";
        int count = _document.BlockCount;
        try
        {
            using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 16))
            {
                var writer = new BinaryWriter(output);
                writer.Write(0x54534446);
                writer.Write(SavedFormatVersion);
                writer.Write(version.length);
                writer.Write(version.ticks);
                writer.Write(count);
                for (int i = 0; i < count; i++) writer.Write(_lengths[i]);
                writer.Flush();
                for (int i = 0; i < count;)
                {
                    // blocks whose texts follow each other in the temporary file: one read
                    long runStart = _starts[i];
                    long runChars = _lengths[i];
                    int runEnd = i + 1;
                    while (runEnd < count && _starts[runEnd] == runStart + runChars && runChars + _lengths[runEnd] <= ReadPieceChars) runChars += _lengths[runEnd++];
                    ReadOnlySpan<char> text = Read(runStart, (int)runChars);
                    EnsureBytes(text.Length * 2);
                    for (int c = 0; c < text.Length; c++) { _bytes[2 * c] = (byte)text[c]; _bytes[2 * c + 1] = (byte)(text[c] >> 8); }
                    output.Write(_bytes, 0, text.Length * 2);
                    i = runEnd;
                }
            }
            if (File.Exists(path)) File.Delete(path);
            File.Move(temporary, path);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            try { File.Delete(temporary); } catch (Exception cleanup) when (cleanup is IOException or UnauthorizedAccessException) { }
            return;
        }
        _triedLoad = false;
        TryLoad();             // searched from the saved file now; the temporary one goes
        TrimSaved();
    }

    /// <summary>The folder keeps the most recently used saved texts only.</summary>
    private void TrimSaved()
    {
        try
        {
            var files = new DirectoryInfo(_directory).GetFiles("*" + SavedExtension).OrderByDescending(file => file.LastWriteTimeUtc).ToList();
            long kept = 0;
            for (int i = 0; i < files.Count; i++)
            {
                kept += files[i].Length;
                if (i < SavedFiles && kept <= SavedBytes) continue;
                try { files[i].Delete(); } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // in use by another open
            }
            foreach (FileInfo left in new DirectoryInfo(_directory).GetFiles("*" + CapturingExtension).Concat(new DirectoryInfo(_directory).GetFiles("*" + SavedExtension + ".*.tmp")))
                if (DateTime.UtcNow - left.LastWriteTimeUtc > TimeSpan.FromDays(1))
                    try { left.Delete(); } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
    }

    /// <summary><see cref="IWordWindowedDocument.Search"/>, the same results; from the cached search text where it can.</summary>
    public WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
    {
        var matcher = new WordDocumentSearchMatcher(query, options);
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        if (_isDisabled || !_document.IsIndexComplete || fromBlock >= _document.BlockCount)
            return _document.Search(query, options, fromBlock, maxBlocksToScan);
        int count = _document.BlockCount;
        int end = (int)Math.Min(count, (long)fromBlock + Math.Max(1, maxBlocksToScan));
        if (!Cache(fromBlock, end)) return _document.Search(query, options, fromBlock, maxBlocksToScan);
        var hits = new List<int>();
        var counts = new List<int>();
        Match(matcher, Range(fromBlock, end), hits, counts);
        bool reachedEnd = end >= count;
        return new WordDocumentSearchBatch(hits.ToArray(), counts.ToArray(), reachedEnd ? -1 : end, reachedEnd);
    }

    /// <summary>
    /// The search over the listed blocks only (ascending, distinct): a query typed on from a finished search can match only
    /// inside the previous query's hit blocks, wherever they are. Returns the hits among them; <see cref="WordDocumentSearchBatch.ReachedEnd"/>
    /// true. An incomplete index, or a document whose text cannot be cached, searches each run of adjacent blocks in the document.
    /// </summary>
    public WordDocumentSearchBatch SearchBlocks(string query, WordDocumentSearchOptions options, IReadOnlyList<int> blocks)
    {
        var matcher = new WordDocumentSearchMatcher(query, options);
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        int count = _document.BlockCount;
        var listed = new List<int>(blocks.Count);
        foreach (int block in blocks)
            if (block >= 0 && block < count && (listed.Count == 0 || block > listed[listed.Count - 1])) listed.Add(block);
        var hits = new List<int>();
        var counts = new List<int>();
        bool cached = !_isDisabled && _document.IsIndexComplete;
        for (int i = 0; cached && i < listed.Count;)
        {
            int end = i + 1;
            while (end < listed.Count && listed[end] == listed[end - 1] + 1) end++;
            if (!Cache(listed[i], listed[end - 1] + 1)) cached = false;
            i = end;
        }
        if (cached) Match(matcher, listed, hits, counts);
        else
        {
            var provisional = new List<int>();
            for (int i = 0; i < listed.Count;)
            {
                int end = i + 1;
                while (end < listed.Count && listed[end] == listed[end - 1] + 1) end++;
                WordDocumentSearchBatch run = _document.Search(query, options, listed[i], end - i);
                for (int h = 0; h < run.HitBlocks.Length; h++)
                    if (run.HitBlocks[h] >= listed[i] && run.HitBlocks[h] <= listed[end - 1]) { hits.Add(run.HitBlocks[h]); counts.Add(run.HitCounts[h]); }
                provisional.AddRange(run.ProvisionalBlocks);
                i = end;
            }
            return new WordDocumentSearchBatch(hits.ToArray(), counts.ToArray(), -1, true) { ProvisionalBlocks = provisional.ToArray() };
        }
        return new WordDocumentSearchBatch(hits.ToArray(), counts.ToArray(), -1, true);
    }

    private static IReadOnlyList<int> Range(int from, int end)
    {
        var blocks = new int[end - from];
        for (int i = 0; i < blocks.Length; i++) blocks[i] = from + i;
        return blocks;
    }

    /// <summary>The cached text of every listed block (ascending, all cached) matched: blocks whose texts follow each other in the file are one read.</summary>
    private void Match(WordDocumentSearchMatcher matcher, IReadOnlyList<int> blocks, List<int> hits, List<int> counts)
    {
        for (int i = 0; i < blocks.Count;)
        {
            long runStart = _starts[blocks[i]];
            long runChars = _lengths[blocks[i]];
            int runEnd = i + 1;
            while (runEnd < blocks.Count && _starts[blocks[runEnd]] == runStart + runChars && runChars + _lengths[blocks[runEnd]] <= ReadPieceChars)
            {
                runChars += _lengths[blocks[runEnd]];
                runEnd++;
            }
            ReadOnlySpan<char> text = Read(runStart, (int)runChars);
            int at = 0;
            for (int r = i; r < runEnd; r++)
            {
                int block = blocks[r];
                int length = _lengths[block];
                if (length > 0)
                {
                    matcher.Reset();
                    matcher.FeedCapturedSearchText(text.Slice(at, length));
                    int found = matcher.Count;
                    if (found > 0) { hits.Add(block); counts.Add(found); }
                }
                at += length;
            }
            i = runEnd;
        }
        if (_chars.Length > ReadPieceChars) { _chars = []; _bytes = []; }   // a huge block's buffer is not kept
    }

    /// <summary>Every block of [from, end) cached (the missing runs read through the format's scan). False: this document's
    /// text cannot be cached (a provisional block, a text holding the separator character, an unexpected batch) - it never is again.</summary>
    private bool Cache(int from, int end)
    {
        if (!_triedLoad) TryLoad();
        if (_starts.Length < _document.BlockCount)
        {
            int old = _starts.Length;
            Array.Resize(ref _starts, _document.BlockCount);
            Array.Resize(ref _lengths, _document.BlockCount);
            for (int i = old; i < _starts.Length; i++) _starts[i] = -1;
        }
        for (int block = from; block < end;)
        {
            if (_starts[block] >= 0) { block++; continue; }
            int missingEnd = block + 1;
            while (missingEnd < end && _starts[missingEnd] < 0) missingEnd++;
            if (!Capture(block, missingEnd)) { Disable(); return false; }
            _cachedBlocks += missingEnd - block;
            block = missingEnd;
        }
        if (!_isSaved && _cachedBlocks == _document.BlockCount) Save();
        return true;
    }

    private bool Capture(int from, int end)
    {
        WordDocumentSearchMatcher capture = WordDocumentSearchMatcher.ForSearchTextCapture();
        WordDocumentSearchBatch batch = ((IWordDocumentSearchScan)_document).ScanBlocks(capture, from, end - from);
        if (batch.ProvisionalBlocks.Length > 0 || capture.TextHoldsSeparator) return false;
        if (!(batch.NextBlock == end || (batch.ReachedEnd && end >= _document.BlockCount))) return false;
        _file ??= new FileStream(Path.Combine(_directory, Guid.NewGuid().ToString("N") + CapturingExtension), FileMode.CreateNew, FileAccess.ReadWrite,
                                 FileShare.None, 1 << 16, FileOptions.DeleteOnClose);
        _file.Position = _fileChars * 2;
        int hit = 0;
        for (int block = from; block < end; block++)
        {
            _starts[block] = _fileChars;
            _lengths[block] = 0;
            while (hit < batch.HitBlocks.Length && batch.HitBlocks[hit] < block) hit++;
            if (hit >= batch.HitBlocks.Length || batch.HitBlocks[hit] != block) continue;
            System.Text.StringBuilder entry = capture.CapturedEntry(batch.HitCounts[hit]);
            int length = entry.Length;
            if (_chars.Length < length) _chars = new char[Math.Max(length, ReadPieceChars / 4)];
            entry.CopyTo(0, _chars, 0, length);
            EnsureBytes(length * 2);
            Buffer.BlockCopy(_chars, 0, _bytes, 0, length * 2);
            _file.Write(_bytes, 0, length * 2);
            _lengths[block] = length;
            _fileChars += length;
        }
        _file.Flush();
        return true;
    }

    private ReadOnlySpan<char> Read(long start, int chars)
    {
        if (chars == 0) return default;
        EnsureBytes(chars * 2);
        if (_chars.Length < chars) _chars = new char[chars];
        _file!.Position = _textOffsetBytes + start * 2;
        int filled = 0;
        while (filled < chars * 2)
        {
            int read = _file.Read(_bytes, filled, chars * 2 - filled);
            if (read <= 0) throw new EndOfStreamException("Search text cache ended early.");
            filled += read;
        }
        Buffer.BlockCopy(_bytes, 0, _chars, 0, chars * 2);
        return _chars.AsSpan(0, chars);
    }

    private void EnsureBytes(int length)
    {
        if (_bytes.Length < length) _bytes = new byte[length];
    }

    private void Disable()
    {
        _isDisabled = true;
        _file?.Dispose();
        _file = null;
        _starts = [];
        _lengths = [];
    }

    public void Dispose()
    {
        _file?.Dispose();
        _file = null;
    }
}
