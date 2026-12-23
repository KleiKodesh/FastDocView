using FastDocView.Html;

namespace FastDocView.DocBinary;

/// <summary>
/// A binary .doc opened for windowed rendering. The piece table already gives random access to the
/// text; the only pass is the block scan (paragraphs and table rows, headings), kept in memory for
/// small files and saved as a sidecar for big ones (policy). Everything else — PAPX, CHPX, styles,
/// fonts, note bodies — is looked up on demand. <see cref="OpenFromStream"/> is the host-agnostic (WASM) entry.
/// </summary>
public sealed class DocBinaryWindowedDocument : IWordWindowedDocument, IWordDocumentSearchScan, IWordDocumentRendersNoteKeys, IWordDocumentNoteTextScan, IWordDocumentWithHeadersFooters, IWordDocumentWithPageSides, IWordDocumentWithNoteNumbering, IWordDocumentWithParagraphSpacing, IWordDocumentWithNoteSeparator, IWordDocumentWithSectionReach
{
    private readonly CompoundFileReader? _compoundFile;       // null for a Word 1.x / 2.0 file (no compound file)
    private readonly Stream? _word2File;
    private readonly Stream _wordDocument;
    private readonly Stream _tableStream;
    private readonly Stream? _dataStream;
    private DocBinaryBlockIndex _indexField;
    private DocBinaryCompactBlockTable _tableField;
    private DocBinaryBlockIndexBuilder? _builder;          // null once the index is complete
    private bool _isIndexStale;                            // the builder knows more blocks than _indexField
    private string? _sidecarPathToSave;                    // an on-demand first open saves the finished index here
    private readonly DocBinaryParagraphHtmlRenderer _renderer;
    private readonly DocBinaryStyleSheet _styles;
    private readonly DocBinaryNoteReferences _notes;

    public string FilePath { get; }
    /// <summary>The blocks known so far while an on-demand index is scanning (only grows), exact once complete.</summary>
    public int BlockCount => KnownBlockCount;

    /// <summary>
    /// A first open with <see cref="WordIndexPolicy.IndexesOnDemand"/> (any size; only a sidecar-sized one saves its index) returns once this many blocks are known; the
    /// rest of the block scan runs under <see cref="ScanAhead"/> and the windows past the known blocks.
    /// </summary>
    public const int OnDemandFirstBlockCount = 256;

    /// <summary>The index of the blocks known so far (a partial index is re-made only after the scan moved on).</summary>
    private DocBinaryBlockIndex _index
    {
        get
        {
            if (_isIndexStale && IsRefreshDue()) RefreshIndex(_builder!.CreatePartialIndex());
            return _indexField;
        }
    }

    private DocBinaryCompactBlockTable _table
    {
        get
        {
            if (_isIndexStale && IsRefreshDue()) RefreshIndex(_builder!.CreatePartialIndex());
            return _tableField;
        }
    }

    // Re-making the partial index copies its tables (O(known blocks)), so it is re-made only when the known blocks doubled or half
    // a second passed (a scan interleaved with window reads stays linear), and at once when a window needs blocks past it.
    private long _refreshedAtTicks = System.Diagnostics.Stopwatch.GetTimestamp();
    private bool IsRefreshDue() => _builder!.KnownBlockCount >= 2L * Math.Max(1, _indexField.BlockCount)
                                   || System.Diagnostics.Stopwatch.GetTimestamp() - _refreshedAtTicks > System.Diagnostics.Stopwatch.Frequency / 2;

    /// <summary>The partial index covers blocks before <paramref name="end"/> (or every known block).</summary>
    private void CoverKnownBlocks(long end)
    {
        if (_isIndexStale && end > _indexField.BlockCount) RefreshIndex(_builder!.CreatePartialIndex());
    }

    private void RefreshIndex(DocBinaryBlockIndex index)
    {
        _isIndexStale = false;
        _refreshedAtTicks = System.Diagnostics.Stopwatch.GetTimestamp();
        _indexField = index;
        _tableField = new DocBinaryCompactBlockTable(index, PieceTable, _renderer, _styles, ListDefinitions);
        _sections = null;
        _noteReferences = null;
        _searchCursor = null;
    }

    /// <summary>
    /// The block holding a bookmark's start: the bookmark tables (SttbfBkmk + PlcfBkf, small, read at open) give its CP and the
    /// block index maps it - nothing stored in the index, no text read. Bookmarks outside the main text (notes, headers) are null.
    /// </summary>
    public int? FindBookmark(string name)
    {
        if (Bookmarks.StartOf(name) is not { } cp || cp >= FileInformationBlock.MainTextCharacterCount) return null;
        lock (_readLock)      // Monitor is reentrant: ScanAhead takes it again
        {
            while (_builder is not null && cp >= KnownEndCp()) ScanAhead(4096);
            return KnownBookmark(name);
        }
    }

    /// <summary>A bookmark among the blocks known so far (no scanning: field lookups run mid-render).</summary>
    private int? KnownBookmark(string name)
    {
        if (Bookmarks.StartOf(name) is not { } cp || cp >= FileInformationBlock.MainTextCharacterCount) return null;
        lock (_readLock)
        {
            CoverKnownBlocks(int.MaxValue);
            return _index.BlockCount > 0 && cp < _index.MainTextCharacterCount ? WithTable(() => _table.BlockAt(cp)) : null;
        }
    }

    /// <summary>Where the blocks of the index end (the main text's end once complete).</summary>
    private int KnownEndCp() { CoverKnownBlocks(int.MaxValue); return _index.MainTextCharacterCount; }

    public DocBinaryBookmarks Bookmarks { get; }

    /// <summary>The page layout per section: the layouts the index pass read from the Sepx records, at the blocks the sections start in.</summary>
    public IReadOnlyList<WordDocumentSection> Sections
    {
        get { lock (_readLock) return _sections ??= DocBinarySectionTable.Sections(_index.SectionFirstBlocks, _index.SectionLayouts, _notes.Numbering.FootnoteRules); }
    }
    private IReadOnlyList<WordDocumentSection>? _sections;

    /// <inheritdoc/>
    /// <remarks>
    /// The blocks the partial index covers: it is re-made less often than the scan moves on (<see cref="IsRefreshDue"/>), and the sections
    /// past its end all stand at that end, so a block after it would take the last section's page setup and headers.
    /// </remarks>
    public int SettledBlockCount { get { lock (_readLock) return _builder is null ? _indexField.BlockCount : _index.BlockCount; } }

    public bool IsIndexComplete { get { lock (_readLock) return _builder is null; } }
    public int KnownBlockCount { get { lock (_readLock) return _builder?.KnownBlockCount ?? _indexField.BlockCount; } }

    /// <summary>Scans on by up to <paramref name="blocks"/> blocks (index only, nothing rendered); saves the sidecar when the pass ends.</summary>
    public int ScanAhead(int blocks)
    {
        lock (_readLock)
        {
            if (_builder is not { } builder) return _indexField.BlockCount;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                builder.AdvanceUntilKnown((int)Math.Min(int.MaxValue, (long)builder.KnownBlockCount + Math.Max(1, blocks)));
                if (builder.IsEveryBlockKnown) CompleteIndexLocked();
                else _isIndexStale = true;
                return _builder?.KnownBlockCount ?? _indexField.BlockCount;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private void CompleteIndexLocked()
    {
        DocBinaryBlockIndex index = _builder!.Complete();
        _builder = null;
        RefreshIndex(index);
        if (_sidecarPathToSave is null) return;
        try { index.Save(_sidecarPathToSave); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache
        _sidecarPathToSave = null;
    }

    /// <summary>Scans on until blocks before <paramref name="end"/> are known (or the text ends) and the index covers them.</summary>
    private void EnsureKnown(long end)
    {
        if (_builder is { } builder && builder.KnownBlockCount < end) ScanAhead((int)Math.Min(int.MaxValue, end - builder.KnownBlockCount));
        CoverKnownBlocks(end);
    }
    public bool IsRightToLeft { get; }
    public string Stylesheet { get; }
    public WordIndexDecision Decision { get; }
    public DocBinaryFileInformationBlock FileInformationBlock { get; }
    public DocBinaryPieceTable PieceTable { get; }
    public DocBinaryFormattedDiskPages FormattedDiskPages { get; }
    public DocBinaryStyleSheet StyleSheet => _styles;
    public DocBinaryListDefinitions ListDefinitions { get; }
    public DocBinaryBlockIndex BlockIndex => _index;
    internal DocBinaryParagraphHtmlRenderer Renderer => _renderer;
    /// <summary>The block containing a main-text CP.</summary>
    public int BlockAtCp(int cp) => WithTable(() => _table.BlockAt(cp));
    /// <summary>The block's list label ("3.", a bullet) as the index pass counted it, or null - recovered by rescanning the block's span.</summary>
    public string? ListLabelOf(int blockIndex) => WithTable(() => _table.ListLabelOf(blockIndex));
    public WordDocumentBlockKind BlockKindOf(int blockIndex) => WithTable(() => _table.BlockKindOf(blockIndex));
    /// <summary>The block's main-text CP range.</summary>
    public (int startCp, int endCp) BlockRange(int blockIndex) => WithTable(() => (_table.BlockStartCp(blockIndex), _table.BlockEndCp(blockIndex)));

    /// <inheritdoc/>
    public WordDocumentNoteNumberRule FootnoteRuleAt(int blockIndex)
        // a section the index has not reached yet (FirstBlockIndex = the known block count): the defaults until it is; the
        // host asks again when the index grows
        => WithTable(() => blockIndex >= _table.BlockCount ? WordDocumentNoteNumberRule.FootnoteDefault
                                                           : _notes.Numbering.SectionOf(WordDocumentNoteKind.Footnote, _table.BlockStartCp(blockIndex)).rule);

    /// <summary>A table lookup that may rescan a span (reads the file): under the read lock, the file released afterwards like a window.</summary>
    private T WithTable<T>(Func<T> lookup)
    {
        lock (_readLock)
        {
            try { return lookup(); }
            finally { _releasableFile?.Release(); }
        }
    }

    public static WordIndexDecision Decide(string filePath, WordIndexPolicy policy)
    {
        DocBinaryFileInformationBlock fib;
        using (Stream file = WordDocumentFileStream.OpenShared(filePath))
        {
            if (DocBinaryWord2FileStream.StartsWithWord2Identifier(file)) fib = new DocBinaryFileInformationBlock(file);
            else
            {
                using var compoundFile = new CompoundFileReader(file);
                ThrowWhenEncryptedPackage(compoundFile);
                using Stream wordDocument = compoundFile.OpenRootStream("WordDocument") ?? throw new InvalidDataException("No WordDocument stream.");
                fib = new DocBinaryFileInformationBlock(wordDocument);
            }
        }
        bool hasCachedIndex = DocBinaryBlockIndex.TryLoad(policy.IndexPathFor(filePath), filePath) is not null;
        return policy.Decide(filePath, (long)fib.MainTextCharacterCount * 2, hasCachedIndex);
    }

    public static DocBinaryWindowedDocument Open(string filePath, WordIndexPolicy? policy = null,
                                                 IProgress<WordDocumentIndexProgress>? progress = null,
                                                 CancellationToken cancellation = default)
    {
        policy ??= WordIndexPolicy.Default;
        var info = new FileInfo(filePath);
        string indexPath = policy.IndexPathFor(filePath);
        DocBinaryBlockIndex? cached = DocBinaryBlockIndex.TryLoad(indexPath, filePath);
        var file = new WordDocumentFileStream(filePath);
        try
        {
            var document = new DocBinaryWindowedDocument(file, filePath, policy, cached, info.Length, info.LastWriteTimeUtc.Ticks, progress, cancellation, indexPath);
            if (document.Decision.Mode == WordIndexMode.Sidecar && !document.Decision.HasCachedIndex && document._builder is null)
            {
                try { document._indexField.Save(indexPath); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache
            }
            document._releasableFile = file;
            document._isReadingFromFile = true;                // .doc text is always read through the piece table
            file.Release();                                   // no handle on the file between windows (Word must be able to save it)
            return document;
        }
        catch
        {
            file.Dispose();
            throw;
        }
    }

    /// <summary>Host-agnostic entry: the stream stays open for the document's lifetime and is disposed with it.</summary>
    public static DocBinaryWindowedDocument OpenFromStream(Stream file, string displayPath, WordIndexPolicy policy,
                                                           DocBinaryBlockIndex? cachedIndex, long sourceLength, long sourceLastWriteTicksUtc,
                                                           IProgress<WordDocumentIndexProgress>? progress = null,
                                                           CancellationToken cancellation = default)
        => new(file, displayPath, policy, cachedIndex, sourceLength, sourceLastWriteTicksUtc, progress, cancellation);

    private DocBinaryWindowedDocument(Stream file, string displayPath, WordIndexPolicy policy, DocBinaryBlockIndex? cachedIndex,
                                      long sourceLength, long sourceLastWriteTicksUtc,
                                      IProgress<WordDocumentIndexProgress>? progress, CancellationToken cancellation, string? onDemandSidecarPath = null)
    {
        // the FIB, tables, styles, fonts, notes and sections: structure, not text (IndexWithText counts it apart) - up to the index pass
        WordDocumentRereads.Scope structure = WordDocumentRereads.Structure();
        FilePath = displayPath;
        if (DocBinaryWord2FileStream.StartsWithWord2Identifier(file))
        {
            _word2File = file;                                  // Word 1.x / 2.0: the file itself is the WordDocument stream
            _wordDocument = new DocBinaryWord2FileStream(file);
        }
        else
        {
            _compoundFile = new CompoundFileReader(file);
            ThrowWhenEncryptedPackage(_compoundFile);
            _wordDocument = _compoundFile.OpenRootStream("WordDocument") ?? throw new InvalidDataException("No WordDocument stream — not a Word binary file.");
        }
        FileInformationBlock = new DocBinaryFileInformationBlock(_wordDocument);
        _tableStream = OpenRootStream(FileInformationBlock.TableStreamName)
                       ?? throw new InvalidDataException($"Table stream {FileInformationBlock.TableStreamName} is missing.");
        PieceTable = new DocBinaryPieceTable(_wordDocument, _tableStream, FileInformationBlock);
        DocBinaryWord6Sprms? word6Sprms = DocBinaryWord6Sprms.For(FileInformationBlock);
        _styles = new DocBinaryStyleSheet(_tableStream, FileInformationBlock.StyleSheet, word6Sprms)
        {
            Fonts = DocBinaryFontTable.Read(_tableStream, FileInformationBlock.FontTable, FileInformationBlock.IsWord6, FileInformationBlock.IsWord2),
        };
        if (FileInformationBlock.IsWord6) PieceTable.UpperHalf = DocBinaryTextDecoder.UpperHalfOf(Word6CodePage(_styles.Fonts, FibLanguage(FileInformationBlock)));
        // Word 6/95 keeps picture data in the WordDocument stream (no Data stream; ww8par.cxx: m_pDataStream = m_pStrm for bVer67)
        _dataStream = OpenRootStream(FileInformationBlock.IsWord6 ? "WordDocument" : "Data");
        FormattedDiskPages = new DocBinaryFormattedDiskPages(_wordDocument, _tableStream, FileInformationBlock, _dataStream);
        if (FileInformationBlock.IsWord6) PieceTable.Word6Runs = Word6RunCodePages();
        _notes = new DocBinaryNoteReferences(_tableStream, FileInformationBlock);
        _notes.Numbering = DocBinarySectionTable.ReadNoteNumbering(_wordDocument, _tableStream, FileInformationBlock.SectionDescriptors, word6Sprms);
        _renderer = new DocBinaryParagraphHtmlRenderer(PieceTable, FormattedDiskPages, _styles, _notes);
        ListDefinitions = DocBinaryListDefinitions.Read(_tableStream, FileInformationBlock.ListFormats, FileInformationBlock.ListFormatOverrides);
        _renderer.Lists = ListDefinitions;
        if (word6Sprms is not null)
        {
            _renderer.IsWord6 = true;
            _renderer.Word6OutlineAt = DocBinarySectionTable.ReadWord6Outlines(_wordDocument, _tableStream, FileInformationBlock.SectionDescriptors, word6Sprms);
        }
        _renderer.DefaultTabStopTwips = ReadDefaultTabStop(_tableStream, FileInformationBlock.DocumentProperties);
        _renderer.IsAutoHyphenation = ReadAutoHyphenation(_tableStream, FileInformationBlock.DocumentProperties);
        Bookmarks = DocBinaryBookmarks.Read(_tableStream, FileInformationBlock);
        _renderer.Bookmarks = Bookmarks;
        // fields: the PlcFld tables (flags, open fields at a block start, counters), the property streams, FFData, bookmarks' text
        _renderer.FieldTable = DocBinaryFields.Read(_tableStream, FileInformationBlock);
        // a note in a saved result Word's print replaces is gone with it: not numbered, not listed (as .docx / RTF)
        _notes.DropInReplacedResults(cp => _renderer.FieldTable.IsInReplacedResult(cp, PieceTable.ReadText));
        _renderer.MainTextEnd = FileInformationBlock.MainTextCharacterCount;
        _renderer.SectionBoundaryCps = DocBinarySectionTable.ReadBoundaryCps(_tableStream, FileInformationBlock.SectionDescriptors, FileInformationBlock.IsWord2);
        _renderer.FieldContext = FieldContext(displayPath);
        _renderer.FormFieldData = FormFieldData;
        _renderer.HeadingPositions = () => _index is null || _table is null ? [] : Headings.Select(heading => (_table.BlockStartCp(heading.BlockIndex), heading.Level));
        _renderer.Pictures = new DocBinaryPictures(_dataStream, isLegacy: FileInformationBlock.IsWord6);
        _renderer.Charts = ReadChart;
        _renderer.FloatingPictures = new DocBinaryFloatingPictures(_tableStream, _wordDocument, _dataStream, FileInformationBlock);
        HeaderDrawings = new DocBinaryFloatingPictures(_tableStream, _wordDocument, _dataStream, FileInformationBlock, isHeader: true);
        HasMirrorMargins = DocBinarySectionTable.IsMirrorMargins(_tableStream, FileInformationBlock.DocumentProperties);
        UsesLargerParagraphSpacing = DocBinarySectionTable.UsesLargerParagraphSpacing(_tableStream, FileInformationBlock.DocumentProperties);
        _renderer.UsesLargerParagraphSpacing = UsesLargerParagraphSpacing;
        _headerStories = DocBinaryHeaderStories.Read(_tableStream, FileInformationBlock);     // Plcfhdd: a few CPs per section, and the Dop's first word

        int[] sectionStartCps = DocBinarySectionTable.ReadStartCps(_tableStream, FileInformationBlock.SectionDescriptors, FileInformationBlock.IsWord2);
        bool isCacheValid = cachedIndex is not null && cachedIndex.MatchesSource(sourceLength, sourceLastWriteTicksUtc)
                            && cachedIndex.NoteReferenceBlocks.Length == _notes.References.Length
                            && cachedIndex.SectionFirstBlocks.Length == sectionStartCps.Length && cachedIndex.SectionLayouts.Length == sectionStartCps.Length;
        Decision = policy.Decide(displayPath, (long)FileInformationBlock.MainTextCharacterCount * 2, isCacheValid);
        DocBinaryBlockIndex index;
        if (isCacheValid) index = cachedIndex!;
        else
        {
            // a sidecar first open with on-demand indexing returns after the first blocks; the scan goes on under ScanAhead
            // each section's page layout from its Sepx (one small record per section); a Word 6/95 Dop ends at 0x54: no iGutterPos word
            // there (that is a Word 97 addition) - the gutter stays at the side
            WordDocumentSection[] sectionLayouts = DocBinarySectionTable.ReadLayouts(_wordDocument, _tableStream, FileInformationBlock.SectionDescriptors,
                                                                                     FileInformationBlock.IsWord6 ? default : FileInformationBlock.DocumentProperties, word6Sprms,
                                                                                     _headerStories);
            var builder = new DocBinaryBlockIndexBuilder(PieceTable, _renderer, _styles, ListDefinitions, _notes.References.Select(r => r.ReferenceCp).ToArray(), sectionStartCps, sectionLayouts,
                                                         FileInformationBlock.MainTextCharacterCount, sourceLength, sourceLastWriteTicksUtc, progress, cancellation);
            // on demand also below the sidecar size (the text is read through the piece table either way): no sidecar is saved then
            bool isOnDemand = onDemandSidecarPath is not null && policy.IndexesOnDemand;
            structure.Dispose();
            structure = default;
            builder.AdvanceUntilKnown(isOnDemand ? OnDemandFirstBlockCount : int.MaxValue);
            if (builder.IsEveryBlockKnown) index = builder.Complete();
            else
            {
                builder.ClearCancellation();                    // the cancellation stops the open only: later steps run under the host's calls
                _builder = builder;
                _sidecarPathToSave = Decision.Mode == WordIndexMode.Sidecar ? onDemandSidecarPath : null;
                index = builder.CreatePartialIndex();
            }
        }
        structure.Dispose();
        _indexField = index;
        _isBuiltThisOpen = !isCacheValid;
        _tableField = new DocBinaryCompactBlockTable(index, PieceTable, _renderer, _styles, ListDefinitions);
        // a text sample: read again after the pass (this open built the index), or the text's first read (a kept index)
        using (!isCacheValid ? WordDocumentRereads.Reread() : WordDocumentRereads.Pass()) IsRightToLeft = DetectRightToLeft();
        if (_renderer.FieldContext is { } fieldContext) fieldContext.IsRightToLeftText = IsRightToLeft;
        // the document default in the set its (mostly right-to-left) text draws in: sprmPFBiDi no longer makes runs complex
        WordRunFormatting defaultRun = _styles.ResolveParagraphStyle(0).RunFormatting;
        if (IsRightToLeft && !defaultRun.IsRightToLeft) { defaultRun = defaultRun.Clone(); defaultRun.IsRightToLeft = true; }
        Stylesheet = WordDocumentHtmlStylesheet.Build(WordDocumentHtmlStylesheet.WithWordShaping(defaultRun), IsRightToLeft);
    }

    /// <summary>
    /// Word 6/95: each character run's code page as LibreOffice picks it (ww8par.cxx GetCurrentCharSet for bVer67): the run's
    /// font character set (sprmCFtc); an ANSI font (chs 0) is "don't know" (ww8par6.cxx GetFontParams #i52786#) and falls to
    /// the paragraph style's font, then to the language (sprmCLid, else the style's; GetCharSetFromLanguage), else the
    /// document's code page. A symbol font (chs 2) reads as cp1252. An Asian font (chs 128 / 129 / 134 / 136) makes the 8-bit
    /// code page double-byte. The CJK code page of extended-character units (GetCurrentCJKCharSet) is the run's or style's
    /// Asian font, else the run's language, else the document's (its first Asian font, else the FIB language), else cp932.
    /// Cached per run and style.
    /// </summary>
    private Func<uint, (uint, char[]?, int, int)> Word6RunCodePages()
    {
        var cache = new Dictionary<(uint, int), (char[]?, int, int)>();
        DocBinaryFontTable fonts = _styles.Fonts;
        int CodePageOfFont(int fontIndex)
            => fontIndex < 0 || fontIndex >= fonts.CharacterSets.Count ? -1
             : fonts.CharacterSets[fontIndex] == 2 ? 1252
             : DocBinaryTextDecoder.DoubleByteCodePageOfCharacterSet(fonts.CharacterSets[fontIndex]) is var asian and > 0 ? asian
             : DocBinaryTextDecoder.CodePageOfCharacterSet(fonts.CharacterSets[fontIndex]);
        int documentCjk = 0;
        foreach (byte characterSet in fonts.CharacterSets)
            if (DocBinaryTextDecoder.DoubleByteCodePageOfCharacterSet(characterSet) is var asian and > 0) { documentCjk = asian; break; }
        if (documentCjk == 0) documentCjk = DocBinaryTextDecoder.DoubleByteCodePageOfLanguage(FibLanguage(FileInformationBlock));
        if (documentCjk == 0) documentCjk = 932;
        return fc =>
        {
            DocBinaryFormattedDiskPages.PropertyRun? run = FormattedDiskPages.CharacterRunAt(fc);
            uint runEnd = run is { } r && r.FcStart <= fc && r.FcEnd > fc ? r.FcEnd : uint.MaxValue;   // no run: up to the paragraph end (the caller caps at its count)
            DocBinaryFormattedDiskPages.PropertyRun? paragraph = FormattedDiskPages.ParagraphRunAt(fc);
            int styleIndex = paragraph is { GrpprlLength: >= 2 } p && p.FcStart <= fc && p.FcEnd > fc ? BitConverter.ToUInt16(p.Page, p.GrpprlStart) : 0;
            if (paragraph is { } paragraphRun && paragraphRun.FcEnd > fc) runEnd = Math.Min(runEnd, paragraphRun.FcEnd);
            if (run is { } own && !(own.FcStart <= fc && own.FcEnd > fc)) run = null;
            uint runStart = run?.FcStart ?? uint.MaxValue;
            if (cache.TryGetValue((runStart, styleIndex), out (char[]? half, int doubleByte, int cjk) cached)) return (runEnd, cached.half, cached.doubleByte, cached.cjk);
            int font = -1, language = -1, bidiFont = -1, bidiLanguage = -1;
            bool isRightToLeft = false;
            if (run is { GrpprlLength: > 0 } direct)
                foreach ((ushort opcode, int at, int length) in DocBinaryPropertyModifiers.Sprms(direct.Page, direct.GrpprlStart, direct.GrpprlLength))
                {
                    if (opcode == 0x4A4F && length >= 2) font = BitConverter.ToUInt16(direct.Page, at);
                    else if (opcode == 0x486D && length >= 2) language = BitConverter.ToUInt16(direct.Page, at);
                    else if (opcode == 0x4A5E && length >= 2) bidiFont = BitConverter.ToUInt16(direct.Page, at);
                    else if (opcode == 0x485F && length >= 2) bidiLanguage = BitConverter.ToUInt16(direct.Page, at);
                    else if (opcode == 0x085A && length >= 1) isRightToLeft = direct.Page[at] != 0;
                }
            // a right-to-left run (Word 2's chp.fBiDi) is typed in its right-to-left font and language (ftcBi / lidBi): their
            // code page first (a Hebrew Word 2 run keeps a Latin ftc and the Hebrew font in ftcBi)
            int codePage = isRightToLeft ? CodePageOfFont(bidiFont) : -1;
            if (codePage <= 0 && isRightToLeft && bidiLanguage > 0) codePage = DocBinaryTextDecoder.CodePageOfLanguage(bidiLanguage);
            if (codePage <= 0) codePage = CodePageOfFont(font);
            WordRunFormatting style = _styles.ResolveParagraphStyle(styleIndex).RunFormatting;
            int styleCodePage = style.FontName is { } styleFont ? CodePageOfFont(fonts.IndexOf(styleFont)) : -1;
            if (codePage < 0) codePage = styleCodePage;
            if (codePage < 0 && language > 0) codePage = DocBinaryTextDecoder.CodePageOfLanguage(language);
            if (codePage < 0) codePage = DocBinaryTextDecoder.CodePageOfLanguageTag(style.Language);
            int doubleByte = codePage is 932 or 936 or 949 or 950 ? codePage : 0;
            int cjk = doubleByte > 0 ? doubleByte
                    : styleCodePage is 932 or 936 or 949 or 950 ? styleCodePage
                    : language > 0 && DocBinaryTextDecoder.DoubleByteCodePageOfLanguage(language) is var fromLanguage and > 0 ? fromLanguage
                    : documentCjk;
            char[]? upperHalf = codePage < 0 ? PieceTable.UpperHalf : codePage == 1252 || doubleByte > 0 ? DocBinaryTextDecoder.Cp1252UpperHalf : DocBinaryTextDecoder.UpperHalfOf(codePage);
            if (cache.Count >= 4096) cache.Clear();
            cache[(runStart, styleIndex)] = (upperHalf, doubleByte, cjk);
            return (runEnd, upperHalf, doubleByte, cjk);
        };
    }

    /// <summary>
    /// The code page of a Word 6/95 file's 8-bit text. LibreOffice decides per run (ww8par.cxx GetCurrentCharSet: the run's
    /// font character set, else its style's, else the language's code page; an ANSI font counts as "don't know", ww8par6.cxx
    /// GetFontParams #i52786#). FastDocView decodes a whole document with one code page: the first font in the font table with
    /// a single-byte non-ANSI character set (Hebrew fonts are 177 = cp1255), else the code page of the FIB's language, else
    /// cp1252. A document mixing two non-Latin scripts in one 8-bit file shows only one of them right (docs/UNSUPPORTED-FEATURES).
    /// </summary>
    /// <summary>The FIB's lid as a language: in files before Word 2.0 a value below 999 is a country code (nLocale), not a lid
    /// (ww8scan.cxx GetFIBCharset), and names no code page.</summary>
    private static int FibLanguage(DocBinaryFileInformationBlock fib) => fib.IsWord2 && fib.Language < 999 ? 0 : fib.Language;

    internal static int Word6CodePage(DocBinaryFontTable fonts, int fibLanguage)
    {
        foreach (byte characterSet in fonts.CharacterSets)
            if (DocBinaryTextDecoder.CodePageOfCharacterSet(characterSet) is var codePage and > 0) return codePage;
        return DocBinaryTextDecoder.CodePageOfLanguage(fibLanguage);
    }

    private Fields.WordFieldContext FieldContext(string path)
    {
        DocBinaryFieldProperties? properties = null;
        DocBinaryFieldProperties Properties() => properties ??= new DocBinaryFieldProperties(ReadPropertyStream);
        long? size = null;
        try { size = File.Exists(path) ? new FileInfo(path).Length : null; } catch (IOException) { } catch (UnauthorizedAccessException) { }
        return new Fields.WordFieldContext
        {
            DocumentProperty = name => Properties().Property(name),
            DocumentDate = name => Properties().Date(name),
            FileName = Path.GetFileName(path),
            FilePath = path,
            FileSize = size,
            BookmarkText = BookmarkText,
            BookmarkBlock = KnownBookmark,
            IsBookmarkListComplete = () => _builder is null,
            ListLabelOfBlock = block => block >= 0 && block < _index.BlockCount ? _table.ListLabelOf(block) : null,
            ListContextOfBlock = block => block >= 0 && block < _index.BlockCount ? _table.ListContextOf(block) : null,
            NoteMarkOfBookmark = NoteMarkOfBookmark,
            StyledParagraph = StyledParagraph,
            Headings = () => _index is null ? [] : Headings,
            IndexEntries = () => _renderer.FieldTable.IndexEntries(PieceTable.ReadText).Select(entry => (WithTable(() => _table.BlockAt(entry.cp)), entry.code)).ToList(),
        };
    }

    /// <summary>NOTEREF: the label of the first note referenced in the bookmark's block.</summary>
    private string? NoteMarkOfBookmark(string name)
    {
        if (KnownBookmark(name) is not { } block) return null;
        ReadOnlySpan<DocBinaryNoteReferences.NoteReference> references = _notes.InRange(_table.BlockStartCp(block), _table.BlockEndCp(block));
        return references.Length > 0 ? _notes.Label(references[0]) : null;
    }

    /// <summary>STYLEREF: the nearest paragraph block in the named style (its PAPX istd, the style's STD name), backward from a block or forward after it.</summary>
    private (int block, string text)? StyledParagraph(string styleName, int from, bool forward)
    {
        int known = _index.BlockCount;
        for (int block = forward ? from + 1 : Math.Min(from, known - 1); forward ? block < known : block >= 0; block += forward ? 1 : -1)
        {
            if (_table.BlockKindOf(block) == WordDocumentBlockKind.TableRow) continue;
            int start = _table.BlockStartCp(block), end = _table.BlockEndCp(block);
            if (_styles[_renderer.ResolveParagraph(start, end).styleIndex] is not { } style || !string.Equals(style.Name, styleName, StringComparison.OrdinalIgnoreCase)) continue;
            return (block, _renderer.PlainText(start, end));
        }
        return null;
    }

    private byte[]? ReadPropertyStream(string name)
    {
        using Stream? stream = _compoundFile?.OpenRootStream(name);
        if (stream is null) return null;
        var bytes = new MemoryStream();
        stream.CopyTo(bytes);
        return bytes.ToArray();
    }

    /// <summary>The text a bookmark marks (PlcfBkf start to PlcfBkl end) as the reader shows it, for a REF Word saved without a result.</summary>
    private string? BookmarkText(string name)
    {
        // a REF inside its own bookmark (or a formula naming it) would come back here: not followed again
        if (_isReadingBookmarkText || Bookmarks.RangeOf(name) is not { } range) return null;
        int end = range.end >= range.start ? range.end : range.start;
        _isReadingBookmarkText = true;
        try { return _renderer.PlainText(range.start, Math.Min(end, range.start + 64 * 1024)); }
        finally { _isReadingBookmarkText = false; }
    }

    private bool _isReadingBookmarkText;

    /// <summary>
    /// A form field's FFData ([MS-DOC] FFData, read as LibreOffice's WW8FormulaControl::FormulaRead, ww8par3.cxx:2127-2240): at
    /// the 0x01's picture location, after the 68-byte PICF (ww8graf2.cxx:442-457 PicRead): version 0xFFFFFFFF; bits (iType in
    /// bits 0-1: 0 text, 1 checkbox, 2 drop-down; iRes in bits 2-6: a checkbox's state unless 25, a drop-down's selection);
    /// cch; hps; xstzName; xstzTextDef (text) or wDef (checkbox default); five more strings; a drop-down's SSTB of entries.
    /// </summary>
    private Fields.WordFormFieldState? FormFieldData(uint location)
    {
        if (_dataStream is null || location + 68 + 10 > _dataStream.Length) return null;
        try
        {
            var reader = new BinaryReader(_dataStream, System.Text.Encoding.Unicode, leaveOpen: true);
            _dataStream.Position = location + 68;
            if (reader.ReadUInt32() != 0xFFFFFFFF) return null;
            byte bits = reader.ReadByte();
            reader.ReadByte();
            int type = bits & 0x3, result = (bits & 0x7C) >> 2;
            reader.ReadUInt16(); reader.ReadUInt16();                       // cch, hps
            string Xstz() { int length = reader.ReadUInt16(); string text = new(reader.ReadChars(length)); reader.ReadUInt16(); return text; }
            Xstz();                                                         // xstzName
            if (type == 0) return new Fields.WordFormFieldState { DefaultText = Xstz() };
            ushort defaultValue = reader.ReadUInt16();
            if (type == 1) return new Fields.WordFormFieldState { IsChecked = (result != 25 ? result : defaultValue) != 0 };
            for (int i = 0; i < 5; i++) Xstz();                             // format, help, status, entry macro, exit macro
            if (reader.ReadUInt16() != 0xFFFF) return null;                  // SSTB fExtend
            int count = reader.ReadUInt16();
            reader.ReadUInt16();                                            // cbExtra
            var entries = new List<string>(count);
            for (int i = 0; i < count; i++) entries.Add(new string(reader.ReadChars(reader.ReadUInt16())));
            return new Fields.WordFormFieldState { Entries = entries, SelectedEntry = result };
        }
        catch (EndOfStreamException) { return null; }
    }

    /// <summary>
    /// A password-protected .docx/.docm is an OLE compound file holding EncryptionInfo and
    /// EncryptedPackage streams ([MS-OFFCRYPTO] §2.3.4 / §2.3.4.4), often with a decoy WordDocument stream.
    /// </summary>
    // ── embedded chart objects: read when their block is rendered or searched, a few kept ──

    private const int ChartCacheSize = 16;
    private readonly Dictionary<uint, DocxHtml.DocxChart?> _charts = new();

    /// <summary>The Excel chart in ObjectPool/_<paramref name="objectId"/> (<see cref="DocxHtml.ExcelBinaryChart"/>); null when there is none.</summary>
    private DocxHtml.DocxChart? ReadChart(uint objectId)
    {
        if (_charts.TryGetValue(objectId, out DocxHtml.DocxChart? cached)) return cached;
        DocxHtml.DocxChart? chart = _compoundFile is null ? null : DocxHtml.ExcelBinaryChart.FromObjectPool(_compoundFile, objectId);
        if (_charts.Count >= ChartCacheSize) _charts.Clear();
        _charts[objectId] = chart;
        return chart;
    }

    internal static void ThrowWhenEncryptedPackage(CompoundFileReader compoundFile)
    {
        if (compoundFile.HasRootStream("EncryptedPackage") && compoundFile.HasRootStream("EncryptionInfo"))
            throw new WordDocumentEncryptedException("Encrypted (password-protected) Word 2007+ documents are not supported.");
    }

    /// <summary>Normal style bidi, else a Hebrew/Arabic share of the first few thousand characters.</summary>
    /// <summary>Dop dxaTab: the default tab stop interval, a 16-bit value at offset 10 of the Dop (LibreOffice ww8scan.cxx WW8Dop); 720 when absent.</summary>
    private static int ReadDefaultTabStop(Stream tableStream, (uint offset, uint length) dop)
    {
        if (dop.length < 12 || dop.offset + 12 > tableStream.Length) return WordListLabelHtml.DefaultTabStopTwips;
        tableStream.Position = dop.offset + 10;
        int low = tableStream.ReadByte(), high = tableStream.ReadByte();
        int value = (short)(low | high << 8);
        return value > 0 ? value : WordListLabelHtml.DefaultTabStopTwips;
    }

    /// <summary>Dop fAutoHyphen: bit 0x10 of the Dop byte at offset 5 (LibreOffice ww8scan.cxx WW8Dop: "a8Bit = Get_Byte( pData ); // 5 0x05" ... "fAutoHyphen = 0 != ( a8Bit &amp; 0x10 )").</summary>
    private static bool ReadAutoHyphenation(Stream tableStream, (uint offset, uint length) dop)
    {
        if (dop.length < 6 || dop.offset + 6 > tableStream.Length) return false;
        tableStream.Position = dop.offset + 5;
        return (tableStream.ReadByte() & 0x10) != 0;
    }

    private bool DetectRightToLeft()
    {
        if (_styles.ResolveParagraphStyle(0).IsRightToLeft) return true;
        string sample = PieceTable.ReadText(0, Math.Min(4000, FileInformationBlock.MainTextCharacterCount));
        int rightToLeft = 0, letters = 0;
        foreach (char c in sample)
        {
            if (!char.IsLetter(c)) continue;
            letters++;
            if (c is >= '֐' and <= 'ࣿ') rightToLeft++;
        }
        return letters > 0 && rightToLeft * 5 > letters;
    }

    /// <summary>Exact once the block's span has been rescanned (a window near it was read), else its 64-block group's average.</summary>
    public int EstimatedTextLength(int blockIndex)
    {
        lock (_readLock) return _table.KnownTextLength(blockIndex) ?? _index.EstimatedTextLength(blockIndex);
    }

    private WordDocumentFileStream? _releasableFile;   // set by Open(path): released after every window
    private bool _isReadingFromFile;                    // false when the whole text was inflated in memory (small .docx)
    private WordDocumentBlockRenderGuard? _blockRenderGuardField;
    private WordDocumentBlockRenderGuard _blockRenderGuard => _blockRenderGuardField ??= new WordDocumentBlockRenderGuard(FilePath);
    private readonly object _readLock = new();

    public bool HasSourceChanged => _releasableFile?.HasSourceChanged ?? false;

    /// <inheritdoc/>
    /// <remarks>An inline picture's id is its PICF offset in the Data stream (sprmCPicLocation); its PICF and OfficeArt headers
    /// and then its blip bytes are read (<see cref="DocBinaryPictures"/>). A floating picture's id is "s" + its shape id
    /// (<see cref="DocBinaryFloatingPictures"/>).</remarks>
    public WordDocumentPicture? ReadPicture(string pictureId)
    {
        bool isFloating = pictureId.StartsWith(DocBinaryFloatingPictures.IdPrefix, StringComparison.Ordinal);
        uint location = 0;
        if (!isFloating && !uint.TryParse(pictureId, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out location)) return null;
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return isFloating ? _renderer.FloatingPictures?.Read(pictureId) : _renderer.Pictures.Read(location); }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <inheritdoc/>
    /// <remarks>The compound file's two property set streams only (a Word 1.x / 2.0 file has none).</remarks>
    public WordDocumentProperties ReadProperties()
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return new DocBinaryFieldProperties(ReadPropertyStream).Document; }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The header / footer shapes (read only when asked: the paged view; the flow view shows no headers).</summary>
    internal DocBinaryFloatingPictures? HeaderDrawings { get; private set; }

    private readonly DocBinaryHeaderStories _headerStories;

    /// <inheritdoc/>
    /// <remarks>Dop fMirrorMargins (<see cref="DocBinarySectionTable.IsMirrorMargins"/>), read at open.</remarks>
    public bool HasMirrorMargins { get; }

    /// <inheritdoc cref="IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing"/>
    public bool UsesLargerParagraphSpacing { get; }

    /// <inheritdoc/>
    /// <remarks>Dop fFacingPages ([MS-DOC] 2.7.2 DopBase: "whether even and odd pages have different headers and footers";
    /// LibreOffice ww8par.cxx:4318-4319 shares the left and right headers without it, ww8par6.cxx:1249-1250 reads the even stories with it).</remarks>
    public bool HasEvenAndOddHeaders => _headerStories.IsFacingPages;

    private const int HeaderFooterCacheSize = 32;
    private readonly Dictionary<int, WordDocumentHeaderFooterHtml?> _headerFooters = new();

    private (bool isRead, string? html) _footnoteSeparator;

    /// <summary>The footnote separator story (<see cref="DocBinaryHeaderStories.FootnoteSeparatorRange"/>) rendered once.</summary>
    public string? RenderFootnoteSeparator()
    {
        lock (_readLock)
        {
            if (_footnoteSeparator.isRead) return _footnoteSeparator.html;
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                string? html = _headerStories.FootnoteSeparatorRange() is { } range ? RenderHeaderStory(0, range.start, range.end) : null;
                _footnoteSeparator = (true, html);
                return html;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <inheritdoc/>
    /// <remarks>
    /// Story <paramref name="id"/>'s CP range in the header document (<see cref="DocBinaryHeaderStories.RangeOf"/>), and nothing
    /// else, is read: its paragraphs and table rows as the body draws them (<see cref="DocBinaryParagraphHtmlRenderer.RenderStory"/>),
    /// its fields from the header PlcFld (PAGE / NUMPAGES / SECTIONPAGES as placeholders), its floating pictures and shapes from
    /// the header's PlcSpaHdr (<see cref="HeaderDrawings"/>). Laid out at the text width of the first section that uses it. The
    /// last <see cref="HeaderFooterCacheSize"/> stories are kept.
    /// </remarks>
    public WordDocumentHeaderFooterHtml? RenderHeaderFooter(int id)
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            if (_headerFooters.TryGetValue(id, out WordDocumentHeaderFooterHtml? cached)) return cached;
            try
            {
                WordDocumentHeaderFooterHtml? html = _headerStories.RangeOf(id) is { } range ? new WordDocumentHeaderFooterHtml(id, RenderHeaderStory(id, range.start, range.end)) : null;
                if (_headerFooters.Count >= HeaderFooterCacheSize) _headerFooters.Clear();
                _headerFooters[id] = html;
                return html;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private string RenderHeaderStory(int id, int start, int end)
    {
        WordDocumentSection? user = null;
        foreach (WordDocumentSection section in Sections)
            if (section.Headers is var set && (set.HeaderDefault == id || set.HeaderFirst == id || set.HeaderEven == id
                                               || set.FooterDefault == id || set.FooterFirst == id || set.FooterEven == id)) { user = section; break; }
        WordDocumentSection layout = user ?? (Sections.Count > 0 ? Sections[0] : DocBinarySectionTable.DefaultLayout);
        DocBinaryFloatingPictures? bodyDrawings = _renderer.FloatingPictures;
        double width = _renderer.ColumnWidthPt, left = _renderer.ColumnLeftPt;
        Fields.WordFieldContext? context = _renderer.FieldContext;
        int? block = context?.CurrentBlock;
        bool usedIncompleteIndex = context?.UsedIncompleteIndex ?? false;
        _renderer.FloatingPictures = HeaderDrawings;
        _renderer.FloatingAnchorBase = FileInformationBlock.HeaderStoryStart;
        _renderer.ColumnWidthPt = layout.TextWidthTwips / 20.0;
        _renderer.ColumnLeftPt = layout.ColumnLeftTwips >= 0 ? layout.ColumnLeftTwips / 20.0 : -1;
        if (context is not null) context.CurrentBlock = layout.FirstBlockIndex;     // fields that look at "the block before" look at the section's start
        try { return Html.WordParagraphFloats.Hoist(_renderer.RenderStory(start, end)); }
        finally
        {
            _renderer.FloatingPictures = bodyDrawings;
            _renderer.FloatingAnchorBase = 0;
            _renderer.ColumnWidthPt = width;
            _renderer.ColumnLeftPt = left;
            if (context is not null) { context.CurrentBlock = block; context.UsedIncompleteIndex = usedIncompleteIndex; }
        }
    }

    /// <summary>
    /// Scans blocks [fromBlock, fromBlock + maxBlocksToScan): one pass over the piece characters gives both the block
    /// boundaries and the text the matcher reads (<see cref="DocBinarySearchCursor"/> - no FKP formatting, no rendering, no
    /// span rescan, no second read). Note bodies live in their own subdocument, outside the main text, so a block counts only
    /// its own text (the reference mark is all its HTML shows of a note). A batch that starts where the previous one ended continues its cursor. The index of a .doc is always complete.
    /// </summary>
    public WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
        => ((IWordDocumentSearchScan)this).ScanBlocks(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan);

    /// <summary>The product block scan, shared with <see cref="WordDocumentText"/> (one text path, <see cref="IWordDocumentSearchScan"/>).</summary>
    WordDocumentSearchBatch IWordDocumentSearchScan.ScanBlocks(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
        => SearchBlocksWith(matcher, fromBlock, maxBlocksToScan, onePass: true);

    /// <summary>The search as it was before the one pass: block ranges from the compact table, each block's text read again - the golden reference.</summary>
    internal WordDocumentSearchBatch SearchByBlockRanges(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
        => SearchBlocks(query, options, fromBlock, maxBlocksToScan, onePass: false);

    private DocBinarySearchCursor? _searchCursor;
    private bool _isBuiltThisOpen;     // the index was built by this open (not loaded from a sidecar)

    /// <summary>The notes search, apart from the blocks' (see <see cref="IWordWindowedDocument.SearchNotes"/>).</summary>
    public WordDocumentSearchBatch SearchNotes(string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan)
        => WordDocumentNoteSearch.Search(this, query, options, fromNote, maxNotesToScan);

    private WordDocumentSearchBatch SearchBlocks(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan, bool onePass)
        => SearchBlocksWith(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan, onePass);

    /// <summary>The same scan with a caller's matcher (<see cref="WordDocumentText"/> captures the text through it).</summary>
    internal WordDocumentSearchBatch SearchBlocksWith(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan, bool onePass)
    {
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                // what this batch reads: the index pass's chunks count as the pass (its own scope, nested: taken out of this one); any
                // other read of text this open's pass read is a re-read (the open's first window, a complete index) - a kept index's: the one read
                using WordDocumentRereads.Scope reread = _isBuiltThisOpen ? WordDocumentRereads.Reread() : WordDocumentRereads.Pass();
                DocBinarySearchCursor? cursor = null;
                int wantedEnd = (int)Math.Min(int.MaxValue, (long)fromBlock + Math.Max(1, maxBlocksToScan));
                // while the index is building, a batch that starts where the scan is reads the text and the block boundaries
                // through the scan (one read for both - IndexWithText): no partial index is re-made for it; the next batch resumes it
                if (onePass && _builder is { } builder && fromBlock < builder.KnownBlockCount)
                    cursor = _searchCursor is { IsFollowing: true } following && following.NextBlock == fromBlock ? following
                           : DocBinarySearchCursor.Following(builder, PieceTable, _renderer, _styles, ListDefinitions, fromBlock,
                                                             builder.BlockStartCp(fromBlock), FileInformationBlock.MainTextCharacterCount);
                DocBinarySearchCursor? previous = _searchCursor;
                if (previous is { IsFollowing: true } && previous != cursor) previous.Detach();
                _searchCursor = null;                      // a cursor that throws mid-batch is not resumed
                int end = wantedEnd;
                if (cursor is null)
                {
                    EnsureKnown(wantedEnd);
                    end = Math.Min(_index.BlockCount, wantedEnd);
                }
                var hits = new List<int>();
                var counts = new List<int>();
                var provisional = new SortedSet<int>();   // a field read the partial index (RenderBlocks' IsProvisional)
                if (cursor is null && onePass && fromBlock < end)
                    cursor = previous is { IsFollowing: false } && previous.NextBlock == fromBlock ? previous
                           : new DocBinarySearchCursor(PieceTable, _renderer, _styles, ListDefinitions, fromBlock, _table.BlockStartCp(fromBlock),
                                                       _index.BlockCount, _index.MainTextCharacterCount);
                bool isFollowing = cursor is { IsFollowing: true };
                for (int blockIndex = fromBlock; blockIndex < end; blockIndex++)
                {
                    int start, blockEnd;
                    matcher.Reset();
                    if (_renderer.FieldContext is { } fieldContext) { fieldContext.CurrentBlock = blockIndex; fieldContext.UsedIncompleteIndex = false; }
                    if (cursor is not null)
                    {
                        if (!cursor.TryNext(out start, out blockEnd, out ReadOnlySpan<char> text) && isFollowing) { end = blockIndex; break; }   // the text ended
                        _renderer.FeedSearchCharacters(text, start, matcher, isBlock: true);
                    }
                    else
                    {
                        start = _table.BlockStartCp(blockIndex);
                        blockEnd = _table.BlockEndCp(blockIndex);
                        _renderer.FeedSearchText(start, blockEnd, matcher, isBlock: true);
                    }
                    // text-box text belongs to the block that anchors its shape (the story is not in the main text: found once)
                    if (_renderer.FloatingPictures is { } drawings)
                        foreach (DocBinaryShapeText text in drawings.TextRangesIn(start, blockEnd))
                        {
                            matcher.Separator();
                            if (text.Literal is { } literal) DocBinaryParagraphHtmlRenderer.FeedLiteralSearchCharacters(literal.AsSpan(), matcher);
                            else _renderer.FeedSearchText(text.Start, text.End, matcher);
                        }
                    if (matcher.Count > 0) { hits.Add(blockIndex); counts.Add(matcher.Count); }
                    if (_renderer.FieldContext?.UsedIncompleteIndex == true) provisional.Add(blockIndex);
                }
                cursor?.ReleaseLargeBuffer();
                if (isFollowing)
                {
                    // the scan ran under the cursor: the document learns what it found (the partial index is re-made when a window needs it)
                    if (_builder is { IsEveryBlockKnown: true }) CompleteIndexLocked();
                    else if (_builder is not null) _isIndexStale = true;
                    if (_builder is null) cursor!.Detach();                  // the scan has ended: the cursor (and the builder it holds) goes
                    _searchCursor = cursor is { IsFollowing: true } ? cursor : null;
                }
                // a cursor made over a partial index ends at its last block: not resumed while the index grows
                else _searchCursor = _builder is not null ? null : cursor ?? (previous is { IsFollowing: false } ? previous : null);
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromBlock), isIndexComplete: _builder is null, _builder?.KnownBlockCount ?? _index.BlockCount, provisional);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    public IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            // Only documents that still read the file (index mode) are at risk; a stale in-memory body is still consistent.
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                EnsureKnown((long)Math.Max(0, firstBlockIndex) + Math.Max(0, count) + 1);   // +1: a row's last-row border looks at the next block
                return _blockRenderGuard.Render(firstBlockIndex, count, _index.BlockCount, RenderBlocksLocked, _table.BlockKindOf);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private IReadOnlyList<WordDocumentBlockHtml> RenderBlocksLocked(int firstBlockIndex, int count)
    {
        var result = new List<WordDocumentBlockHtml>(count);
        int known = _index.BlockCount;
        int last = Math.Min(known, firstBlockIndex + count);
        for (int blockIndex = Math.Max(0, firstBlockIndex); blockIndex < last; blockIndex++)
        {
            int start = _table.BlockStartCp(blockIndex), end = _table.BlockEndCp(blockIndex);
            WordDocumentBlockKind kind = _table.BlockKindOf(blockIndex);
            if (_renderer.FieldContext is { } fieldContext) { fieldContext.CurrentBlock = blockIndex; fieldContext.UsedIncompleteIndex = false; }
            _renderer.ColumnWidthPt = WordDocumentPageSetup.TextWidthPointsAt(Sections, blockIndex);
            _renderer.ColumnLeftPt = WordDocumentPageSetup.ColumnLeftPointsAt(Sections, blockIndex);
            string html;
            IReadOnlyList<WordDocumentNoteHtml> notes;
            if (kind == WordDocumentBlockKind.TableRow)
            {
                int row = blockIndex;
                // the table's outer top / bottom border on its first / last row (the block kinds around it, from the index)
                bool isFirstRow = blockIndex == 0 || _table.BlockKindOf(blockIndex - 1) != WordDocumentBlockKind.TableRow;
                bool isLastRow = blockIndex + 1 >= known || _table.BlockKindOf(blockIndex + 1) != WordDocumentBlockKind.TableRow;
                html = _renderer.RenderRow(start, end, _index.CellsMergedBelow(blockIndex), isFirstRow, isLastRow, () => ParagraphBefore(row, isInRow: true), () => ParagraphAfter(row, isInRow: true));
                notes = RenderNotesIn(start, end);
            }
            else if (IsDropCapJoiningNext(blockIndex)) { html = ""; notes = []; }      // drawn, with its notes, by the next paragraph
            else
            {
                int block = blockIndex;
                (int start, int end)? dropCap = IsDropCapJoiningNext(blockIndex - 1)
                    ? (_table.BlockStartCp(blockIndex - 1), _table.BlockEndCp(blockIndex - 1)) : null;
                html = _renderer.Render(start, end, () => ParagraphBefore(block, isInRow: false), () => ParagraphAfter(block, isInRow: false), listLabel: _table.ListLabelOf(blockIndex), dropCapParagraph: dropCap,
                                         startsSectionPage: block > 0 && SectionStartAt(block) is { } sectionStart && sectionStart != WordDocumentSectionStart.Continuous);
                notes = dropCap is { } initial ? [.. RenderNotesIn(initial.start, initial.end), .. RenderNotesIn(start, end)] : RenderNotesIn(start, end);
            }
            // the last known block of a partial index: the block after it (a following row's merged cells, the table's end) is not known yet
            bool isAwaitingNext = _builder is not null && blockIndex == known - 1;
            result.Add(new WordDocumentBlockHtml(blockIndex, kind, Html.WordParagraphFloats.Hoist(html), notes,
                                                 _renderer.FieldContext?.UsedIncompleteIndex == true || isAwaitingNext));
        }
        return result;
    }

    /// <summary>How the section starts whose first block this is; null inside a section.</summary>
    private WordDocumentSectionStart? SectionStartAt(int blockIndex)
        => Array.BinarySearch(_index.SectionFirstBlocks, blockIndex) is >= 0 and int section ? section < _index.SectionLayouts.Length ? _index.SectionLayouts[section].Start : WordDocumentSectionStart.Unknown : null;

    /// <summary>
    /// The paragraph before a block and the one after it, for "the same style" (WordParagraphFormatting.DropSameStyleSpace): null at the
    /// text's ends, beside a table unless the block is a row itself, and over a continuous section's edge.
    /// </summary>
    private (int start, int end)? ParagraphBefore(int blockIndex, bool isInRow)
    {
        if (blockIndex == 0 || SectionStartAt(blockIndex) == WordDocumentSectionStart.Continuous) return null;
        bool isRow = _table.BlockKindOf(blockIndex - 1) == WordDocumentBlockKind.TableRow;
        return isRow && !isInRow ? null : _renderer.LastParagraphOf(_table.BlockStartCp(blockIndex - 1), _table.BlockEndCp(blockIndex - 1), isRow);
    }

    private (int start, int end)? ParagraphAfter(int blockIndex, bool isInRow)
        => blockIndex + 1 < (_builder?.KnownBlockCount ?? _index!.BlockCount) && SectionStartAt(blockIndex + 1) != WordDocumentSectionStart.Continuous
           && (isInRow || _table.BlockKindOf(blockIndex + 1) != WordDocumentBlockKind.TableRow) ? _renderer.FirstParagraphOf(_table.BlockStartCp(blockIndex + 1), _table.BlockEndCp(blockIndex + 1)) : null;

    /// <summary>
    /// A drop-cap frame paragraph followed by an ordinary paragraph: Word keeps the initial in a paragraph of its own, drawn
    /// inside the next one (LibreOffice ww8par.cxx m_bDropCap: the stored frame node is joined to the following paragraph).
    /// </summary>
    private bool IsDropCapJoiningNext(int blockIndex)
    {
        bool IsParagraph(int index) => index >= 0 && index < _index.BlockCount && _table.BlockKindOf(index) == WordDocumentBlockKind.Paragraph;
        return IsParagraph(blockIndex) && IsParagraph(blockIndex + 1)
               && _renderer.IsDropCapFrame(_table.BlockStartCp(blockIndex), _table.BlockEndCp(blockIndex))
               && !_renderer.IsDropCapFrame(_table.BlockStartCp(blockIndex + 1), _table.BlockEndCp(blockIndex + 1));
    }

    private IReadOnlyList<WordDocumentNoteHtml> RenderNotesIn(int cpStart, int cpEnd)
    {
        ReadOnlySpan<DocBinaryNoteReferences.NoteReference> references = _notes.InRange(cpStart, cpEnd);
        if (references.IsEmpty) return [];
        var notes = new List<WordDocumentNoteHtml>(references.Length);
        foreach (DocBinaryNoteReferences.NoteReference reference in references)
        {
            notes.Add(RenderNote(reference));
        }
        return notes;
    }


    /// <summary><see cref="WordWindowedDocumentHostExtensions.RenderBlocks(IWordWindowedDocument, int, int, bool)"/> without the note
    /// bodies: each block's notes carry their keys (kind, number, label) and an empty body - nothing of a note is rendered.</summary>
    IReadOnlyList<WordDocumentBlockHtml> IWordDocumentRendersNoteKeys.RenderBlocksWithNoteKeys(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            _rendersNoteBodies = false;
            try { return RenderBlocks(firstBlockIndex, count); }
            finally { _rendersNoteBodies = true; }
        }
    }

    private bool _rendersNoteBodies = true;

    /// <summary>
    /// One note as the notes pane shows it; provisional (<see cref="WordDocumentNoteHtml.IsProvisional"/>) when its own fields
    /// read the partial index - that flag merged back into the block's.
    /// </summary>
    private WordDocumentNoteHtml RenderNote(DocBinaryNoteReferences.NoteReference reference)
    {
        string label = _notes.Label(reference);
        if (!_rendersNoteBodies) return new WordDocumentNoteHtml(reference.Kind, reference.Number, label, "");
        Fields.WordFieldContext? context = _renderer.FieldContext;
        bool outer = context?.UsedIncompleteIndex == true;
        if (context is not null) context.UsedIncompleteIndex = false;
        string html = _renderer.RenderNote(reference.TextStartCp, reference.TextEndCp, label);
        bool isProvisional = context?.UsedIncompleteIndex == true;
        if (context is not null) context.UsedIncompleteIndex = outer || isProvisional;
        return new WordDocumentNoteHtml(reference.Kind, reference.Number, label, html, isProvisional);
    }

    /// <summary>The notes' direct text (<see cref="IWordDocumentNoteTextScan"/>): each note's own CP range fed to the search's
    /// character path with its label at its mark - what <see cref="RenderNote"/> draws, without the HTML.</summary>
    WordDocumentSearchBatch IWordDocumentNoteTextScan.ScanNotes(WordDocumentSearchMatcher matcher, int fromNote, int maxNotes)
    {
        fromNote = Math.Max(0, fromNote);
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                int known = NoteReferences.Count;
                int end = (int)Math.Min(known, (long)fromNote + Math.Max(1, maxNotes));
                var hits = new List<int>();
                var counts = new List<int>();
                var provisional = new SortedSet<int>();
                Fields.WordFieldContext? context = _renderer.FieldContext;
                for (int i = fromNote; i < end; i++)
                {
                    DocBinaryNoteReferences.NoteReference reference = _notes.References[i];
                    if (context is not null) context.UsedIncompleteIndex = false;
                    matcher.Reset();
                    _renderer.FeedSearchText(reference.TextStartCp, reference.TextEndCp, matcher, noteMark: _notes.Label(reference));
                    if (context?.UsedIncompleteIndex == true) provisional.Add(i);
                    if (matcher.Count > 0) { hits.Add(i); counts.Add(matcher.Count); }
                }
                if (context is not null) context.UsedIncompleteIndex = false;
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromNote), _builder is null, known, provisional);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The index pass reads the main text only: the notes (their own subdocument) are read once, after it.</summary>
    bool IWordDocumentNoteTextScan.CaptureNotesDuringIndex(Action<int, string, bool>? onNote) => false;

    bool IWordDocumentNoteTextScan.NotesReadByIndexPass => false;

    /// <summary>Notes [firstNoteIndex, +count) in body order, each rendered from its own text range only.</summary>
    public IReadOnlyList<WordDocumentNoteHtml> RenderNotes(int firstNoteIndex, int count)
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                DocBinaryNoteReferences.NoteReference[] references = _notes.References;
                (int first, int end) = WordDocumentNoteWindow.Clamp(firstNoteIndex, count, references.Length);
                var notes = new List<WordDocumentNoteHtml>(end - first);
                for (int i = first; i < end; i++)
                {
                    notes.Add(RenderNote(references[i]));
                }
                return notes;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>From the index — captured during the block scan, so a reopen reads no text for the TOC.</summary>
    public IReadOnlyList<WordDocumentHeading> Headings { get { lock (_readLock) return _index.Headings; } }

    public (int footnotes, int endnotes) NoteCounts => (_notes.FootnoteCount, _notes.EndnoteCount);

    public IReadOnlyList<WordDocumentNoteReference> NoteReferences
    {
        get
        {
            lock (_readLock)
            {
                DocBinaryBlockIndex index = _index;            // a partial index knows the blocks of the references before its end only
                return _noteReferences ??= _notes.References.Take(index.NoteReferenceBlocks.Length)
                    .Select((r, i) => new WordDocumentNoteReference(r.Kind, r.Number, index.NoteReferenceBlocks[i])).ToArray();
            }
        }
    }
    private WordDocumentNoteReference[]? _noteReferences;

    public void Dispose()
    {
        _dataStream?.Dispose();
        _tableStream.Dispose();
        _wordDocument.Dispose();
        _compoundFile?.Dispose();
        _word2File?.Dispose();
    }

    /// <summary>A root stream of the compound file; a Word 1.x / 2.0 file has one only, "WordDocument" = the file itself.</summary>
    private Stream? OpenRootStream(string name)
        => _compoundFile is not null ? _compoundFile.OpenRootStream(name)
         : name == "WordDocument" && _word2File is not null ? new DocBinaryWord2FileStream(_word2File) : null;
}
