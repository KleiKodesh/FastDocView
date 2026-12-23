namespace FastDocView.Markup;

public enum ToratEmetInterleaveEntryKind : byte
{
    /// <summary>A block of the base book outside any verse (header, headings, text before the first verse label of a chapter).</summary>
    BaseBlock = 0,
    /// <summary>One source's blocks of one verse (the base book's own verse is a part too).</summary>
    VersePart = 1,
    /// <summary>A note that a source book is missing.</summary>
    MissingSource = 2,
}

/// <summary>One output block: <see cref="Source"/> = the [FileN] index (0-based), its blocks [<see cref="Start"/>, Start + <see cref="Count"/>).</summary>
public readonly record struct ToratEmetInterleaveEntry(ToratEmetInterleaveEntryKind Kind, byte Flags, int Source, int Start, int Count)
{
    public const byte FirstPart = 1, LastPart = 2;
}

/// <summary>
/// The index of an interleave view: per output block the source book and its block range. Built ON DEMAND in one forward pass: the base
/// book's blocks are read in order (its own windowed index grows as needed); at each verse label <c>! {X}</c> the verse unit (the label block
/// and the text blocks after it up to the next label or heading) is the base part, and every other source gives its next verse unit when that
/// unit has the same key: chapter = the text of the last <c>~</c> heading since the last other heading (a parasha <c>^</c> starts an empty
/// chapter; letters and digits only), verse = the label's number (Hebrew numerals or digits). A unit with another key waits - for good, until
/// the base passes the next parasha heading (see <see cref="SourceCursor"/>): what the program does (toratemetfreeware.com/online,
/// every Torah combined view). Text a source has before its first label in a chapter, and its own headings, are not shown (the base book
/// gives the structure). Saved as a sidecar once complete; valid while the interleave file and every source keep their length and time.
/// </summary>
public sealed class ToratEmetInterleaveAlignment
{
    private const int Magic = 0x4C455446;   // "FTEL"
    internal const int FormatVersion = 2;     // 2: a parasha heading starts a new verse context; a source unit that does not match holds the source
    private const int ContentBatch = 16;

    private readonly List<ToratEmetInterleaveEntry> _entries = [];
    private readonly List<int> _outputOfBaseBlock = [];          // per base block: its output block, -1 inside a verse part
    private readonly string[] _sourcePaths;
    private readonly (long length, long ticks)[] _stamps = [];
    private readonly MarkupWindowedDocument?[]? _documents;
    private readonly SourceCursor?[]? _cursors;
    private ChapterId? _chapter;
    private int _baseNext;
    private bool _areMissingNotesWritten;
    private int _parashot;                                      // "^" headings the base passed

    /// <summary>A parasha heading ("^"): it starts a new, empty chapter context and is where a held source starts again.</summary>
    internal static bool IsParasha(BlockClass kind, string content) => kind == BlockClass.Heading && content.Length > 0 && content[0] == '^';

    public int BaseSource { get; }
    public bool IsComplete { get; private set; }
    /// <summary>Loaded from a valid sidecar (complete, nothing read from the sources).</summary>
    public bool IsLoaded { get; }
    public int Count => _entries.Count;
    public ToratEmetInterleaveEntry this[int index] => _entries[index];

    public ToratEmetInterleaveAlignment(MarkupWindowedDocument?[] documents, int baseSource, string[] sourcePaths)
    {
        _documents = documents;
        _sourcePaths = sourcePaths;
        BaseSource = baseSource;
        _stamps = sourcePaths.Select(Stamp).ToArray();      // the versions this pass reads (a source saved during the pass is not trusted later)
        _cursors = new SourceCursor?[documents.Length];
        for (int i = 0; i < documents.Length; i++)
            if (i != baseSource && documents[i] is { } document) _cursors[i] = new SourceCursor(document);
    }

    private ToratEmetInterleaveAlignment(string[] sourcePaths, int baseSource)
    {
        _sourcePaths = sourcePaths;
        BaseSource = baseSource;
        IsLoaded = true;
        IsComplete = true;
    }

    public int? OutputOfBaseBlock(int baseBlock) => baseBlock >= 0 && baseBlock < _outputOfBaseBlock.Count && _outputOfBaseBlock[baseBlock] >= 0 ? _outputOfBaseBlock[baseBlock] : null;

    /// <summary>Makes sure <paramref name="block"/> is a known block of an on-demand source (scans on); false past its end.</summary>
    internal static bool EnsureKnown(MarkupWindowedDocument document, int block)
    {
        while (block >= document.KnownBlockCount && !document.IsIndexComplete)
        {
            int known = document.KnownBlockCount;
            if (document.ScanAhead(64) <= known && !document.IsIndexComplete) break;   // no progress: never spin
        }
        return block < document.KnownBlockCount;
    }

    public void AdvanceUntil(int target, CancellationToken cancellation = default)
    {
        while (!IsComplete && _entries.Count < target)
        {
            cancellation.ThrowIfCancellationRequested();
            Step();
        }
    }

    private void Step()
    {
        MarkupWindowedDocument document = _documents![BaseSource]!;
        bool hasHeadBlock = document.ToratEmet is { HasHead: true };
        if (_baseNext == 0 && hasHeadBlock && EnsureKnown(document, 0)) { AddBase(0); _baseNext = 1; return; }
        if (!_areMissingNotesWritten)
        {
            _areMissingNotesWritten = true;
            for (int i = 0; i < _documents.Length; i++)
                if (_documents[i] is null) _entries.Add(new ToratEmetInterleaveEntry(ToratEmetInterleaveEntryKind.MissingSource, 0, i, 0, 0));
            return;
        }
        if (!EnsureKnown(document, _baseNext)) { IsComplete = true; return; }
        string baseContent = ContentOf(document, _baseNext);
        BlockClass kind = Classify(baseContent, out string text);
        if (kind == BlockClass.Chapter) _chapter = ChapterId.Of(text);
        else if (IsParasha(kind, baseContent))
        {
            _chapter = ChapterId.OfParasha(++_parashot);
            foreach (SourceCursor? cursor in _cursors!) cursor?.SyncToParasha(_parashot);
        }
        if (kind != BlockClass.Label) { AddBase(_baseNext++); return; }

        int start = _baseNext, end = start + 1;
        while (EnsureKnown(document, end) && Classify(ContentOf(document, end), out _) == BlockClass.Text) end++;
        var key = new VerseKey(_chapter, VerseNumber(text), LabelText(text));
        int firstPart = _entries.Count;
        for (int i = 0; i < _documents.Length; i++)
        {
            (int from, int count) = i == BaseSource ? (start, end - start) : _cursors![i] is { } cursor ? cursor.Take(key) : (0, 0);
            if (count > 0) _entries.Add(new ToratEmetInterleaveEntry(ToratEmetInterleaveEntryKind.VersePart, 0, i, from, count));
        }
        if (_entries.Count > firstPart)
        {
            _entries[firstPart] = _entries[firstPart] with { Flags = (byte)(_entries[firstPart].Flags | ToratEmetInterleaveEntry.FirstPart) };
            int last = _entries.Count - 1;
            _entries[last] = _entries[last] with { Flags = (byte)(_entries[last].Flags | ToratEmetInterleaveEntry.LastPart) };
        }
        for (int block = start; block < end; block++) SetOutput(block, -1);
        _baseNext = end;
    }

    private void AddBase(int block)
    {
        SetOutput(block, _entries.Count);
        _entries.Add(new ToratEmetInterleaveEntry(ToratEmetInterleaveEntryKind.BaseBlock, 0, BaseSource, block, 1));
    }

    private void SetOutput(int baseBlock, int output)
    {
        while (_outputOfBaseBlock.Count <= baseBlock) _outputOfBaseBlock.Add(-1);
        _outputOfBaseBlock[baseBlock] = output;
    }

    // ---- block classes ----

    internal enum BlockClass { Text, Label, Chapter, Heading, Head }

    /// <summary>What a block's characters (as the book decodes them) start with: a <c>!</c> label, a <c>~</c> chapter heading, another heading mark, or text.
    /// <paramref name="text"/> = the first line without its mark.</summary>
    internal static BlockClass Classify(string content, out string text)
    {
        text = "";
        if (content.Length < 2 || content[1] != ' ') return BlockClass.Text;
        int lineEnd = content.IndexOfAny(['\r', '\n']);
        text = (lineEnd < 0 ? content.Substring(2) : content.Substring(2, lineEnd - 2)).Trim();
        return content[0] switch
        {
            '!' => BlockClass.Label,
            '~' => BlockClass.Chapter,
            '$' or '#' or '@' or '^' => BlockClass.Heading,
            _ => BlockClass.Text,
        };
    }

    /// <summary>
    /// A chapter: <see cref="Key"/> = letters and digits of the heading text ("Genesis chapter-1" and "Genesis chapter 1" are one chapter);
    /// <see cref="Stem"/> and <see cref="Number"/> = the same without / of its last word (a Hebrew numeral or digits), to tell a chapter the
    /// base book lacks (behind or ahead of the base) when the stems agree.
    /// </summary>
    internal readonly record struct ChapterId(string Key, string Stem, int? Number)
    {
        public static ChapterId Of(string text)
        {
            string trimmed = text.Trim();
            int split = trimmed.LastIndexOfAny([' ', '-', '	', '־']);
            string last = split < 0 ? trimmed : trimmed.Substring(split + 1);
            string stem = split < 0 ? "" : trimmed.Substring(0, split);
            return new ChapterId(LettersAndDigits(trimmed), LettersAndDigits(stem), last.Length is > 0 and <= 4 ? VerseNumber(last) : null);
        }

        /// <summary>
        /// The verse context after the n-th parasha heading ("^"): the program's verse key holds the chapter text since the last parasha heading,
        /// empty right after it (the site's verse anchors in parashat Noach are "-{T}", not "...perek-6-{T}"), so a source verse after its n-th
        /// parasha heading matches the base verse after the base's n-th, whatever chapter heading either book wrote before, whatever spelling the
        /// parasha has (Baal HaTurim has no "~ perek-6": its 6:9 is Noach 6:9, never 5:9; Onkelos's "פנחס" is the base's "פינחס").
        /// </summary>
        public static ChapterId OfParasha(int ordinal)
        {
            string key = "^" + ordinal.ToString(System.Globalization.CultureInfo.InvariantCulture);
            return new ChapterId(key, key, null);
        }

        private static string LettersAndDigits(string text)
        {
            var key = new System.Text.StringBuilder(text.Length);
            foreach (char c in text) if (char.IsLetterOrDigit(c)) key.Append(c);
            return key.ToString();
        }
    }

    /// <summary>The text of a label: inside its braces when it has them.</summary>
    internal static string LabelText(string text)
    {
        int open = text.IndexOf('{'), close = open < 0 ? -1 : text.IndexOf('}', open + 1);
        return (close > open ? text.Substring(open + 1, close - open - 1) : text).Trim();
    }

    /// <summary>A label's number: digits, else the value of its Hebrew letters (gershayim and geresh ignored); null when it has neither.</summary>
    internal static int? VerseNumber(string text)
    {
        string label = LabelText(text);
        int digits = 0;
        bool hasDigit = false;
        foreach (char c in label)
        {
            if (c is >= '0' and <= '9') { hasDigit = true; digits = digits * 10 + (c - '0'); if (digits > 1_000_000) break; }
            else if (hasDigit) break;
        }
        if (hasDigit) return digits;
        int value = 0;
        foreach (char c in label) value += HebrewLetterValue(c);
        return value > 0 ? value : null;
    }

    private static int HebrewLetterValue(char c) => c switch
    {
        'א' => 1, 'ב' => 2, 'ג' => 3, 'ד' => 4, 'ה' => 5, 'ו' => 6, 'ז' => 7, 'ח' => 8, 'ט' => 9,
        'י' => 10, 'ך' or 'כ' => 20, 'ל' => 30, 'ם' or 'מ' => 40, 'ן' or 'נ' => 50, 'ס' => 60,
        'ע' => 70, 'ף' or 'פ' => 80, 'ץ' or 'צ' => 90, 'ק' => 100, 'ר' => 200, 'ש' => 300, 'ת' => 400,
        _ => 0,
    };

    private readonly record struct VerseKey(ChapterId? Chapter, int? Number, string Label)
    {
        public bool IsSameVerse(VerseKey other) => Number is int a && other.Number is int b ? a == b : string.Equals(Label, other.Label, StringComparison.Ordinal);
    }

    // one batch of decoded block contents per document (the pass reads forward)
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<MarkupWindowedDocument, ContentWindow> ContentWindows = new();

    private sealed class ContentWindow
    {
        public int First = -1;
        public IReadOnlyList<string> Contents = [];
    }

    private static string ContentOf(MarkupWindowedDocument document, int block)
    {
        ContentWindow window = ContentWindows.GetValue(document, _ => new ContentWindow());
        if (window.First < 0 || block < window.First || block >= window.First + window.Contents.Count)
        {
            EnsureKnown(document, block + ContentBatch - 1);
            window.First = block;
            window.Contents = document.ReadBlockContents(block, ContentBatch);
        }
        return window.Contents[block - window.First];
    }

    /// <summary>
    /// A source read forward as the program reads it (site evidence, every Torah combined view): its next verse unit waits until the base reaches
    /// the same verse key (chapter context + verse); a unit whose key the base never meets (Ibn Ezra's "~ perek-28" verses in parashat Vayetze,
    /// where the base's verses follow "^ Vayetze" without a chapter heading) holds the source back - the site shows no Ibn Ezra again until
    /// parashat Vayishlach, not even for chapter 29 where both books have "~ perek-29". At the base's n-th parasha heading ("^") a source not yet
    /// there skips to just past its own n-th one (by number, not text: Onkelos spells "פנחס", the base "פינחס"); that is where a held source starts again.
    /// </summary>
    private sealed class SourceCursor(MarkupWindowedDocument document)
    {
        private int _next;
        private ChapterId? _chapter;
        private (VerseKey key, int start, int end)? _pending;
        private bool _isEnded;
        private int _parashot;                                                           // "^" headings read so far
        private int UnitParasha => _parashot;                                            // the pending unit lies after the last heading read

        private (VerseKey key, int start, int end)? Peek()
        {
            if (_pending is not null || _isEnded) return _pending;
            bool hasHeadBlock = document.ToratEmet is { HasHead: true };
            while (true)
            {
                if (!EnsureKnown(document, _next)) { _isEnded = true; return null; }
                if (_next == 0 && hasHeadBlock) { _next++; continue; }
                BlockClass kind = Classify(ContentOf(document, _next), out string text);
                if (kind == BlockClass.Chapter) { _chapter = ChapterId.Of(text); _next++; continue; }
                if (IsParasha(kind, ContentOf(document, _next))) { _chapter = ChapterId.OfParasha(++_parashot); _next++; continue; }
                if (kind != BlockClass.Label) { _next++; continue; }      // text before a label: the base gives the structure
                int start = _next, end = start + 1;
                while (EnsureKnown(document, end) && Classify(ContentOf(document, end), out _) == BlockClass.Text) end++;
                _next = end;
                return _pending = (new VerseKey(_chapter, VerseNumber(text), LabelText(text)), start, end);
            }
        }

        /// <summary>The base passed its <paramref name="ordinal"/>-th parasha heading: a source behind it skips to just past its own heading of that number.</summary>
        public void SyncToParasha(int ordinal)
        {
            if (_pending is not null && UnitParasha >= ordinal) return;          // its next verse is already in that parasha (or a later one): it waits
            bool hasHeadBlock = document.ToratEmet is { HasHead: true };
            int next = _next, parashot = _parashot;
            while (parashot < ordinal && EnsureKnown(document, next))
            {
                if (!(next == 0 && hasHeadBlock))
                {
                    string content = ContentOf(document, next);
                    if (IsParasha(Classify(content, out _), content)) parashot++;
                }
                next++;
            }
            if (parashot < ordinal) return;                    // no such heading further on (a book without parasha headings): it reads on as it is
            _pending = null;
            _isEnded = false;
            _next = next;
            _parashot = parashot;
            _chapter = ChapterId.OfParasha(parashot);
        }

        /// <summary>
        /// This source's next verse unit when it is the base verse <paramref name="key"/>, or none. One unit only: a second unit with the same label
        /// (Ramban's two "{י}" in Numbers 10) is not joined - it holds the source, as the site shows (no Ramban again until parashat Shelach).
        /// </summary>
        public (int start, int count) Take(VerseKey key)
        {
            if (Peek() is not { } unit || unit.key.Chapter?.Key != key.Chapter?.Key || !unit.key.IsSameVerse(key)) return (0, 0);
            _pending = null;
            return (unit.start, unit.end - unit.start);
        }
    }

    // ---- sidecar ----

    public void Save(string path, long length, long lastWriteTicks)
    {
        string temporary = path + ".tmp";
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        using (var writer = new BinaryWriter(File.Create(temporary)))
        {
            writer.Write(Magic);
            writer.Write(FormatVersion);
            writer.Write(length);
            writer.Write(lastWriteTicks);
            writer.Write(BaseSource);
            writer.Write(_sourcePaths.Length);
            for (int i = 0; i < _sourcePaths.Length; i++)
            {
                string source = _sourcePaths[i];
                (long sourceLength, long sourceTicks) = _stamps[i];
                if (Stamp(source) != (sourceLength, sourceTicks)) throw new IOException("A source changed during the pass: not saved.");
                writer.Write(source);
                writer.Write(sourceLength);
                writer.Write(sourceTicks);
            }
            writer.Write(_entries.Count);
            foreach (ToratEmetInterleaveEntry entry in _entries)
            {
                writer.Write((byte)entry.Kind);
                writer.Write(entry.Flags);
                writer.Write(entry.Source);
                writer.Write(entry.Start);
                writer.Write(entry.Count);
            }
            writer.Write(_outputOfBaseBlock.Count);
            foreach (int output in _outputOfBaseBlock) writer.Write(output);
        }
        if (File.Exists(path)) File.Replace(temporary, path, null);
        else File.Move(temporary, path);
    }

    private static (long length, long ticks) Stamp(string path)
    {
        if (path.Length == 0) return (-1, 0);
        var info = new FileInfo(path);
        return info.Exists ? (info.Length, info.LastWriteTimeUtc.Ticks) : (-1, 0);
    }

    /// <summary>The saved alignment when it matches the interleave file and every source (a source missing then must still be missing), else null.</summary>
    public static ToratEmetInterleaveAlignment? TryLoad(string path, long length, long lastWriteTicks, string[] sourcePaths)
    {
        try
        {
            if (!File.Exists(path)) return null;
            using var reader = new BinaryReader(File.OpenRead(path));
            if (reader.ReadInt32() != Magic || reader.ReadInt32() != FormatVersion || reader.ReadInt64() != length || reader.ReadInt64() != lastWriteTicks) return null;
            int baseSource = reader.ReadInt32();
            int sources = reader.ReadInt32();
            if (sources != sourcePaths.Length || baseSource < 0 || baseSource >= sources) return null;
            for (int i = 0; i < sources; i++)
            {
                string source = reader.ReadString();
                long sourceLength = reader.ReadInt64(), sourceTicks = reader.ReadInt64();
                if (!string.Equals(source, sourcePaths[i], StringComparison.OrdinalIgnoreCase) || Stamp(source) != (sourceLength, sourceTicks)) return null;
            }
            var alignment = new ToratEmetInterleaveAlignment(sourcePaths, baseSource);
            int entries = reader.ReadInt32();
            if (entries < 0 || entries > reader.BaseStream.Length / 14) return null;
            for (int i = 0; i < entries; i++)
            {
                var kind = (ToratEmetInterleaveEntryKind)reader.ReadByte();
                byte flags = reader.ReadByte();
                int source = reader.ReadInt32(), start = reader.ReadInt32(), count = reader.ReadInt32();
                if (source < 0 || source >= sources || kind > ToratEmetInterleaveEntryKind.MissingSource || start < 0 || count < 0) return null;
                alignment._entries.Add(new ToratEmetInterleaveEntry(kind, flags, source, start, count));
            }
            int outputs = reader.ReadInt32();
            if (outputs < 0 || outputs > reader.BaseStream.Length / 4) return null;
            for (int i = 0; i < outputs; i++) alignment._outputOfBaseBlock.Add(reader.ReadInt32());
            return alignment;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or FormatException or ArgumentException or OverflowException) { return null; }
    }
}
