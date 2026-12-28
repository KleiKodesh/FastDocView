using System.Globalization;

namespace FastDocView.Fields;

/// <summary>A computed field value before its switches format it: a number, a date or text.</summary>
public readonly record struct WordFieldValue(string? Text = null, decimal? Number = null, DateTime? Date = null, int Decimals = 0, bool Grouped = false,
                                             string? DefaultDatePicture = null)
{
    public static WordFieldValue OfText(string text) => new(Text: text);
    public static WordFieldValue OfNumber(decimal number) => new(Number: number);
}

/// <summary>A table the formula field is in: cells by zero-based row and column, and the field's own cell.</summary>
public interface IWordFieldTable
{
    int RowCount { get; }
    int ColumnCount(int row);
    /// <summary>The cell's text (null when the cell does not exist).</summary>
    string? CellText(int row, int column);
    int CurrentRow { get; }
    int CurrentColumn { get; }
}

/// <summary>
/// What a field needs from its document to compute a result Word did not save. Every member is optional: a field whose
/// source is missing keeps its cached result (or shows nothing). Set by each format's windowed document.
/// </summary>
public sealed class WordFieldContext
{
    /// <summary>Day / month names and AM / PM for date pictures - Word takes them from the system (see <see cref="WordFieldFormat.FormatDate"/>).</summary>
    public CultureInfo Culture { get; init; } = CultureInfo.CurrentCulture;

    /// <summary>The time DATE / TIME show (null: now).</summary>
    public DateTime? Now { get; init; }

    /// <summary>
    /// Built-in document properties by Word's field name (TITLE, SUBJECT, AUTHOR, KEYWORDS, COMMENTS, LASTSAVEDBY, TEMPLATE,
    /// REVNUM, NUMPAGES, NUMWORDS, NUMCHARS, EDITTIME, COMPANY, MANAGER, CATEGORY ...) and custom ones by their own name
    /// (DOCPROPERTY); null when unknown.
    /// </summary>
    public Func<string, string?>? DocumentProperty { get; init; }

    /// <summary>CREATEDATE / SAVEDATE / PRINTDATE by that name; null when the document does not record it.</summary>
    public Func<string, DateTime?>? DocumentDate { get; init; }

    /// <summary>The file's name (FILENAME; with \p the full path).</summary>
    public string? FileName { get; init; }
    public string? FilePath { get; init; }
    public long? FileSize { get; init; }

    /// <summary>DOCVARIABLE values (.docx w:docVars, .doc SttbfAssoc / docvars); null when absent.</summary>
    public Func<string, string?>? DocumentVariable { get; init; }

    /// <summary>The text a bookmark marks (REF, and a bookmark name in a formula); null when the bookmark is not known here.</summary>
    public Func<string, string?>? BookmarkText { get; init; }

    /// <summary>A counted field (SEQ, AUTONUM, LISTNUM) was met since this was last unset (the reader does, per block).</summary>
    internal bool HasCounted { get; set; }

    /// <summary>The bookmarks whose text is being read (a REF inside a bookmark that a REF shows): one met again gives its saved text.</summary>
    internal List<string> BookmarksRead { get; } = [];

    /// <summary>The block the field being rendered is in (REF / NOTEREF \p, STYLEREF's search start); set by the reader per block.</summary>
    public int? CurrentBlock { get; set; }

    /// <summary>
    /// Which paragraph of <see cref="CurrentBlock"/> the field stands in, asked for when a field needs it: in a table or a content control its list number is that paragraph's
    /// (LibreOffice reffld.cxx MakeRefNumStr: the field's text node). Null, or giving null: the block is a paragraph, or it is not known.
    /// </summary>
    public Func<int?>? CurrentParagraph { get; set; }

    /// <summary>Which paragraph of its block a bookmark starts in; null when the block is a paragraph.</summary>
    public Func<string, int?>? BookmarkParagraph { get; init; }

    /// <summary>
    /// False while the bookmark list is still being built (an index scanning on): a bookmark not found yet is then unknown,
    /// not missing - the field shows nothing rather than an error, and nothing scans the rest of the document mid-render.
    /// </summary>
    public Func<bool>? IsBookmarkListComplete { get; init; }

    /// <summary>
    /// Set when a field read a list the index was still building (a bookmark not found yet, the headings for TOC, the XE / TA
    /// entries, a STYLEREF not found): the block is drawn provisionally (<see cref="WordDocumentBlockHtml.IsProvisional"/>) and
    /// the page fetches it again once the index is complete. The reader clears it before each block.
    /// </summary>
    public bool UsedIncompleteIndex { get; set; }

    /// <summary>Whether the index is complete; when it is not, the caller is reading partial data (<see cref="UsedIncompleteIndex"/>).</summary>
    internal bool ReadsCompleteIndex()
    {
        if (IsBookmarkListComplete?.Invoke() ?? true) return true;
        UsedIncompleteIndex = true;
        return false;
    }

    /// <summary>The block a bookmark starts in; null when it is not known (yet).</summary>
    public Func<string, int?>? BookmarkBlock { get; init; }

    /// <summary>The list label as shown ("2.a.", "ג.") of a block (null) or of one of its paragraphs; null when it is not a list item (REF / STYLEREF \n \r \w).</summary>
    public Func<int, int?, string?>? ListLabelOfBlock { get; init; }

    /// <summary>
    /// A block's list number in full context: the list's id ("#3") then each level's own label from the top, joined by
    /// U+0001 (REF / STYLEREF \w and \r); null when the format keeps none for the block.
    /// </summary>
    public Func<int, int?, string?>? ListContextOfBlock { get; init; }

    /// <summary>
    /// The number (as <see cref="ListContextOfBlock"/>) a list item (block, paragraph) would show with its list's counters as they stand before a place (block, paragraph); null: no item of
    /// its list is before it. Not set: the format does not tell it, and \r from outside the list shows the item's own level.
    /// </summary>
    public Func<int, int?, int, int?, string?>? ListContextBefore { get; init; }

    /// <summary>
    /// Whether the text the fields stand in is right-to-left (Hebrew): REF / NOTEREF / STYLEREF \p write "מעל" / "מתחת"
    /// then, as Word 16 writes them in Hebrew text. The document's direction (each reader knows it before any text).
    /// </summary>
    public bool IsRightToLeftText { get; set; }

    /// <summary>What a SEQ counter (first argument) shows at a bookmark (second); null: not known.</summary>
    public Func<string, string, int?>? CounterAtBookmark { get; set; }

    /// <summary>The mark of the first note referenced in the bookmark's block (NOTEREF); null when none.</summary>
    public Func<string, string?>? NoteMarkOfBookmark { get; init; }

    /// <summary>The nearest paragraph in a style from a block, backward (forward = true: after it): its block and text (STYLEREF); null when none.</summary>
    public Func<string, int, bool, (int block, string text)?>? StyledParagraph { get; init; }

    /// <summary>The XE / TA field codes in the document with their blocks, as known now: an INDEX / TOA Word saved without a result is built from them.</summary>
    public Func<IReadOnlyList<(int block, string code)>>? IndexEntries { get; init; }

    /// <summary>The document's headings as known now: a TOC Word saved without a result is built from them.</summary>
    public Func<IReadOnlyList<WordDocumentHeading>>? Headings { get; init; }

    /// <summary>The table a formula field sits in (null outside a table).</summary>
    public IWordFieldTable? Table { get; set; }

    /// <summary>SEQ counters, by identifier, as they stand where the window starts (from the index); null: counting starts here.</summary>
    public WordFieldSequenceCounters? Sequences { get; set; }

    /// <summary>The current heading level-1..9 numbers for SEQ \s (the heading level that resets the sequence).</summary>
    public Func<int, int>? HeadingCount { get; set; }
}

/// <summary>
/// SEQ field counters (ECMA-376 Part 1 17.16.5.56): each identifier counts up at every SEQ that is not \c; \r n resets it to n;
/// \s n starts that field over when a heading of level 1 to n came since the last field of the name - of any field, so a plain SEQ after the
/// heading counts on and the \s after it too (Word 16, word-automation-probe run 51491980241, cases seq-level-of-one-field and seq-levels).
/// LibreOffice reads no \s from a .docx (DomainMapper_Impl.cxx, FIELD_SEQ: "TODO \s isn't handled"). Word 16 check (2026-11-04): SEQ Fig → 1, 2; \c → 2; \h → (hidden, counts) ;
/// next → 4; \r 10 → 10; \* roman → xi.
/// </summary>
public sealed class WordFieldSequenceCounters
{
    private readonly Dictionary<string, int> _values = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _headings = new(StringComparer.OrdinalIgnoreCase);     // the highest heading (lowest level) since the last field of the name

    public WordFieldSequenceCounters Clone()
    {
        var clone = new WordFieldSequenceCounters();
        foreach (var pair in _values) clone._values[pair.Key] = pair.Value;
        foreach (var pair in _headings) clone._headings[pair.Key] = pair.Value;
        return clone;
    }

    /// <summary>A counted field or a heading: what the field shows (a heading: 0), the counters moved on.</summary>
    public int Apply(WordFieldCount count)
    {
        switch (count.Kind)
        {
            case WordFieldCount.CountKind.Heading: Heading(count.Level!.Value); return 0;
            case WordFieldCount.CountKind.Reference: case WordFieldCount.CountKind.SequenceAt: return 0;
            case WordFieldCount.CountKind.AutoNumber: return AdvanceAutoNumber();
            case WordFieldCount.CountKind.ListNumber: return AdvanceListNumber(count.Level!.Value, count.Value);
        }
        _values.TryGetValue(count.Name, out int value);
        if (_headings.TryGetValue(count.Name, out int heading))
        {
            if (count.Level >= heading) value = 0;
            _headings.Remove(count.Name);
        }
        value = count.Value ?? (count.Repeats ? value : value + 1);
        _values[count.Name] = value;
        return value;
    }

    /// <summary>What SEQ <paramref name="name"/> shows last here; 0 before its first field.</summary>
    public int ValueOf(string name) => _values.TryGetValue(name, out int value) ? value : 0;

    /// <summary>Whether both count on alike; the SEQ names of <paramref name="unused"/> are not asked about, nor the headings since for one of <paramref name="withoutLevel"/> (no \s).</summary>
    public bool IsSameAs(WordFieldSequenceCounters other, Predicate<string>? unused = null, Predicate<string>? withoutLevel = null)
    {
        return Holds(_values, other._values, null) && Holds(other._values, _values, null) && Holds(_headings, other._headings, withoutLevel) && Holds(other._headings, _headings, withoutLevel);

        bool Holds(Dictionary<string, int> these, Dictionary<string, int> those, Predicate<string>? left)
        {
            foreach (var pair in those)
                if (!(these.TryGetValue(pair.Key, out int value) && value == pair.Value) && !(unused?.Invoke(pair.Key) ?? false) && !(left?.Invoke(pair.Key) ?? false)) return false;
            return true;
        }
    }

    /// <summary>The counter of AUTONUM or a level of LISTNUM, no SEQ's.</summary>
    internal static bool IsOwnName(string name) => name.StartsWith("\u0002", StringComparison.Ordinal);

    private const string AutoNumberKey = "\u0002AUTONUM";
    private const string ListNumberKey = "\u0002LISTNUM";

    /// <summary>
    /// AUTONUM / AUTONUMLGL / AUTONUMOUT: one counter shared by the three (Word 16, 2026-11-04: AUTONUM, AUTONUM, AUTONUM \s :,
    /// AUTONUMLGL, AUTONUMOUT in body paragraphs → 1. 2. 3: 4. 5.).
    /// </summary>
    public int AdvanceAutoNumber()
    {
        _values.TryGetValue(AutoNumberKey, out int value);
        _values[AutoNumberKey] = ++value;
        return value;
    }

    /// <summary>
    /// LISTNUM: one set of level counters shared by every list name (Word 16: LISTNUM, LISTNUM, LISTNUM \l 2,
    /// LISTNUM NumberDefault \l 1 \s 5, LISTNUM LegalDefault, LISTNUM OutlineDefault → 1) 2) a) 5) 6. VII.); a level counts
    /// up, \s sets it, deeper levels start over.
    /// </summary>
    public int AdvanceListNumber(int level, int? start)
    {
        string key = ListNumberKey + level.ToString(CultureInfo.InvariantCulture);
        _values.TryGetValue(key, out int value);
        value = start ?? value + 1;
        _values[key] = value;
        for (int deeper = level + 1; deeper <= 9; deeper++) _values.Remove(ListNumberKey + deeper.ToString(CultureInfo.InvariantCulture));
        return value;
    }

    /// <summary>A heading of a level: the next field of each name starts over if its \s is that level or a deeper one.</summary>
    public void Heading(int level)
    {
        foreach (string name in _values.Keys)
            if (!IsOwnName(name) && !(_headings.TryGetValue(name, out int highest) && highest <= level)) _headings[name] = level;
    }

    /// <summary>The state as one string (index storage): identifier=value(;highest heading since) joined by U+0003, by name (the order they came in says nothing).</summary>
    public string Serialize()
        => string.Join("\u0003", _values.OrderBy(pair => pair.Key, StringComparer.Ordinal).Select(pair => pair.Key + "=" + pair.Value.ToString(CultureInfo.InvariantCulture)
                                                     + (_headings.TryGetValue(pair.Key, out int level) ? ";" + level.ToString(CultureInfo.InvariantCulture) : "")));

    public static WordFieldSequenceCounters Deserialize(string? serialized)
    {
        var counters = new WordFieldSequenceCounters();
        if (string.IsNullOrEmpty(serialized)) return counters;
        foreach (string entry in serialized!.Split('\u0003'))
        {
            int equals = entry.LastIndexOf('=');
            if (equals <= 0) continue;
            string rest = entry.Substring(equals + 1);
            int colon = rest.IndexOf(';');
            if (int.TryParse(colon < 0 ? rest : rest.Substring(0, colon), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value))
                counters._values[entry.Substring(0, equals)] = value;
            if (colon >= 0 && int.TryParse(rest.Substring(colon + 1), NumberStyles.Integer, CultureInfo.InvariantCulture, out int level))
                counters._headings[entry.Substring(0, equals)] = level;
        }
        return counters;
    }

    public bool IsEmpty => _values.Count == 0;
}
