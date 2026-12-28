using System.Text;
namespace FastDocView.DocxHtml;

/// <summary>
/// Runs the list counters during the index pass: one counter vector per abstractNum (after w:numStyleLink), start
/// values and per-num start overrides honoured, deeper levels restarted by their w:lvlRestart rule (§17.9.10: absent =
/// restart whenever a higher level is used; 0 = never; N = when one of the levels 1..N is used — the same reading as
/// Open-Xml-PowerTools' PreviousParagraphsForLvlRestart). Returns the finished label ("3.", "ב.", "1.2") and its level
/// definition (suffix, label formatting) for each list paragraph in document order.
/// </summary>
public sealed class DocxListCounter
{
    internal const int MaxLevels = 9;

    private readonly DocxNumberingDefinitions _definitions;
    private readonly Dictionary<int, int[]> _countersByAbstractId = new();
    private readonly HashSet<(int numId, int level)> _appliedStartOverrides = new();

    private readonly IDocxListStart? _start;

    public DocxListCounter(DocxNumberingDefinitions definitions) : this(definitions, null) { }

    /// <summary>Counts on from <paramref name="start"/> (null: the document's start): a list's counters are asked for when a paragraph uses it.</summary>
    internal DocxListCounter(DocxNumberingDefinitions definitions, IDocxListStart? start)
    {
        _definitions = definitions;
        _start = start;
    }

    /// <summary>Advances the counter for this paragraph and returns its label, or null when numId is not a list.</summary>
    public string? Next(int numId, int level) => NextWithDefinition(numId, level)?.label;

    /// <summary>
    /// The paragraph's number in full context, as REF / STYLEREF \w and \r need it (17.16.5.47): one entry per level from
    /// the top, each level's own lvlText with the current counters (Word 16: levels "%1)" "%2)" "%3)" at 2 / b / i →
    /// "2)b)i)"); an upper level whose number the deeper level's text already holds (%1 in "%1.%2.") is not repeated.
    /// The first entry is the list's abstract id ("#3"), so contexts of different lists never share a prefix. Call after
    /// <see cref="NextWithDefinition"/> for the same paragraph.
    /// </summary>
    public string[] ContextOf(int numId, int level)
    {
        if (numId <= 0 || _definitions.AbstractIdOf(numId) is not { } abstractId || !_countersByAbstractId.TryGetValue(abstractId, out int[]? counters)) return [];
        level = Math.Max(0, Math.Min(MaxLevels - 1, level));
        DocxNumberingDefinitions.LevelDefinition?[] levels = _definitions.LevelsOf(numId, abstractId);
        var included = new List<string>();
        var covered = new HashSet<int>();
        for (int k = level; k >= 0; k--)
        {
            if (covered.Contains(k)) continue;
            included.Insert(0, k.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\u0002" + _definitions.FormatLabel(numId, abstractId, k, counters));
            string text = levels[k]?.Text ?? "";
            for (int i = 0; i + 1 < text.Length; i++)
                if (text[i] == '%' && text[i + 1] is >= '1' and <= '9') covered.Add(text[i + 1] - '1');
        }
        included.Insert(0, "#" + abstractId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        return included.ToArray();
    }

    private readonly System.Text.StringBuilder _context = new();

    /// <summary>
    /// <see cref="ContextOf"/> joined by U+0001, built in one reused builder (no array, list or set per paragraph):
    /// <paramref name="label"/> is the label <see cref="NextWithDefinition"/> just returned for this paragraph (its own level's
    /// entry). The same string as <c>string.Join("\u0001", ContextOf(numId, level))</c>.
    /// </summary>
    public string ContextStringOf(int numId, int level, string label)
        => numId > 0 && _definitions.AbstractIdOf(numId) is { } abstractId && _countersByAbstractId.TryGetValue(abstractId, out int[]? counters)
           ? ContextStringOf(numId, level, label, counters) : "";

    /// <summary>The same for a paragraph whose counters were kept (<see cref="Count"/>).</summary>
    public string ContextStringOf(int numId, int level, string label, int[] counters)
    {
        if (_definitions.AbstractIdOf(numId) is not { } abstractId) return "";
        level = LevelInRange(level);
        DocxNumberingDefinitions.LevelDefinition?[] levels = _definitions.LevelsOf(numId, abstractId);
        Span<int> included = stackalloc int[MaxLevels];
        int count = 0, covered = 0;
        for (int k = level; k >= 0; k--)
        {
            if ((covered & (1 << k)) != 0) continue;
            included[count++] = k;
            string text = levels[k]?.Text ?? "";
            for (int i = 0; i + 1 < text.Length; i++)
                if (text[i] == '%' && text[i + 1] is >= '1' and <= '9') covered |= 1 << (text[i + 1] - '1');
        }
        StringBuilder context = _context.Clear().Append('#').Append(abstractId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        for (int j = count - 1; j >= 0; j--)
        {
            int k = included[j];
            context.Append('\u0001').Append((char)('0' + k)).Append('\u0002');
            if (k == level) context.Append(label);
            else _definitions.AppendLabel(context, numId, abstractId, k, counters);
        }
        return context.ToString();
    }

    public (string label, DocxNumberingDefinitions.LevelDefinition? definition)? NextWithDefinition(int numId, int level)
        => Count(numId, level) is { } counters ? LabelOf(numId, level, counters) : null;

    /// <summary>The label a list paragraph has at these counters, and its level's definition.</summary>
    public (string label, DocxNumberingDefinitions.LevelDefinition? definition) LabelOf(int numId, int level, int[] counters)
    {
        if (_definitions.AbstractIdOf(numId) is not { } abstractId) throw new ArgumentOutOfRangeException(nameof(numId), numId, "Not a list.");
        level = LevelInRange(level);
        return (_definitions.FormatLabel(numId, abstractId, level, counters), _definitions.LevelsOf(numId, abstractId)[level]);
    }

    internal static int LevelInRange(int level) => Math.Max(0, Math.Min(MaxLevels - 1, level));

    /// <summary>A level's counter before its first item: one less than its w:start.</summary>
    internal static int BeforeStart(DocxNumberingDefinitions.LevelDefinition? level) => (level?.Start ?? 1) - 1;

    /// <summary>The counters of a list no paragraph used yet, for the num that uses it first.</summary>
    internal static int[] StartsOf(DocxNumberingDefinitions.LevelDefinition?[] levels) => Array.ConvertAll(levels, level => BeforeStart(level));

    /// <summary>Whether an item at <paramref name="level"/> restarts the deeper level <paramref name="deeper"/> (w:lvlRestart).</summary>
    internal static bool Restarts(DocxNumberingDefinitions.LevelDefinition? deeper, int level) =>
        deeper?.Restart is not { } restart || (restart > 0 && level <= restart - 1);

    /// <summary>
    /// Counts this paragraph and returns its list's counters (null when numId is not a list) without making the label: the array
    /// is the counter's own, valid until the next call. With numId and level it is all a label is made of (<see cref="LabelOf"/>).
    /// What a run of paragraphs does to the counters is <see cref="DocxListFunction"/>: a change here is a change there.
    /// </summary>
    public int[]? Count(int numId, int level)
    {
        if (numId <= 0 || _definitions.AbstractIdOf(numId) is not { } abstractId) return null;
        level = LevelInRange(level);
        DocxNumberingDefinitions.LevelDefinition?[] levels = _definitions.LevelsOf(numId, abstractId);
        if (!_countersByAbstractId.TryGetValue(abstractId, out int[]? counters))
            _countersByAbstractId[abstractId] = counters = _start?.CountersOf(abstractId) ?? StartsOf(levels);
        if (_definitions.StartOverrideOf(numId, level) is { } start && _appliedStartOverrides.Add((numId, level)) && _start?.IsUsed(numId, level) != true)
            counters[level] = start - 1;

        counters[level]++;
        for (int deeper = level + 1; deeper < MaxLevels; deeper++)
            if (Restarts(levels[deeper], level)) counters[deeper] = BeforeStart(levels[deeper]);
        return counters;
    }

    /// <summary>Counts a run of paragraphs as <see cref="Count"/> counts them one by one.</summary>
    internal void Pass(byte[] run)
    {
        foreach (DocxListFunction list in DocxListRun.Read(run))
        {
            if (!_countersByAbstractId.TryGetValue(list.ListId, out int[]? counters))
                _countersByAbstractId[list.ListId] = counters = _start?.CountersOf(list.ListId) ?? (int[])list.Starts.Clone();
            list.Resolve((numId, level) => _appliedStartOverrides.Contains((numId, level)) || _start?.IsUsed(numId, level) == true).ApplyTo(counters);
            foreach (DocxListFunction.Override used in list.Overrides) _appliedStartOverrides.Add((used.NumId, used.Level));
        }
    }
}
