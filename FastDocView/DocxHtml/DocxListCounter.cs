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

    public DocxListCounter(DocxNumberingDefinitions definitions)
    {
        _definitions = definitions;
    }

    /// <summary>Advances the counter for this paragraph and returns its label, or null when numId is not a list.</summary>
    public string? Next(int numId, int level) => NextWithDefinition(numId, level)?.label;

    /// <summary>
    /// The complete numbering state (every list's counters, the start overrides already applied), as the compact index
    /// stores it per checkpoint: a renderer that restores it and replays the list paragraphs from there produces the same
    /// labels as the one pass that counted them all. Zigzag varints; a few bytes per list.
    /// </summary>
    public byte[] ExportState() => Serialize(_countersByAbstractId, _appliedStartOverrides);

    /// <summary>Replaces the numbering state by one <see cref="ExportState"/> wrote.</summary>
    public void ImportState(byte[] state)
    {
        _countersByAbstractId.Clear();
        _appliedStartOverrides.Clear();
        (Dictionary<int, int[]> lists, HashSet<(int, int)> overrides) = Parse(state);
        foreach (KeyValuePair<int, int[]> list in lists) _countersByAbstractId[list.Key] = list.Value;
        _appliedStartOverrides.UnionWith(overrides);
    }

    /// <summary>
    /// <paramref name="current"/> as a delta from <paramref name="previous"/> (both <see cref="ExportState"/> forms): only the lists
    /// whose counters changed or appeared, and the overrides newly applied — the state only grows along a document, so a
    /// span's delta is a few lists where the full state is every list ever seen.
    /// </summary>
    public static byte[] DeltaState(byte[] previous, byte[] current)
    {
        (Dictionary<int, int[]> oldLists, HashSet<(int, int)> oldOverrides) = Parse(previous);
        (Dictionary<int, int[]> newLists, HashSet<(int, int)> newOverrides) = Parse(current);
        var changedLists = new Dictionary<int, int[]>();
        foreach (KeyValuePair<int, int[]> list in newLists)
            if (!oldLists.TryGetValue(list.Key, out int[]? old) || !old.AsSpan().SequenceEqual(list.Value)) changedLists[list.Key] = list.Value;
        var addedOverrides = new HashSet<(int, int)>(newOverrides);
        addedOverrides.ExceptWith(oldOverrides);
        return Serialize(changedLists, addedOverrides);
    }

    /// <summary>
    /// The lists (abstract ids) that count on differently from the two states (both <see cref="ExportState"/> forms): other
    /// counters, or a start override applied in only one of them. Null when <paramref name="previous"/> is not known: every list.
    /// </summary>
    internal static HashSet<int>? ListsThatDiffer(byte[]? previous, byte[] current, DocxNumberingDefinitions definitions)
    {
        if (previous is null) return null;
        (Dictionary<int, int[]> oldLists, HashSet<(int, int)> oldOverrides) = Parse(previous);
        (Dictionary<int, int[]> newLists, HashSet<(int, int)> newOverrides) = Parse(current);
        var differ = new HashSet<int>();
        foreach (KeyValuePair<int, int[]> list in newLists)
            if (!oldLists.TryGetValue(list.Key, out int[]? old) || !old.AsSpan().SequenceEqual(list.Value)) differ.Add(list.Key);
        foreach (int list in oldLists.Keys)
            if (!newLists.ContainsKey(list)) differ.Add(list);
        oldOverrides.SymmetricExceptWith(newOverrides);
        foreach ((int numId, _) in oldOverrides)
            if (definitions.AbstractIdOf(numId) is { } list) differ.Add(list);
        return differ;
    }

    /// <summary>The full state <paramref name="delta"/> (from <see cref="DeltaState"/>) makes out of <paramref name="previous"/>.</summary>
    public static byte[] ApplyDelta(byte[] previous, byte[] delta)
    {
        return ApplyDeltas(previous, [delta]);
    }

    /// <summary><see cref="ApplyDelta"/> of one delta after another: the state is read once and written once, however many there are.</summary>
    public static byte[] ApplyDeltas(byte[] previous, IEnumerable<byte[]> deltas)
    {
        (Dictionary<int, int[]> lists, HashSet<(int, int)> overrides) = Parse(previous);
        foreach (byte[] delta in deltas)
        {
            if (delta.Length == 0) continue;
            (Dictionary<int, int[]> changed, HashSet<(int, int)> added) = Parse(delta);
            foreach (KeyValuePair<int, int[]> list in changed) lists[list.Key] = list.Value;
            overrides.UnionWith(added);
        }
        return Serialize(lists, overrides);
    }

    private static (Dictionary<int, int[]> lists, HashSet<(int numId, int level)> overrides) Parse(byte[] state)
    {
        var lists = new Dictionary<int, int[]>();
        var overrides = new HashSet<(int, int)>();
        if (state.Length == 0) return (lists, overrides);
        int position = 0;
        int listCount = (int)IndexBinaryArrays.ReadVarint(state, ref position);
        for (int i = 0; i < listCount; i++)
        {
            int abstractId = Unzigzag(IndexBinaryArrays.ReadVarint(state, ref position));
            var counters = new int[MaxLevels];
            for (int level = 0; level < MaxLevels; level++) counters[level] = Unzigzag(IndexBinaryArrays.ReadVarint(state, ref position));
            lists[abstractId] = counters;
        }
        int overrideCount = (int)IndexBinaryArrays.ReadVarint(state, ref position);
        for (int i = 0; i < overrideCount; i++)
        {
            int numId = Unzigzag(IndexBinaryArrays.ReadVarint(state, ref position));
            int level = (int)IndexBinaryArrays.ReadVarint(state, ref position);
            overrides.Add((numId, level));
        }
        return (lists, overrides);
    }

    private static byte[] Serialize(Dictionary<int, int[]> lists, HashSet<(int numId, int level)> overrides)
    {
        if (lists.Count == 0 && overrides.Count == 0) return [];
        var bytes = new List<byte>();
        IndexBinaryArrays.AppendVarint(bytes, (uint)lists.Count);
        foreach (KeyValuePair<int, int[]> list in lists.OrderBy(pair => pair.Key))
        {
            IndexBinaryArrays.AppendVarint(bytes, Zigzag(list.Key));
            foreach (int counter in list.Value) IndexBinaryArrays.AppendVarint(bytes, Zigzag(counter));
        }
        IndexBinaryArrays.AppendVarint(bytes, (uint)overrides.Count);
        foreach ((int numId, int level) in overrides.OrderBy(pair => pair.numId).ThenBy(pair => pair.level))
        {
            IndexBinaryArrays.AppendVarint(bytes, Zigzag(numId));
            IndexBinaryArrays.AppendVarint(bytes, (uint)level);
        }
        return bytes.ToArray();
    }

    private static ulong Zigzag(int value) => (ulong)(uint)((value << 1) ^ (value >> 31));
    private static int Unzigzag(ulong value) => (int)((uint)value >> 1) ^ -(int)((uint)value & 1);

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

    private static int LevelInRange(int level) => Math.Max(0, Math.Min(MaxLevels - 1, level));

    /// <summary>
    /// Counts this paragraph and returns its list's counters (null when numId is not a list) without making the label: the array
    /// is the counter's own, valid until the next call. With numId and level it is all a label is made of (<see cref="LabelOf"/>).
    /// </summary>
    public int[]? Count(int numId, int level)
    {
        if (numId <= 0 || _definitions.AbstractIdOf(numId) is not { } abstractId) return null;
        level = LevelInRange(level);
        DocxNumberingDefinitions.LevelDefinition?[] levels = _definitions.LevelsOf(numId, abstractId);
        if (!_countersByAbstractId.TryGetValue(abstractId, out int[]? counters))
        {
            counters = new int[MaxLevels];
            for (int i = 0; i < MaxLevels; i++) counters[i] = (levels[i]?.Start ?? 1) - 1;
            _countersByAbstractId[abstractId] = counters;
        }
        if (_definitions.StartOverrideOf(numId, level) is { } start && _appliedStartOverrides.Add((numId, level)))
            counters[level] = start - 1;

        counters[level]++;
        for (int deeper = level + 1; deeper < MaxLevels; deeper++)
        {
            DocxNumberingDefinitions.LevelDefinition? deeperDefinition = levels[deeper];
            int? restart = deeperDefinition?.Restart;
            bool restarts = restart is null || (restart > 0 && level <= restart.Value - 1);
            if (restarts) counters[deeper] = (deeperDefinition?.Start ?? 1) - 1;
        }
        return counters;
    }
}
