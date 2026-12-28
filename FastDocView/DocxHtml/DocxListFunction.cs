namespace FastDocView.DocxHtml;

/// <summary>
/// What a run of paragraphs does to one list's nine counters, whatever they were: a level gets a number, or a number is added to it.
/// Those two are closed under "one after the other", so a run of any length is nine numbers and a bit each (<see cref="Then"/>).
/// </summary>
internal sealed class DocxListStep
{
    public static readonly DocxListStep None = new(0, []);

    private readonly int _set;          // bit k: level k gets its value, whatever it was; else its value is added
    private readonly int[] _values;     // by level, up to the last that is not 0

    private DocxListStep(int set, int[] values) { _set = set; _values = values; }

    private int ValueOf(int level) => level < _values.Length ? _values[level] : 0;

    public void ApplyTo(int[] counters)
    {
        for (int level = 0; level < DocxListCounter.MaxLevels; level++)
            counters[level] = (_set & (1 << level)) != 0 ? ValueOf(level) : counters[level] + ValueOf(level);
    }

    /// <summary>The levels (a bit each) this step gives a number of its own, whatever they were before.</summary>
    public int SetLevels => _set;

    /// <summary>The levels (a bit each) this step and <paramref name="other"/> leave with another number, from counters that were alike.</summary>
    public int LevelsApart(DocxListStep other)
    {
        int apart = _set ^ other._set;
        for (int level = 0; level < DocxListCounter.MaxLevels; level++)
            if (ValueOf(level) != other.ValueOf(level)) apart |= 1 << level;
        return apart;
    }

    /// <summary>This step, then <paramref name="next"/>, as one.</summary>
    public DocxListStep Then(DocxListStep next)
    {
        if (ReferenceEquals(this, None)) return next;
        if (ReferenceEquals(next, None)) return this;
        var both = new Builder();
        both.Then(this);
        both.Then(next);
        return both.Take();
    }

    internal void AppendTo(List<byte> bytes)
    {
        IndexBinaryArrays.AppendVarint(bytes, (uint)_set);
        DocxListRun.AppendVector(bytes, _values);
    }

    internal static DocxListStep Read(byte[] bytes, ref int position)
    {
        int set = (int)IndexBinaryArrays.ReadVarint(bytes, ref position);
        int[] values = DocxListRun.ReadVector(bytes, ref position);
        return set == 0 && values.Length == 0 ? None : new DocxListStep(set, values);
    }

    /// <summary>A step under construction, changed in place.</summary>
    internal sealed class Builder
    {
        private int _set;
        private readonly int[] _values = new int[DocxListCounter.MaxLevels];

        public void AddOne(int level) => _values[level]++;

        public void Set(int level, int value) { _set |= 1 << level; _values[level] = value; }

        public void Then(DocxListStep next)
        {
            for (int level = 0; level < _values.Length; level++)
                if ((next._set & (1 << level)) != 0) Set(level, next.ValueOf(level)); else _values[level] += next.ValueOf(level);
        }

        /// <summary>The step made so far; the builder starts anew.</summary>
        public DocxListStep Take()
        {
            DocxListStep made = _set == 0 && _values.All(value => value == 0) ? None : new DocxListStep(_set, DocxListRun.Trimmed(_values));
            _set = 0;
            Array.Clear(_values, 0, _values.Length);
            return made;
        }
    }
}

/// <summary>
/// What a run of paragraphs does to one list (a w:abstractNum) of the document: THE definition, and its law.
/// <para><b>One paragraph</b> (<see cref="DocxListCounter.Count"/>) at a level of a num of the list: (1) a list no paragraph used before starts at that
/// num's w:start values, less one; (2) the num's w:startOverride for the level, when no paragraph used it before, sets the level to it, less one; (3) the
/// level gets one more; (4) the deeper levels its w:lvlRestart rule restarts are set to their w:start, less one. (3) and (4) are a
/// <see cref="DocxListStep"/> of the paragraph alone. (1) and (2) depend on what came before the run in two yes-or-no questions only:
/// was the list used, was this override used.</para>
/// <para><b>A run</b> therefore is: <see cref="Starts"/>, for the first question; <see cref="First"/>, the step up to the first use of an override in the run;
/// and for every override used in it, at its first use there, the value it sets if it was not used before, and the step from there to the next such place
/// (<see cref="Overrides"/>). A later use of the same override in the run is an ordinary paragraph: the run itself used it before.</para>
/// <para><b>The law</b> (<see cref="Then"/>): F, then G, is F's starts (G's are never needed: F used the list), F's steps, then G's, where an override of G
/// that F uses too sets nothing and its step joins the one before. So (F then G) then H = F then (G then H) = the count of all their paragraphs one after
/// the other, from any state. Proved by DocxListFunctionTest against <see cref="DocxListCounter"/>.</para>
/// <para>Cost: <see cref="Then"/> and <see cref="Resolve"/> follow the overrides used in the run, never the w:nums the document defines or uses elsewhere.
/// Once the questions are answered (<see cref="Resolve"/>) a run is one step, and composing two is nine additions
/// (<see cref="Docx.DocxListSpans"/>).</para>
/// LibreOffice keeps a number per node and counts later siblings on from the last valid one (sw/source/core/SwNumberTree/SwNumberTree.cxx
/// SwNumberTreeNode::ValidateHierarchical): work that follows the items after the change; here it follows the change.
/// </summary>
internal sealed class DocxListFunction(int listId, int[] starts, DocxListStep first, DocxListFunction.Override[] overrides)
{
    /// <summary>A start override at its first use in the run: what it sets its level to, and the step from there on.</summary>
    internal readonly record struct Override(int NumId, int Level, int Value, DocxListStep After);

    /// <summary>The w:abstractNum (after w:numStyleLink) whose counters these are.</summary>
    public int ListId { get; } = listId;
    /// <summary>The counters the run starts from when nothing before it used the list.</summary>
    public int[] Starts { get; } = starts;
    public DocxListStep First { get; } = first;
    /// <summary>In the order of their first use.</summary>
    public Override[] Overrides { get; } = overrides;

    /// <summary>This run, then <paramref name="next"/> (of the same list), as one.</summary>
    public DocxListFunction Then(DocxListFunction next)
    {
        var used = new HashSet<(int, int)>(Overrides.Select(o => (o.NumId, o.Level)));
        DocxListStep first = First;
        var overrides = new List<Override>(Overrides);
        void Join(DocxListStep step)
        {
            if (overrides.Count == 0) first = first.Then(step);
            else
            {
                Override last = overrides[overrides.Count - 1];
                overrides[overrides.Count - 1] = last with { After = last.After.Then(step) };
            }
        }
        Join(next.First);
        foreach (Override o in next.Overrides)
            if (used.Contains((o.NumId, o.Level))) Join(o.After); else overrides.Add(o);
        return new DocxListFunction(ListId, Starts, first, overrides.ToArray());
    }

    /// <summary>The run as one step, for a place where <paramref name="isUsedBefore"/> tells which overrides (numId, level) were used before it.</summary>
    public DocxListStep Resolve(Func<int, int, bool> isUsedBefore)
    {
        if (Overrides.Length == 0) return First;
        var step = new DocxListStep.Builder();
        step.Then(First);
        foreach (Override o in Overrides)
        {
            if (!isUsedBefore(o.NumId, o.Level)) step.Set(o.Level, o.Value);
            step.Then(o.After);
        }
        return step.Take();
    }
}

/// <summary>
/// The <see cref="DocxListFunction"/> of every list a run of paragraphs uses, as bytes: what the index keeps per span. The same functions are always the
/// same bytes (lists by id, overrides in order of use, varints).
/// </summary>
internal static class DocxListRun
{
    /// <summary>The run that uses no list.</summary>
    public static readonly byte[] Empty = [];

    /// <summary>Run <paramref name="first"/>, then run <paramref name="next"/>: <see cref="DocxListFunction.Then"/> per list.</summary>
    public static byte[] Compose(byte[] first, byte[] next)
    {
        if (first.Length == 0) return next;
        if (next.Length == 0) return first;
        var lists = new SortedDictionary<int, DocxListFunction>();
        foreach (DocxListFunction list in Read(first)) lists[list.ListId] = list;
        foreach (DocxListFunction list in Read(next)) lists[list.ListId] = lists.TryGetValue(list.ListId, out DocxListFunction? before) ? before.Then(list) : list;
        return Write(lists.Values);
    }

    public static byte[] Write(IReadOnlyCollection<DocxListFunction> lists)
    {
        if (lists.Count == 0) return Empty;
        var bytes = new List<byte>();
        IndexBinaryArrays.AppendVarint(bytes, (uint)lists.Count);
        foreach (DocxListFunction list in lists)
        {
            IndexBinaryArrays.AppendVarint(bytes, Zigzag(list.ListId));
            AppendVector(bytes, Trimmed(list.Starts));
            list.First.AppendTo(bytes);
            IndexBinaryArrays.AppendVarint(bytes, (uint)list.Overrides.Length);
            foreach (DocxListFunction.Override o in list.Overrides)
            {
                IndexBinaryArrays.AppendVarint(bytes, Zigzag(o.NumId));
                IndexBinaryArrays.AppendVarint(bytes, (uint)o.Level);
                IndexBinaryArrays.AppendVarint(bytes, Zigzag(o.Value));
                o.After.AppendTo(bytes);
            }
        }
        return bytes.ToArray();
    }

    public static DocxListFunction[] Read(byte[] run)
    {
        if (run.Length == 0) return [];
        int position = 0;
        var lists = new DocxListFunction[(int)IndexBinaryArrays.ReadVarint(run, ref position)];
        for (int i = 0; i < lists.Length; i++)
        {
            int listId = Unzigzag(IndexBinaryArrays.ReadVarint(run, ref position));
            int[] starts = ReadVector(run, ref position);
            Array.Resize(ref starts, DocxListCounter.MaxLevels);
            DocxListStep first = DocxListStep.Read(run, ref position);
            var overrides = new DocxListFunction.Override[(int)IndexBinaryArrays.ReadVarint(run, ref position)];
            for (int k = 0; k < overrides.Length; k++)
            {
                int numId = Unzigzag(IndexBinaryArrays.ReadVarint(run, ref position)), level = (int)IndexBinaryArrays.ReadVarint(run, ref position);
                int value = Unzigzag(IndexBinaryArrays.ReadVarint(run, ref position));
                overrides[k] = new DocxListFunction.Override(numId, level, value, DocxListStep.Read(run, ref position));
            }
            lists[i] = new DocxListFunction(listId, starts, first, overrides);
        }
        return lists;
    }

    /// <summary>
    /// What two versions of the same paragraphs leave otherwise in one list, from counters that were alike before them.
    /// </summary>
    /// <param name="Levels">The levels (a bit each) that may count otherwise after them.</param>
    /// <param name="IsUntilSet">Both versions use the same start overrides: a level counts alike again once something after them gives it a number of its own.
    /// Else an override used in one version only sets its level later in the other, so nothing after them is known to count alike.</param>
    /// <param name="NeedsUseBefore">Only so when something before them used the list: else the first paragraph of each version starts it, at its own num's numbers.</param>
    internal readonly record struct Difference(int ListId, int Levels, bool IsUntilSet, bool NeedsUseBefore);

    /// <summary>The levels (a bit each) of list <paramref name="listId"/> the items of a run give a number of their own: the deeper ones they restart
    /// (not what a start override sets at its first use). Null: the run does not use the list.</summary>
    public static int? LevelsRestarted(byte[] run, int listId)
    {
        if (Array.Find(Read(run), one => one.ListId == listId) is not { } list) return null;
        int levels = list.First.SetLevels;
        foreach (DocxListFunction.Override used in list.Overrides) levels |= used.After.SetLevels;
        return levels;
    }

    /// <summary>Every level.</summary>
    internal const int AllLevels = (1 << DocxListCounter.MaxLevels) - 1;

    /// <summary>The lists that count otherwise after a run became another: usually none or one. The work follows the lists and overrides the two runs use.</summary>
    public static List<Difference> Differences(byte[] before, byte[] after)
    {
        var differences = new List<Difference>();
        if (before.AsSpan().SequenceEqual(after)) return differences;
        DocxListFunction[] was = Read(before), now = Read(after);
        for (int i = 0, j = 0; i < was.Length || j < now.Length;)
        {
            // both by list id, ascending
            DocxListFunction? one = i < was.Length && (j >= now.Length || was[i].ListId <= now[j].ListId) ? was[i] : null;
            DocxListFunction? other = j < now.Length && (i >= was.Length || now[j].ListId <= was[i].ListId) ? now[j] : null;
            if (one is not null) i++;
            if (other is not null) j++;
            if (LevelsApart(one, other) is not { } levels) differences.Add(new Difference((one ?? other)!.ListId, AllLevels, false, false));
            else if (one is null || other is null || !one.Starts.AsSpan().SequenceEqual(other.Starts)) differences.Add(new Difference((one ?? other)!.ListId, levels, true, true));
            else if (levels != 0) differences.Add(new Difference(one.ListId, levels, true, false));
        }
        return differences;
    }

    /// <summary>The levels two functions of one list (null: the paragraphs do not use it) leave otherwise; null when they do not use the same overrides.</summary>
    private static int? LevelsApart(DocxListFunction? one, DocxListFunction? other)
    {
        DocxListFunction.Override[] was = one?.Overrides ?? [], now = other?.Overrides ?? [];
        if (was.Length != now.Length) return null;
        int apart = 0;
        void Then(DocxListStep a, DocxListStep b) => apart = apart & ~(a.SetLevels & b.SetLevels) | a.LevelsApart(b);
        Then(one?.First ?? DocxListStep.None, other?.First ?? DocxListStep.None);
        for (int i = 0; i < was.Length; i++)
        {
            if (was[i].NumId != now[i].NumId || was[i].Level != now[i].Level) return null;
            if (was[i].Value != now[i].Value) apart |= 1 << was[i].Level;
            Then(was[i].After, now[i].After);
        }
        return apart;
    }

    /// <summary>The values up to the last that is not 0.</summary>
    internal static int[] Trimmed(int[] values)
    {
        int used = values.Length;
        while (used > 0 && values[used - 1] == 0) used--;
        return used == 0 ? [] : values.AsSpan(0, used).ToArray();
    }

    internal static void AppendVector(List<byte> bytes, int[] values)
    {
        IndexBinaryArrays.AppendVarint(bytes, (uint)values.Length);
        foreach (int value in values) IndexBinaryArrays.AppendVarint(bytes, Zigzag(value));
    }

    internal static int[] ReadVector(byte[] bytes, ref int position)
    {
        int count = (int)IndexBinaryArrays.ReadVarint(bytes, ref position);
        if (count == 0) return [];
        if (count > DocxListCounter.MaxLevels) throw new InvalidDataException("Word index: more list levels than there are.");
        var values = new int[count];
        for (int i = 0; i < count; i++) values[i] = Unzigzag(IndexBinaryArrays.ReadVarint(bytes, ref position));
        return values;
    }

    private static ulong Zigzag(int value) => (uint)((value << 1) ^ (value >> 31));
    private static int Unzigzag(ulong value) => (int)((uint)value >> 1) ^ -(int)((uint)value & 1);

    /// <summary>Makes a run's functions from its list paragraphs, in order (the definition at <see cref="DocxListFunction"/>).</summary>
    internal sealed class Builder(DocxNumberingDefinitions definitions)
    {
        private sealed class Making(int[] starts)
        {
            public readonly int[] Starts = starts;
            public readonly DocxListStep.Builder Step = new();
            public DocxListStep First = DocxListStep.None;
            public readonly List<DocxListFunction.Override> Overrides = [];
            public readonly HashSet<(int, int)> Used = [];

            public void EndStep()
            {
                DocxListStep step = Step.Take();
                if (Overrides.Count == 0) First = step;
                else Overrides[Overrides.Count - 1] = Overrides[Overrides.Count - 1] with { After = step };
            }
        }

        private readonly SortedDictionary<int, Making> _lists = new();

        /// <summary>One paragraph, as <see cref="DocxListCounter.Count"/> counts it.</summary>
        public void Count(int numId, int level)
        {
            if (numId <= 0 || definitions.AbstractIdOf(numId) is not { } listId) return;
            level = DocxListCounter.LevelInRange(level);
            DocxNumberingDefinitions.LevelDefinition?[] levels = definitions.LevelsOf(numId, listId);
            if (!_lists.TryGetValue(listId, out Making? list)) _lists[listId] = list = new Making(DocxListCounter.StartsOf(levels));
            if (definitions.StartOverrideOf(numId, level) is { } start && list.Used.Add((numId, level)))
            {
                list.EndStep();
                list.Overrides.Add(new DocxListFunction.Override(numId, level, start - 1, DocxListStep.None));
            }
            list.Step.AddOne(level);
            for (int deeper = level + 1; deeper < DocxListCounter.MaxLevels; deeper++)
                if (DocxListCounter.Restarts(levels[deeper], level)) list.Step.Set(deeper, DocxListCounter.BeforeStart(levels[deeper]));
        }

        public byte[] ToRun()
        {
            var lists = new List<DocxListFunction>(_lists.Count);
            foreach (KeyValuePair<int, Making> pair in _lists)
            {
                pair.Value.EndStep();
                lists.Add(new DocxListFunction(pair.Key, pair.Value.Starts, pair.Value.First, pair.Value.Overrides.ToArray()));
            }
            _lists.Clear();
            return Write(lists);
        }
    }
}

/// <summary>What stands before the paragraphs a <see cref="DocxListCounter"/> counts, asked list by list as it meets them.</summary>
internal interface IDocxListStart
{
    /// <summary>The list's counters there (an array of the caller's own), or null when nothing before used the list.</summary>
    int[]? CountersOf(int listId);

    /// <summary>Whether a paragraph before used this start override.</summary>
    bool IsUsed(int numId, int level);
}

/// <summary>What stands before the paragraphs after a run: what stood before it, then the run.</summary>
internal sealed class DocxListStartAfter(IDocxListStart before, byte[] run) : IDocxListStart
{
    private readonly DocxListFunction[] _lists = DocxListRun.Read(run);

    public int[]? CountersOf(int listId)
    {
        int[]? counters = before.CountersOf(listId);
        if (Array.Find(_lists, list => list.ListId == listId) is not { } passed) return counters;
        counters ??= (int[])passed.Starts.Clone();
        passed.Resolve(before.IsUsed).ApplyTo(counters);
        return counters;
    }

    public bool IsUsed(int numId, int level) => Array.Exists(_lists, list => Array.Exists(list.Overrides, used => used.NumId == numId && used.Level == level)) || before.IsUsed(numId, level);
}
