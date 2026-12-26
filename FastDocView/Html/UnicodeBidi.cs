using System;
using System.Collections.Generic;

namespace FastDocView.Html;

/// <summary>A character's bidirectional class, numbered as ICU's UCharDirection.</summary>
internal enum UnicodeBidiClass : byte { L, R, EN, ES, ET, AN, CS, B, S, WS, ON, LRE, LRO, AL, RLE, RLO, PDF, NSM, BN, FSI, LRI, RLI, PDI }

/// <summary>
/// The Unicode Bidirectional Algorithm (UAX #9) as ICU's ubidi_setPara runs it with a direction given for the paragraph: the level of each character. Checked against ICU itself
/// (DocxTextDirectionTest). One pass of the text for each rule: the work is the text's length.
/// </summary>
internal static class UnicodeBidi
{
    private static readonly byte[] Latin1 = FirstClasses();
    private static byte[] FirstClasses()
    {
        var classes = new byte[0x600];      // Latin to Hebrew: asked without a search
        for (int c = 0; c < classes.Length; c++) classes[c] = (byte)Find(c);
        return classes;
    }

    public static UnicodeBidiClass ClassOf(int character) => character < Latin1.Length ? (UnicodeBidiClass)Latin1[character] : Find(character);

    private static UnicodeBidiClass Find(int character)
    {
        int[] ranges = UnicodeBidiData.Ranges;
        int at = Array.BinarySearch(ranges, character * 32 + 31);
        return (UnicodeBidiClass)(ranges[~at - 1] & 31);
    }

    /// <summary>The class of the character that begins at <paramref name="at"/>; the second unit of a pair is <see cref="UnicodeBidiClass.BN"/>, which goes with what is before it.</summary>
    public static UnicodeBidiClass ClassAt(ReadOnlySpan<char> text, int at)
    {
        char c = text[at];
        if (!char.IsSurrogate(c)) return ClassOf(c);
        if (char.IsHighSurrogate(c)) return at + 1 < text.Length && char.IsLowSurrogate(text[at + 1]) ? ClassOf(char.ConvertToUtf32(c, text[at + 1])) : ClassOf(c);
        return at > 0 && char.IsHighSurrogate(text[at - 1]) ? UnicodeBidiClass.BN : ClassOf(c);
    }

    /// <summary>The bracket that closes this one, or that this one closes; 0: no bracket. U+2329 and U+232A are those of U+3008 and U+3009 (UAX #9 BD16).</summary>
    private static char BracketOf(char c, out bool opens)
    {
        opens = false;
        if (c is not ('(' or ')' or '[' or ']' or '{' or '}') && c < '\u0F3A') return '\0';
        int at = UnicodeBidiData.Brackets.IndexOf(c);
        if (at < 0) return '\0';
        opens = (at & 1) == 0;
        return Canonical(UnicodeBidiData.Brackets[at ^ 1]);
    }
    private static char Canonical(char bracket) => bracket switch { '\u2329' => '\u3008', '\u232A' => '\u3009', _ => bracket };
    public static bool IsBracket(char c) => BracketOf(c, out _) != '\0';

    /// <summary>The level of each unit of the text; a paragraph separator in it (a line break) ends a paragraph, each has the direction given.</summary>
    public static byte[] Levels(ReadOnlySpan<char> text, bool isRightToLeft)
    {
        var levels = new byte[text.Length];
        byte paragraph = isRightToLeft ? (byte)1 : (byte)0;
        var classes = new UnicodeBidiClass[text.Length];
        bool isPlain = !isRightToLeft;      // all left to right: nothing to decide
        for (int i = 0; i < text.Length; i++)
        {
            classes[i] = ClassAt(text, i);
            isPlain &= classes[i] is not (UnicodeBidiClass.R or UnicodeBidiClass.AL or UnicodeBidiClass.AN) && !IsExplicit(classes[i]);
        }
        if (isPlain) return levels;
        for (int start = 0; start < text.Length;)
        {
            int end = start;
            while (end < text.Length && classes[end] != UnicodeBidiClass.B) end++;
            Paragraph(text, classes, levels, start, end, paragraph);
            if (end < text.Length) levels[end] = paragraph;
            start = end + 1;
        }
        return levels;
    }

    /// <summary>A mark that opens or closes an embedding, an override or an isolate.</summary>
    public static bool IsExplicit(UnicodeBidiClass kind) => kind is UnicodeBidiClass.LRE or UnicodeBidiClass.LRO or UnicodeBidiClass.RLE or UnicodeBidiClass.RLO or UnicodeBidiClass.PDF or >= UnicodeBidiClass.FSI;
    private static bool IsInitiator(UnicodeBidiClass kind) => kind is UnicodeBidiClass.LRI or UnicodeBidiClass.RLI or UnicodeBidiClass.FSI;
    /// <summary>What X9 takes out of the text the rules see.</summary>
    public static bool IsTakenOut(UnicodeBidiClass kind) => kind is UnicodeBidiClass.BN or UnicodeBidiClass.LRE or UnicodeBidiClass.LRO or UnicodeBidiClass.RLE or UnicodeBidiClass.RLO or UnicodeBidiClass.PDF;

    private static void Paragraph(ReadOnlySpan<char> text, UnicodeBidiClass[] original, byte[] levels, int start, int end, byte paragraph)
    {
        if (start == end) return;
        var classes = new UnicodeBidiClass[end - start];
        Array.Copy(original, start, classes, 0, classes.Length);
        bool isExplicit = false;
        for (int i = 0; i < classes.Length && !isExplicit; i++) isExplicit = IsExplicit(classes[i]);
        var places = new List<int>(classes.Length);
        if (!isExplicit)
        {
            for (int i = 0; i < classes.Length; i++) if (classes[i] != UnicodeBidiClass.BN) places.Add(i);
            Sequence(text.Slice(start), classes, levels, start, places, paragraph, paragraph, paragraph);
        }
        else Explicit(text.Slice(start), classes, levels, start, paragraph);
        // what X9 took out has the level before it
        for (int i = start; i < end; i++) if (IsTakenOut(original[i])) levels[i] = i > start ? levels[i - 1] : paragraph;
        // L1: tabs, and the spaces before them and at the end
        bool isAtEnd = true;
        for (int i = end - 1; i >= start; i--)
        {
            isAtEnd = original[i] == UnicodeBidiClass.S || isAtEnd && (original[i] is UnicodeBidiClass.WS or >= UnicodeBidiClass.FSI || IsTakenOut(original[i]) && !(i > 0 && char.IsLowSurrogate(text[i])));
            if (isAtEnd) levels[i] = paragraph;
        }
    }

    /// <summary>X1-X8 and X10: the embeddings, and each isolating run sequence decided on its own.</summary>
    private static void Explicit(ReadOnlySpan<char> text, UnicodeBidiClass[] classes, byte[] levels, int start, byte paragraph)
    {
        const int MaxDepth = 125;
        var original = (UnicodeBidiClass[])classes.Clone();
        var closes = new int[classes.Length];      // an initiator's PDI, or the end (BD9)
        var opened = new Stack<int>();
        var opens = new int[classes.Length];
        for (int i = 0; i < classes.Length; i++)
        {
            closes[i] = classes.Length;
            opens[i] = -1;
            if (IsInitiator(classes[i])) opened.Push(i);
            else if (classes[i] == UnicodeBidiClass.PDI && opened.Count > 0) { opens[i] = opened.Pop(); closes[opens[i]] = i; }
        }
        var status = new Stack<(byte Level, UnicodeBidiClass Override, bool IsIsolate)>();
        status.Push((paragraph, UnicodeBidiClass.ON, false));
        int overflowIsolates = 0, overflowEmbeddings = 0, validIsolates = 0;
        for (int i = 0; i < classes.Length; i++)
        {
            UnicodeBidiClass kind = original[i];
            (byte level, UnicodeBidiClass forced, bool _) = status.Peek();
            switch (kind)
            {
                case UnicodeBidiClass.RLE or UnicodeBidiClass.LRE or UnicodeBidiClass.RLO or UnicodeBidiClass.LRO:
                {
                    levels[start + i] = level;
                    int next = kind is UnicodeBidiClass.RLE or UnicodeBidiClass.RLO ? level + 1 | 1 : level + 2 & ~1;
                    if (next <= MaxDepth && overflowIsolates == 0 && overflowEmbeddings == 0)
                        status.Push(((byte)next, kind == UnicodeBidiClass.RLO ? UnicodeBidiClass.R : kind == UnicodeBidiClass.LRO ? UnicodeBidiClass.L : UnicodeBidiClass.ON, false));
                    else if (overflowIsolates == 0) overflowEmbeddings++;
                    break;
                }
                case UnicodeBidiClass.RLI or UnicodeBidiClass.LRI or UnicodeBidiClass.FSI:
                {
                    levels[start + i] = level;
                    if (forced != UnicodeBidiClass.ON) classes[i] = forced;
                    bool isRightToLeft = kind == UnicodeBidiClass.RLI || kind == UnicodeBidiClass.FSI && FirstIsRightToLeft(original, closes, i + 1, closes[i]);
                    int next = isRightToLeft ? level + 1 | 1 : level + 2 & ~1;
                    if (next <= MaxDepth && overflowIsolates == 0 && overflowEmbeddings == 0) { validIsolates++; status.Push(((byte)next, UnicodeBidiClass.ON, true)); }
                    else overflowIsolates++;
                    break;
                }
                case UnicodeBidiClass.PDI:
                    if (overflowIsolates > 0) overflowIsolates--;
                    else if (validIsolates > 0)
                    {
                        overflowEmbeddings = 0;
                        while (!status.Peek().IsIsolate) status.Pop();
                        status.Pop();
                        validIsolates--;
                    }
                    levels[start + i] = status.Peek().Level;
                    if (status.Peek().Override != UnicodeBidiClass.ON) classes[i] = status.Peek().Override;
                    break;
                case UnicodeBidiClass.PDF:
                    if (overflowIsolates > 0) { }
                    else if (overflowEmbeddings > 0) overflowEmbeddings--;
                    else if (!status.Peek().IsIsolate && status.Count > 1) status.Pop();
                    levels[start + i] = level;
                    break;
                case UnicodeBidiClass.BN: levels[start + i] = level; break;
                default:
                    levels[start + i] = level;
                    if (forced != UnicodeBidiClass.ON) classes[i] = forced;
                    break;
            }
        }
        var seen = new List<int>();
        for (int i = 0; i < classes.Length; i++) if (!IsTakenOut(original[i])) seen.Add(i);
        var embedded = new byte[classes.Length];
        Array.Copy(levels, start, embedded, 0, embedded.Length);
        // the level runs, each by the index in seen it starts at
        var runEnds = new Dictionary<int, int>();
        var indexOf = new Dictionary<int, int>();
        for (int at = 0; at < seen.Count;)
        {
            int to = at + 1;
            while (to < seen.Count && embedded[seen[to]] == embedded[seen[at]]) to++;
            runEnds[at] = to;
            at = to;
        }
        for (int at = 0; at < seen.Count; at++) if (original[seen[at]] == UnicodeBidiClass.PDI) indexOf[seen[at]] = at;
        foreach (int first in new List<int>(runEnds.Keys))
        {
            if (original[seen[first]] == UnicodeBidiClass.PDI && opens[seen[first]] >= 0) continue;      // goes on a run before
            var places = new List<int>();
            int run = first, to;
            while (true)
            {
                to = runEnds[run];
                for (int at = run; at < to; at++) places.Add(seen[at]);
                int last = seen[to - 1];
                if (!IsInitiator(original[last]) || closes[last] >= classes.Length || !indexOf.TryGetValue(closes[last], out int next) || !runEnds.ContainsKey(next)) break;
                run = next;
            }
            byte own = embedded[places[0]], before = first > 0 ? embedded[seen[first - 1]] : paragraph;
            bool isOpen = IsInitiator(original[places[places.Count - 1]]);
            byte after = !isOpen && to < seen.Count ? embedded[seen[to]] : paragraph;
            Sequence(text, classes, levels, start, places, own, Math.Max(own, before), Math.Max(own, after));
        }
    }

    /// <summary>P2, P3 between an FSI and its PDI.</summary>
    private static bool FirstIsRightToLeft(UnicodeBidiClass[] classes, int[] closes, int from, int to)
    {
        for (int i = from; i < to; i++)
        {
            if (classes[i] is UnicodeBidiClass.R or UnicodeBidiClass.AL) return true;
            if (classes[i] == UnicodeBidiClass.L) return false;
            if (IsInitiator(classes[i])) i = closes[i];
        }
        return false;
    }

    /// <summary>W1-W7, N0-N2, I1 and I2 over one sequence of the text at one level; <paramref name="before"/>, <paramref name="after"/>: the levels sos and eos are of.</summary>
    private static void Sequence(ReadOnlySpan<char> text, UnicodeBidiClass[] classes, byte[] levels, int start, List<int> places, byte level, byte before, byte after)
    {
        int count = places.Count;
        if (count == 0) return;
        UnicodeBidiClass sos = (before & 1) != 0 ? UnicodeBidiClass.R : UnicodeBidiClass.L, eos = (after & 1) != 0 ? UnicodeBidiClass.R : UnicodeBidiClass.L;
        UnicodeBidiClass embedding = (level & 1) != 0 ? UnicodeBidiClass.R : UnicodeBidiClass.L;
        var kinds = new UnicodeBidiClass[count];
        bool hasBrackets = false;
        // W1-W3
        UnicodeBidiClass previous = sos, strong = sos;
        for (int i = 0; i < count; i++)
        {
            UnicodeBidiClass kind = classes[places[i]];
            if (kind == UnicodeBidiClass.NSM) kind = previous is UnicodeBidiClass.LRI or UnicodeBidiClass.RLI or UnicodeBidiClass.FSI or UnicodeBidiClass.PDI ? UnicodeBidiClass.ON : previous;
            previous = kind;
            if (kind is UnicodeBidiClass.L or UnicodeBidiClass.R or UnicodeBidiClass.AL) strong = kind;
            else if (kind == UnicodeBidiClass.EN && strong == UnicodeBidiClass.AL) kind = UnicodeBidiClass.AN;
            hasBrackets |= kind == UnicodeBidiClass.ON;
            kinds[i] = kind;
        }
        // (AL is looked back for by W2 alone; a mark after digits W2 changed is changed with them, as strong is still AL there)
        for (int i = 0; i < count; i++) if (kinds[i] == UnicodeBidiClass.AL) kinds[i] = UnicodeBidiClass.R;
        // W4
        for (int i = 1; i < count - 1; i++)
            if (kinds[i] is UnicodeBidiClass.ES or UnicodeBidiClass.CS && kinds[i - 1] == kinds[i + 1]
                && (kinds[i - 1] == UnicodeBidiClass.EN || kinds[i - 1] == UnicodeBidiClass.AN && kinds[i] == UnicodeBidiClass.CS)) kinds[i] = kinds[i - 1];
        // W5, W6
        for (int i = 0; i < count; i++)
        {
            if (kinds[i] == UnicodeBidiClass.ET)
            {
                int to = i;
                while (to < count && kinds[to] == UnicodeBidiClass.ET) to++;
                UnicodeBidiClass with = i > 0 && kinds[i - 1] == UnicodeBidiClass.EN || to < count && kinds[to] == UnicodeBidiClass.EN ? UnicodeBidiClass.EN : UnicodeBidiClass.ON;
                for (; i < to; i++) kinds[i] = with;
                i--;
            }
            else if (kinds[i] is UnicodeBidiClass.ES or UnicodeBidiClass.CS) kinds[i] = UnicodeBidiClass.ON;
        }
        // W7
        strong = sos;
        for (int i = 0; i < count; i++)
            if (kinds[i] is UnicodeBidiClass.L or UnicodeBidiClass.R) strong = kinds[i];
            else if (kinds[i] == UnicodeBidiClass.EN && strong == UnicodeBidiClass.L) kinds[i] = UnicodeBidiClass.L;
        if (hasBrackets) Brackets(text, classes, places, kinds, sos, embedding);
        // N1, N2
        UnicodeBidiClass side = sos;
        for (int i = 0; i < count; i++)
        {
            if (!IsNeutral(kinds[i])) { side = SideOf(kinds[i]); continue; }
            int to = i;
            while (to < count && IsNeutral(kinds[to])) to++;
            UnicodeBidiClass next = to < count ? SideOf(kinds[to]) : eos, with = side == next ? side : embedding;
            for (; i < to; i++) kinds[i] = with;
            i--;
        }
        for (int i = 0; i < count; i++)
            levels[start + places[i]] = (byte)(level + ((level & 1) == 0 ? kinds[i] switch { UnicodeBidiClass.R => 1, UnicodeBidiClass.L => 0, _ => 2 } : kinds[i] == UnicodeBidiClass.R ? 0 : 1));
    }

    private static bool IsNeutral(UnicodeBidiClass kind) => kind is UnicodeBidiClass.B or UnicodeBidiClass.S or UnicodeBidiClass.WS or UnicodeBidiClass.ON or >= UnicodeBidiClass.FSI;
    private static UnicodeBidiClass SideOf(UnicodeBidiClass kind) => kind == UnicodeBidiClass.L ? kind : UnicodeBidiClass.R;      // digits count as right to left

    /// <summary>N0: a pair of brackets has one direction: the text's around it when that stands in it, else that of the other letters in it, when what is before it has it too.</summary>
    private static void Brackets(ReadOnlySpan<char> text, UnicodeBidiClass[] classes, List<int> places, UnicodeBidiClass[] kinds, UnicodeBidiClass sos, UnicodeBidiClass embedding)
    {
        var pairs = new List<(int Open, int Close)>();
        var opened = new List<(char Closing, int At)>();
        for (int i = 0; i < kinds.Length; i++)
        {
            if (kinds[i] != UnicodeBidiClass.ON) continue;
            char c = text[places[i]], other = BracketOf(c, out bool opens);
            if (other == '\0') continue;
            if (opens) { opened.Add((other, i)); continue; }
            char closing = Canonical(c);
            for (int k = opened.Count - 1; k >= 0; k--)
                if (opened[k].Closing == closing) { pairs.Add((opened[k].At, i)); opened.RemoveRange(k, opened.Count - k); break; }
        }
        if (pairs.Count == 0) return;
        pairs.Sort((a, b) => a.Open.CompareTo(b.Open));
        // how many letters of each side stand before each place (digits count as right to left)
        var sides = new int[kinds.Length + 1];
        var others = new int[kinds.Length + 1];
        for (int i = 0; i < kinds.Length; i++)
        {
            bool isLetter = !IsNeutral(kinds[i]);
            sides[i + 1] = sides[i] + (isLetter && SideOf(kinds[i]) == embedding ? 1 : 0);
            others[i + 1] = others[i] + (isLetter && SideOf(kinds[i]) != embedding ? 1 : 0);
        }
        UnicodeBidiClass before = sos;
        int read = 0;
        foreach ((int open, int close) in pairs)
        {
            for (; read < open; read++) if (!IsNeutral(kinds[read])) before = SideOf(kinds[read]);
            UnicodeBidiClass with;
            if (sides[close] > sides[open]) with = embedding;
            else if (others[close] > others[open]) with = before != embedding ? before : embedding;
            else continue;
            foreach (int bracket in new[] { open, close })
            {
                kinds[bracket] = with;
                for (int mark = bracket + 1; mark < kinds.Length && classes[places[mark]] == UnicodeBidiClass.NSM; mark++) kinds[mark] = with;
            }
        }
    }
}
