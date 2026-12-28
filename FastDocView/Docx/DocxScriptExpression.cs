using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A regular expression as the page writes it (JavaScript's, with VS Code's flags "gu" and with the case aside "i": textModelSearch.ts
/// parseSearchRequest), rewritten for .NET's own engine so both find the same. Everything reads as in VS Code but the words:
/// <c>\w</c> is a letter, vowel point, digit or connector of any script, and <c>\b</c> parts words as LibreOffice's search does
/// (i18npool/source/search/textsearch.cxx TextSearch::RESrchPrepare: ICU with UREGEX_UWORD; ICU rematch.cpp
/// RegexMatcher::isUWordBoundary over brkitr/rules/word.txt): an abbreviation such as ayin-quote-alef is one word. JavaScript's own count
/// no Hebrew letter as a word's. The page's own route (vsCodeFind.ts) reads the words by the very same rule.
/// Expressions the two engines cannot be made to read alike are refused (<see cref="NotSupportedException"/>): the page searches those.
/// </summary>
internal sealed class DocxScriptExpression
{
    // ── the words (word.txt; Unicode's WordBreakProperty) ──
    /// <summary>
    /// The first plane's letters and marks that are in Unicode 17 and not in .NET 10's tables, written out here and in the page's vsCodeFindWords.ts, so that no
    /// word depends on whose table is newer (the page's comes with its browser). Newer ones to come are not in a word here.
    /// </summary>
    private const string NewLetters = @"\u088F\u0C5C\u0CDC\uA7CE\uA7CF\uA7D2\uA7D4\uA7F1", NewMarks = @"\u1ACF-\u1ADD\u1AE0-\u1AEB";
    internal static bool IsNewLetterOrMark(char c) => c >= '\u088F' && c is '\u088F' or '\u0C5C' or '\u0CDC' or '\uA7CE' or '\uA7CF' or '\uA7D2' or '\uA7D4' or '\uA7F1' or (>= '\u1ACF' and <= '\u1ADD') or (>= '\u1AE0' and <= '\u1AEB');
    private const string Letter = NewLetters + @"\p{L}\p{Nl}\u00B8\u02C2-\u02C5\u02D2-\u02D7\u02DE\u02DF\u02E5-\u02EB\u02ED\u02EF-\u02FF\u055A-\u055C\u055E\u058A\u05F3\u24B6-\u24E9\uA708-\uA716\uA720\uA721\uA789\uA78A\uAB5B";
    private const string Hebrew = @"\u05D0-\u05EA\u05EF-\u05F2\uFB1D\uFB1F-\uFB28\uFB2A-\uFB36\uFB38-\uFB3C\uFB3E\uFB40\uFB41\uFB43\uFB44\uFB46-\uFB4F";
    /// <summary>\w as ICU has it (regexst.cpp, the \w set: letters, marks, digits, connectors, the two joiners): .NET's own leaves out
    /// spacing and enclosing marks, letter numbers and the joiners. Not here: the circled letters U+24B6-24E9, alphabetic in ICU.</summary>
    private const string WordCharacters = NewLetters + NewMarks + @"\w\p{M}\p{Nl}\u200C\u200D";
    /// <summary>\W: every category that is not in <see cref="WordCharacters"/>, the format characters one by one (the joiners are two of them). The new letters, of no category in .NET, are taken out (<see cref="Of"/>).</summary>
    private const string OtherCharacters = @"\p{No}\p{Z}\p{Pd}\p{Ps}\p{Pe}\p{Pi}\p{Pf}\p{Po}\p{S}\p{Cc}\p{Cs}\p{Co}\p{Cn}\u00AD\u0600-\u0605\u061C\u06DD\u070F\u0890\u0891\u08E2\u180E\u200B\u200E\u200F\u202A-\u202E\u2060-\u206F\uFEFF\uFFF9-\uFFFB";
    /// <summary>Rules 5, 8-10, 13: a letter, a digit or a connector goes on with another.</summary>
    private const string InWord = "[" + Letter + @"\p{Nd}\p{Pc}\u202F]";
    /// <summary>Rule 4: a vowel point, an accent or a direction mark belongs to the character before it.</summary>
    private const string Mark = "[" + NewMarks + @"\p{M}\p{Cf}]";
    private const string MidBoth = @".'\u2018\u2019\u2024\uFE52\uFF07\uFF0E";
    /// <summary>Rules 6, 7: between two letters (gershayim, an apostrophe, a full stop).</summary>
    private const string MidLetter = "[" + MidBoth + @"\u00B7\u0387\u055F\u05F4\u2027\uFE13]";
    /// <summary>Rules 11, 12: between two digits.</summary>
    private const string MidNumber = "[" + MidBoth + @",;\u037E\u0589\u060C\u060D\u066C\u07F8\u2044\uFE10\uFE14\uFE50\uFE54\uFF0C\uFF1B]";
    private const string L = "[" + Letter + "]", H = "[" + Hebrew + "]", N = @"\p{Nd}", S = @"[ \u1680\u2000-\u2006\u2008-\u200A\u205F\u3000]", M = Mark + "*";

    /// <summary>No word ends here, whatever stands on either side.</summary>
    private const string Inside =
        $"(?<={InWord}{M})(?:{InWord}|(?<={L}{M}){MidLetter}{M}{L}|(?<={H}{M})(?:'|\"{M}{H})|(?<={N}{M}){MidNumber}{M}{N})"
        + $"|(?<={L}{M}{MidLetter}{M}){L}|(?<={H}{M}\"{M}){H}|(?<={N}{M}{MidNumber}{M}){N}"
        + $@"|(?<=[^\n-\r\u0085\u2028\u2029]){Mark}|(?<={S}){S}";

    /// <summary>What an item of the expression is known to start and end with: a boundary beside it need only look at its other side.</summary>
    private enum Side { Unknown, Hebrew, Latin, Digit }

    private static string Boundary(bool isBoundary, Side before, Side after)
    {
        string no = isBoundary ? "!" : "=";
        string? behind = after switch
        {
            Side.Hebrew => $"{InWord}{M}|{L}{M}{MidLetter}{M}|{H}{M}\"{M}",
            Side.Latin => $"{InWord}{M}|{L}{M}{MidLetter}{M}",
            Side.Digit => $"{InWord}{M}|{N}{M}{MidNumber}{M}",
            _ => null,
        };
        if (behind is not null) return $"(?<{no}{behind})";
        string? ahead = before switch
        {
            Side.Hebrew => $"{InWord}|{Mark}|'|{MidLetter}{M}{L}|\"{M}{H}",
            Side.Latin => $"{InWord}|{Mark}|{MidLetter}{M}{L}",
            Side.Digit => $"{InWord}|{Mark}|{MidNumber}{M}{N}",
            _ => null,
        };
        return $"(?{no}{ahead ?? Inside})";
    }

    // ── the expression ──
    private const int LastCodePoint = 0x10FFFF;
    /// <summary>A letter in both cases with its odd forms, or a choice such as [\u05D1\u05E4].</summary>
    private const int FewCharacters = 4;
    private readonly string _source;
    private readonly bool _foldsCase, _readsPairs;
    private readonly IReadOnlyDictionary<string, int[]>? _properties;
    private readonly Dictionary<string, int> _names = [];
    private readonly HashSet<int> _closedGroups = [];
    /// <summary>Read for the paragraphs joined with line ends (JavaScript's "m"), not for one line.</summary>
    private readonly bool _joinsLines;
    /// <summary>The line ends a group may take, for the references to it; the sets repeated without a limit that take one (<see cref="LineReach"/>).</summary>
    private readonly Dictionary<int, int> _groupLines = [];
    private readonly List<string> _growing = [];
    private int _at, _groups, _lookbehinds, _linesBehind;

    private DocxScriptExpression(string source, bool foldsCase, bool readsPairs, IReadOnlyDictionary<string, int[]>? properties, bool joinsLines) => (_source, _foldsCase, _readsPairs, _properties, _joinsLines) = (source, foldsCase, readsPairs, properties, joinsLines);

    /// <param name="readsPairs">For a text that holds surrogate pairs: each is one character, as with JavaScript's "u".</param>
    /// <param name="landmark">What every match holds and where it can begin before that; null: .NET's own look for the first character does as well.</param>
    /// <param name="properties">The characters of each Unicode property in it (<see cref="DocxExpressionFind"/>); one that is not there is not read.</param>
    public static string Translate(string source, bool foldsCase, bool readsPairs, out Landmark? landmark, IReadOnlyDictionary<string, int[]>? properties = null) =>
        Translate(source, foldsCase, readsPairs, out landmark, properties, joinsLines: false, out _);

    /// <summary>The same for the paragraphs joined with line ends, and how far a match may see from the line it begins in.</summary>
    public static string TranslateJoined(string source, bool foldsCase, bool readsPairs, out Landmark? landmark, IReadOnlyDictionary<string, int[]>? properties, out LineReach reach) =>
        Translate(source, foldsCase, readsPairs, out landmark, properties, joinsLines: true, out reach);

    private static string Translate(string source, bool foldsCase, bool readsPairs, out Landmark? landmark, IReadOnlyDictionary<string, int[]>? properties, bool joinsLines, out LineReach reach)
    {
        var expression = new DocxScriptExpression(source, foldsCase, readsPairs, properties, joinsLines);
        try
        {
            expression.NameGroups();
            Part made = expression.Alternatives();
            if (expression._at != source.Length) throw Unread("its syntax");
            landmark = LandmarkIn(made.Taken);
            reach = new LineReach(made.Lines, expression._linesBehind, expression._growing.Count == 0 ? null : $@"\A(?>(?:{string.Join("|", expression._growing.Distinct())})*)\z");
            return made.Text;
        }
        // the page has parsed it (new RegExp) before it asks; what is cut short here is not one we know
        catch (Exception exception) when (exception is ArgumentOutOfRangeException or IndexOutOfRangeException or FormatException or OverflowException or KeyNotFoundException) { throw Unread("its syntax"); }
    }

    private static NotSupportedException Unread(string what) => new($"The expression is not read here: {what}.");

    /// <summary>One item or sequence: its text, whether it can match nothing, whether it holds a group, and what it takes of the text, in order (null: nothing).</summary>
    private readonly record struct Part(string Text, bool CanBeEmpty, bool HasGroup, Side First = Side.Unknown, Side Last = Side.Unknown, char Boundary = '\0', List<Taken>? Taken = null)
    {
        /// <summary>The most line ends it takes or looks over; a set that grows (<see cref="LineReach"/>) counts as one.</summary>
        public int Lines { get; init; }
        /// <summary>One set of characters, nothing around it, and none of them a letter: repeated without a limit it goes only over paragraphs that are wholly of it.</summary>
        public bool IsSetWithoutLetters { get; init; }
    }

    /// <summary>
    /// How far a match over joined paragraphs sees. From the paragraph it begins in, it comes into at most <paramref name="Ahead"/> others after it, and looks into at most
    /// <paramref name="Behind"/> before it, not counting those that are wholly of characters it repeats without a limit (<paramref name="Growing"/>, an expression for such a whole paragraph):
    /// <c>\n+</c> goes on over empty paragraphs, <c>\s*</c> over blank ones, however many. Each line end is taken by an item that takes a counted number of them, or by a repeat of one set;
    /// what lies between two line ends of the same repeat is wholly of its set, so each repeat brings the match into one other paragraph at most.
    /// </summary>
    internal readonly record struct LineReach(int Ahead, int Behind, string? Growing);

    /// <summary>More than this is not counted: the page reads such an expression.</summary>
    private const int MostLines = 100;

    private static int Counted(long lines) => lines <= MostLines ? (int)lines : throw Unread("a match over very many paragraphs");

    /// <summary>A step of what a match takes: exactly one character out of a few (<paramref name="IsFew"/>), or any number, none too, out of a set, at most <paramref name="Most"/>.</summary>
    private readonly record struct Taken(string Set, bool IsFew, long Most = 1);

    /// <summary>
    /// Each match holds <paramref name="Text"/>, an expression of a few known characters in a row, and from the match's start to it stand only characters of
    /// <paramref name="Before"/> (one item of an expression), <paramref name="Most"/> of them at most. Always true of a match, not the other way round: it only says where none can be.
    /// </summary>
    internal readonly record struct Landmark(string Text, string Before, int Most);

    /// <summary>The longest row of characters each out of a few that a match holds, not at its start: from there .NET looks for them itself.</summary>
    private static Landmark? LandmarkIn(List<Taken>? taken)
    {
        int best = 0, length = 0;
        for (int i = 0; taken is not null && i < taken.Count;)
        {
            int end = i;
            while (end < taken.Count && taken[end].IsFew) end++;
            if (end - i > length) (best, length) = (i, end - i);
            i = end + 1;
        }
        if (best == 0) return null;
        // half a pair too: a character beyond the first plane is two here, and never cut
        IEnumerable<string> before = taken!.Take(best).Select(step => step.Set).Append(@"[\uD800-\uDFFF]").Distinct();
        return new Landmark(string.Concat(taken!.Skip(best).Take(length).Select(step => step.Set)), $"(?:{string.Join("|", before)})", (int)Math.Min(int.MaxValue / 2, 2 * taken.Take(best).Aggregate(0L, (sum, step) => Math.Min(Unbounded, sum + step.Most))));
    }

    /// <summary>The same characters, how many of them and in which order not known.</summary>
    /// <param name="times">So often at most.</param>
    private static List<Taken>? AnyOf(List<Taken>? taken, long times = 1) =>
        taken?.GroupBy(step => step.Set).Select(steps => new Taken(steps.Key, false, Times(steps.Aggregate(0L, (sum, step) => Math.Min(Unbounded, sum + step.Most)), times))).ToList();
    private const long Unbounded = int.MaxValue;
    private static long Times(long most, long times) => most == 0 || times == 0 ? 0 : most >= Unbounded / Math.Min(times, Unbounded) ? Unbounded : most * times;

    private void NameGroups()
    {
        int groups = 0;
        bool isInClass = false;
        for (int i = 0; i < _source.Length; i++)
        {
            char c = _source[i];
            if (c == '\\') i++;
            else if (isInClass) isInClass = c != ']';
            else if (c == '[') isInClass = true;
            else if (c == '(' && _source[i + 1] != '?') groups++;
            else if (c == '(' && _source[i + 2] == '<' && _source[i + 3] is not ('=' or '!'))
            {
                string name = _source.Substring(i + 3, _source.IndexOf('>', i) - i - 3);
                if (_names.ContainsKey(name)) throw Unread("one name for two groups");
                _names.Add(name, ++groups);
            }
        }
    }

    private char Next => _at < _source.Length ? _source[_at] : '\0';

    private Part Alternatives()
    {
        Part made = Sequence();
        if (Next != '|') return made;
        var text = new StringBuilder(made.Text);
        while (Next == '|')
        {
            _at++;
            Part other = Sequence();
            text.Append('|').Append(other.Text);
            List<Taken>? taken = AnyOf([.. made.Taken ?? [], .. other.Taken ?? []]);
            made = new Part("", made.CanBeEmpty | other.CanBeEmpty, made.HasGroup | other.HasGroup, made.First == other.First ? made.First : Side.Unknown, made.Last == other.Last ? made.Last : Side.Unknown, Taken: taken) { Lines = Math.Max(made.Lines, other.Lines) };
        }
        return made with { Text = text.ToString() };
    }

    private Part Sequence()
    {
        var items = new List<Part>();
        while (_at < _source.Length && _source[_at] is not ('|' or ')')) items.Add(Item());
        var text = new StringBuilder();
        List<Taken>? taken = null;
        bool canBeEmpty = true, hasGroup = false;
        long lines = 0;
        for (int i = 0; i < items.Count; i++)
        {
            Part item = items[i];
            text.Append(item.Boundary == '\0' ? item.Text : Boundary(item.Boundary == 'b', i > 0 ? items[i - 1].Last : Side.Unknown, i + 1 < items.Count ? items[i + 1].First : Side.Unknown));
            canBeEmpty &= item.CanBeEmpty;
            hasGroup |= item.HasGroup;
            lines += item.Lines;
            if (item.Taken is not null) (taken ??= []).AddRange(item.Taken);
        }
        // what stands past an assertion at the edge is not known here
        return new Part(text.ToString(), canBeEmpty, hasGroup, items.Count > 0 ? items[0].First : Side.Unknown, items.Count > 0 ? items[items.Count - 1].Last : Side.Unknown, Taken: taken) { Lines = Counted(lines) };
    }

    private Part Item()
    {
        char c = _source[_at];
        Part made;
        bool isPlainGroup = false;
        switch (c)
        {
            case '^': _at++; return new Part(_joinsLines ? $"(?<![^{LineEnds}])" : @"\A", true, false);
            case '$': _at++; return new Part(_joinsLines ? $"(?![^{LineEnds}])" : @"\z", true, false);
            case '(':
                _at++;
                if (Next == '?')
                {
                    char kind = _source[++_at];
                    if (kind == ':') { _at++; made = Closed("(?:"); break; }
                    if (kind is '=' or '!')
                    {
                        _at++;
                        Part ahead = Closed("(?" + kind);
                        if (kind == '!' && ahead.HasGroup) throw Unread("a group in a negative lookahead");
                        return ahead with { CanBeEmpty = true, First = Side.Unknown, Last = Side.Unknown, Taken = null };
                    }
                    if (kind != '<') throw Unread("flags inside it");
                    if (_source[_at + 1] is '=' or '!')
                    {
                        string open = "(?<" + _source[_at + 1];
                        _at += 2;
                        _lookbehinds++;
                        Part behind = Closed(open);
                        _lookbehinds--;
                        if (behind.HasGroup) throw Unread("a group in a lookbehind");
                        _linesBehind = Math.Max(_linesBehind, behind.Lines);
                        // a lookahead inside it may see as far the other way
                        return new Part(behind.Text, true, false) { Lines = behind.Lines };
                    }
                    _at = _source.IndexOf('>', _at) + 1;
                }
                int group = ++_groups;      // .NET numbers named groups last: all are written without their names
                made = Closed("(");
                isPlainGroup = !made.HasGroup;
                made = made with { HasGroup = true };
                _closedGroups.Add(group);
                _groupLines[group] = made.Lines;
                break;
            case '[': made = Class(); break;
            case '.': _at++; made = Of(new Characters([(10, 10), (13, 13), (0x2028, 0x2029)]) { IsNegated = true }); break;
            case '\\' when _source[_at + 1] is 'b' or 'B':
                _at += 2;
                return new Part("", true, false, Boundary: _source[_at - 1]);
            case '\\' when _source[_at + 1] == 'k':
                int nameEnd = _source.IndexOf('>', _at), named = _names[_source.Substring(_at + 3, nameEnd - _at - 3)];
                _at = nameEnd + 1;
                made = Again(named);
                break;
            case '\\' when _source[_at + 1] is >= '1' and <= '9':
                int number = 0;
                for (_at++; Next is >= '0' and <= '9'; _at++) number = checked(number * 10 + Next - '0');
                made = Again(number);
                break;
            case '\\': made = Of(Escaped(isInClass: false, out _)); break;
            case '*' or '+' or '?' or '{' or '}' or ']' or ')': throw Unread("its syntax");
            default:
                int character = CodePoint();
                made = Of(new Characters(Folded([(character, character)])));
                break;
        }
        return Repeated(made, isPlainGroup);
    }

    /// <summary>What ends a line for JavaScript's ^ and $ (ECMA-262 LineTerminator).</summary>
    private const string LineEnds = @"\n\r\u2028\u2029";

    private Part Closed(string open)
    {
        Part inner = Alternatives();
        if (Next != ')') throw Unread("its syntax");
        _at++;
        return inner with { Text = open + inner.Text + ")", IsSetWithoutLetters = false };
    }

    private Part Repeated(Part made, bool isPlainGroup)
    {
        int start = _at;
        long least, most;
        switch (Next)
        {
            case '*': (least, most) = (0, long.MaxValue); _at++; break;
            case '+': (least, most) = (1, long.MaxValue); _at++; break;
            case '?': (least, most) = (0, 1); _at++; break;
            case '{':
                int end = _source.IndexOf('}', _at);
                string[] counts = _source.Substring(_at + 1, end - _at - 1).Split(',');
                if (counts.Any(count => count.Length > 9)) throw Unread("a huge count");
                least = long.Parse(counts[0]);
                most = counts.Length == 1 ? least : counts[1].Length == 0 ? long.MaxValue : long.Parse(counts[1]);
                _at = end + 1;
                break;
            default: return made;
        }
        // JavaScript drops a round that matched nothing, and clears the groups at each round; .NET does neither
        if (made.CanBeEmpty) throw Unread("a repeated part that can match nothing");
        if (made.HasGroup && ((most > 1 && !isPlainGroup) || most == 0)) throw Unread("a group inside a repeated part");
        if (Next == '?') _at++;
        int lines = made.Lines;
        if (_joinsLines && lines > 0 && most > 1)
        {
            // the one rule for what goes over any number of paragraphs: a single set, and one no paragraph with a letter in it is wholly of. Another could run through the whole document
            if (made.IsSetWithoutLetters && most > 9) _growing.Add(made.Text);
            else if (most == long.MaxValue) throw Unread("a repeat without a limit over paragraphs with letters");
            else lines = Counted(lines * most);
        }
        made = made with { Text = made.Text + _source.Substring(start, _at - start), CanBeEmpty = least == 0, Taken = AnyOf(made.Taken, most), Lines = lines, IsSetWithoutLetters = false };
        return least == 0 ? made with { First = Side.Unknown, Last = Side.Unknown } : made;
    }

    /// <summary>A reference to a group; one that took no part matches nothing, and is matched so in JavaScript.</summary>
    private Part Again(int group)
    {
        if (_lookbehinds > 0) throw Unread("a reference in a lookbehind");
        if (!_closedGroups.Contains(group)) throw Unread("a reference to a group not closed yet");
        if (_foldsCase) throw Unread("a reference with the case aside");
        return new Part($@"(?({group})\{group}(?:)|)", true, false, Taken: [new(@"[\0-\uFFFF]", false, Unbounded)]) { Lines = _groupLines[group] };
    }

    // ── characters ──
    /// <summary>A set of characters: ranges, with those of a word (<c>\w</c>) or all others (<c>\W</c>).</summary>
    private sealed class Characters(List<(int First, int Last)> ranges)
    {
        public readonly List<(int First, int Last)> Ranges = ranges;
        public bool HasWord, HasNotWord, IsNegated;
    }

    private int CodePoint()
    {
        int character = char.ConvertToUtf32(_source, _at);      // half of a pair alone: refused
        _at += character > 0xFFFF ? 2 : 1;
        return character;
    }

    private static List<(int First, int Last)> Joined(List<(int First, int Last)> ranges)
    {
        ranges.Sort();
        var joined = new List<(int First, int Last)>();
        foreach ((int first, int last) in ranges)
            if (joined.Count > 0 && first <= joined[joined.Count - 1].Last + 1) joined[joined.Count - 1] = (joined[joined.Count - 1].First, Math.Max(joined[joined.Count - 1].Last, last));
            else joined.Add((first, last));
        return joined;
    }

    private static List<(int First, int Last)> AllBut(List<(int First, int Last)> ranges)
    {
        var others = new List<(int, int)>();
        int at = 0;
        foreach ((int first, int last) in Joined(ranges))
        {
            if (first > at) others.Add((at, first - 1));
            at = last + 1;
        }
        if (at <= LastCodePoint) others.Add((at, LastCodePoint));
        return others;
    }

    /// <summary>The characters <paramref name="ranges"/> match with the case aside (ECMA-262 Canonicalize, simple case folding): ASCII's written out, another script's letters with cases refused.</summary>
    private List<(int First, int Last)> Folded(List<(int First, int Last)> ranges)
    {
        if (!_foldsCase) return ranges;
        var folded = new List<(int First, int Last)>(ranges);
        foreach ((int first, int last) in ranges)
        {
            for (int c = Math.Max(first, 'A'); c <= Math.Min(last, 'z'); c++)
            {
                int lower = c | 0x20;
                if (lower is < 'a' or > 'z') continue;
                folded.Add((c ^ 0x20, c ^ 0x20));
                if (lower == 'k') folded.Add((0x212A, 0x212A));
                if (lower == 's') folded.Add((0x17F, 0x17F));
            }
            if (!(first <= 0x10000 && last == LastCodePoint) && s_scriptsWithCases.Any(script => first <= script.Last && last >= script.First)) throw Unread("letters beyond the first plane, case aside");
            for (int c = Math.Max(first, 0x80); c <= Math.Min(last, 0xFFFF); c++)
                if (HasCases((char)c)) throw Unread("another script's letters, case aside");
        }
        return folded;
    }

    /// <summary>Beyond the first plane, the blocks with letters in two cases (Unicode 17): Deseret, Osage, Vithkuqi, Old Hungarian, Garay; Warang Citi; Medefaidrin, Beria Erfe; Adlam.</summary>
    private static readonly (int First, int Last)[] s_scriptsWithCases = [(0x10400, 0x10DFF), (0x118A0, 0x118DF), (0x16E40, 0x16EDF), (0x1E900, 0x1E943)];

    private static bool HasCases(char c) => char.ToUpperInvariant(c) != c || char.ToLowerInvariant(c) != c
        || c is '\u0345' or '\u03C2' or '\uA7CE' or '\uA7CF' or '\uA7D2' or '\uA7D4' || char.GetUnicodeCategory(c) is System.Globalization.UnicodeCategory.UppercaseLetter or System.Globalization.UnicodeCategory.LowercaseLetter or System.Globalization.UnicodeCategory.TitlecaseLetter;

    /// <summary>What an escape stands for; <paramref name="single"/>: its one character, -1 for a set.</summary>
    private Characters Escaped(bool isInClass, out int single)
    {
        char c = _source[_at + 1];
        _at += 2;
        single = -1;
        switch (c)
        {
            case 'd': return new([('0', '9')]);
            case 'D': return new(AllBut([('0', '9')]));
            case 'w': return new([]) { HasWord = true };
            case 'W': return new([]) { HasNotWord = true };
            case 's': return new(Space());
            case 'S': return new(AllBut(Space()));
            case 'p' or 'P':
                int propertyEnd = _source.IndexOf('}', _at) + 1;
                if (_properties?.TryGetValue(_source.Substring(_at - 2, propertyEnd - _at + 2), out int[]? ends) != true) throw Unread("a Unicode property");
                _at = propertyEnd;
                return new(Enumerable.Range(0, ends!.Length / 2).Select(i => (ends[2 * i], ends[2 * i + 1])).ToList());
            case 't': single = 9; break;
            case 'n': single = 10; break;
            case 'v': single = 11; break;
            case 'f': single = 12; break;
            case 'r': single = 13; break;
            case '0': single = 0; break;
            case 'b' when isInClass: single = 8; break;
            case 'c': single = _source[_at++] & 31; break;
            case 'x': single = Convert.ToInt32(_source.Substring(_at, 2), 16); _at += 2; break;
            case 'u' when Next == '{':
                int end = _source.IndexOf('}', _at);
                single = Convert.ToInt32(_source.Substring(_at + 1, end - _at - 1), 16);
                _at = end + 1;
                break;
            case 'u': single = Convert.ToInt32(_source.Substring(_at, 4), 16); _at += 4; break;
            default: single = c; break;
        }
        if (single is >= 0xD800 and <= 0xDFFF) throw Unread("half of a pair");
        return new(isInClass ? [(single, single)] : Folded([(single, single)]));
    }

    private static List<(int First, int Last)> Space() =>
        [(9, 13), (32, 32), (0xA0, 0xA0), (0x1680, 0x1680), (0x2000, 0x200A), (0x2028, 0x2029), (0x202F, 0x202F), (0x205F, 0x205F), (0x3000, 0x3000), (0xFEFF, 0xFEFF)];

    private Part Class()
    {
        _at++;
        bool isNegated = Next == '^';
        if (isNegated) _at++;
        var typed = new List<(int First, int Last)>();
        var made = new Characters([]) { IsNegated = isNegated };
        while (_source[_at] != ']')
        {
            Characters set = Member(out int first);
            if (first < 0)
            {
                made.Ranges.AddRange(set.Ranges);
                made.HasWord |= set.HasWord;
                made.HasNotWord |= set.HasNotWord;
            }
            else if (_source[_at] == '-' && _source[_at + 1] != ']')
            {
                _at++;
                Member(out int last);
                if (last < first) throw Unread("its syntax");
                typed.Add((first, last));
            }
            else typed.Add((first, first));
        }
        _at++;
        made.Ranges.AddRange(Folded(typed));
        return Of(made);

        Characters Member(out int single)
        {
            if (_source[_at] == '\\') return Escaped(isInClass: true, out single);
            single = CodePoint();
            return new([(single, single)]);
        }
    }

    private Part Of(Characters set)
    {
        List<(int First, int Last)> ranges = Joined(set.Ranges);
        var body = new StringBuilder();
        bool hasHalves = set.HasNotWord;
        // the characters beyond the first plane, two units each
        List<(int First, int Last)> pairs = set.HasNotWord ? [(0x10000, LastCodePoint)] : ranges.Where(range => range.Last > 0xFFFF).Select(range => (Math.Max(range.First, 0x10000), range.Last)).ToList();
        if (set.IsNegated) pairs = AllBut([(0, 0xFFFF), .. pairs]);
        bool hasPairs = pairs.Count > 0;
        foreach ((int first, int last) in ranges)
        {
            if (first <= 0xD800 && last >= 0xDFFF) hasHalves = true;
            else if (first <= 0xDFFF && last >= 0xD800) throw Unread("half of a pair");
            if (first <= 0xFFFF) body.Append(Escape(first)).Append('-').Append(Escape(Math.Min(last, 0xFFFF)));
        }
        if (set.HasWord) body.Append(WordCharacters);
        if (set.HasNotWord) body.Append(OtherCharacters);
        // \W's categories hold the new letters (.NET: unassigned): out of them, but for the ones named beside it
        string letters = !set.HasNotWord || set.HasWord ? "" : string.Concat(Enumerable.Range(0x88F, 0xA7F2 - 0x88F).Where(c => IsNewLetterOrMark((char)c) && !ranges.Exists(range => range.First <= c && c <= range.Last)).Select(Escape));
        if (set.IsNegated) hasHalves = !hasHalves;
        bool isNone = body.Length == 0 && !set.IsNegated;      // in the first plane
        if (isNone && !(_readsPairs && hasPairs)) return new Part("(?!)", false, false);
        string not = set.IsNegated && body.Length > 0 ? "^" : "";
        if (body.Length == 0) body.Append(@"\0-\uFFFF");
        Side side = !set.IsNegated && !set.HasWord && !set.HasNotWord && ranges.Count > 0 ? SideOf(ranges) : Side.Unknown;
        string taken = (letters.Length > 0 && !set.IsNegated ? letters : "") + (_readsPairs ? @"\uD800-\uDFFF" : "");
        string text = isNone ? "(?!)" : taken.Length > 0 ? $"[{not}{body}-[{taken}]]" : $"[{not}{body}]";
        bool addsLetters = letters.Length > 0 && set.IsNegated;
        if (addsLetters) text += $"|[{letters}]";
        if (!_readsPairs || !(hasPairs || hasHalves)) text = addsLetters ? $"(?:{text})" : text;
        else
            text = "(?:" + text + string.Concat(pairs.SelectMany(PairsOf))
                 + (hasHalves ? @"|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]" : "") + ")";
        bool isFew = !set.IsNegated && !set.HasWord && !set.HasNotWord && !hasPairs && !hasHalves && ranges.Sum(range => range.Last - range.First + 1) <= FewCharacters;
        // (a line end is in no word)
        bool Holds(int c, bool isLetter) => (ranges.Exists(range => range.First <= c && c <= range.Last) || (isLetter ? set.HasWord : set.HasNotWord)) != set.IsNegated;
        bool holdsLetter = Enumerable.Range('A', 26).Concat(Enumerable.Range('a', 26)).Concat(Enumerable.Range('\u05D0', 27)).Any(c => Holds(c, isLetter: true));
        return new Part(text, false, false, side, side, Taken: [new(text, isFew)]) { Lines = _joinsLines && Holds('\n', isLetter: false) ? 1 : 0, IsSetWithoutLetters = !holdsLetter };
    }

    /// <summary>A range beyond the first plane in its two units: the first ones that go with every second one, and the two at the ends, which may not.</summary>
    private static IEnumerable<string> PairsOf((int First, int Last) range)
    {
        (int high, int low) = Units(range.First);
        (int lastHigh, int lastLow) = Units(range.Last);
        if (high == lastHigh) { yield return $"|{Escape(high)}[{Escape(low)}-{Escape(lastLow)}]"; yield break; }
        if (low > 0xDC00) yield return $"|{Escape(high++)}[{Escape(low)}-\\uDFFF]";
        if (lastLow < 0xDFFF) yield return $"|{Escape(lastHigh--)}[\\uDC00-{Escape(lastLow)}]";
        if (high <= lastHigh) yield return $"|[{Escape(high)}-{Escape(lastHigh)}][\\uDC00-\\uDFFF]";

        static (int High, int Low) Units(int character) => (0xD800 + ((character - 0x10000) >> 10), 0xDC00 + (character & 0x3FF));
    }

    private static Side SideOf(List<(int First, int Last)> ranges)
    {
        if (ranges.TrueForAll(range => range.First >= 0x5D0 && range.Last <= 0x5EA)) return Side.Hebrew;
        if (ranges.TrueForAll(range => range.First >= '0' && range.Last <= '9')) return Side.Digit;
        return ranges.TrueForAll(range => (range.First >= 'A' && range.Last <= 'Z') || (range.First >= 'a' && range.Last <= 'z') || range is (0x17F, 0x17F) or (0x212A, 0x212A)) ? Side.Latin : Side.Unknown;
    }

    private static string Escape(int c) => "\\u" + c.ToString("X4", System.Globalization.CultureInfo.InvariantCulture);
}
