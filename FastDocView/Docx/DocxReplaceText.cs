using System.Globalization;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The text a match is replaced with, as VS Code makes it: in expression mode <c>$1</c>, <c>$&amp;</c>, <c>$$</c>, <c>\n</c>, <c>\t</c> and the
/// case operators <c>\u \U \l \L</c> (src/vs/editor/contrib/find/browser/replacePattern.ts parseReplaceString, ReplacePattern.buildReplaceString), and
/// "preserve case" (src/vs/base/common/search.ts buildReplaceStringWithCasePreserved). The page's vsCodeFind.ts holds the same port; letters
/// change case as in JavaScript. Two things of VS Code's are not taken over: its _largeReplaceAll hands String.replace's own arguments on as groups, so $2 of an
/// expression with one group becomes the match's place in the text (here "$2" stays as written, as in its _regularReplaceAll), and it forgets the whole word box.
/// </summary>
public sealed class DocxReplaceText
{
    /// <summary>A fixed text, or (<see cref="Text"/> null) a group of the match with the case operators written before it.</summary>
    private readonly record struct Piece(string? Text, int Group, string CaseOperators);

    private readonly List<Piece> _pieces = [];
    private readonly bool _preservesCase;

    /// <summary>The one text every match becomes; null: it is made from each match (<see cref="For"/>).</summary>
    public string? Fixed { get; }
    /// <summary>Two with the same key make the same text of a match.</summary>
    internal string Key { get; }

    public DocxReplaceText(string source, bool isExpression, bool preservesCase)
    {
        Key = $"{isExpression} {preservesCase} {source}";
        if (isExpression) Parse(source);
        else _pieces.Add(new Piece(source, 0, ""));
        if (_pieces.Count == 0) _pieces.Add(new Piece("", 0, ""));
        // as VS Code: preserve case works on a fixed text only
        _preservesCase = preservesCase && _pieces.Count == 1 && _pieces[0].Text is not null;
        Fixed = !_preservesCase && _pieces.Count == 1 ? _pieces[0].Text : null;
    }

    /// <summary>The text for one match; <paramref name="groups"/>: the match, then its groups (null: one that took no part).</summary>
    public string For(string?[] groups)
    {
        if (Fixed is not null) return Fixed;
        if (_preservesCase) return WithCaseOf(groups[0], _pieces[0].Text!);
        var text = new StringBuilder();
        foreach (Piece piece in _pieces)
            if (piece.Text is not null) text.Append(piece.Text);
            else AppendCased(text, Substitute(piece.Group, groups), piece.CaseOperators);
        return text.ToString();
    }

    private void Parse(string source)
    {
        var text = new StringBuilder();
        string operators = "";
        int last = 0;
        void Emit(int upTo, string value, int next)
        {
            text.Append(source, last, upTo - last).Append(value);
            last = next;
        }
        void EmitGroup(int upTo, int group, int next)
        {
            Emit(upTo, "", next);
            if (text.Length > 0) _pieces.Add(new Piece(text.ToString(), 0, ""));
            text.Clear();
            _pieces.Add(new Piece(null, group, operators));
            operators = "";
        }
        for (int i = 0; i < source.Length; i++)
        {
            char c = source[i];
            if (c is not ('\\' or '$')) continue;
            int start = i;
            if (++i == source.Length) break;
            char next = source[i];
            if (c == '\\')
            {
                switch (next)
                {
                    case '\\': Emit(start, "\\", i + 1); break;
                    case 'n': Emit(start, "\n", i + 1); break;
                    case 't': Emit(start, "\t", i + 1); break;
                    case 'u' or 'U' or 'l' or 'L': Emit(start, "", i + 1); operators += next; break;
                }
            }
            else if (next == '$') Emit(start, "$", i + 1);
            else if (next is '0' or '&') EmitGroup(start, 0, i + 1);
            else if (next is >= '1' and <= '9')
            {
                int group = next - '0';
                if (i + 1 < source.Length && source[i + 1] is >= '0' and <= '9') group = group * 10 + source[++i] - '0';
                EmitGroup(start, group, i + 1);
            }
        }
        Emit(source.Length, "", source.Length);
        if (text.Length > 0) _pieces.Add(new Piece(text.ToString(), 0, ""));
    }

    /// <summary>ReplacePattern._substitute: $12 with one group reads as group 1 and "2"; a group past the last stays as written.</summary>
    private static string Substitute(int group, string?[] groups)
    {
        if (group == 0) return groups[0] ?? "";
        string rest = "";
        for (; group > 0; group /= 10)
        {
            if (group < groups.Length) return groups[group] + rest;
            rest = (char)('0' + group % 10) + rest;
        }
        return "$" + rest;
    }

    private static void AppendCased(StringBuilder made, string text, string operators)
    {
        int at = 0;
        for (int i = 0; i < text.Length; i++)
        {
            if (at == operators.Length) { made.Append(text, i, text.Length - i); return; }
            char change = operators[at];
            made.Append(change is 'u' or 'U' ? Upper(text[i]) : Lower(text[i]));
            if (change is 'u' or 'l') at++;
        }
    }

    /// <summary>buildReplaceStringWithCasePreserved.</summary>
    private static string WithCaseOf(string? match, string text)
    {
        if (string.IsNullOrEmpty(match)) return text;
        bool SplitsAlike(char c) => match!.IndexOf(c) >= 0 && match.Count(x => x == c) == text.Count(x => x == c);
        bool hyphens = SplitsAlike('-'), underscores = SplitsAlike('_');
        if (hyphens != underscores)
        {
            char by = hyphens ? '-' : '_';
            string[] parts = match!.Split(by);
            return string.Join(by.ToString(), text.Split(by).Select((part, i) => WithCaseOf(parts[i], part)));
        }
        if (Upper(match!) == match) return Upper(text);
        if (Lower(match!) == match) return Lower(text);
        if (text.Length == 0) return text;
        string first = match!.Substring(0, 1);
        if (Lower(match[0]) != first) return Upper(text[0]) + text.Substring(1);
        if (Upper(match[0]) != first) return Lower(text[0]) + text.Substring(1);
        return text;
    }

    // ── letters' cases as JavaScript changes them (ECMA-262 toUpperCase / toLowerCase over Unicode's SpecialCasing) ──

    private static string Upper(string text) => Cased(text, isUpper: true);
    private static string Lower(string text) => Cased(text, isUpper: false);

    private static string Cased(string text, bool isUpper)
    {
        // letters beyond the first plane change as pairs, then the rest one by one
        string simple = isUpper ? text.ToUpperInvariant() : text.ToLowerInvariant();
        if (simple.Length != text.Length) return simple;
        StringBuilder? made = null;
        for (int i = 0; i < text.Length; i++)
        {
            string? special = char.IsSurrogate(text[i]) ? null : isUpper ? UpperOf(text[i])
                : text[i] == '\u03A3' && EndsWord(text, i) ? "\u03C2" : LowerOf(text[i]);
            if (special is not null) made ??= new StringBuilder(simple, 0, i, text.Length + 8);
            if (special is not null) made!.Append(special);
            else made?.Append(simple[i]);
        }
        return made?.ToString() ?? simple;
    }

    /// <summary>Unicode's Final_Sigma: a letter before it and none after.</summary>
    private static bool EndsWord(string text, int at)
    {
        int before = at - 1, after = at + 1;
        while (before >= 0 && IsPassedOver(text[before])) before--;
        while (after < text.Length && IsPassedOver(text[after])) after++;
        return before >= 0 && HasCase(text[before]) && !(after < text.Length && HasCase(text[after]));
        static bool IsPassedOver(char c) => c is '\'' or '.' or ':' or '\u00B7' or '\u2019' || CharUnicodeInfo.GetUnicodeCategory(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark or UnicodeCategory.Format;
        static bool HasCase(char c) => char.IsUpper(c) || char.IsLower(c) || CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.TitlecaseLetter;
    }

    private static string Upper(char c) => (char.IsSurrogate(c) ? null : UpperOf(c)) ?? char.ToUpperInvariant(c).ToString();
    private static string Lower(char c) => LowerOf(c) ?? char.ToLowerInvariant(c).ToString();

    /// <summary>The small letters .NET's invariant mapping does not give; null: it does.</summary>
    private static string? LowerOf(char c)
    {
        if (c == '\u0130') return "i\u0307";
        int at = c < '\u1C89' ? -1 : NewPairs.IndexOf(c);
        return at % 2 == 1 ? NewPairs[at - 1].ToString() : null;
    }

    /// <summary>
    /// Small letters and their capitals of Unicode 16 and 17, each after the other: written out here and in the page's vsCodeFind.ts, so that neither side's tables decide
    /// (.NET's differ between an app with <c>InvariantGlobalization</c>, as the service is, and one without).
    /// </summary>
    private const string NewPairs = "\u019B\uA7DC\u0264\uA7CB\u1C8A\u1C89\uA7CD\uA7CC\uA7CF\uA7CE\uA7D3\uA7D2\uA7D5\uA7D4\uA7DB\uA7DA";

    /// <summary>The capitals .NET's invariant mapping does not give; null: it does.</summary>
    private static string? UpperOf(char c)
    {
        if (c < '\u00DF') return null;
        if (c == '\u0131') return "I";
        if (c == '\u017F') return "S";
        if (NewPairs.IndexOf(c) is >= 0 and var at && at % 2 == 0) return NewPairs[at + 1].ToString();
        return SeveralCapitals.TryGetValue(c, out string? capitals) ? capitals : null;
    }

    /// <summary>The letters whose capital is several characters (Unicode's SpecialCasing, unconditional): each letter, then its capitals.</summary>
    private static readonly Dictionary<char, string> SeveralCapitals =
        ("\u00DF\u0053\u0053|\u0149\u02BC\u004E|\u01F0\u004A\u030C|\u0390\u0399\u0308\u0301|\u03B0\u03A5\u0308\u0301|\u0587\u0535\u0552|\u1E96\u0048\u0331|"
        + "\u1E97\u0054\u0308|\u1E98\u0057\u030A|\u1E99\u0059\u030A|\u1E9A\u0041\u02BE|\u1F50\u03A5\u0313|\u1F52\u03A5\u0313\u0300|\u1F54\u03A5\u0313\u0301|"
        + "\u1F56\u03A5\u0313\u0342|\u1F80\u1F08\u0399|\u1F81\u1F09\u0399|\u1F82\u1F0A\u0399|\u1F83\u1F0B\u0399|\u1F84\u1F0C\u0399|\u1F85\u1F0D\u0399|"
        + "\u1F86\u1F0E\u0399|\u1F87\u1F0F\u0399|\u1F88\u1F08\u0399|\u1F89\u1F09\u0399|\u1F8A\u1F0A\u0399|\u1F8B\u1F0B\u0399|\u1F8C\u1F0C\u0399|\u1F8D\u1F0D\u0399|"
        + "\u1F8E\u1F0E\u0399|\u1F8F\u1F0F\u0399|\u1F90\u1F28\u0399|\u1F91\u1F29\u0399|\u1F92\u1F2A\u0399|\u1F93\u1F2B\u0399|\u1F94\u1F2C\u0399|\u1F95\u1F2D\u0399|"
        + "\u1F96\u1F2E\u0399|\u1F97\u1F2F\u0399|\u1F98\u1F28\u0399|\u1F99\u1F29\u0399|\u1F9A\u1F2A\u0399|\u1F9B\u1F2B\u0399|\u1F9C\u1F2C\u0399|\u1F9D\u1F2D\u0399|"
        + "\u1F9E\u1F2E\u0399|\u1F9F\u1F2F\u0399|\u1FA0\u1F68\u0399|\u1FA1\u1F69\u0399|\u1FA2\u1F6A\u0399|\u1FA3\u1F6B\u0399|\u1FA4\u1F6C\u0399|\u1FA5\u1F6D\u0399|"
        + "\u1FA6\u1F6E\u0399|\u1FA7\u1F6F\u0399|\u1FA8\u1F68\u0399|\u1FA9\u1F69\u0399|\u1FAA\u1F6A\u0399|\u1FAB\u1F6B\u0399|\u1FAC\u1F6C\u0399|\u1FAD\u1F6D\u0399|"
        + "\u1FAE\u1F6E\u0399|\u1FAF\u1F6F\u0399|\u1FB2\u1FBA\u0399|\u1FB3\u0391\u0399|\u1FB4\u0386\u0399|\u1FB6\u0391\u0342|\u1FB7\u0391\u0342\u0399|"
        + "\u1FBC\u0391\u0399|\u1FC2\u1FCA\u0399|\u1FC3\u0397\u0399|\u1FC4\u0389\u0399|\u1FC6\u0397\u0342|\u1FC7\u0397\u0342\u0399|\u1FCC\u0397\u0399|"
        + "\u1FD2\u0399\u0308\u0300|\u1FD3\u0399\u0308\u0301|\u1FD6\u0399\u0342|\u1FD7\u0399\u0308\u0342|\u1FE2\u03A5\u0308\u0300|\u1FE3\u03A5\u0308\u0301|"
        + "\u1FE4\u03A1\u0313|\u1FE6\u03A5\u0342|\u1FE7\u03A5\u0308\u0342|\u1FF2\u1FFA\u0399|\u1FF3\u03A9\u0399|\u1FF4\u038F\u0399|\u1FF6\u03A9\u0342|"
        + "\u1FF7\u03A9\u0342\u0399|\u1FFC\u03A9\u0399|\uFB00\u0046\u0046|\uFB01\u0046\u0049|\uFB02\u0046\u004C|\uFB03\u0046\u0046\u0049|\uFB04\u0046\u0046\u004C|"
        + "\uFB05\u0053\u0054|\uFB06\u0053\u0054|\uFB13\u0544\u0546|\uFB14\u0544\u0535|\uFB15\u0544\u053B|\uFB16\u054E\u0546|\uFB17\u0544\u053D")
        .Split('|').ToDictionary(entry => entry[0], entry => entry.Substring(1));
}
