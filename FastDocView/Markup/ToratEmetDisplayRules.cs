using System.Globalization;
using System.Text;

namespace FastDocView.Markup;

/// <summary>
/// The display rules of a Torat Emet book: its line-1 CosmeticsType value, "#key=value" options, compiled once per head.
/// No documentation of the original viewer was found (2026-11-29: web search, the install folder's Config.txt / BooksConfig.txt only name the key),
/// so every meaning here is INFERRED from the 1,490 books that carry the option (Books + MyBooks):
/// <list type="bullet">
/// <item>"#rep", "#rep2" ... "#repN" (any number): "FROM=TO" pairs split by "^^"; FROM ends at the first "=" after its first character. Each key is
/// ONE pass over the text, keys in numeric order ("#rep" first), pairs of a key in their order, plain case-sensitive replacement. Evidence: a key never
/// holds a FROM that starts or ends another FROM of the same key, while 93 such pairs sit in different keys ("[[" in #rep, "[[[" in #rep2), so a single
/// leftmost pass in text order cannot be what the program does; and a later key rewrites an earlier key's output ("{{{{=BB" in #rep, "BB=&lt;b ...&gt;(" in
/// #rep7). An empty TO removes the FROM ("&lt;&lt;&lt;&lt;="). In both: "_nbsp;" / "_nbsp" = a no-break space, a doubled apostrophe = one (as in
/// alt='''' src='..\pics\dot.bmp''). TO is HTML: it goes through the same tag whitelist as the book's own tags (b i u big small sup sub br drawn,
/// everything else dropped with its text kept); script and style elements in a TO are removed with their content (ExpandCollapse calls).
/// Keys that are not "rep" + digits ("#rep20xxx", "#jjjj") are disabled copies and ignored.</item>
/// <item>"#pr1".."#pr5" / "#su1".."#su5": HTML before / after a heading of level 1-5 (! ~ @ # ^ = 1-5, per the program's option docs): line breaks / paragraphs, a rule
/// (hr) and centring are drawn; any other tag or text in them is not (only tags this class writes reach the page).</item>
/// <item>"#bs1".."#bs5": the heading's font size in pixels (20-40 in the files), drawn relative to a 16 px body (N / 16 em).</item>
/// </list>
/// Not applied (the original program's index pane / UI, or no visible meaning found): ip / ix / is (contents entry prefix, suffix, size), cp / cs,
/// rlp / rls / rnp / rns (comment prefixes), MIXn colour codes (values like "0,1,50" are no RGB; they only appear inside dropped style attributes),
/// FONTn, nik, sem, sil, rus, dii, rnft, irfb, eoi, ec2, sp, ti2, orp, mxp, inp / ins, bp, ap, ft, wp and the rest.
/// </summary>
public sealed class ToratEmetDisplayRules
{
    public static readonly ToratEmetDisplayRules None = new([], new string[6], new string[6], new string[6], new bool[6], "");

    private readonly (string From, string To)[][] _passes;
    private readonly string[] _headingBefore, _headingAfter, _headingSize;     // per level 1-5 (index 0 unused); "" = none
    private readonly bool[] _headingCentered;

    /// <summary>Brackets doubled inside a FROM: runs of these are the book's markup and are never collapsed (<see cref="ToratEmetFormat.CollapseBracketRuns"/>).</summary>
    public string RuleBrackets { get; }
    public bool HasReplacements => _passes.Length > 0;

    private ToratEmetDisplayRules((string, string)[][] passes, string[] before, string[] after, string[] size, bool[] centered, string ruleBrackets)
    {
        _passes = passes; _headingBefore = before; _headingAfter = after; _headingSize = size; _headingCentered = centered; RuleBrackets = ruleBrackets;
    }

    public static ToratEmetDisplayRules Compile(string? cosmetics)
    {
        if (string.IsNullOrEmpty(cosmetics)) return None;
        var passes = new List<(int Number, int Order, (string, string)[] Pairs)>();
        string[] before = new string[6], after = new string[6], size = new string[6];
        bool[] centered = new bool[6];
        var brackets = new StringBuilder();
        foreach ((string key, string value) in Options(cosmetics!))
        {
            if (key.StartsWith("rep", StringComparison.Ordinal) && IsDigits(key, 3))
            {
                int number = key.Length == 3 ? 0 : int.TryParse(key.Substring(3), NumberStyles.None, CultureInfo.InvariantCulture, out int n) ? n : int.MaxValue;
                var pairs = new List<(string, string)>();
                foreach (string pair in value.Split(["^^"], StringSplitOptions.None))
                {
                    int equals = pair.Length < 2 ? -1 : pair.IndexOf('=', 1);
                    if (equals < 0) continue;
                    string from = Unescape(pair.Substring(0, equals)), to = DropScripts(Unescape(pair.Substring(equals + 1)));
                    if (from.Length == 0 || from == to) continue;
                    pairs.Add((from, to));
                    for (int i = 1; i < from.Length; i++)
                        if (from[i] == from[i - 1] && ToratEmetFormat.IsCollapsedBracket(from[i]) && brackets.ToString().IndexOf(from[i]) < 0) brackets.Append(from[i]);
                }
                if (pairs.Count > 0) passes.Add((number, passes.Count, pairs.ToArray()));
            }
            else if (key.Length == 3 && key[2] is >= '1' and <= '5' && (key.StartsWith("pr", StringComparison.Ordinal) || key.StartsWith("su", StringComparison.Ordinal)))
            {
                int level = key[2] - '0';
                string frame = HeadingFrame(value, ref centered[level]);
                if (key[0] == 'p') before[level] = frame; else after[level] = frame;
            }
            else if (key.Length == 3 && key.StartsWith("bs", StringComparison.Ordinal) && key[2] is >= '1' and <= '5'
                     && int.TryParse(value.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int pixels) && pixels is >= 6 and <= 200)
                size[key[2] - '0'] = (pixels / 16.0).ToString("0.###", CultureInfo.InvariantCulture) + "em";
        }
        passes.Sort((a, b) => a.Number != b.Number ? a.Number.CompareTo(b.Number) : a.Order.CompareTo(b.Order));
        var compiled = new (string, string)[passes.Count][];
        for (int i = 0; i < passes.Count; i++) compiled[i] = passes[i].Pairs;
        return new ToratEmetDisplayRules(compiled, before, after, size, centered, brackets.ToString());
    }

    /// <summary>The options of the value: "#" starts one only when a key (a letter, then letters / digits / underscore) and "=" follow; a "#" anywhere else (a colour such as #A83963 inside a TO) stays in the value.</summary>
    private static IEnumerable<(string Key, string Value)> Options(string cosmetics)
    {
        int keyStart = -1, valueStart = -1;
        for (int i = 0; i <= cosmetics.Length; i++)
        {
            int keyEnd = i < cosmetics.Length && cosmetics[i] == '#' ? KeyEnd(cosmetics, i + 1) : -1;
            if (i < cosmetics.Length && keyEnd < 0) continue;
            if (keyStart >= 0) yield return (cosmetics.Substring(keyStart, valueStart - 1 - keyStart), cosmetics.Substring(valueStart, i - valueStart));
            if (i == cosmetics.Length) yield break;
            keyStart = i + 1; valueStart = keyEnd + 1; i = keyEnd;
        }
    }

    private static int KeyEnd(string text, int at)
    {
        if (at >= text.Length || !(text[at] is >= 'a' and <= 'z' or >= 'A' and <= 'Z')) return -1;
        int i = at + 1;
        while (i < text.Length && (text[i] is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '_')) i++;
        return i < text.Length && text[i] == '=' ? i : -1;
    }

    private static bool IsDigits(string text, int from)
    {
        for (int i = from; i < text.Length; i++) if (text[i] is < '0' or > '9') return false;
        return true;
    }

    private static string Unescape(string text) => text.Replace("''", "'").Replace("_nbsp;", "&nbsp;").Replace("_nbsp", "&nbsp;");

    private static string DropScripts(string html)
    {
        foreach (string name in new[] { "script", "style" })
            for (int open = html.IndexOf("<" + name, StringComparison.OrdinalIgnoreCase); open >= 0; open = html.IndexOf("<" + name, open, StringComparison.OrdinalIgnoreCase))
            {
                int close = html.IndexOf("</" + name, open, StringComparison.OrdinalIgnoreCase);
                int end = close < 0 ? html.Length : html.IndexOf('>', close) is int gt and >= 0 ? gt + 1 : html.Length;
                html = html.Remove(open, end - open);
            }
        return html;
    }

    /// <summary>A heading prefix / suffix as this class draws it: br and p = a line break, hr = a rule, center = the heading is centred; nothing else.</summary>
    private static string HeadingFrame(string html, ref bool centered)
    {
        var frame = new StringBuilder();
        for (int i = html.IndexOf('<'); i >= 0; i = html.IndexOf('<', i + 1))
        {
            int end = i + 1;
            while (end < html.Length && (html[end] is >= 'a' and <= 'z' or >= 'A' and <= 'Z')) end++;
            switch (html.Substring(i + 1, end - i - 1).ToLowerInvariant())
            {
                case "br": case "p": frame.Append("<br>"); break;
                case "hr": frame.Append("<hr class=\"te-rule\">"); break;
                case "center": centered = true; break;
            }
        }
        return frame.ToString();
    }

    /// <summary>
    /// The replacement passes on one block's text (after its bracket runs are collapsed). A line mark and its space, and a leading "! {verse}" label,
    /// are the format's syntax and are copied as they are (the label is also what an interleave merge aligns by).
    /// </summary>
    public string Apply(string text)
    {
        if (_passes.Length == 0 || text.Length == 0) return text;
        int keep = 0;
        if (ToratEmetFormat.HasMark(text, out int level))
        {
            keep = 2;
            if (level < 0 && text.Length > 2 && text[2] == '{')
            {
                int close = text.IndexOf('}', 3);
                while (close >= 0 && close + 1 < text.Length && text[close + 1] == '}') close++;
                if (close >= 0) keep = close + 1;
            }
        }
        string rest = ApplyText(keep == 0 ? text : text.Substring(keep));
        return keep == 0 ? rest : text.Substring(0, keep) + rest;
    }

    /// <summary>The replacement passes on text without a line mark (heading text for the contents).</summary>
    public string ApplyText(string text)
    {
        foreach ((string From, string To)[] pass in _passes)
            foreach ((string from, string to) in pass)
                if (text.IndexOf(from, StringComparison.Ordinal) >= 0) text = text.Replace(from, to);
        return text;
    }

    /// <summary>Level 1-5 of a heading mark in the option names as the program's option docs number them (! ~ @ # ^ = 1-5); 0 for anything else.</summary>
    public static int OptionLevel(char mark) => mark switch { '!' => 1, '~' => 2, '@' => 3, '#' => 4, '^' => 5, _ => 0 };

    public string HeadingBefore(char mark) => OptionLevel(mark) is int l and > 0 ? _headingBefore[l] ?? "" : "";
    public string HeadingAfter(char mark) => OptionLevel(mark) is int l and > 0 ? _headingAfter[l] ?? "" : "";
    public string? HeadingSize(char mark) => OptionLevel(mark) is int l and > 0 ? _headingSize[l] : null;
    public bool IsHeadingCentered(char mark) => OptionLevel(mark) is int l and > 0 && _headingCentered[l];
}
