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
/// (hr), centring and spans (their style checked by <see cref="Css"/>) are drawn; any other tag or text in them is not (only tags this class writes reach the page).
/// Level 1 is the "! label" line: only the spans of pr1 / su1 are drawn, around the label text (w_tanchuma: a framed box), as the site draws them.</item>
/// <item>"#bs1".."#bs5" ("body text size" per level, program docs): the label (level 1) and heading (2-5) font size. The site's pages draw
/// floor(bs * 1.3) px, times 1.25 with "#nik" on (nikud mode); without bsN the level's own default (14 / 22 / 28 / 32 / 24). Evidence: every cached
/// Torah page of toratemetfreeware.com/online: labels 18 px (22 with nik=1), "~" 28 (35), "^" with bs5=24 31 (39), w_tanchuma bs1=25 + nik=1 label 40,
/// "#" 52, w_ts_shimoni nik=1 "@" 45, "~" 35. The "^" default (no page without bs5) is not known: 24, the value every such book sets. Drawn as px / 16 em (the page's 16 px body).</item>
/// <item>"#MIXn=a,b,p" (program docs): the text MIXn in a style is a colour, (100-p)% of colour a and p% of colour b, colour 0 the background
/// (white), 1 the main text (black), 2-11 the commentary colours (PaletteColor), 32 the link colour (Config.txt LinkColor 0,50,255); 12-31 are not known and
/// such a declaration is dropped. Site evidence: 0,1,50 = RGB(127,127,127) (Rashi), 0,0,0 = white and 1,1,1 = black (w_ts_shimoni).</item>
/// </list>
/// Not applied (the original program's index pane / UI, or no visible meaning found): ip / ix / is (contents entry prefix, suffix, size), cp / cs,
/// FONTn, sem, sil, rus, dii, rnft, irfb, eoi, ec2, sp, ti2, orp, mxp, inp / ins, bp, ap, ft, wp and the rest.
/// </summary>
public sealed class ToratEmetDisplayRules
{
    private static readonly (string, string, string, string) DefaultLink = ("(=", "=)", "", "");
    /// <summary>The program's level sizes without a bsN (index = option level; 0 unused).</summary>
    private static readonly int[] DefaultSizes = [0, 14, 22, 28, 32, 24];
    public static readonly ToratEmetDisplayRules None = new([], new string[6], new string[6], (int[])DefaultSizes.Clone(), new bool[6], "", DefaultLink, 0, new Dictionary<int, string>(), "", "", false);

    /// <summary>The colour the program draws labels and headings in (every cached site page).</summary>
    public const string TitleColor = "rgb(47,109,187)";

    private readonly (string From, string To)[][] _passes;
    private readonly string[] _headingBefore, _headingAfter;     // per level 1-5 (index 0 unused); "" = none
    private readonly int[] _sizes;                               // bsN per level 1-5, defaults filled in
    private readonly bool[] _headingCentered;
    private readonly (string Prefix, string Suffix, string NewPrefix, string NewSuffix) _link;   // runtime links: rlp / rls / rnp / rns
    private readonly int _nikud;                                 // the #nik value (0 = off)
    private readonly bool _isMixedView;                          // the sizes of an interleave view (ForMixedView)
    private readonly Dictionary<int, string> _mix;               // MIXn -> rgb(...)

    /// <summary>The spans of pr1 / su1, drawn around a label's text.</summary>
    public string LabelBefore { get; }
    public string LabelAfter { get; }

    /// <summary>Brackets doubled inside a FROM: runs of these are the book's markup and are never collapsed (<see cref="ToratEmetFormat.CollapseBracketRuns"/>).</summary>
    public string RuleBrackets { get; }
    /// <summary>
    /// Brackets that are a whole FROM ("#rep3=(=&lt;small&gt;(^^)=)&lt;/small&gt;"): their runs collapse AFTER the rules, the extra brackets dropped
    /// and their tags kept, so "(x (y))" shows one ")" yet closes both smalls, as the site draws it (w_ts_shimoni "(KTWB BRMZ (M'))": the "." after it is plain).
    /// </summary>
    public string LateBrackets { get; }
    public bool HasReplacements => true;
    /// <summary>A rule writes a tag (a TO or a new link prefix / suffix with "&lt;"): such a tag may be closed on a later line (MarkupBlockScanner keeps it open there).</summary>
    public bool WritesTags => _passes.Any(pass => pass.Any(pair => pair.To.IndexOf('<') >= 0)) || _link.NewPrefix.IndexOf('<') >= 0 || _link.NewSuffix.IndexOf('<') >= 0;

    private ToratEmetDisplayRules((string, string)[][] passes, string[] before, string[] after, int[] sizes, bool[] centered, string ruleBrackets,
                                  (string, string, string, string) link, int nikud, Dictionary<int, string> mix, string labelBefore, string labelAfter, bool isMixedView)
    {
        _passes = passes; _headingBefore = before; _headingAfter = after; _sizes = sizes; _headingCentered = centered; RuleBrackets = ruleBrackets; _link = link;
        var late = new StringBuilder();
        foreach ((string From, string To)[] pass in passes)
            foreach ((string from, _) in pass)
                if (from.Length == 1 && ToratEmetFormat.IsCollapsedBracket(from[0]) && ruleBrackets.IndexOf(from[0]) < 0 && late.ToString().IndexOf(from[0]) < 0) late.Append(from[0]);
        LateBrackets = late.ToString();
        _nikud = nikud; _mix = mix; LabelBefore = labelBefore; LabelAfter = labelAfter; _isMixedView = isMixedView;
    }

    public static ToratEmetDisplayRules Compile(string? cosmetics)
    {
        if (string.IsNullOrEmpty(cosmetics)) return None;
        var passes = new List<(int Number, int Order, (string, string)[] Pairs)>();
        string[] before = new string[6], after = new string[6];
        int[] sizes = (int[])DefaultSizes.Clone();
        bool[] centered = new bool[6];
        var brackets = new StringBuilder();
        var link = DefaultLink;
        int nikud = 0;
        string labelBefore = "", labelAfter = "";
        var mix = new Dictionary<int, string>();     // read first: a frame's style may name a MIX colour defined after it
        foreach ((string key, string value) in Options(cosmetics!))
            if (key.StartsWith("MIX", StringComparison.Ordinal) && key.Length > 3 && IsDigits(key, 3)
                && int.TryParse(key.Substring(3), NumberStyles.None, CultureInfo.InvariantCulture, out int mixNumber) && MixColor(value) is { } color) mix[mixNumber] = color;
        foreach ((string key, string value) in Options(cosmetics!))
        {
            if (key == "nik") { nikud = int.TryParse(value.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int nik) ? Math.Min(nik, 10) : value.Trim().Length > 0 ? 1 : 0; continue; }
            if (key.StartsWith("MIX", StringComparison.Ordinal)) continue;
            switch (key)
            {
                case "rlp": link.Item1 = Unescape(value); continue;
                case "rls": link.Item2 = Unescape(value); continue;
                case "rnp": link.Item3 = PercentSizesToPixels(DropScripts(Unescape(value))); continue;
                case "rns": link.Item4 = PercentSizesToPixels(DropScripts(Unescape(value))); continue;
            }
            if (key.StartsWith("rep", StringComparison.Ordinal) && IsDigits(key, 3))
            {
                int number = key.Length == 3 ? 0 : int.TryParse(key.Substring(3), NumberStyles.None, CultureInfo.InvariantCulture, out int n) ? n : int.MaxValue;
                var pairs = new List<(string, string)>();
                foreach (string pair in value.Split(["^^"], StringSplitOptions.None))
                {
                    int equals = pair.Length < 2 ? -1 : pair.IndexOf('=', 1);
                    if (equals < 0) continue;
                    string from = Unescape(pair.Substring(0, equals)), to = PercentSizesToPixels(DropScripts(Unescape(pair.Substring(equals + 1))));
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
                bool ignored = false;
                if (level == 1) { if (key[0] == 'p') labelBefore = Frame(value, true, ref ignored, mix); else labelAfter = Frame(value, true, ref ignored, mix); continue; }
                string frame = Frame(value, false, ref centered[level], mix);
                if (key[0] == 'p') before[level] = frame; else after[level] = frame;
            }
            else if (key.Length == 3 && key.StartsWith("bs", StringComparison.Ordinal) && key[2] is >= '1' and <= '5'
                     && int.TryParse(value.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int pixels) && pixels is >= 6 and <= 200)
                sizes[key[2] - '0'] = pixels;
        }
        passes.Sort((a, b) => a.Number != b.Number ? a.Number.CompareTo(b.Number) : a.Order.CompareTo(b.Order));
        var compiled = new (string, string)[passes.Count][];
        for (int i = 0; i < passes.Count; i++) compiled[i] = passes[i].Pairs;
        return new ToratEmetDisplayRules(compiled, before, after, sizes, centered, brackets.ToString(), link, nikud, mix, labelBefore, labelAfter, false);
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

    /// <summary>
    /// A heading (or label) prefix / suffix as this class draws it: br and p = a line break, hr = a rule, center = the heading is centred, a span
    /// (and its end) with its style checked by <see cref="Css(string, Dictionary{int, string})"/>; nothing else. <paramref name="spansOnly"/>: spans only
    /// (a label's frame: the label is already its own line).
    /// </summary>
    private static string Frame(string html, bool spansOnly, ref bool centered, Dictionary<int, string> mix)
    {
        var frame = new StringBuilder();
        for (int i = html.IndexOf('<'); i >= 0; i = html.IndexOf('<', i + 1))
        {
            bool isEnd = i + 1 < html.Length && html[i + 1] == '/';
            int start = isEnd ? i + 2 : i + 1, end = start;
            while (end < html.Length && (html[end] is >= 'a' and <= 'z' or >= 'A' and <= 'Z')) end++;
            string name = html.Substring(start, end - start).ToLowerInvariant();
            if (name == "span")
            {
                int close = html.IndexOf('>', end);
                string css = isEnd || close < 0 ? "" : Css(TagStyle(html.Substring(i, close - i + 1)), mix, true);
                frame.Append(isEnd ? "</span>" : css.Length == 0 ? "<span>" : "<span style=\"" + css + "\">");
                continue;
            }
            if (spansOnly || isEnd) continue;
            switch (name)
            {
                case "br": case "p": frame.Append("<br>"); break;
                case "hr": frame.Append("<hr class=\"te-rule\">"); break;
                case "center": centered = true; break;
            }
        }
        return frame.ToString();
    }

    /// <summary>"a,b,p": (100-p)% of colour a and p% of colour b (integer arithmetic, as RGB(127,127,127) for 0,1,50 shows); null for an unknown colour number.</summary>
    private static string? MixColor(string value)
    {
        string[] parts = value.Split(',');
        if (parts.Length != 3) return null;
        if (!int.TryParse(parts[0].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int a) || !int.TryParse(parts[1].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int b)
            || !int.TryParse(parts[2].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int percent) || percent > 100) return null;
        if (PaletteColor(a) is not { } first || PaletteColor(b) is not { } second) return null;
        int Mix(int x, int y) => (x * (100 - percent) + y * percent) / 100;
        return "rgb(" + Mix(first.R, second.R) + "," + Mix(first.G, second.G) + "," + Mix(first.B, second.B) + ")";
    }

    private static (int R, int G, int B)? PaletteColor(int number) => number switch
    {
        0 => (255, 255, 255),       // the background
        1 => (0, 0, 0),             // the main text colour
        // 2-11: the program's commentary colours (perush 1, 2, ...), as its export draws them (exported pages: 2 in Ahavat Chesed's
        // footnotes = 51,119,204 and 0,2,20 = 214,227,244; 3 via 0,3,15 = 235,220,252; 4-7 in Chok LeYisrael's titles)
        2 => (51, 119, 204),
        3 => (126, 26, 238),
        4 => (27, 141, 92),
        5 => (187, 125, 11),
        6 => (180, 100, 180),
        7 => (206, 99, 34),
        8 => (117, 72, 176),
        9 => (117, 72, 52),
        10 => (76, 65, 107),
        11 => (18, 162, 173),
        32 => (0, 50, 255),         // the link colour (Config.txt LinkColor)
        _ => null,
    };

    /// <summary>The style attribute's value of a tag ("" when it has none): quoted with ' or ", or unquoted.</summary>
    internal static string TagStyle(string tag)
    {
        for (int at = tag.IndexOf("style", StringComparison.OrdinalIgnoreCase); at >= 0; at = tag.IndexOf("style", at + 5, StringComparison.OrdinalIgnoreCase))
        {
            if (at == 0 || !char.IsWhiteSpace(tag[at - 1])) continue;
            int i = at + 5;
            while (i < tag.Length && char.IsWhiteSpace(tag[i])) i++;
            if (i >= tag.Length || tag[i] != '=') continue;
            i++;
            while (i < tag.Length && char.IsWhiteSpace(tag[i])) i++;
            if (i >= tag.Length) return "";
            if (tag[i] is '"' or '\'')
            {
                int close = tag.IndexOf(tag[i], i + 1);
                return close < 0 ? "" : tag.Substring(i + 1, close - i - 1);
            }
            int end = i;
            while (end < tag.Length && !char.IsWhiteSpace(tag[end]) && tag[end] != '>') end++;
            return tag.Substring(i, end - i);
        }
        return "";
    }

    /// <summary>The properties of book / rule markup that are drawn: colours, font, size, weight, style, decoration, and boxes (frames, indents, alignment).</summary>
    private static readonly HashSet<string> CssProperties = new(StringComparer.Ordinal)
    {
        "color", "background-color", "font-size", "font-weight", "font-style", "text-decoration", "font-family", "vertical-align",
        "padding", "padding-left", "padding-right", "padding-top", "padding-bottom", "border", "border-style", "border-width", "border-color",
        "border-left", "border-right", "border-top", "border-bottom", "border-radius",
        "margin", "margin-left", "margin-right", "margin-top", "margin-bottom", "width", "text-align", "float", "direction",
    };

    private static readonly System.Text.RegularExpressions.Regex PercentSize = new(@"font-size\s*:\s*(\d+(?:\.\d+)?)\s*%", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>
    /// A rule's output with its percent font sizes as pixels, floor(18.2 * percent / 100): the program writes a size a rule gives as a percent in absolute pixels
    /// ("font-size:160%" is 29px in its pages) while a percent in the book's own text stays a percent.
    /// </summary>
    internal static string PercentSizesToPixels(string html) =>
        html.IndexOf('%') < 0 ? html : PercentSize.Replace(html, match =>
            double.TryParse(match.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) && percent is >= 0 and <= 1000
                ? "font-size:" + (int)Math.Floor(182 * percent / 1000 + 1e-9) + "px" : match.Value);

    /// <summary>A style attribute of the book's markup (or of a rule's output) as drawn: see <see cref="Css(string, Dictionary{int, string})"/>.</summary>
    public string Css(string style) => Css(style, _mix, false);

    /// <summary>
    /// A style attribute as the site's pages draw it: "MIXn" becomes its colour; a percent font size becomes floor(18.2 * percent / 100) px
    /// (160% = 29 px, 180% = 32 px, 100% = 18 px on the site: the program's 14 * 1.3 base, not the 16 px body), absolute (<see cref="BodyPixels"/>), a px size
    /// too; a unitless padding / border width is pixels (the site's pages are quirks mode); "FONTn" / "COLORn" (the user's fonts / colours), an
    /// unknown MIX, any other property and anything unsafe are dropped. A declaration with "=" for ":" is invalid CSS and dropped, as the
    /// browser drops it on the site.
    /// </summary>
    private static string Css(string style, Dictionary<int, string> mix, bool percentToPixels)
    {
        if (style.Length == 0) return "";
        var css = new StringBuilder();
        string? size = null;
        foreach (string declaration in style.Split(';'))
        {
            int colon = declaration.IndexOf(':');
            if (colon <= 0) continue;
            string name = declaration.Substring(0, colon).Trim().ToLowerInvariant();
            string value = declaration.Substring(colon + 1).Trim();
            if (value.Length == 0 || !CssProperties.Contains(name)) continue;
            if (value.StartsWith("MIX", StringComparison.Ordinal))
            {
                if (!int.TryParse(value.Substring(3), NumberStyles.None, CultureInfo.InvariantCulture, out int number) || !mix.TryGetValue(number, out string? mixed)) continue;
                value = mixed;
            }
            else if (value.StartsWith("FONT", StringComparison.OrdinalIgnoreCase) || value.StartsWith("COLOR", StringComparison.OrdinalIgnoreCase)) continue;
            if (name == "font-size" && value.EndsWith("%", StringComparison.Ordinal))
            {
                if (!double.TryParse(value.Substring(0, value.Length - 1).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) || percent < 0 || percent > 1000) continue;
                // a percent in the book's own text stays a plain CSS percent, as the program's pages draw it (of the 16 px body: 90% = 14 px); one a rule writes
                // was already made pixels when the rules were read (PercentSizesToPixels)
                size = percentToPixels ? BodyPixels((int)Math.Floor(182 * percent / 1000 + 1e-9)) : percent.ToString("0.##", CultureInfo.InvariantCulture) + "%";
                continue;
            }
            else if (name == "font-size" && value.EndsWith("px", StringComparison.OrdinalIgnoreCase))
            {
                if (!double.TryParse(value.Substring(0, value.Length - 2).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double px) || px < 0 || px > 400) continue;
                size = BodyPixels(px);
                continue;
            }
            else if ((name.StartsWith("padding", StringComparison.Ordinal) || name.StartsWith("margin", StringComparison.Ordinal) || name == "border-width" || name == "width")
                     && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double plain))
                value = plain.ToString("0.##", CultureInfo.InvariantCulture) + "px";
            css.Append(name).Append(':').Append(value).Append(';');
        }
        string checkedCss = css.Length == 0 ? "" : WebArchiveStylesheet.SanitizeInline(css.ToString()).Replace("\"", "").Replace("<", "").Replace(">", "");
        return size is null ? checkedCss : checkedCss + "font-size:" + size + ";";
    }

    /// <summary>
    /// An absolute size as the site draws it (px, not relative to the parent): N px of the page's 16 px body, through the registered
    /// --te-body length (<see cref="ToratEmetFormat.Stylesheet"/>: the document's own size, computed once), so a size inside a sized parent
    /// ("(" small inside "[" small, w_ts_shimoni) stays N px instead of compounding as em would.
    /// </summary>
    internal static string BodyPixels(double pixels) => "calc(var(--te-body) * " + (pixels / 16).ToString("0.####", CultureInfo.InvariantCulture) + ")";

    internal static string Em(int pixels) => (pixels / 16.0).ToString("0.####", CultureInfo.InvariantCulture) + "em";

    /// <summary>
    /// The drawn px of a label (level 1) or heading (2-5): floor(bs * 1.3), times 1.25 in nikud mode (integer arithmetic: 24 -> 31 / 39).
    /// In an interleave view (<see cref="ForMixedView"/>) floor(bs * 1.3 * nik), nik at least 1: the site's combined pages (every cached
    /// Torah part page, 2026-11-30) draw "^" bs5=40 nik=1 at 52 px and "~" bs2=26 at 33; bs5=20 nik=2 at 52 and bs2=16 nik=2 at 41.
    /// </summary>
    private int Pixels(int level) => _isMixedView ? _sizes[level] * 13 * Math.Max(1, _nikud) / 10 : _sizes[level] * 13 * (_nikud > 0 ? 5 : 4) / 40;

    /// <summary>The drawn px of a label ('!') or heading of this mark; 0 for a mark without an option level.</summary>
    public int HeadingPixels(char mark) => OptionLevel(mark) is int l and > 0 ? Pixels(l) : 0;

    /// <summary>The same rules with the heading sizes of an interleave (combined) view, see <see cref="Pixels"/>.</summary>
    public ToratEmetDisplayRules ForMixedView() => _isMixedView ? this
        : new ToratEmetDisplayRules(_passes, _headingBefore, _headingAfter, _sizes, _headingCentered, RuleBrackets, _link, _nikud, _mix, LabelBefore, LabelAfter, true);

    /// <summary>
    /// The replacement passes on one block's text (after its bracket runs are collapsed). A line mark and its space, and a leading "! {verse}" label,
    /// are the format's syntax and are copied as they are (the label is also what an interleave merge aligns by).
    /// </summary>
    public string Apply(string text)
    {
        if (text.Length == 0) return text;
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

    /// <summary>
    /// Runtime links (rlp / rls, default "(=" / "=)"): each prefix..suffix span on the line loses them and gets rnp / rns instead (default
    /// none), and its two apostrophes become a double quote, as the program shows a link (Tanchuma "(SH''S h)" shows with a double quote).
    /// Runs before the replacement passes ("replace the () before other functions").
    /// </summary>
    private string ApplyLinks(string text)
    {
        (string prefix, string suffix, string newPrefix, string newSuffix) = _link;
        if (prefix.Length == 0 || suffix.Length == 0) return text;
        bool skipOpenRuns = IsRuleMarker(prefix), skipCloseRuns = IsRuleMarker(suffix);
        int open = IndexOfLinkBracket(text, prefix, 0, skipOpenRuns);
        if (open < 0) return text;
        var result = new StringBuilder(text.Length + 16);
        int done = 0;
        while (open >= 0)
        {
            int close = IndexOfLinkBracket(text, suffix, open + prefix.Length, skipCloseRuns);
            if (close < 0) break;
            string inner = text.Substring(open + prefix.Length, close - open - prefix.Length).Replace("''", "\"");
            // a book-chapter-verse reference is a link to that verse in that book (as the program's pages link it); other text keeps its markers' replacement only
            string? link = ToratEmetReference.LinkOf(inner) ?? ToratEmetReference.LinkOf(ApplyPasses(inner));   // junk a replacement rule removes ("ו-ז ??x" -> a comment) does not make it a non-reference
            result.Append(text, done, open - done);
            if (link is not null) result.Append("<a href=\"").Append(link).Append("\">");
            result.Append(newPrefix).Append(inner).Append(newSuffix);
            if (link is not null) result.Append("</a>");
            done = close + suffix.Length;
            open = IndexOfLinkBracket(text, prefix, done, skipOpenRuns);
        }
        return result.Append(text, done, text.Length - done).ToString();
    }

    /// <summary>True when the bracket is one character and one of the book's replacement rules is written with it doubled ("{{" / "}}"): a run of it is that rule's marker.</summary>
    private bool IsRuleMarker(string bracket)
    {
        if (bracket.Length != 1) return false;
        string doubled = bracket + bracket;
        foreach ((string From, string To)[] pass in _passes)
            foreach ((string from, string _) in pass)
                if (from.Contains(doubled, StringComparison.Ordinal)) return true;
        return false;
    }

    /// <summary>
    /// The next link bracket at or after <paramref name="from"/>. With <paramref name="skipRuns"/> (the book has a rule written with the doubled bracket), a bracket that sits in a run of the same character ("{{" / "}}") is the book's own
    /// rule marker (rep6: "{{" -> small, "}}" -> end of small), never a link bracket: pairing the first "{" of "{{( {x} )}}" with the inner "}" left the rule's
    /// markers half used and opened small tags that never closed.
    /// </summary>
    private static int IndexOfLinkBracket(string text, string bracket, int from, bool skipRuns)
    {
        for (int at = text.IndexOf(bracket, from, StringComparison.Ordinal); at >= 0; at = text.IndexOf(bracket, at + 1, StringComparison.Ordinal))
        {
            bool isRun = skipRuns && ((at > 0 && text[at - 1] == bracket[0]) || (at + 1 < text.Length && text[at + 1] == bracket[0]));
            if (!isRun) return at;
        }
        return -1;
    }

    /// <summary>
    /// One Torat Emet block as drawing, search and text read it (the scanner's heading text does the same steps): runs of one bracket collapse (but the book's markup
    /// brackets and <see cref="LateBrackets"/>), the rules apply, then runs of <see cref="LateBrackets"/> collapse with the rules' tags kept.
    /// </summary>
    public string Decode(string text)
    {
        text = Apply(ToratEmetFormat.CollapseBracketRuns(text, RuleBrackets + LateBrackets));
        if (LateBrackets.Length > 0) text = ToratEmetFormat.CollapseBracketRuns(text, RuleBrackets, hasTags: true, only: LateBrackets);
        return ToratEmetTaamim.Decode(text);     // after the rules, as the program's final pass does: a rule never rewrites the taamim font span
    }

    /// <summary>The replacement passes on text without a line mark (heading text for the contents).</summary>
    public string ApplyText(string text)
    {
        return ApplyPassesOutsideLinkTargets(ApplyLinks(ToratEmetReference.ApplyExportMarkers(text)));
    }

    // the links' own hrefs are percent-encoded ("%AA", "%BB"...): a rule code such as AA or BB must not rewrite inside them (it opened a <small> that never closed and every later line carried it)
    private static readonly System.Text.RegularExpressions.Regex LinkTarget = new(
        "href=\"#torat-emet(?:-id)?:[^\"]*\"", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    private string ApplyPassesOutsideLinkTargets(string text)
    {
        if (text.IndexOf("href=\"#torat-emet", StringComparison.Ordinal) < 0) return ApplyPasses(text);
        var result = new StringBuilder(text.Length + 16);
        int done = 0;
        foreach (System.Text.RegularExpressions.Match target in LinkTarget.Matches(text))
        {
            result.Append(ApplyPasses(text.Substring(done, target.Index - done))).Append(target.Value);
            done = target.Index + target.Length;
        }
        return result.Append(ApplyPasses(text.Substring(done))).ToString();
    }

    private string ApplyPasses(string text)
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
    /// <summary>The font size of a heading of this mark (a label: '!'), as em of the 16 px body; null for a mark without an option level (the dollar title).</summary>
    public string? HeadingSize(char mark) => OptionLevel(mark) is int l and > 0 ? Em(Pixels(l)) : null;
    public bool IsHeadingCentered(char mark) => OptionLevel(mark) is int l and > 0 && _headingCentered[l];
}
