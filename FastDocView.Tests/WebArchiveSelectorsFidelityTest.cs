using System.Text;
using System.Text.RegularExpressions;
using FastDocView;
using FastDocView.Markup;

namespace FastDocView.Tests;

/// <summary>
/// A web archive's sheet beyond Word's own rules (test-data/word-mhtml/css-selectors-v1.mht, hand-written): attribute selectors,
/// sibling combinators, structural pseudo-classes, pseudo-elements and @media print. Word's print ignores all of them
/// (css-selectors-v1.pdf: only the plain class rules colour the controls); Edge's print applies them (css-selectors-v1-edge.pdf,
/// msedge --headless --print-to-pdf) - a browser's archive is printed as the browser prints it, so the expectations are Edge's.
/// Then the same body repeated many times is read windowed (sidecar spans rescanned, shuffled windows) and must equal the
/// in-memory read: the selector state the index pass keeps per block reproduces the continuous resolution.
/// </summary>
public static class WebArchiveSelectorsFidelityTest
{
    private static string Fixture => Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-mhtml", "css-selectors-v1.mht");

    public static void Run()
    {
        TestReport.Step("Web archive selectors: attribute, sibling, structural, pseudo-elements, @media print (Edge's print)");
        if (!File.Exists(Fixture)) { TestReport.Check(false, "test-data/word-mhtml/css-selectors-v1.mht present"); return; }
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Fixture, policy))
        {
            string all = string.Join("\n", document.RenderBlocks(0, document.BlockCount).Select(b => b.Html));
            string Tag(string text)
            {
                int at = all.IndexOf(">" + text, StringComparison.Ordinal);
                if (at < 0) return "";
                int start = all.LastIndexOf('<', at);
                return all.Substring(start, at + 1 - start);
            }
            void Expect(string text, string what, params string[] wanted)
                => TestReport.Check(Tag(text) is { Length: > 0 } tag && wanted.All(w => w.StartsWith("!", StringComparison.Ordinal) ? !tag.Contains(w.Substring(1)) : tag.Contains(w)), $"css-selectors: {what} [{Tag(text)}]");
            Expect("Case attr-present", "[title] underlines", "text-decoration:underline;", "!color:");
            Expect("Case attr-exact", "[title=\"exact\"] red, [title] still underlines", "text-decoration:underline;", "color:#C00000;");
            Expect("Case attr-dash", "[lang|=en] bold", "font-weight:bold;");
            Expect("Case attr-word", "[class~=word] italic", "font-style:italic;");
            Expect("Case attr-prefix", "[data-x^=pre] blue", "color:#0070C0;", "!#00B050");
            Expect("Case attr-suffix", "[data-x$=suf] green", "color:#00B050;", "!#0070C0");
            Expect("Case attr-substring", "[data-x*=mid] spaced", "letter-spacing:3pt;");
            Expect("Case adjacent", "h2 + p across blocks purple", "color:#7030A0;");
            Expect("Case general-sibling", "h2 ~ p.later across blocks small caps, not adjacent", "font-variant:small-caps;", "!#7030A0");
            Expect("Item one", "li:nth-child(odd) underlines the first item", "text-decoration:underline;", "!font-weight", "!color");
            Expect("Item two", "li:nth-child(2) bold", "font-weight:bold;", "!underline");
            Expect("Item three", "li:last-child red, odd underlined", "text-decoration:underline;", "color:#C00000;");
            Expect("Only item", "li:only-child green, odd underlined", "text-decoration:underline;", "color:#00B050;");
            Expect("Cell A", "td:first-of-type yellow", "background:#FFFF00;", "!font-weight");
            Expect("Cell B", "a middle cell neither", "!background", "!font-weight");
            Expect("Cell C", "td:last-of-type bold", "font-weight:bold;", "!background");
            Expect("Case media", "@media print applies, @media screen does not", "color:#00B050;", "!#C00000");
            Expect("Case screen-only", "@media screen display:none does not print", "!display:none");
            Expect("Case print-hide", "@media print display:none hides", "display:none;");
            Expect("Control one", "a plain class rule before them", "color:#C00000;");
            Expect("Control two", "a plain class rule after them", "color:#0070C0;");
            // ::before / ::after are drawn as real spans (their text is DOM text the highlighter marks); the rule's other declarations style the span
            Match before = Regex.Match(document.Stylesheet, @"\[data-wa-gb~=""(\d+)""\] \{ color:#C00000; \}");
            Match after = Regex.Match(document.Stylesheet, @"\[data-wa-ga~=""(\d+)""\] \{ color:#0070C0; \}");
            Match letter = Regex.Match(document.Stylesheet, @"\[data-wa-pe~=""(\d+)""\]::first-letter \{ font-size:200%;color:#C00000; \}");
            Match line = Regex.Match(document.Stylesheet, @"\[data-wa-pe~=""(\d+)""\]::first-line \{ text-transform:uppercase; \}");
            TestReport.Check(before.Success && after.Success && letter.Success && line.Success, "css-selectors: the pseudo-element rules are in the page stylesheet with their content " + string.Join(" | ", document.Stylesheet.Split((char)10).Where(l => l.Contains("data-wa-"))));
            string plainRules = string.Join("\n", document.Stylesheet.Split((char)10).Where(l => !l.Contains(":is(table")));
            TestReport.Check(!plainRules.Contains("::before { content:\"") && !plainRules.Contains("::after { content:\"")
                             && document.Stylesheet.Contains("[data-wa-gb], .word-document [data-wa-ga] { user-select: none;"),
                             "css-selectors: no generated text left in CSS; the boxes are not selectable (Edge copies without generated content)");
            if (before.Success && after.Success && letter.Success && line.Success)
            {
                TestReport.Check(all.Contains($"<span data-wa-gb=\"{before.Groups[1].Value}\">[B] </span>Case before"), "css-selectors: ::before drawn as the element's first content, its string as text");
                TestReport.Check(all.Contains($"suffixed.<span data-wa-ga=\"{after.Groups[1].Value}\"> [A]</span></p>"),
                                 "css-selectors: ::after drawn as the element's last content, its string as text");
                Expect("Case first-letter", "::first-letter on its element", $"data-wa-pe=\"{letter.Groups[1].Value}\"");
                Expect("Case first-line", "::first-line on its element", $"data-wa-pe=\"{line.Groups[1].Value}\"");
            }
            TestReport.Check(!all.Contains("data-fdv-s") && !all.Contains("fdv-root"), "css-selectors: the index pass's state never reaches the page");
            // search and text follow what is printed: generated content found, a hidden paragraph not
            TestReport.Check(Hits(document, "[B] Case before") == 1 && Hits(document, "suffixed. [A]") == 1, "css-selectors: search finds ::before / ::after text with the element's own");
            TestReport.Check(Hits(document, "hidden in print") == 0 && Hits(document, "hidden on screen only") == 1, "css-selectors: search skips what @media print hides, finds what only the screen hides");
            string documentText = WordDocumentText.GetText(document);
            TestReport.Check(documentText.Contains("[B] Case before") && !documentText.Contains("hidden in print"), "css-selectors: GetText shows what the page shows");
        }

        string css = File.ReadAllText(Fixture);
        int open = css.IndexOf("<style>", StringComparison.Ordinal) + 7, close = css.IndexOf("</style>", StringComparison.Ordinal);
        string normalized = WebArchiveStylesheet.Normalize(css.Substring(open, close - open));
        TestReport.Check(WebArchiveStylesheet.Normalize(normalized) == normalized && normalized.Contains("li:last-child") && !normalized.Contains("@media"),
                         "css-selectors: the stored sheet reads back the same (matching @media flattened)");
        TestReport.Check(MatchesPrint("print") && MatchesPrint("all") && !MatchesPrint("screen") && MatchesPrint("not screen") && !MatchesPrint("not print")
                         && MatchesPrint("screen, print") && MatchesPrint("print and (orientation: portrait)") && !MatchesPrint("print and (orientation: landscape)")
                         && MatchesPrint("(min-width: 600px)") && !MatchesPrint("(min-width: 1000px)") && MatchesPrint("(max-width: 8in)") && !MatchesPrint("print and (hover: hover)")
                         && MatchesPrint("(color)") && !MatchesPrint("(monochrome)"),
                         "css-selectors: @media queries evaluated for Edge's print (Letter, 1 cm margins)");

        Windowed();
        CrossBlock();
        FirstOpenProvisional();
        GeneratedBoxes();
        OwnVisibility();
        ContentFunctions();
    }

    /// <summary>
    /// ::before / ::after drawn as spans: the drawn text and the shown text (search, GetText) are the same strings at the same
    /// places, so the page's highlighter (which marks the drawn HTML's text) marks exactly what the search counts.
    /// </summary>
    private static void GeneratedBoxes()
    {
        TestReport.Step("Web archive selectors: ::before / ::after as real spans (search, text and highlight one path)");
        static string TextOf(string html) => System.Net.WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]*>", ""));
        var sheet = WebArchiveStylesheet.Parse(
            "q.a::before { content: open-quote \"x\" close-quote; }\n"
            + "p.b::before { content: \"one\"; } p.b.c::before { content: none; }\n"
            + "div.clear::after { content: \"\"; display: block; clear: both; }\n"
            + "p.hide { display: none; } p.hide::after { content: \"Secret\"; }\n"
            + "p.amp::before { content: \"<&>\"; font-weight: bold; }\n"
            + "br::before { content: \"Void\"; }\n"
            + "table::before { content: \"Tab\"; } table::after { content: \"End\"; } tbody::before { content: \"Body\"; }\n"
            + "tr::before { content: \"Row\"; color: red; } colgroup::before { content: \"Cols\"; } optgroup::before { content: \"Group\"; }\n"
            + "div.sc { color: blue; }\n"
            + "p.bn::before { content: \"Bnone\"; display: none; } p.bn.back::before { display: inline; }\n"
            + "p.bv::before { content: \"Binv\"; } p.bv::before { visibility: hidden; } p.bv::after { content: \"Avis\"; visibility: hidden; } p.bv.on::after { visibility: visible; }\n");
        var shown = new StringBuilder();
        string html = MarkupBlockRenderer.Render("", "<p><q class=\"a\">in</q></p><p class=\"b c\">none wins</p><div class=\"clear\">box</div>"
            + "<div><p class=\"hide\">gone</p>tail</div><p class=\"amp\">amp</p><p>a<br>b</p>"
            + "<p class=\"bn\">bn</p><p class=\"bn back\">bb</p><p class=\"bv on\">bv</p>", false, sheet, new MarkupBlockRenderer.NextBlock(-1), shown);
        TestReport.Check(html.Contains("<span data-wa-gb=\"") && html.Contains("<span data-wa-q=\"open-quote\"></span>x<span data-wa-q=\"close-quote\"></span></span>in</q>"),
                         "generated boxes: quote keywords drawn by CSS around the string, the string as text [" + html + "]");
        TestReport.Check(!html.Contains(">one<"), "generated boxes: a later content:none wins the cascade (no box)");
        TestReport.Check(Regex.IsMatch(html, "box<span data-wa-ga=\"\\d+\"></span></div>"), "generated boxes: an empty string still draws its box (clearfix)");
        TestReport.Check(html.Contains("&lt;&amp;&gt;</span>amp"), "generated boxes: the string is encoded text");
        TestReport.Check(!html.Contains("Void") && !shown.ToString().Contains("Void"), "generated boxes: none on void elements (no content box there)");
        // table parts: Edge draws the boxes in anonymous table boxes (real cells here); colgroup / optgroup: Edge draws none, so none is searched
        var tableShown = new StringBuilder();
        string table = MarkupBlockRenderer.Render("", "<table><colgroup><col></colgroup><tbody><tr><td>c</td></tr></tbody></table><optgroup label=\"g\">o</optgroup>",
                                                  false, sheet, new MarkupBlockRenderer.NextBlock(-1), tableShown);
        const string Cell = "<td data-wa-cell><span data-wa-g";
        TestReport.Check(Regex.IsMatch(table, "^<table[^>]*><tbody data-wa-cell><tr data-wa-cell>" + Cell + "b=\"\\d+\">Tab</span></td></tr></tbody>")
                         && Regex.IsMatch(table, "<tbody[^>]*><tr data-wa-cell>" + Cell + "b=\"\\d+\">Body</span></td></tr><tr[^>]*>" + Cell + "b=\"\\d+\">Row</span></td><td>c</td>")
                         && Regex.IsMatch(table, "<tbody data-wa-cell><tr data-wa-cell>" + Cell + "a=\"\\d+\">End</span></td></tr></tbody></table>"),
                         "generated boxes: table / row group / row boxes drawn in anonymous cells [" + table + "]");
        TestReport.Check(!table.Contains("Cols") && !table.Contains("Group") && TextOf(table) == TextOf(tableShown.ToString()) && TextOf(table) == "TabBodyRowcEndo",
                         $"generated boxes: no colgroup / optgroup box, drawn text = shown text [{TextOf(table)}] vs [{TextOf(tableShown.ToString())}]");
        TestReport.Check(sheet.PseudoElementCss.Contains("[data-wa-cell] { border: 0 !important;") && !sheet.PseudoElementCss.Contains(":is("), "generated boxes: anonymous table boxes have no border / padding");
        // "<div/>" opens the div (the HTML parser ignores the slash on a non-void HTML element): its style reaches the text after it
        string selfClosed = MarkupBlockRenderer.Render("", "<div class=\"sc\"/>after<p>p2</p>", false, sheet, new MarkupBlockRenderer.NextBlock(-1), null);
        TestReport.Check(Regex.IsMatch(selfClosed, "^<div[^>]*color:blue[^>]*>after<p>p2</p></div>$"), "self-closed div opens (as Edge parses it) [" + selfClosed + "]");
        string shownText = TextOf(shown.ToString());
        TestReport.Check(!shownText.Contains("Secret") && shownText.Contains("xin") && shownText.Contains("<&>amp"),
                         "generated boxes: shown text skips a hidden element's ::after [" + shownText + "]");
        // a ::before rule's own display:none draws no box (Edge: none) and shows no text; a later display wins it back;
        // visibility:hidden keeps the box (its room) but its text is not shown, and the span is marked hidden for the highlighter
        TestReport.Check(!html.Contains("Bnone</span>bn<") && !shownText.Contains("Bnonebn") && html.Contains("Bnone</span>bb<") && shownText.Contains("Bnonebb"),
                         "generated boxes: ::before display:none draws no box, a later display:inline draws it [" + shownText + "]");
        TestReport.Check(Regex.IsMatch(html, "<span data-wa-gb=\"[0-9 ]+\" data-wa-hidden>Binv</span>bv<span data-wa-ga=\"[0-9 ]+\" data-wa-visibility=\"visible\">Avis</span>") && !shownText.Contains("Binv") && shownText.Contains("bvAvis"),
                         "generated boxes: ::before visibility:hidden drawn, marked data-wa-hidden, not shown; a later visible wins on ::after [" + html + "]");
        TestReport.Check(Regex.IsMatch(html, "<p[^>]*display:none[^>]*data-wa-hidden[^>]*>gone<"), "hidden element: drawn with data-wa-hidden (the highlighter skips it)");
        // outside the elements marked hidden, the drawn text is exactly the shown text
        string drawnVisible = TextOf(Regex.Replace(html, "<(\\w+)[^>]*data-wa-hidden[^>]*>.*?</\\1>", ""));
        TestReport.Check(drawnVisible == shownText, $"generated boxes: drawn text = shown text [{drawnVisible}] vs [{shownText}]");
        TestReport.Check(sheet.PseudoElementCss.Contains("[data-wa-gb~=") && sheet.PseudoElementCss.Contains("font-weight:bold;") && !sheet.PseudoElementCss.Contains("content:\""),
                         "generated boxes: the page rules style the spans, no generated text in CSS");
    }

    /// <summary>
    /// An element's own visibility:hidden / collapse (headless Edge 2026-11-29, window.find: "vishidden" / "viscollapse" not found, a
    /// visibility:visible child inside a hidden parent found): drawn (its room kept, marked data-wa-visibility), its text not shown;
    /// inherited by children and ::before / ::after boxes unless they set their own; inline style wins over the sheet unless !important.
    /// </summary>
    private static void OwnVisibility()
    {
        TestReport.Step("Web archive selectors: an element's own visibility:hidden (drawn, not searched, not marked)");
        static string TextOf(string html) => System.Net.WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]*>", ""));
        var sheet = WebArchiveStylesheet.Parse(
            "span.h { visibility: hidden; } span.c { visibility: collapse; } span.v { visibility: visible; }\n"
            + "span.hb::before { content: \"Inh\"; } span.hv::before { content: \"Own\"; visibility: visible; }\n"
            + "span.imp { visibility: hidden !important; }\n");
        var shown = new StringBuilder();
        string html = MarkupBlockRenderer.Render("", "<p>alpha <span class=\"h\">gone1</span> <span class=\"c\">gone2</span> beta</p>"
            + "<p><span class=\"h\">out <span class=\"v\">back</span> out2</span></p>"
            + "<p><span class=\"h hb\">x</span><span class=\"h hv\">y</span></p>"
            + "<p><span class=\"h\" style=\"visibility:visible\">inl</span><span class=\"imp\" style=\"visibility:visible\">impwins</span><span class=\"imp\" style=\"visibility:visible !important\">inlimp</span></p>"
            + "<div style=\"visibility:hidden\"><p>blockgone</p></div><p>after</p>",
            false, sheet, new MarkupBlockRenderer.NextBlock(-1), shown);
        string shownText = TextOf(shown.ToString());
        TestReport.Check(shownText.Contains("alpha") && shownText.Contains("beta") && !shownText.Contains("gone1") && !shownText.Contains("gone2"),
                         $"own visibility: hidden / collapse text not shown [{shownText}]");
        TestReport.Check(html.Contains("visibility:hidden;") && Regex.IsMatch(html, "<span[^>]*data-wa-visibility=\"hidden\"[^>]*>gone1<"),
                         "own visibility: drawn with its style (room kept) and marked data-wa-visibility=\"hidden\" [" + html + "]");
        TestReport.Check(shownText.Contains("back") && !shownText.Contains("out") && Regex.IsMatch(html, "<span[^>]*data-wa-visibility=\"visible\"[^>]*>back<"),
                         $"own visibility: a visible child of a hidden parent is shown, marked visible [{shownText}]");
        TestReport.Check(!shownText.Contains("Inh") && shownText.Contains("Own") && !shownText.Contains("x") && !shownText.Contains("y"),
                         $"own visibility: a ::before box inherits it unless it sets its own [{shownText}]");
        TestReport.Check(shownText.Contains("inl") && !shownText.Contains("impwins") && shownText.Contains("inlimp"), $"own visibility: inline wins over the sheet, a sheet !important over inline, an inline !important over that [{shownText}]");
        TestReport.Check(!shownText.Contains("blockgone") && shownText.Contains("after"),
                         $"own visibility: inherited into child blocks [{shownText}]");
        // across blocks: an element reopened from the previous block keeps its visibility for the text of this block
        var reopenedShown = new StringBuilder();
        MarkupBlockRenderer.Render("<span class=\"h\">", "still gone<span class=\"v\">seen</span>", false, sheet, new MarkupBlockRenderer.NextBlock(-1), reopenedShown);
        TestReport.Check(TextOf(reopenedShown.ToString()) == "seen", $"own visibility: a reopened hidden element hides this block's text [{TextOf(reopenedShown.ToString())}]");
    }

    /// <summary>
    /// content functions (headless Edge 2026-11-29, getComputedStyle(::before).content): counter() / counters() win over a lower rule's
    /// string ("counter(x) \"HIGHSTR\""), attr(data-x) draws the attribute ("ATTRVALHIGHA"), an unknown function (frob()) is dropped at
    /// parse time so the lower string wins ("LOWBAD").
    /// </summary>
    private static void ContentFunctions()
    {
        TestReport.Step("Web archive selectors: content functions in the cascade (attr drawn, counter wins, unknown dropped)");
        static string TextOf(string html) => System.Net.WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]*>", ""));
        string sheetText =
            ".c::before { content: \"LOWSTR\"; } p.c::before { content: counter(x) \"HIGHSTR\"; }\n"
            + ".cs::before { content: \"LOWCS\"; } p.cs::before { content: counters(y, \".\") \"HIGHCS\"; }\n"
            + ".a::before { content: \"LOWA\"; } p.a::before { content: attr(data-x) \"HIGHA\"; }\n"
            + ".m::before { content: \"LOWM\"; } p.m::before { content: \"[\" attr(data-missing) \"]\"; }\n"
            + ".bad::before { content: \"LOWBAD\"; } p.bad::before { content: frob(1) \"HIGHBAD\"; }\n"
            + ".alt::before { content: \"LOWALT\"; } p.alt::before { content: \"Shown\" / \"Alt\"; }\n"
            + ".u::before { content: \"LOWU\"; } p.u::before { content: url(x.png); }\n";
        var sheet = WebArchiveStylesheet.Parse(sheetText);
        var shown = new StringBuilder();
        string html = MarkupBlockRenderer.Render("", "<p class=\"c\">c</p><p class=\"cs\">cs</p><p class=\"a\" data-x=\"A&lt;V\">a</p><p class=\"m\">m</p>"
            + "<p class=\"bad\">b</p><p class=\"alt\">t</p><p class=\"u\">u</p>", false, sheet, new MarkupBlockRenderer.NextBlock(-1), shown);
        string drawn = TextOf(html), shownText = TextOf(shown.ToString());
        TestReport.Check(drawn == shownText, $"content functions: drawn text = shown text [{drawn}] vs [{shownText}]");
        TestReport.Check(shownText.Contains("HIGHSTRc") && !shownText.Contains("LOWSTR") && shownText.Contains("HIGHCScs") && !shownText.Contains("LOWCS"),
                         $"content functions: counter() / counters() keep the declaration (it wins), the counter draws nothing [{shownText}]");
        TestReport.Check(shownText.Contains("A<VHIGHAa") && !shownText.Contains("LOWA") && html.Contains("A&lt;VHIGHA"),
                         $"content functions: attr() draws the attribute as text [{shownText}]");
        TestReport.Check(shownText.Contains("[]m") && !shownText.Contains("LOWM"), $"content functions: a missing attribute draws an empty string [{shownText}]");
        TestReport.Check(shownText.Contains("LOWBADb") && !shownText.Contains("HIGHBAD"), $"content functions: an unknown function drops the declaration (the lower wins) [{shownText}]");
        TestReport.Check(shownText.Contains("Shownt") && !shownText.Contains("Alt") && !shownText.Contains("LOWALT"), $"content functions: \"/ alt\" text is not drawn [{shownText}]");
        TestReport.Check(!shownText.Contains("LOWU") && !html.Contains("x.png"), $"content functions: url() wins, loads nothing [{shownText}]");
        // the index stores the checked sheet (Normalize) and parses it again: the same drawing from it
        string again = MarkupBlockRenderer.Render("", "<p class=\"c\">c</p><p class=\"cs\">cs</p><p class=\"a\" data-x=\"A&lt;V\">a</p><p class=\"m\">m</p>"
            + "<p class=\"bad\">b</p><p class=\"alt\">t</p><p class=\"u\">u</p>", false, WebArchiveStylesheet.Parse(WebArchiveStylesheet.Normalize(sheetText)),
            new MarkupBlockRenderer.NextBlock(-1), null);
        TestReport.Check(TextOf(again) == drawn, $"content functions: the normalized sheet draws the same [{TextOf(again)}] vs [{drawn}]");
    }

    private static string CrossBlockFixture => Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-mhtml", "css-crossblock-v1.mht");

    /// <summary>
    /// Later-sibling pseudo-classes whose answer lies in blocks a window does not read (test-data/word-mhtml/css-crossblock-v1.mht, Edge print: css-crossblock-v1-edge.pdf;
    /// hand-written; every expectation checked against that PDF): :nth-last-child / :nth-last-of-type /
    /// :last-of-type / :only-of-type when the parent goes on into the next block, :last-child on elements that
    /// span blocks, :only-of-type under body. The index pass records each spanning element's end; every policy and every
    /// one-block window must draw the same.
    /// </summary>
    private static void CrossBlock()
    {
        TestReport.Step("Web archive selectors: later-sibling pseudo-classes across blocks (index-time element ends)");
        if (!File.Exists(CrossBlockFixture)) { TestReport.Check(false, "test-data/word-mhtml/css-crossblock-v1.mht present"); return; }
        string cache = Path.Combine(TestReport.OutputDirectory, "css-crossblock-cache-" + Guid.NewGuid().ToString("N"));
        try
        {
            foreach ((string name, WordIndexPolicy policy) in new[]
                     {
                         ("in memory", new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory, CacheDirectory = cache }),
                         ("on demand", new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache, IndexesOnDemand = true }),
                         ("sidecar", new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache }),
                     })
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(CrossBlockFixture, policy);
                if (!document.IsIndexComplete) document.ScanAhead(int.MaxValue / 2);
                // one block per window, from the end backwards: no window sees a later sibling's block
                var blocks = new string[document.BlockCount];
                for (int block = document.BlockCount - 1; block >= 0; block--) blocks[block] = document.RenderBlocks(block, 1)[0].Html;
                string all = string.Join("\n", blocks);
                string Tag(string text)
                {
                    int at = all.IndexOf(">" + text, StringComparison.Ordinal);
                    if (at < 0) return "";
                    int start = all.LastIndexOf('<', at);
                    return all.Substring(start, at + 1 - start);
                }
                void Expect(string text, string what, params string[] wanted)
                    => TestReport.Check(Tag(text) is { Length: > 0 } tag && wanted.All(w => w.StartsWith("!", StringComparison.Ordinal) ? !tag.Contains(w.Substring(1)) : tag.Contains(w)),
                                        $"css-crossblock ({name}): {what} [{Tag(text)}]");
                Expect("Item A", "no later-sibling rule on the first of four", "!color:", "!font-weight", "!text-decoration");
                Expect("Item B", ":nth-last-of-type(3)", "text-decoration:underline;", "!color:");
                Expect("Item C", ":nth-last-child(2) while the list goes on", "color:#112233;", "!font-weight");
                Expect("Item D", ":last-of-type", "font-weight:bold;");
                Expect("Lone item", ":only-of-type", "color:#00B050;", "font-weight:bold;");
                Expect("Only para", ":only-of-type and :last-of-type while its div goes on", "color:#445566;", "font-style:italic;");
                Expect("First of two", "not :only-of-type, not :last-of-type", "!color:", "!font-style");
                Expect("Second of two", ":last-of-type with a heading after it", "font-style:italic;", "!color:");
                Expect("Last paragraph", ":only-of-type under body", "color:#445566;", "font-style:italic;");
                Expect("Inner two", ":last-of-type inside a div that spans blocks", "font-style:italic;");
                Expect("After inner2", ":only-of-type after a spanning div", "color:#445566;", "font-style:italic;");
                MatchCollection hollow = Regex.Matches(all, "<div[^>]*hollow[^>]*>");
                TestReport.Check(hollow.Count >= 1 && hollow.Cast<Match>().All(m => m.Value.Contains("border-top")),
                                 $"css-crossblock ({name}): :empty on a div in its own block ({string.Join(" ", hollow.Cast<Match>().Select(m => m.Value))})");
                MatchCollection inner = Regex.Matches(all, "<div[^>]*class=\"?inner\"?[ >][^>]*>|<div[^>]*class=\"?inner\"?>");
                TestReport.Check(inner.Count >= 2 && inner.Cast<Match>().All(m => m.Value.Contains("color:#AA0000;")),
                                 $"css-crossblock ({name}): :last-child on a div that spans blocks, in every block it shows in ({inner.Count}: {string.Join(" ", inner.Cast<Match>().Select(m => m.Value))})");
                MatchCollection inner2 = Regex.Matches(all, "<div[^>]*inner2[^>]*>");
                TestReport.Check(inner2.Count >= 2 && inner2.Cast<Match>().All(m => !m.Value.Contains("#BB0000")),
                                 $"css-crossblock ({name}): a spanning div with a later sibling is no :last-child ({string.Join(" ", inner2.Cast<Match>().Select(m => m.Value))})");
            }
        }
        finally
        {
            if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
        }
    }

    /// <summary>A web archive whose body is one long div: its first paragraph's later-sibling rules depend on the div's end.</summary>
    internal static string WriteLongParentArchive(string path, int paragraphs)
    {
        const string Boundary = "----=_NextPart_01DB0000.00000002";
        var body = new StringBuilder(paragraphs * 40);
        body.Append("MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=\"").Append(Boundary).Append("\"\r\n\r\n--").Append(Boundary).Append("\r\n")
            .Append("Content-Location: file:///C:/css-provisional.htm\r\nContent-Transfer-Encoding: 8bit\r\nContent-Type: text/html; charset=\"us-ascii\"\r\n\r\n")
            .Append("<html>\r\n<head>\r\n<style>\r\n<!--\r\n")
            .Append("div.long > p:nth-last-of-type(").Append(paragraphs).Append(") { color:#2E7D32; }\r\n")
            .Append("div.long > p:last-child { font-weight:bold; }\r\n-->\r\n</style>\r\n</head>\r\n<body>\r\n<div class=long>\r\n");
        for (int i = 1; i <= paragraphs; i++) body.Append("<p>Paragraph ").Append(i).Append("</p>\r\n");
        body.Append("</div>\r\n</body>\r\n</html>\r\n\r\n--").Append(Boundary).Append("--\r\n");
        File.WriteAllText(path, body.ToString(), new UTF8Encoding(false));
        return path;
    }

    /// <summary>
    /// A first open still indexing: a block drawn before its parent's end is recorded gets no later-sibling style and is marked
    /// provisional; once the index is complete the same block is drawn with the style and is final (the host refetches provisional blocks).
    /// </summary>
    private static void FirstOpenProvisional()
    {
        TestReport.Step("Web archive selectors: blocks drawn before a parent's end are provisional on a first open");
        const int Paragraphs = 40000;
        string path = WriteLongParentArchive(Path.Combine(TestReport.OutputDirectory, "css-provisional-v1-" + Guid.NewGuid().ToString("N") + ".mht"), Paragraphs);
        string cache = Path.Combine(TestReport.OutputDirectory, "css-provisional-cache-" + Guid.NewGuid().ToString("N"));
        try
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache, IndexesOnDemand = true });
            bool wasPartial = !document.IsIndexComplete;
            WordDocumentBlockHtml early = document.RenderBlocks(0, 2).First(b => b.Html.Contains("Paragraph 1<"));
            TestReport.Check(wasPartial, "css-provisional: the first open indexes on demand");
            TestReport.Check(early.IsProvisional && !early.Html.Contains("#2E7D32"),
                             $"css-provisional: the first paragraph drawn before the div's end is provisional, without the style ({early.IsProvisional})");
            document.ScanAhead(int.MaxValue / 2);
            TestReport.Check(document.IsIndexComplete, "css-provisional: the index completes");
            WordDocumentBlockHtml again = document.RenderBlocks(early.BlockIndex, 1)[0];
            TestReport.Check(!again.IsProvisional && again.Html.Contains("color:#2E7D32;"),
                             $"css-provisional: drawn again after the index completes it has :nth-last-of-type({Paragraphs}) and is final");
            WordDocumentBlockHtml last = document.RenderBlocks(document.BlockCount - 1, 1)[0];
            TestReport.Check(!last.IsProvisional && last.Html.Contains("font-weight:bold;"), "css-provisional: the last paragraph has :last-child");
            TestReport.Check(document.RenderBlocks(0, document.BlockCount).All(b => !b.IsProvisional), "css-provisional: no block is provisional on a complete index");
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
            if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
        }
    }

    private static bool MatchesPrint(string query) => WebArchiveStylesheet.Normalize("@media " + query + " { p { color:red; } }").Contains("color:red");

    /// <summary>The fixture's body repeated: every window read from rescanned spans equals the same window of the in-memory read.</summary>
    private static void Windowed()
    {
        const int Copies = 1500;
        string source = File.ReadAllText(Fixture);
        int bodyStart = source.IndexOf("<div class=WordSection1>", StringComparison.Ordinal), bodyEnd = source.IndexOf("</div>\r\n</body>", StringComparison.Ordinal) + 6;
        var big = new StringBuilder(source.Length * Copies / 2);
        big.Append(source, 0, bodyStart);
        for (int copy = 0; copy < Copies; copy++) big.Append(source, bodyStart, bodyEnd - bodyStart).Append("\r\n");
        big.Append(source, bodyEnd, source.Length - bodyEnd);
        string path = Path.Combine(TestReport.OutputDirectory, "css-selectors-windowed-v1-" + Guid.NewGuid().ToString("N") + ".mht");
        string cache = Path.Combine(TestReport.OutputDirectory, "css-selectors-cache-" + Guid.NewGuid().ToString("N"));
        try
        {
            File.WriteAllText(path, big.ToString(), new UTF8Encoding(false));
            List<string> expected;
            int expectedHits;
            using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory, CacheDirectory = cache }))
            {
                expected = document.RenderBlocks(0, document.BlockCount).Select(b => b.Html).ToList();
                expectedHits = Hits(document, "[B] Case before");
            }
            TestReport.Check(expectedHits == Copies, $"css-selectors windowed: every copy's generated text is found ({expectedHits})");
            TestReport.Check(expected.Count(h => h.Contains("color:#7030A0;")) == Copies && expected.Count(h => h.Contains("Item three") && h.Contains("color:#C00000;")) == Copies,
                             "css-selectors windowed: the sibling and last-child rules hold in every copy");
            foreach ((string name, WordIndexPolicy policy) in new[]
                     {
                         ("on demand", new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache, IndexesOnDemand = true }),
                         ("sidecar", new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache }),
                     })
            {
                if (name == "on demand" && Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
                if (!document.IsIndexComplete) document.ScanAhead(int.MaxValue / 2);
                var random = new Random(17);
                int mismatches = 0, checkedBlocks = 0;
                string firstMismatch = "";
                for (int round = 0; round < 60; round++)
                {
                    int first = random.Next(expected.Count);
                    IReadOnlyList<WordDocumentBlockHtml> window = document.RenderBlocks(first, 25);
                    for (int i = 0; i < window.Count; i++, checkedBlocks++)
                        if (window[i].Html != expected[first + i]) { mismatches++; if (firstMismatch.Length == 0) firstMismatch = $"block {first + i}: {window[i].Html} | expected {expected[first + i]}"; }
                }
                TestReport.Check(mismatches == 0 && checkedBlocks > 0, $"css-selectors windowed ({name}): {checkedBlocks} blocks in shuffled windows equal the continuous read ({mismatches} differ) {firstMismatch}");
            }
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
            if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
        }
    }

    private static int Hits(IWordWindowedDocument document, string query)
    {
        int hits = 0, from = 0;
        while (true)
        {
            WordDocumentSearchBatch batch = document.Search(query, WordDocumentSearchOptions.Default, from, 500);
            hits += batch.HitCounts.Sum();
            if (batch.ReachedEnd) return hits;
            from = batch.NextBlock;
        }
    }
}
