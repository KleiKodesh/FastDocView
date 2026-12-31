using FastDocView.Html;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// Theme fonts and colors (theme1.xml + settings.xml clrSchemeMapping / themeFontLang), underline
/// patterns and colors, emphasis marks — checked on the rendered CSS of the generator's sample
/// paragraphs. Expected values follow ECMA-376's own worked tint / shade examples (per-component
/// RGB: tint C' = 255 − (255 − C)·T/255, shade C' = C·S/255).
/// </summary>
public static class DocxThemeAndUnderlineTest
{
    public static void Run()
    {
        TestReport.Step("Theme fonts / colors, underline styles, emphasis marks (synthetic docx with theme1.xml)");
        // dark-theme variants: CIELAB lightness inverted, hue kept (Chromium LABColorFilter); the light value stays as written
        TestReport.Check(WordHtmlColor.DarkVariant(0, 0, 0) == (255, 255, 255), "dark variant: black text becomes white");
        (int whiteRed, int whiteGreen, int whiteBlue) = WordHtmlColor.DarkVariant(255, 255, 255);
        TestReport.Check(whiteRed < 48 && whiteRed == whiteGreen && whiteGreen == whiteBlue, "dark variant: white shading becomes a dark gray");
        (int red, int green, int blue) = WordHtmlColor.DarkVariant(0x80, 0, 0);
        TestReport.Check(red > green + 60 && red > blue + 60 && red > 0x80, "dark variant: dark red stays red, lighter");
        TestReport.Check(WordHtmlColor.Css("FF0000").StartsWith("light-dark(#FF0000,", StringComparison.Ordinal)
                         && WordHtmlColor.Css("yellow").StartsWith("light-dark(#ffff00,", StringComparison.Ordinal)
                         && WordHtmlColor.Css("transparent") == "transparent", "Css: light-dark(original, variant); unknown values unchanged");
        string markup = WordHtmlColor.ThemeAwareMarkup("<svg><rect fill=\"#FFFFFF\" stroke='#000' style=\"fill:url(#g1)\"/><use href=\"#abc\"/></svg><span style=\"background:linear-gradient(#ff0000,#00ff00);color:light-dark(#000000,#ffffff)\">#ffffff text</span>");
        string named = WordHtmlColor.ThemeAwareMarkup("<svg><path fill=\"yellow\" stroke=\"none\" class=\"red\"/></svg><span style=\"background:navy;font-family:Red\">red</span>");
        TestReport.Check(named.Contains("fill=\"light-dark(#ffff00,") && named.Contains("stroke=\"none\"") && named.Contains("class=\"red\"")
                         && named.Contains("background:light-dark(#000080,") && named.Contains("font-family:Red") && named.Contains(">red<"),
                         "ThemeAwareMarkup: named paint colours remapped only as paint values");
        TestReport.Check(WordHtmlColor.ThemeAwareMarkup("<span title=\"a&#160;b\" style=\"color:fed\">x</span>") == "<span title=\"a&#160;b\" style=\"color:fed\">x</span>",
                         "ThemeAwareMarkup: character references and hex-letter words are not colours");
        string allow = WordHtmlColor.ThemeAwareMarkup("<p data-x=\"#abcdef\" title=\"#fff red\" alt=\"#000\" bgcolor=\"#ffffff\"><style>.a { color: #000; } @media print { .b { border: 1px solid red } }</style></p>");
        TestReport.Check(allow.Contains("data-x=\"#abcdef\"") && allow.Contains("title=\"#fff red\"") && allow.Contains("alt=\"#000\"")
                         && allow.Contains("bgcolor=\"light-dark(#ffffff,") && allow.Contains(".a { color: light-dark(#000,") && allow.Contains("solid light-dark(#ff0000,"),
                         "ThemeAwareMarkup: only allowlisted attributes / colour properties, <style> sheets too");
        string functional = WordHtmlColor.ThemeAwareMarkup("<span style=\"color:rgb(255, 0, 0);background:rgba(0 0 0 / 50%);border-color:hsl(240deg 100% 50%)\">x</span>");
        TestReport.Check(functional.Contains("color:light-dark(rgb(255, 0, 0),#") && functional.Contains("background:light-dark(rgba(0 0 0 / 50%),rgba(255,255,255,0.5))")
                         && functional.Contains("border-color:light-dark(hsl(240deg 100% 50%),#"), "ThemeAwareMarkup: rgb() / rgba() / hsl() get the light-dark pair: " + functional);
        string nestedParentheses = "<span style=\"color:light-dark(rgb(1,2,3),rgb(4,5,6));background:url(a(b).png) red\">x</span>";
        string nestedParenthesesOut = WordHtmlColor.ThemeAwareMarkup(nestedParentheses);
        TestReport.Check(nestedParenthesesOut.StartsWith("<span style=\"color:light-dark(rgb(1,2,3),rgb(4,5,6));background:url(a(b).png) light-dark(#ff0000,", StringComparison.Ordinal),
                         "ThemeAwareMarkup: light-dark(...) and url(...) skipped to their matching parenthesis: " + nestedParenthesesOut);
        TestReport.Check(WordHtmlColor.ThemeAwareMarkup("<span style=\"color:rgb(var(--x))\">x</span>") == "<span style=\"color:rgb(var(--x))\">x</span>", "ThemeAwareMarkup: rgb(var()) left as written");
        TestReport.Check(WordHtmlColor.ThemeAwareMarkup("<span style=\"background:url(it's.png) red\">x</span>").Contains("url(it's.png) light-dark(#ff0000,")
                         && WordHtmlColor.ThemeAwareMarkup("<span style=\"color:rgb(NaN,0,0)\">x</span>") == "<span style=\"color:rgb(NaN,0,0)\">x</span>",
                         "ThemeAwareMarkup: an unquoted url() with a quote ends at its ')'; rgb(NaN) left as written");
        string onRed = WordHtmlColor.ThemeAwareMarkup("<span class=\"word-shape\"><svg><path fill=\"#FF0000\"/></svg><span class=\"text-box word-shape-text\">x</span></span>");
        string onWhite = WordHtmlColor.ThemeAwareMarkup("<span class=\"text-box\" style=\"background:#FFFFFF\">x</span>");
        TestReport.Check(onRed.StartsWith("<span class=\"word-shape " + WordHtmlColor.DarkTextOnFillClass + "\">", StringComparison.Ordinal)
                         && !onRed.Contains("word-shape-text " + WordHtmlColor.DarkTextOnFillClass) && !onWhite.Contains(WordHtmlColor.DarkTextOnFillClass),
                         "ThemeAwareMarkup: dark text on a red fill (light remapped), theme text on white (dark remapped)");
        const string tricky = "<!-- a > b <x fill=\"#000\"> --><a href=x/>t</a><br/><span class=\"word-shape\"><svg><path fill=\"#FF0000\"/></svg></span>";
        string trickyOut = WordHtmlColor.ThemeAwareMarkup(tricky);
        TestReport.Check(trickyOut.StartsWith("<!-- a > b <x fill=\"#000\"> --><a href=x/>t</a><br/><span class=\"word-shape " + WordHtmlColor.DarkTextOnFillClass + "\">", StringComparison.Ordinal),
                         "ThemeAwareMarkup: comments copied, '/' in an unquoted value is not self-closing");
        TestReport.Check(markup.Contains("fill=\"light-dark(#FFFFFF,") && markup.Contains("stroke='light-dark(#000,#ffffff)'")
                         && markup.Contains("url(#g1)") && markup.Contains("href=\"#abc\"") && markup.Contains("linear-gradient(light-dark(#ff0000,")
                         && markup.Contains("color:light-dark(#000000,#ffffff)\"") && markup.Contains(">#ffffff text<"),
                         "ThemeAwareMarkup: SVG / CSS colours in tags remapped; references, text and existing light-dark kept");
        string path = Path.Combine(TestReport.OutputDirectory, "synthetic-theme-v1-120.docx");
        SyntheticDocxGenerator.Write(path, 120, withThemeSamples: true);
        var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache") };
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);

        // cstheme="minorBidi" + themeFontLang bidi=he-IL → the minor font's "Hebr" face (Arial), not the explicit cs="David" and not the a:cs (empty)
        string themeFont = Html(document, SyntheticDocxGenerator.ThemeFontParagraph);
        TestReport.Check(themeFont.Contains("font-family:'Arial'"), "cstheme=minorBidi resolves to the theme's Hebrew face (Arial)");
        TestReport.Check(Regex.IsMatch(themeFont, "<span style=\"[^\"]*font-family:'Arial';\">") && !Regex.IsMatch(themeFont, "<span[^>]*David"), "the theme attribute wins over the explicit cs face (the w:rtl run takes szCs and the theme's Hebrew face)");

        // accent1 4472C4 with tint 99 → 8FAADC (val FF0000 is ignored); shd themeFill accent6 70AD47 shade 80 → 385724
        string themeColor = Html(document, SyntheticDocxGenerator.ThemeColorParagraph);
        TestReport.Check(themeColor.Contains("color:light-dark(#8FAADC,"), "themeColor accent1 + themeTint 99 → #8FAADC");
        TestReport.Check(!themeColor.Contains("#FF0000"), "explicit val / fill ignored when the theme resolves");
        TestReport.Check(themeColor.Contains("background-color:light-dark(#385724,"), "shd themeFill accent6 + themeFillShade 80 → #385724");

        // underline: double + explicit color; "none" stays off; wavyHeavy + themeColor text2 (→ t2 → dark2 44546A)
        string underline = Html(document, SyntheticDocxGenerator.UnderlineParagraph);
        TestReport.Check(underline.Contains("text-decoration:underline;text-decoration-style:double;text-decoration-color:light-dark(#00B050,"), "u double + color → text-decoration-style / -color");
        TestReport.Check(underline.Contains("</span> ללא קו<span"), "u none renders as plain text (no underline span)");
        TestReport.Check(underline.Contains("text-decoration-style:wavy;text-decoration-thickness:0.15em;text-decoration-color:light-dark(#44546A,"), "u wavyHeavy + themeColor text2 → wavy, thick, #44546A");

        // paragraph mark underlined (single) + run dotted: the run must re-declare the line, or the style has nothing to apply to
        string nested = Html(document, SyntheticDocxGenerator.UnderlinedParagraphMarkParagraph);
        TestReport.Check(nested.Contains("<span style=\"text-decoration:underline;text-decoration-style:dotted;\">"), "a differently patterned underline inside an underlined paragraph re-declares text-decoration");

        // emphasis marks
        string emphasis = Html(document, SyntheticDocxGenerator.EmphasisParagraph);
        TestReport.Check(emphasis.Contains("text-emphasis:filled dot;text-emphasis-position:under right;"), "em underDot → text-emphasis filled dot, under");
        TestReport.Check(emphasis.Contains("text-emphasis:filled sesame;") && !emphasis.Contains("sesame;text-emphasis-position"), "em comma → filled sesame above");

        // clrSchemeMapping: background1 → bg1 → light1 FFFFFF shade 80 → 808080; accent2 remapped to accent6 (70AD47) on a paragraph border
        string mapped = Html(document, SyntheticDocxGenerator.MappedColorParagraph);
        TestReport.Check(mapped.Contains("color:light-dark(#808080,"), "themeColor background1 + themeShade 80 → #808080 through clrSchemeMapping");
        TestReport.Check(mapped.Contains("#70AD47"), "pBdr themeColor accent2 follows clrSchemeMapping accent2=accent6");

        // a document without a theme part still renders explicit colors and fonts unchanged
        string plainPath = Path.Combine(TestReport.OutputDirectory, "synthetic-theme-v1-none-60.docx");
        SyntheticDocxGenerator.Write(plainPath, 60);
        using IWordWindowedDocument plain = WordWindowedDocumentOpener.Open(plainPath, policy);
        TestReport.Check(plain.RenderBlocks(0, 1)[0].Html.Contains("color:light-dark(#2F5496,"), "no theme part: explicit style color kept");
    }

    private static string Html(IWordWindowedDocument document, int blockIndex) => DocxFidelityTest.AsShown(document.RenderBlocks(blockIndex, 1)[0].Html);
}
