using System.Globalization;
using System.Xml.Linq;

namespace FastDocView.DocxHtml;

/// <summary>
/// settings.xml w:compat (ECMA-376 §17.15.3): the compatibility options the renderer acts on, read the way LibreOffice's
/// SettingsTable.cxx reads them. compatibilityMode comes from w:compatSetting name="compatibilityMode"
/// uri="http://schemas.microsoft.com/office/word"; when repeated the highest wins and only values above 10 count
/// (GetWordCompatibilityMode); absent means Word 2007 (12). The on/off options are CT_OnOff (present = on unless val is
/// false). settings.xml is a small part already parsed at every open (theme mapping, note formats), so these live with
/// the document parts and are not copied into the body index.
/// </summary>
public sealed class DocxCompatibilitySettings
{
    private static readonly XNamespace W = DocxStyleCascade.W;
    private const string WordCompatibilityUri = "http://schemas.microsoft.com/office/word";

    /// <summary>The Word version the document is laid out for: 11 (2003), 12 (2007, also when absent), 14 (2010), 15 (2013+).</summary>
    public int CompatibilityMode { get; } = 12;

    /// <summary>Whether settings.xml states a compatibility mode at all (LibreOffice keeps -1 then, and its "mode &lt;= 14" rules need 0 &lt; mode).</summary>
    public bool HasCompatibilityMode { get; }

    /// <summary>w:doNotExpandShiftReturn: a justified line ending in a manual line break is NOT stretched (Word's default stretches it).</summary>
    public bool DoesNotExpandShiftReturn { get; }
    /// <summary>w:splitPgBreakAndParaMark: the mark of a paragraph that ends with a page break stands on the next page as a line (LibreOffice SettingsTable.cxx
    /// GetSplitPgBreakAndParaMark, DomainMapper.cxx lcl_utext); without it the break is the next paragraph's.</summary>
    public bool SplitsPageBreakAndParagraphMark { get; }

    /// <summary>w:doNotUseHTMLParagraphAutoSpacing: auto spacing before / after is 100 twips instead of 280 (DomainMapper.cxx).</summary>
    public bool DoesNotUseHtmlParagraphAutoSpacing { get; }

    /// <summary>w:ulTrailSpace: underline the spaces at the end of a line too (Word's default leaves them plain).</summary>
    public bool UnderlinesTrailingSpaces { get; }

    /// <summary>compatSetting overrideTableStyleFontSizeAndJustification: the default paragraph style's 11 / 12 pt size and left alignment are not replaced by a table style's.</summary>
    public bool OverridesTableStyleFontSizeAndJustification { get; }

    /// <summary>w:compat w:noColumnBalance: text columns are not balanced at a section's end (LibreOffice SettingsTable.cxx:418-419, applied to every section in PropertyMap.cxx:903).</summary>
    public bool IsColumnBalanceOff { get; }

    /// <summary>Every w:compat child and compatSetting name present (for the formatting audit).</summary>
    public IReadOnlyList<string> PresentOptions { get; } = [];

    public static readonly DocxCompatibilitySettings Default = new(null);

    /// <summary>w:gutterAtTop (ECMA-376 17.15.1.49): the gutter is at the top of the page and takes nothing from the text width.</summary>
    public bool IsGutterAtTop { get; }

    /// <summary>
    /// w:evenAndOddHeaders (ECMA-376 17.10.1 / 17.15.1.35; CT_OnOff): even pages use their own header / footer. LibreOffice
    /// SettingsTable.cxx:282-283 (m_bEvenAndOddHeaders), read by the header import (DomainMapper_Impl.cxx:4385).
    /// </summary>
    public bool HasEvenAndOddHeaders { get; }

    /// <summary>
    /// w:mirrorMargins (ECMA-376 17.15.1.57; CT_OnOff): on even pages the left and right margins change places. LibreOffice
    /// SettingsTable.cxx:338-339 (m_bMirrorMargin) → PageStyleLayout_MIRRORED (writerfilter PropertyMap.cxx:1919-1921).
    /// </summary>
    public bool HasMirrorMargins { get; }

    /// <summary>w:defaultTabStop (ECMA-376 17.15.1.25): the interval of the default tab stops, twips; 720 when absent.</summary>
    public int DefaultTabStopTwips { get; } = 720;

    /// <summary>w:autoHyphenation (§17.15.1.10): the document hyphenates automatically (LibreOffice SettingsTable.cxx m_bAutoHyphenation → ParaIsHyphenation on the default style).</summary>
    public bool IsAutoHyphenation { get; }

    /// <summary>m:mathPr (ECMA-376 22.1.2.62): the document's equation settings.</summary>
    public Html.WordOfficeMathSettings Math { get; } = Html.WordOfficeMathSettings.Default;

    public DocxCompatibilitySettings(XDocument? settingsDocument)
    {
        Math = Html.WordOfficeMathSettings.FromOoxml(settingsDocument?.Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "mathPr" && e.Name.NamespaceName == Html.WordOfficeMathHtml.MathNamespace));
        if (settingsDocument?.Root?.Element(W + "autoHyphenation") is { } autoHyphenation) IsAutoHyphenation = DocxStyleCascade.IsOn(autoHyphenation.Attribute(W + "val"));
        if (DocxStyleCascade.TwipsAttribute(settingsDocument?.Root?.Element(W + "defaultTabStop"), "val") is > 0 and var tabStop) DefaultTabStopTwips = tabStop;
        if (settingsDocument?.Root?.Element(W + "evenAndOddHeaders") is { } evenAndOdd) HasEvenAndOddHeaders = DocxStyleCascade.IsOn(evenAndOdd.Attribute(W + "val"));
        if (settingsDocument?.Root?.Element(W + "mirrorMargins") is { } mirror) HasMirrorMargins = DocxStyleCascade.IsOn(mirror.Attribute(W + "val"));
        if (settingsDocument?.Root?.Element(W + "gutterAtTop") is { } gutterAtTop) IsGutterAtTop = DocxStyleCascade.IsOn(gutterAtTop.Attribute(W + "val"));
        XElement? compat = settingsDocument?.Root?.Element(W + "compat");
        if (compat is null) return;
        var present = new List<string>();
        int mode = -1;
        foreach (XElement option in compat.Elements())
        {
            if (option.Name == W + "compatSetting")
            {
                string? name = (string?)option.Attribute(W + "name");
                string? value = (string?)option.Attribute(W + "val");
                if (name is null) continue;
                present.Add(name);
                if ((string?)option.Attribute(W + "uri") != WordCompatibilityUri) continue;
                if (name == "compatibilityMode" && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int candidate) && candidate > 10 && candidate > mode)
                    mode = candidate;
                else if (name == "overrideTableStyleFontSizeAndJustification") OverridesTableStyleFontSizeAndJustification = value is "1" or "true" or "on";
                continue;
            }
            if (option.Name.Namespace != W) continue;
            present.Add(option.Name.LocalName);
            bool isOn = DocxStyleCascade.IsOn(option.Attribute(W + "val"));
            switch (option.Name.LocalName)
            {
                case "doNotExpandShiftReturn": DoesNotExpandShiftReturn = isOn; break;
                case "splitPgBreakAndParaMark": SplitsPageBreakAndParagraphMark = isOn; break;
                case "doNotUseHTMLParagraphAutoSpacing": DoesNotUseHtmlParagraphAutoSpacing = isOn; break;
                case "ulTrailSpace": UnderlinesTrailingSpaces = isOn; break;
                case "noColumnBalance": IsColumnBalanceOff = isOn; break;
            }
        }
        if (mode > 0) { CompatibilityMode = mode; HasCompatibilityMode = true; }
        PresentOptions = present;
    }
}
