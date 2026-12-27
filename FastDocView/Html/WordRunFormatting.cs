using System.Globalization;
using System.Text;

namespace FastDocView.Html;

/// <summary>
/// The resolved character formatting of a run, format-neutral: .docx fills it from the style
/// cascade + rPr, .doc from CHPX sprms. <see cref="ToCss"/> emits only what differs from the
/// paragraph's base run formatting, so most runs carry no inline style at all.
/// </summary>
public sealed class WordRunFormatting
{
    public bool IsBold;
    public bool IsItalic;
    /// <summary>
    /// .doc: the complex-script bold / italic (sprmCFBoldBi / sprmCFItalicBi), kept apart from sprmCFBold / sprmCFItalic;
    /// a right-to-left / complex-script run draws with these ([MS-DOC] 2.6.1; LibreOffice ww8par6.cxx Read_BoldBiDiUsw maps
    /// them to the CTL weight / posture only). .docx resolves the same choice through its toggle layers instead.
    /// </summary>
    public bool HasComplexScriptBoldItalic, IsBoldComplexScript, IsItalicComplexScript;

    /// <summary>The bold this run draws with.</summary>
    public bool EffectiveIsBold => HasComplexScriptBoldItalic && UsesComplexScriptProperties ? IsBoldComplexScript : IsBold;
    /// <summary>The italic this run draws with.</summary>
    public bool EffectiveIsItalic => HasComplexScriptBoldItalic && UsesComplexScriptProperties ? IsItalicComplexScript : IsItalic;
    public bool IsUnderlined;
    public bool IsUnderlineWordsOnly;       // w:u words: no line under spaces (ST_Underline)
    public string? UnderlineStyleCss;       // CSS text-decoration-style for the underline (double, dotted, dashed, wavy); null = solid
    public bool IsUnderlineThick;           // thick / *Heavy underline patterns
    public string? UnderlineColorHex;       // "RRGGBB" from w:u/@color (+ theme); null = the text color
    public string? EmphasisMarkCss;         // CSS text-emphasis value ("filled dot", "filled sesame", "open circle"); null = none
    public bool IsEmphasisMarkBelow;        // w:em underDot
    public bool IsStrikethrough;
    public bool IsDoubleStrikethrough;      // w:dstrike / sprmCFDStrike
    public bool IsSuperscript;

    /// <summary>
    /// The size of raised and lowered text, percent of its run's: LibreOffice's for an automatic one (include/editeng/escapementitem.hxx DFLT_ESC_PROP), which its .docx, .doc and .rtf
    /// import give w:vertAlign, sprmCIss and \super / \sub; an .odt names its own (style:text-position).
    /// </summary>
    public const int AutomaticRaisedPercent = 58;
    public int RaisedPercent = AutomaticRaisedPercent;
    public bool IsSubscript;
    public bool IsHidden;
    public bool IsSmallCaps;
    public bool IsAllCaps;
    public int CharacterSpacingTwips;
    /// <summary>Character scale in percent (narrowed / widened letters): .docx w:w, .doc sprmCCharScale, RTF \charscalex,
    /// ODT style:text-scale; 0 = 100. Drawn per word by <see cref="WordHtmlText.AppendScaled"/>, not by <see cref="ToCss(WordRunFormatting?, WordDecorationOutput)"/>.</summary>
    public int CharacterScalePercent;
    public int PositionHalfPoints;          // raised (+) / lowered (−) text, w:position / sprmCHpsPos
    public bool IsOutline;
    public double TextOutlineWidthPt;       // Word 2010 text outline (w14:textOutline): stroke width in pt, 0 = none
    public string? TextOutlineColorHex;     // its colour "RRGGBB"
    public bool IsTextFillNone;             // w14:textFill/w14:noFill: hollow letters (only the outline shows)
    public bool IsShadow;
    /// <summary>Word 2010 text fill (w14:textFill) when it is more than a plain colour: a CSS declaration set (an rgba colour,
    /// or a gradient clipped to the glyphs); null = none. A plain solid fill goes to <see cref="ColorHex"/> instead.</summary>
    public string? TextFillCss;
    /// <summary>Word 2010 w14:shadow and w14:glow as CSS text-shadow layers (comma-separated); null = none.</summary>
    public string? TextEffectShadowCss;
    /// <summary>.docx w14:ligatures ([MS-DOCX] 2.6.4.3 ST_Ligatures: none, standard, contextual, historical, discretional, their
    /// combinations, all); null = not set, which Word draws as none.</summary>
    public string? Ligatures;
    /// <summary>.docx w14:numForm: "lining" / "oldStyle"; null = the font's default.</summary>
    public string? NumberForm;
    /// <summary>.docx w14:numSpacing: "proportional" / "tabular"; null = the font's default.</summary>
    public string? NumberSpacing;
    /// <summary>.docx w14:cntxtAlts: OpenType contextual alternates (calt) on. Word applies them only when set.</summary>
    public bool IsContextualAlternates;
    /// <summary>.docx w14:stylisticSets as font-feature-settings entries ("'ss02' 1,'ss03' 1"); null = none.</summary>
    public string? StylisticSetsCss;
    /// <summary>The run follows Word's OpenType defaults (.docx): no ligatures and no contextual alternates unless the run sets
    /// them, where a browser applies both by default. Set on the .docx document defaults and inherited from there.</summary>
    public bool UsesWordOpenTypeDefaults;
    /// <summary>.docx: this is the base of a right-to-left paragraph, so its OpenType CSS takes the complex-script form its
    /// Hebrew runs use (they then repeat nothing; a Latin run there writes its own). Not inherited by runs (ResolveRun clears it).</summary>
    public bool IsParagraphShapedAsComplexScript;
    /// <summary>.docx w14:reflection as a -webkit-box-reflect value; null = none. Drawn per word by
    /// <see cref="WordHtmlText.AppendScaled"/>, not by <see cref="ToCss(WordRunFormatting?, WordDecorationOutput)"/>.</summary>
    public string? ReflectionCss;
    public bool IsEmboss;
    public bool IsImprint;
    public string? BorderCss;               // a border around the run (w:bdr / sprmCBrc)
    public bool IsRightToLeft;
    public int FontSizeHalfPoints;          // 0 = inherited/default
    public int ComplexScriptFontSizeHalfPoints;
    public string? ColorHex;                // "RRGGBB", null = auto
    public string? HighlightCssColor;
    public string? ShadingHex;              // run shading (w:shd / sprmCShd) "RRGGBB"; a highlight is drawn instead when both are set
    public string? FontName;
    public string? ComplexScriptFontName;
    /// <summary>ODT: the OpenType features a LibreOffice font name carries ("Name:-liga") as font-feature-settings entries; null = none.</summary>
    public string? FontFeaturesCss;
    /// <summary>ODT: the same for the complex-script font.</summary>
    public string? ComplexScriptFontFeaturesCss;
    public bool IsComplexScript;            // .docx w:cs: complex-script properties without right-to-left direction
    public string? EastAsianFontName;       // .docx rFonts eastAsia / eastAsiaTheme, .doc sprmCRgFtc1, ODT style:font-name-asian: the face East Asian characters draw in (WordEastAsianText)
    /// <summary>ODT style:font-size-asian / -weight-asian / -style-asian: the size (0 = the run's own) and bold / italic the
    /// East Asian characters draw in (LibreOffice CharHeightAsian / CharWeightAsian / CharPostureAsian, applied per character
    /// script); RTF fills them with the Latin slot. <see cref="HasEastAsianBoldItalic"/> false: they take the Latin bold / italic.</summary>
    public int EastAsianFontSizeHalfPoints;
    public bool HasEastAsianBoldItalic, IsBoldEastAsian, IsItalicEastAsian;
    public bool IsEastAsianHint;            // .docx w:hint="eastAsia", .doc sprmCIdctHint 1: characters shared with East Asian scripts take the East Asian face
    /// <summary>The Latin-text language as a BCP 47 tag ("en-US"): .docx w:lang val, .doc sprmCRgLid0, RTF \lang, ODT fo:language + fo:country. Used for hyphenation only.</summary>
    public string? Language;
    /// <summary>ODT only: fo:hyphenate (a text property in ODF 20.206; LibreOffice xmloff txtprmap.cxx:345 maps it to ParaIsHyphenation), null = not stated.</summary>
    public bool? Hyphenate;
    public bool IsWebHidden;                // w:webHidden: hidden in a web view (not a toggle property)
    /// <summary>.docx only: the toggle properties per style layer; <c>DocxStyleCascade</c> resolves them into the flags above.</summary>
    public WordToggleLayers Toggles;

    public WordRunFormatting Clone() => (WordRunFormatting)MemberwiseClone();

    /// <summary>Word 2010 text outline ([MS-DOCX] 2.5.26 CT_TextOutlineEffect): a stroke of its own width and colour,
    /// centred on the glyph edge (algn default "ctr"), over the normal fill; w14:textFill/noFill leaves only the outline.
    /// LibreOffice keeps w14:textOutline only in a grab bag and does not draw it (sw/source/writerfilter/dmapper/DomainMapper.cxx:3750).</summary>
    private string? TextOutlineCss()
    {
        if (TextOutlineWidthPt <= 0) return IsTextFillNone ? "color:transparent;" : null;
        // an unresolvable outline colour (a theme colour with no theme part) falls back to the text colour, then black - never invisible text
        string colorHex = TextOutlineColorHex ?? ColorHex ?? "000000";
        string css = "-webkit-text-stroke:" + TextOutlineWidthPt.ToString("0.##", CultureInfo.InvariantCulture) + "pt " + WordHtmlColor.Css(colorHex) + ";";
        return IsTextFillNone ? css + "color:transparent;" : css;
    }

    /// <summary>Word's ligature default, also what it draws on Hebrew whatever the run sets.</summary>
    public const string WordComplexScriptLigaturesCss = "font-variant-ligatures:no-common-ligatures no-contextual;";

    /// <summary>.docx: the run's own OpenType CSS turns on more than Word gives Hebrew letters (a run without w:rtl / w:cs that
    /// sets ligatures, contextual alternates or a feature list), so its Hebrew letters are set back in their own span
    /// (<see cref="WordHtmlText.WithWordScriptShaping"/>): Word decides by the letters' script, not by the run's flags.</summary>
    public bool ShapesHebrewApart => UsesWordOpenTypeDefaults && OpenTypeCss() is var own
                                     && (own.ligatures != WordComplexScriptLigaturesCss || own.features.Length > 0);

    /// <summary>
    /// Word's OpenType typography (.docx w14:ligatures, numForm, numSpacing, cntxtAlts, stylisticSets) as three CSS declarations
    /// (font-variant-ligatures, font-variant-numeric, font-feature-settings), each "" when it is the browser default. Word draws
    /// no ligatures and no contextual alternates unless they are set (Word 16 XPS output, 2026-11-16: "fl" stays two glyphs
    /// without w14:ligatures, Gabriola's calt alternates appear only with w14:cntxtAlts), so a .docx run turns both off
    /// where a browser would apply them - complex-script runs too, so a Hebrew run in a paragraph does not have to switch them
    /// back (the scripts' required shaping, ccmp / rlig / init / medi / fina / mark, is not affected). The number form and
    /// spacing and the feature list are drawn on Latin runs only: Word 16 ignored w14:numForm on right-to-left digits in the
    /// same check. ST_Ligatures "contextual" is the clig feature, which CSS can only switch together with liga
    /// (common-ligatures), so the two are set apart in font-feature-settings when they differ.
    /// </summary>
    private (string ligatures, string numeric, string features) OpenTypeCss()
    {
        if (!UsesWordOpenTypeDefaults)
            return ("", "", ((UsesComplexScriptProperties && !string.IsNullOrEmpty(ComplexScriptFontName)) || FontName is null ? ComplexScriptFontFeaturesCss : FontFeaturesCss) is { } fontFeatures
                ? "font-feature-settings:" + fontFeatures + ";" : "");
        // Word ignores all five settings on complex-script runs and shapes them its own way (XPS glyphs of w14-scripts-v1.docx:
        // ligatures none vs all + cntxtAlts give the same glyphs): Hebrew without the font's liga (David Libre's vav + U+05C2
        // stays two glyphs), Arabic with it (WordHtmlText.WithWordScriptShaping turns it back on for Arabic letters)
        if (UsesComplexScriptProperties || IsParagraphShapedAsComplexScript) return (WordComplexScriptLigaturesCss, "", "");
        string value = Ligatures ?? "none";
        bool all = value == "all";
        bool standard = all || value.Contains("standard"), contextual = all || value.Contains("ontextual");
        bool historical = all || value.Contains("istorical"), discretional = all || value.Contains("iscretional");
        string ligatures = "font-variant-ligatures:" + (standard || contextual ? "common-ligatures" : "no-common-ligatures")
                           + (discretional ? " discretionary-ligatures" : "") + (historical ? " historical-ligatures" : "")
                           + (IsContextualAlternates ? " contextual" : " no-contextual") + ";";
        string numeric = (NumberForm switch { "lining" => " lining-nums", "oldStyle" => " oldstyle-nums", _ => "" })
                         + (NumberSpacing switch { "proportional" => " proportional-nums", "tabular" => " tabular-nums", _ => "" });
        if (numeric.Length > 0) numeric = "font-variant-numeric:" + numeric.Substring(1) + ";";
        string features = standard != contextual ? "'liga' " + (standard ? "1" : "0") + ",'clig' " + (contextual ? "1" : "0") : "";
        if (StylisticSetsCss is not null) features = features.Length == 0 ? StylisticSetsCss : features + "," + StylisticSetsCss;
        if (features.Length > 0) features = "font-feature-settings:" + features + ";";
        return (ligatures, numeric, features);
    }

    /// <summary>Appends the OpenType declarations that differ from <paramref name="baseline"/>'s (all of them when
    /// <paramref name="isReset"/>: a font-variant shorthand written before them reset the longhands); a declaration the
    /// baseline had and this run has not is set back to normal.</summary>
    private void AppendOpenTypeCss(StringBuilder css, WordRunFormatting? baseline, bool isReset)
    {
        (string ligatures, string numeric, string features) own = OpenTypeCss();
        (string ligatures, string numeric, string features) inherited = baseline is null || isReset ? ("", "", "") : baseline.OpenTypeCss();
        void Append(string mine, string theirs, string property)
        {
            if (mine == theirs) return;
            css.Append(mine.Length > 0 ? mine : property + ":normal;");
        }
        Append(own.ligatures, inherited.ligatures, "font-variant-ligatures");
        Append(own.numeric, inherited.numeric, "font-variant-numeric");
        Append(own.features, inherited.features, "font-feature-settings");
    }

    /// <summary>Shadow / emboss / imprint as CSS text-shadow (Word draws them as offset copies of the glyphs).</summary>
    private string TextShadowCss()
        => TextEffectShadowCss is not null ? TextEffectShadowCss
         : IsShadow ? "1px 1px 1px rgba(0,0,0,.45)"
         : IsEmboss ? "-1px -1px 0 rgba(255,255,255,.8), 1px 1px 0 rgba(0,0,0,.35)"
         : IsImprint ? "1px 1px 0 rgba(255,255,255,.8), -1px -1px 0 rgba(0,0,0,.35)"
         : "";

    /// <summary>
    /// The underline as one CSS declaration set: line, pattern (text-decoration-style), thick / *Heavy (thickness) and
    /// color; empty when not underlined. Always absolute, never relative to a parent: CSS cannot take a parent's
    /// decoration away from a child, so lines are only ever drawn on the run itself (see <see cref="WordDecorationOutput"/>).
    /// </summary>
    public string UnderlineCss()
    {
        if (!IsUnderlined) return "";
        var css = new StringBuilder("text-decoration:underline;");
        if (UnderlineStyleCss is { } style) css.Append("text-decoration-style:").Append(style).Append(';');
        if (IsUnderlineThick) css.Append("text-decoration-thickness:0.15em;");
        if (UnderlineColorHex is not null) css.Append("text-decoration-color:").Append(WordHtmlColor.Css(UnderlineColorHex)).Append(';');
        return css.ToString();
    }

    /// <summary>Single or double strikethrough (w:strike / w:dstrike) as CSS; empty when none.</summary>
    public string StrikeCss()
        => IsDoubleStrikethrough ? "text-decoration:line-through;text-decoration-style:double;"
         : IsStrikethrough ? "text-decoration:line-through;" : "";

    private void AppendDecorations(StringBuilder css, WordDecorationOutput output)
    {
        if (output == WordDecorationOutput.None) return;
        string strike = StrikeCss();
        if (output == WordDecorationOutput.StrikeOnly || !IsUnderlined) { css.Append(strike); return; }
        if (strike.Length == 0) { css.Append(UnderlineCss()); return; }
        // Both on one element: text-decoration has one style for all its lines, so the underline keeps it (its own
        // style / thickness / colour) and the strike is drawn as background lines in the text colour - single or
        // double - over any highlight. (A renderer that can nest asks for StrikeOnly and puts the underline inside.)
        css.Append(UnderlineCss()).Append("background-image:").Append(StrikeBackgroundImage()).Append(';');
    }

    /// <summary>The strike line(s) as a background gradient: one 0.06em line at mid-height, or two for a double strike.</summary>
    private string StrikeBackgroundImage() => IsDoubleStrikethrough
        ? "linear-gradient(transparent calc(50% - 0.12em),currentColor 0 calc(50% - 0.06em),transparent 0 calc(50% + 0.06em),currentColor 0 calc(50% + 0.12em),transparent 0)"
        : "linear-gradient(transparent calc(50% - 0.03em),currentColor 0 calc(50% + 0.03em),transparent 0)";

    /// <summary>w:em as CSS text-emphasis (+ position for marks drawn below the glyphs); empty when none.</summary>
    private string EmphasisCss()
        => EmphasisMarkCss is null ? "" : "text-emphasis:" + EmphasisMarkCss + ";" + (IsEmphasisMarkBelow ? "text-emphasis-position:under right;" : "");

    /// <summary>The run's background: the highlight, else the shading.</summary>
    private string? BackgroundCss => HighlightCssColor ?? (ShadingHex is null ? null : "#" + ShadingHex);

    /// <summary>Whether the complex-script set (bold / italic / size / font) applies to this run.</summary>
    public bool UsesComplexScriptProperties => IsRightToLeft || IsComplexScript;

    public int EffectiveFontSizeHalfPoints
        => UsesComplexScriptProperties && ComplexScriptFontSizeHalfPoints > 0 ? ComplexScriptFontSizeHalfPoints
         : FontSizeHalfPoints > 0 ? FontSizeHalfPoints : ComplexScriptFontSizeHalfPoints;

    public string? EffectiveFontName
        => UsesComplexScriptProperties && !string.IsNullOrEmpty(ComplexScriptFontName) ? ComplexScriptFontName : FontName ?? ComplexScriptFontName;

    /// <summary>Raised or lowered text: superscript, subscript, or a position of its own.</summary>
    public bool HasBaselineShift => IsSuperscript || IsSubscript || PositionHalfPoints != 0;

    /// <summary>
    /// The formatting as a paragraph's own element carries it. A block has no baseline to be raised from, and the run's
    /// line-height 0 on it left its lines no height: all of them were drawn at one place. The paragraph keeps its real size, so
    /// its lines are as high as unraised ones (LibreOffice sw/source/core/txtnode/swfont.cxx SwSubFont::CalcEscHeight: never
    /// less than the unshrunk font's height), and its runs are raised (<see cref="SpanCss"/>).
    /// </summary>
    public WordRunFormatting WithoutBaselineShift()
    {
        if (!HasBaselineShift) return this;
        WordRunFormatting plain = Clone();
        plain.IsSuperscript = plain.IsSubscript = false;
        plain.PositionHalfPoints = 0;
        return plain;
    }

    /// <summary>CSS of a run directly in the paragraph whose own run formatting is <paramref name="paragraphRun"/>: what differs from
    /// what the paragraph's element carries (<see cref="WithoutBaselineShift"/>).</summary>
    public string ToCssInParagraph(WordRunFormatting paragraphRun, WordDecorationOutput decorations = WordDecorationOutput.Combined)
        => ToCss(paragraphRun.WithoutBaselineShift(), decorations);

    /// <summary>What raises or lowers this text, alone; empty for text on the baseline.</summary>
    public string BaselineShiftCss => HasBaselineShift ? ToCss(WithoutBaselineShift(), WordDecorationOutput.None) : "";

    /// <summary>The size raised text is drawn at: in points where the run has a size of its own (the element around it another), else a part of the size around it.</summary>
    private string RaisedSizeCss(WordRunFormatting? baseline)
    {
        int size = EffectiveFontSizeHalfPoints;
        return size > 0 && (baseline is null || size != baseline.EffectiveFontSizeHalfPoints)
            ? "font-size:" + (size / 2.0 * RaisedPercent / 100).ToString("0.##", CultureInfo.InvariantCulture) + "pt;"
            : "font-size:" + RaisedPercent.ToString(CultureInfo.InvariantCulture) + "%;";
    }

    /// <summary>
    /// A raised or lowered run as two spans, one in the other: <c>Run</c>, the run as it would stand unraised - its size and face, all that decides its line - and <c>Raised</c>, which
    /// raises and shrinks what stands in it and carries the rest of its look. So every rule for a run's line, a blank line, a tab or a space holds for it as for any other
    /// (LibreOffice sw/source/core/txtnode/swfont.cxx SwSubFont::CalcEscAscent and CalcEscHeight: an automatic escapement has the unshrunk font's ascent and height). Any other run is one span, <c>Raised</c> empty. An empty style: no span.
    /// </summary>
    public (string Run, string Raised) SpanCss(WordRunFormatting around, WordDecorationOutput decorations = WordDecorationOutput.Combined)
    {
        if (!(IsSuperscript && !around.IsSuperscript || IsSubscript && !around.IsSubscript)) return (ToCss(around, decorations), "");
        WordRunFormatting inside = around.Clone();
        (inside.FontName, inside.ComplexScriptFontName) = (EffectiveFontName, EffectiveFontName);
        (inside.FontSizeHalfPoints, inside.ComplexScriptFontSizeHalfPoints) = (EffectiveFontSizeHalfPoints, EffectiveFontSizeHalfPoints);
        return (LineCss(around), ToCss(inside, decorations));
    }

    /// <summary><see cref="SpanCss"/> of white space alone. Larger than the text around it, the box of the run unraised would stand over its line's top: the one span then, which raises it.</summary>
    public (string Run, string Raised) SpaceCss(WordRunFormatting around, WordDecorationOutput decorations = WordDecorationOutput.Combined)
        => (IsSuperscript || IsSubscript) && EffectiveFontSizeHalfPoints > around.EffectiveFontSizeHalfPoints ? ("", ToCss(around, decorations)) : SpanCss(around, decorations);

    /// <summary>The run's span without its raise, for what is not raised by it: a note's mark (it raises itself), an initial that fills its frame.</summary>
    public (string Run, string Raised) UnraisedCss(WordRunFormatting around, WordDecorationOutput decorations = WordDecorationOutput.Combined)
    {
        if (!IsSuperscript && !IsSubscript) return (ToCss(around, decorations), "");
        WordRunFormatting level = Clone(), plain = around.Clone();
        level.IsSuperscript = level.IsSubscript = plain.IsSuperscript = plain.IsSubscript = false;
        return (level.ToCss(plain, decorations), "");
    }

    /// <summary>What of the run decides its line: its size and face, where they are not <paramref name="around"/>'s.</summary>
    public string LineCss(WordRunFormatting around)
    {
        var css = new StringBuilder();
        AppendSizeCss(css, around);
        AppendFaceCss(css, around);
        return css.ToString();
    }

    /// <summary>CSS for the whole formatting (used for the block's base font).</summary>
    public string ToCss() => ToCss(null);

    /// <summary>CSS for what differs from <paramref name="baseline"/>; empty when nothing differs. Text decorations are not
    /// diffed: they are written whenever the run has them (<paramref name="decorations"/> says which).</summary>
    public string ToCss(WordRunFormatting? baseline, WordDecorationOutput decorations = WordDecorationOutput.Combined)
    {
        var css = new StringBuilder();
        bool bold = EffectiveIsBold, italic = EffectiveIsItalic;
        if (baseline is null || bold != baseline.EffectiveIsBold) css.Append(bold ? "font-weight:bold;" : baseline is null ? "" : "font-weight:normal;");
        if (baseline is null || italic != baseline.EffectiveIsItalic) css.Append(italic ? "font-style:italic;" : baseline is null ? "" : "font-style:normal;");
        AppendDecorations(css, decorations);
        string emphasis = EmphasisCss();
        if (emphasis.Length > 0 && (baseline is null || emphasis != baseline.EmphasisCss())) css.Append(emphasis);
        else if (emphasis.Length == 0 && baseline is not null && baseline.EmphasisCss().Length > 0) css.Append("text-emphasis:none;");
        // line-height 0: raised or lowered text does not make its line taller (the run around it does, SpanCss) - Word's PDF of hon-yosef.doc keeps its 14.7 pt
        // pitch on lines with superscript note references, where the run's own line box, moved up, made ours 0.7-1.5 pt taller
        if (IsSuperscript && (baseline is null || !baseline.IsSuperscript)) css.Append("vertical-align:super;").Append(RaisedSizeCss(baseline)).Append("line-height:0;");
        else if (IsSubscript && (baseline is null || !baseline.IsSubscript)) css.Append("vertical-align:sub;").Append(RaisedSizeCss(baseline)).Append("line-height:0;");
        else if (baseline is not null && (baseline.IsSuperscript || baseline.IsSubscript) && !IsSuperscript && !IsSubscript) css.Append("vertical-align:baseline;");
        if (IsHidden) css.Append("display:none;");
        bool isFontVariantReset = IsSmallCaps && (baseline is null || !baseline.IsSmallCaps);
        if (isFontVariantReset) css.Append("font-variant:small-caps;");
        // after the font-variant shorthand, which resets the ligature and numeric longhands
        AppendOpenTypeCss(css, baseline, isFontVariantReset && baseline is not null);
        if (IsAllCaps && (baseline is null || !baseline.IsAllCaps)) css.Append("text-transform:uppercase;");
        if (PositionHalfPoints != 0 && (baseline is null || PositionHalfPoints != baseline.PositionHalfPoints))
            css.Append("vertical-align:").Append((PositionHalfPoints / 2.0).ToString("0.#", CultureInfo.InvariantCulture)).Append("pt;");
        string effects = TextShadowCss();
        if (effects.Length > 0 && (baseline is null || effects != baseline.TextShadowCss())) css.Append("text-shadow:").Append(effects).Append(';');
        if (IsOutline && (baseline is null || !baseline.IsOutline)) css.Append("-webkit-text-stroke:0.6px currentColor;color:transparent;");
        string? textOutline = TextOutlineCss();
        if (textOutline is not null && (baseline is null || textOutline != baseline.TextOutlineCss())) css.Append(textOutline);
        if (BorderCss is not null && BorderCss != "none" && (baseline is null || BorderCss != baseline.BorderCss)) css.Append("border:").Append(BorderCss).Append(';');
        if (CharacterSpacingTwips != 0 && (baseline is null || CharacterSpacingTwips != baseline.CharacterSpacingTwips))
            css.Append("letter-spacing:").Append((CharacterSpacingTwips / 20.0).ToString("0.##", CultureInfo.InvariantCulture)).Append("pt;");

        if (!IsSuperscript && !IsSubscript) AppendSizeCss(css, baseline);

        if (ColorHex is not null && (baseline is null || ColorHex != baseline.ColorHex)) css.Append("color:").Append(WordHtmlColor.Css(ColorHex)).Append(';');
        else if (ColorHex is null && baseline?.ColorHex is not null) css.Append("color:inherit;");
        string? background = BackgroundCss, baselineBackground = baseline?.BackgroundCss;
        if (background is not null && background != baselineBackground) css.Append("background-color:").Append(WordHtmlColor.Css(background)).Append(';');

        // after the colour: a gradient fill makes the glyphs transparent over its clipped background
        if (TextFillCss is not null && (baseline is null || TextFillCss != baseline.TextFillCss)) css.Append(TextFillCss);
        else if (TextFillCss is null && baseline?.TextFillCss is not null)
            // undo the outer element's fill: background-clip is not inherited but its transparent colour is
            css.Append("background-image:none;color:").Append(ColorHex is null ? "initial" : WordHtmlColor.Css(ColorHex)).Append(';');

        AppendFaceCss(css, baseline);
        return css.ToString();
    }

    private void AppendSizeCss(StringBuilder css, WordRunFormatting? baseline)
    {
        int size = EffectiveFontSizeHalfPoints;
        if (size > 0 && (baseline is null || size != baseline.EffectiveFontSizeHalfPoints)) css.Append("font-size:").Append((size / 2.0).ToString("0.#", CultureInfo.InvariantCulture)).Append("pt;");
    }

    private void AppendFaceCss(StringBuilder css, WordRunFormatting? baseline)
    {
        string? font = EffectiveFontName;
        if (font is not null && (baseline is null || font != baseline.EffectiveFontName)) css.Append("font-family:'").Append(WordHtmlText.CssFontName(font)).Append("';");
    }
}

/// <summary>Which text decorations <see cref="WordRunFormatting.ToCss(WordRunFormatting?, WordDecorationOutput)"/> writes.</summary>
public enum WordDecorationOutput
{
    /// <summary>Underline and strikethrough on the same element (when both are on they share the underline's style).</summary>
    Combined,
    /// <summary>Strikethrough only: the renderer draws the underline on inner elements (word-only underline, untouched trailing spaces).</summary>
    StrikeOnly,
    /// <summary>None: a paragraph element, whose lines its runs could never switch off.</summary>
    None,
}
