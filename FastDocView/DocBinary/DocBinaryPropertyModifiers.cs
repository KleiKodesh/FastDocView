using FastDocView.Html;

namespace FastDocView.DocBinary;

/// <summary>
/// Applies a grpprl (a run of Sprm property modifiers, [MS-DOC] §2.6) to the format-neutral
/// paragraph/run formatting. Only the sprms that matter for HTML flow rendering are interpreted;
/// everything else is skipped by operand size (the audit lists which ones are ignored on purpose:
/// revision ids, language ids, proofing, pagination and frame hints). Fonts resolve through the
/// document's SttbfFfn (<see cref="DocBinaryFontTable"/>).
/// </summary>
public static class DocBinaryPropertyModifiers
{
    private static readonly string?[] IcoPalette =
    [
        null, "000000", "0000FF", "00FFFF", "00FF00", "FF00FF", "FF0000", "FFFF00", "FFFFFF",
        "000080", "008080", "008000", "800080", "800000", "808000", "808080", "C0C0C0",
    ];

    public static void ApplyParagraphSprms(WordParagraphFormatting formatting, byte[] grpprl, int start, int length,
                                           WordParagraphFormatting? styleBaseline = null)
    {
        foreach ((ushort opcode, int operandAt, int operandLength) in Sprms(grpprl, start, length))
        {
            switch (opcode)
            {
                case 0x2403: case 0x2461:
                    byte jc = grpprl[operandAt];
                    formatting.Alignment = jc switch
                    {
                        1 => WordParagraphAlignment.Center,
                        2 => WordParagraphAlignment.End,
                        3 or 4 or 5 => WordParagraphAlignment.Justify,
                        _ => WordParagraphAlignment.Start,
                    };
                    formatting.IsAlignmentPhysical = opcode == 0x2403;   // sprmPJc80 is physical, sprmPJc logical ([MS-DOC] 2.6.2)
                    break;
                // sprmPFBiDi sets only the paragraph's direction: Word picks each run's Latin or complex-script set by the run's own
                // sprmCFBiDi (Word 16 PDF of test-data/word-script/body-script-v1.doc: "English" in a right-to-left paragraph draws in
                // the Latin font and size; LEARNINGS 2026-10-28/29 for .docx w:rtl)
                case 0x2441: formatting.IsRightToLeft = grpprl[operandAt] != 0; break;
                // sprmPDxaLeft80 / sprmPDxaRight80 are physical left / right, sprmPDxaLeft / sprmPDxaRight logical ([MS-DOC] 2.6.2)
                case 0x840F: case 0x845E: formatting.LeftIndentTwips = BitConverter.ToInt16(grpprl, operandAt); formatting.IsLeftIndentPhysical = opcode == 0x840F; break;
                case 0x840E: case 0x845D: formatting.RightIndentTwips = BitConverter.ToInt16(grpprl, operandAt); formatting.IsRightIndentPhysical = opcode == 0x840E; break;
                case 0x8411: case 0x8460: formatting.FirstLineIndentTwips = BitConverter.ToInt16(grpprl, operandAt); break;
                case 0xA413: formatting.SpaceBeforeTwips = WordParagraphFormatting.WordSpace(BitConverter.ToUInt16(grpprl, operandAt)); formatting.IsSpaceBeforeAuto = false; break;
                case 0xA414: formatting.SpaceAfterTwips = WordParagraphFormatting.WordSpace(BitConverter.ToUInt16(grpprl, operandAt)); formatting.IsSpaceAfterAuto = false; break;
                case 0x245B: formatting.IsSpaceBeforeAuto = grpprl[operandAt] != 0; break;    // sprmPFDyaBeforeAuto, sprmPFDyaAfterAuto (ww8par6.cxx Read_ParaAutoBefore): Word writes them behind the two above
                case 0x245C: formatting.IsSpaceAfterAuto = grpprl[operandAt] != 0; break;
                case 0x6412:
                    short line = BitConverter.ToInt16(grpprl, operandAt);
                    formatting.IsLineSpacingAuto = BitConverter.ToInt16(grpprl, operandAt + 2) != 0;
                    formatting.LineSpacingTwipsOrAuto = Math.Abs((int)line);
                    formatting.IsLineSpacingExact = !formatting.IsLineSpacingAuto && line < 0;   // LSPD: negative dyaLine = exactly, positive = at least (LibreOffice ww8par6.cxx Read_LineSpace)
                    break;
                case 0x2416: formatting.IsInTable = grpprl[operandAt] != 0; break;
                // sprmPNLvlAnm80 / sprmPAnld80: only a Word 6/95 file's numbering is read from them (DocBinaryWord6Numbering); Word 97+
                // writes them beside its real lists for older readers, and the scanner ignores them there
                case 0x240D: formatting.Word6NumberingLevel = grpprl[operandAt]; break;
                case 0xC63E: formatting.Word6Numbering = grpprl.AsSpan(operandAt, operandLength).ToArray(); break;
                case 0x260A: formatting.NumberingLevel = grpprl[operandAt]; break;
                case 0x460B: formatting.NumberingId = BitConverter.ToUInt16(grpprl, operandAt); break;
                case 0x2640: formatting.OutlineLevel = grpprl[operandAt] is var level && level <= 8 ? level : -1; break;
                // sprmPFNoAutoHyph / sprmPDcs / sprmPDxaFromText (LibreOffice sprmids.hxx 0x242A / 0x442C / 0x842F): ww8par6.cxx
                // Read_Hyphenation (hyphenate = operand 0), IsDropCap (fdct = DCS & 7: 1 drop, 2 in margin), ww8par.cxx:4049 lines =
                // DCS low byte >> 3, distance = sprmPDxaFromText.
                case 0x242A: formatting.IsAutoHyphenationSuppressed = grpprl[operandAt] != 0; break;
                case 0x442C:
                    int dropCapType = grpprl[operandAt] & 7;
                    formatting.DropCapLines = dropCapType is 1 or 2 ? Math.Max(1, grpprl[operandAt] >> 3) : 0;
                    formatting.IsDropCapInMargin = dropCapType == 2;
                    break;
                case 0x842F:
                    formatting.DropCapDistanceTwips = Math.Max((short)0, BitConverter.ToInt16(grpprl, operandAt));
                    formatting.Frame = (formatting.Frame ?? new()) with { SpaceX = formatting.DropCapDistanceTwips };
                    break;
                // a frame (ww8par6.cxx WW8FlyPara::Read, WW8SwFlyPara): sprmPWr, sprmPPc, sprmPWHeightAbs, sprmPDxaAbs, sprmPDyaAbs, sprmPDxaWidth, sprmPDyaFromText
                case 0x2423:
                    formatting.Frame = (formatting.Frame ?? new()) with { Wrap = grpprl[operandAt] switch { 1 => "notBeside", 2 => "around", 3 => "none", 4 => "tight", 5 => "through", _ => "auto" } };
                    break;
                case 0x443A:                                                                    // sprmPFrameTextFlow
                    formatting.FrameTextDirection = BitConverter.ToUInt16(grpprl, operandAt) switch { 1 => "tbRl", 3 => "btLr", 5 => "tbRlV", 7 => "tbLrV", _ => null };
                    break;
                case 0x261B:
                    int across = grpprl[operandAt] >> 6, down = grpprl[operandAt] >> 4 & 3;
                    formatting.Frame = (formatting.Frame ?? new()) with { OriginX = across switch { 0 => "text", 1 => "margin", _ => "page" }, OriginY = down switch { 0 => "margin", 1 => "page", _ => "text" } };
                    break;
                case 0x442B:
                    int height = BitConverter.ToUInt16(grpprl, operandAt);                       // the high bit: at least
                    formatting.Frame = (formatting.Frame ?? new()) with { Height = height & 0x7FFF, IsHeightExact = height is > 0 and < 0x8000 };
                    break;
                case 0x8418:
                    short x = BitConverter.ToInt16(grpprl, operandAt);
                    string? alignX = x switch { 0 => "left", -4 => "center", -8 => "right", -12 => "inside", -16 => "outside", _ => null };
                    formatting.Frame = (formatting.Frame ?? new()) with { X = alignX is null ? x : null, AlignX = alignX };
                    break;
                case 0x8419:
                    short y = BitConverter.ToInt16(grpprl, operandAt);                           // 0: in line with the text
                    string? alignY = y switch { -4 => "top", -8 => "center", -12 => "bottom", -16 => "inside", -20 => "outside", _ => null };
                    formatting.Frame = (formatting.Frame ?? new()) with { Y = alignY is null && y != 0 ? y : null, AlignY = alignY };
                    break;
                case 0x841A: formatting.Frame = (formatting.Frame ?? new()) with { Width = BitConverter.ToInt16(grpprl, operandAt) is > 10 and var width ? width : 0 }; break;
                case 0x842E: formatting.Frame = (formatting.Frame ?? new()) with { SpaceY = Math.Max((short)0, BitConverter.ToInt16(grpprl, operandAt)) }; break;
                case 0x246D: formatting.IsContextualSpacing = grpprl[operandAt] != 0; break;                     // sprmPFContextualSpacing (sprmids.hxx)
                case 0xC64D: formatting.ShadingHex = ShadingBackground(grpprl, operandAt + 4, operandLength); break;      // SHDOperand: cvFore then cvBack
                case 0x442D: formatting.ShadingHex = Shading80Background(BitConverter.ToUInt16(grpprl, operandAt)); break;
                case 0xC60D: case 0xC615:
                    formatting.FirstTabStopTwips = FirstAddedTabStop(grpprl, operandAt, operandLength, formatting.LeftIndentTwips, opcode == 0xC615) ?? formatting.FirstTabStopTwips;
                    formatting.TabStops = ChangedTabStops(formatting.TabStops, grpprl, operandAt, operandAt + operandLength, opcode == 0xC615);
                    break;
                // paragraph borders: Brc80 (Word 97, 4 bytes) and Brc (Word 2000+, 8 bytes); top, left, bottom, right (physical)
                // with each border its dptSpace, the distance from the text in points (Brc80 byte 3, Brc byte 6, 5 bits; ww8struc.hxx:280, 327)
                case 0x6424: formatting.BorderTopCss = Brc80Css(grpprl, operandAt); formatting.BorderTopSpaceTwips = Brc80Space(grpprl, operandAt); break;
                case 0x6425: formatting.BorderLeftCss = Brc80Css(grpprl, operandAt); formatting.BorderLeftSpaceTwips = Brc80Space(grpprl, operandAt); break;
                case 0x6426: formatting.BorderBottomCss = Brc80Css(grpprl, operandAt); formatting.BorderBottomSpaceTwips = Brc80Space(grpprl, operandAt); break;
                case 0x6427: formatting.BorderRightCss = Brc80Css(grpprl, operandAt); formatting.BorderRightSpaceTwips = Brc80Space(grpprl, operandAt); break;
                case 0xC64E: formatting.BorderTopCss = BrcCss(grpprl, operandAt, operandLength); formatting.BorderTopSpaceTwips = BrcSpace(grpprl, operandAt, operandLength); break;
                case 0xC64F: formatting.BorderLeftCss = BrcCss(grpprl, operandAt, operandLength); formatting.BorderLeftSpaceTwips = BrcSpace(grpprl, operandAt, operandLength); break;
                case 0xC650: formatting.BorderBottomCss = BrcCss(grpprl, operandAt, operandLength); formatting.BorderBottomSpaceTwips = BrcSpace(grpprl, operandAt, operandLength); break;
                case 0xC651: formatting.BorderRightCss = BrcCss(grpprl, operandAt, operandLength); formatting.BorderRightSpaceTwips = BrcSpace(grpprl, operandAt, operandLength); break;
            }
        }
    }

    public static void ApplyCharacterSprms(WordRunFormatting formatting, byte[] grpprl, int start, int length, WordRunFormatting? styleBaseline = null,
                                           DocBinaryFontTable? fonts = null)
    {
        formatting.HasComplexScriptBoldItalic = true;   // .doc keeps the two sets apart (see WordRunFormatting)
        foreach ((ushort opcode, int operandAt, int operandLength) in Sprms(grpprl, start, length))
        {
            switch (opcode)
            {
                case 0x0835: formatting.IsBold = Toggle(grpprl[operandAt], formatting.IsBold, styleBaseline?.IsBold); break;
                case 0x0836: formatting.IsItalic = Toggle(grpprl[operandAt], formatting.IsItalic, styleBaseline?.IsItalic); break;
                // sprmCFBoldBi / sprmCFItalicBi: the complex-script set, used by right-to-left runs (sprmids.hxx 0x085C / 0x085D)
                case 0x085C: formatting.IsBoldComplexScript = Toggle(grpprl[operandAt], formatting.IsBoldComplexScript, styleBaseline?.IsBoldComplexScript); break;
                case 0x085D: formatting.IsItalicComplexScript = Toggle(grpprl[operandAt], formatting.IsItalicComplexScript, styleBaseline?.IsItalicComplexScript); break;
                case 0x0837: formatting.IsStrikethrough = Toggle(grpprl[operandAt], formatting.IsStrikethrough, styleBaseline?.IsStrikethrough); break;
                case 0x083C: formatting.IsHidden = Toggle(grpprl[operandAt], formatting.IsHidden, styleBaseline?.IsHidden); break;
                case 0x085A: formatting.IsRightToLeft = grpprl[operandAt] != 0; break;
                case 0x2A3E: ApplyUnderlineKind(formatting, grpprl[operandAt]); break;
                case 0x6877:
                    // sprmCCvUl: underline COLORREF (red, green, blue, fAuto) - LibreOffice ww8par6.cxx:3737 Read_UnderlineColor
                    formatting.UnderlineColorHex = grpprl[operandAt + 3] != 0 ? null : $"{grpprl[operandAt]:X2}{grpprl[operandAt + 1]:X2}{grpprl[operandAt + 2]:X2}";
                    break;
                // sprmCKcd (sprmids.hxx:314 0x2A34): the emphasis mark, [MS-DOC] kcd 0 none, 1 dot, 2 comma, 3 circle, 4 under dot.
                // LibreOffice ww8par6.cxx:4942-4997 Read_Emphasis varies 1 / 2 by language; we draw them as Word and the .docx w:em path do.
                case 0x2A34:
                    formatting.EmphasisMarkCss = grpprl[operandAt] switch { 1 or 4 => "filled dot", 2 => "filled sesame", 3 => "open circle", _ => null };
                    formatting.IsEmphasisMarkBelow = grpprl[operandAt] == 4;
                    break;
                case 0x2A48: formatting.IsSuperscript = grpprl[operandAt] == 1; formatting.IsSubscript = grpprl[operandAt] == 2; break;
                case 0x486D: case 0x4873: formatting.Language = WordLanguageIds.TagOf(BitConverter.ToUInt16(grpprl, operandAt)) ?? formatting.Language; break;   // sprmCRgLid0_80 / sprmCRgLid0 (ww8par6.cxx Read_Language)
                case 0x4A43: formatting.FontSizeHalfPoints = BitConverter.ToUInt16(grpprl, operandAt); break;
                case 0x4A61: formatting.ComplexScriptFontSizeHalfPoints = BitConverter.ToUInt16(grpprl, operandAt); break;
                case 0x2A42: formatting.ColorHex = grpprl[operandAt] < IcoPalette.Length ? IcoPalette[grpprl[operandAt]] : null; break;
                case 0x6870:
                    // COLORREF: red, green, blue, fAuto
                    if (grpprl[operandAt + 3] != 0) formatting.ColorHex = null;
                    else formatting.ColorHex = $"{grpprl[operandAt]:X2}{grpprl[operandAt + 1]:X2}{grpprl[operandAt + 2]:X2}";
                    break;
                case 0x2A0C:
                    byte ico = grpprl[operandAt];
                    formatting.HighlightCssColor = ico != 0 && ico < IcoPalette.Length ? "#" + IcoPalette[ico] : null;
                    break;
                case 0xCA71: formatting.HighlightCssColor = ShadingBackground(grpprl, operandAt + 4, operandLength) is { } back ? "#" + back : formatting.HighlightCssColor; break;
                case 0x4866: formatting.HighlightCssColor = Shading80Background(BitConverter.ToUInt16(grpprl, operandAt)) is { } back80 ? "#" + back80 : formatting.HighlightCssColor; break;
                case 0x083A: formatting.IsSmallCaps = Toggle(grpprl[operandAt], formatting.IsSmallCaps, styleBaseline?.IsSmallCaps); break;
                case 0x083B: formatting.IsAllCaps = Toggle(grpprl[operandAt], formatting.IsAllCaps, styleBaseline?.IsAllCaps); break;
                case 0x4852: formatting.CharacterScalePercent = BitConverter.ToUInt16(grpprl, operandAt); break;              // sprmCCharScale (sprmids.hxx:335; ww8par6.cxx:5004 Read_ScaleWidth)
                case 0x8840: formatting.CharacterSpacingTwips = BitConverter.ToInt16(grpprl, operandAt); break;
                case 0x4845: formatting.PositionHalfPoints = BitConverter.ToInt16(grpprl, operandAt); break;                            // sprmCHpsPos (LibreOffice sprmids.hxx)
                case 0x0811: formatting.IsHidden = Toggle(grpprl[operandAt], formatting.IsHidden, styleBaseline?.IsHidden); break;     // sprmCFWebHidden (sprmids.hxx; 0x0868 is CFUsePgsuSettings)
                case 0x2A53: formatting.IsDoubleStrikethrough = Toggle(grpprl[operandAt], formatting.IsDoubleStrikethrough, styleBaseline?.IsDoubleStrikethrough); break;   // sprmCFDStrike, a toggle (LibreOffice ww8par6.cxx:6086 Read_BoldUsw)
                case 0x0838: formatting.IsOutline = Toggle(grpprl[operandAt], formatting.IsOutline, styleBaseline?.IsOutline); break;
                case 0x0839: formatting.IsShadow = Toggle(grpprl[operandAt], formatting.IsShadow, styleBaseline?.IsShadow); break;
                case 0x0858: formatting.IsEmboss = Toggle(grpprl[operandAt], formatting.IsEmboss, styleBaseline?.IsEmboss); break;
                case 0x0854: formatting.IsImprint = Toggle(grpprl[operandAt], formatting.IsImprint, styleBaseline?.IsImprint); break;
                case 0x6865: formatting.BorderCss = Brc80Css(grpprl, operandAt); break;                                                  // sprmCBrc80
                case 0xCA72: formatting.BorderCss = BrcCss(grpprl, operandAt, operandLength); break;                                     // sprmCBrc
                case 0x4A4F: formatting.FontName = fonts?.NameOf(BitConverter.ToUInt16(grpprl, operandAt)) ?? formatting.FontName; break;   // ASCII text
                case 0x4A50: formatting.EastAsianFontName = fonts?.NameOf(BitConverter.ToUInt16(grpprl, operandAt)) ?? formatting.EastAsianFontName; break;   // sprmCRgFtc1, East Asian text (sprmids.hxx: 0x4A50)
                case 0x286F: formatting.IsEastAsianHint = grpprl[operandAt] == 1; break;   // sprmCIdctHint: 0 Latin, 1 East Asian, 2 complex bias (ww8par6.cxx Read_IdctHint)
                case 0x4A5E: formatting.ComplexScriptFontName = fonts?.NameOf(BitConverter.ToUInt16(grpprl, operandAt)) ?? formatting.ComplexScriptFontName; break;  // bidi text
            }
        }
    }

    /// <summary>SHDOperand's Shd.cvBack (a COLORREF r,g,b,flag; flag 0xFF = auto) → "RRGGBB", null for auto/white.</summary>
    private static string? ShadingBackground(byte[] grpprl, int colorAt, int operandLength)
    {
        // Sprms() already consumed the operand's cb byte, so the operand IS the Shd and cvBack is at +4.
        int at = colorAt;
        if (operandLength < 10 || at + 4 > grpprl.Length || grpprl[at + 3] == 0xFF) return null;
        string hex = $"{grpprl[at]:X2}{grpprl[at + 1]:X2}{grpprl[at + 2]:X2}";
        return hex == "FFFFFF" ? null : hex;
    }

    /// <summary>An ico ([MS-DOC] 2.9.119) as "RRGGBB"; null for auto or out of range.</summary>
    internal static string? IcoColor(byte ico) => ico > 0 && ico < IcoPalette.Length ? IcoPalette[ico] : null;

    private static int? Brc80Space(byte[] grpprl, int at) => at + 4 <= grpprl.Length ? (grpprl[at + 3] & 0x1F) * 20 : null;
    private static int? BrcSpace(byte[] grpprl, int at, int operandLength) => operandLength >= 8 && at + 8 <= grpprl.Length ? (grpprl[at + 6] & 0x1F) * 20 : null;

    /// <summary>Brc80 ([MS-DOC] §2.9.17): dptLineWidth (eighths of a point), brcType, ico, then spacing/flags.</summary>
    internal static string? Brc80Css(byte[] grpprl, int at)
    {
        if (at + 4 > grpprl.Length) return null;
        byte width = grpprl[at], type = grpprl[at + 1], ico = grpprl[at + 2];
        if (type is 0 or 0xFF) return "none";
        string color = ico > 0 && ico < IcoPalette.Length ? "#" + IcoPalette[ico] : "#000";
        return BorderCss(width, type, color);
    }

    /// <summary>Brc ([MS-DOC] §2.9.16): cv (COLORREF), dptLineWidth, brcType, then spacing/flags. Sprms() already consumed the operand's cb.</summary>
    internal static string? BrcCss(byte[] grpprl, int at, int operandLength)
    {
        if (operandLength < 8 || at + 8 > grpprl.Length) return null;
        byte width = grpprl[at + 4], type = grpprl[at + 5];
        if (type is 0 or 0xFF) return "none";
        string color = grpprl[at + 3] == 0xFF ? "#000" : $"#{grpprl[at]:X2}{grpprl[at + 1]:X2}{grpprl[at + 2]:X2}";
        return BorderCss(width, type, color);
    }

    private static string BorderCss(byte eighthsOfPoint, byte brcType, string color)
    {
        double width = Math.Max(0.25, eighthsOfPoint / 8.0);
        string style = brcType switch { 3 => "double", 6 => "dotted", 7 or 8 or 9 or 22 => "dashed", _ => "solid" };
        return $"{width.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture)}pt {style} {color}";
    }

    /// <summary>Shd80: icoFore (5 bits), icoBack (5 bits), ipat (6 bits) → the background ico as "RRGGBB".</summary>
    private static string? Shading80Background(ushort shd80)
    {
        int icoBack = (shd80 >> 5) & 0x1F;
        return icoBack > 0 && icoBack < IcoPalette.Length && IcoPalette[icoBack] != "FFFFFF" ? IcoPalette[icoBack] : null;
    }

    /// <summary>
    /// sprmPChgTabsPapx / sprmPChgTabs: delete the stops at the listed positions, then add stops with their TBD (jc in
    /// bits 0-2: 0 left, 1 center, 2 right, 3 decimal, 4 bar; leader in bits 3-5; LibreOffice ww8par.cxx Read_Tab). Layout
    /// cDel, rgdxaDel, cAdd, rgdxaAdd, rgtbd; sprmPChgTabs also has rgdxaClose after rgdxaDel (4 bytes per deleted stop:
    /// LibreOffice ww8scan.cxx GetSprmTailLen sizes it 2 + 4 * nDel + 3 * nIns), a stop within its close tolerance is
    /// deleted. Positions: twips from the start margin.
    /// </summary>
    private static WordTabStop[] ChangedTabStops(WordTabStop[] current, byte[] grpprl, int position, int end, bool hasCloseTolerances)
    {
        end = Math.Min(end, grpprl.Length);
        if (position >= end) return current;
        var stops = new List<WordTabStop>(current);
        int deleted = grpprl[position++];
        int closeAt = position + deleted * 2;
        for (int i = 0; i < deleted && position + i * 2 + 2 <= end; i++)
        {
            int at = BitConverter.ToInt16(grpprl, position + i * 2);
            int tolerance = hasCloseTolerances && closeAt + i * 2 + 2 <= end ? Math.Abs((int)BitConverter.ToInt16(grpprl, closeAt + i * 2)) : 0;
            stops.RemoveAll(stop => Math.Abs(stop.PositionTwips - at) <= tolerance);
        }
        position += deleted * (hasCloseTolerances ? 4 : 2);
        if (position < end)
        {
            int added = grpprl[position++];
            int descriptors = position + added * 2;
            for (int i = 0; i < added && descriptors + i < end; i++)
            {
                int at = BitConverter.ToInt16(grpprl, position + i * 2);
                byte descriptor = grpprl[descriptors + i];
                string alignment = (descriptor & 0x07) switch { 1 => "center", 2 => "right", 3 => "decimal", 4 => "bar", _ => "left" };
                // tlc ([MS-DOC] 2.9.329 TLC): 3 single line, 4 heavy line, 5 middle dot (LibreOffice ww8par.cxx Read_Tab :1874-1888 draws 3 and 4
                // as "_" and drops 5; Word draws them as named)
                string leader = ((descriptor >> 3) & 0x07) switch { 1 => "dot", 2 => "hyphen", 3 => "underscore", 4 => "heavy", 5 => "middleDot", _ => "none" };
                stops.RemoveAll(stop => stop.PositionTwips == at);
                stops.Add(new WordTabStop(at, alignment, leader));
            }
        }
        stops.Sort((a, b) => a.PositionTwips.CompareTo(b.PositionTwips));
        return stops.ToArray();
    }

    private static int? FirstAddedTabStop(byte[] grpprl, int operandAt, int operandLength, int leftIndentTwips, bool hasCloseTolerances)
    {
        int position = operandAt;
        if (position >= grpprl.Length) return null;
        int deleted = grpprl[position++];
        position += deleted * (hasCloseTolerances ? 4 : 2);
        if (position >= grpprl.Length) return null;
        int added = grpprl[position++];
        int first = int.MaxValue;
        for (int i = 0; i < added && position + 2 <= grpprl.Length; i++, position += 2) first = Math.Min(first, BitConverter.ToInt16(grpprl, position));
        return first == int.MaxValue || first <= 0 ? null : Math.Max(120, first - leftIndentTwips);
    }

    /// <summary>sprmPIstd / sprmCIstd inside a grpprl, when present.</summary>
    public static int? StyleIndexIn(byte[] grpprl, int start, int length)
    {
        foreach ((ushort opcode, int operandAt, _) in Sprms(grpprl, start, length))
            if (opcode is 0x4600 or 0x4A30) return BitConverter.ToUInt16(grpprl, operandAt);
        return null;
    }

    /// <summary>sprmCSymbol: ftc (2 bytes) then the character (2 bytes); symbol fonts use the private-use area.</summary>
    public static char? SymbolCharacterIn(byte[] grpprl, int start, int length)
    {
        foreach ((ushort opcode, int operandAt, int operandLength) in Sprms(grpprl, start, length))
        {
            if (opcode != 0x6A09 || operandLength < 4) continue;
            int character = BitConverter.ToUInt16(grpprl, operandAt + 2);
            if (character >= 0xF000) character -= 0xF000;
            return (char)character;
        }
        return null;
    }

    /// <summary>The last 4-byte operand of <paramref name="sprm"/> (sprmCPicLocation 0x6A03) in a grpprl; null when absent.</summary>
    public static uint? LocationIn(byte[] grpprl, int start, int length, ushort sprm)
    {
        uint? location = null;
        foreach ((ushort opcode, int operandAt, int operandLength) in Sprms(grpprl, start, length))
            if (opcode == sprm && operandLength >= 4) location = BitConverter.ToUInt32(grpprl, operandAt);
        return location;
    }

    /// <summary>sprmCPicLocation (0x6A03, LibreOffice sprmids.hxx CPicLocation): the picture's PICF offset in the Data stream
    /// (ww8par6.cxx Read_PicLoc: a 4-byte operand, else none); sprmCFOle2 (0x080A) / sprmCFData (0x0806) set mark the 0x01 as
    /// an OLE object / field data instead (ww8par.cxx "case 0x1": bObj -> ImportOle).</summary>
    public static (uint? pictureLocation, bool isObject) PictureCharacterIn(byte[] grpprl, int start, int length)
    {
        uint? location = null;
        bool isObject = false;
        foreach ((ushort opcode, int operandAt, int operandLength) in Sprms(grpprl, start, length))
        {
            if (opcode == 0x6A03 && operandLength >= 4) location = BitConverter.ToUInt32(grpprl, operandAt);
            else if (opcode is 0x080A or 0x0806 && operandLength >= 1) isObject = grpprl[operandAt] != 0;
        }
        return (location, isObject);
    }

    /// <summary>
    /// A list level's picture bullet ([MS-DOC] sprmCPbiIBullet 0x6887, sprmCPbiGrf 0x4888; LibreOffice sprmids.hxx:374-375): with
    /// sprmCPbiGrf bit 0 set, the bullet is picture N of the "_PictureBullets" bookmark, N = sprmCPbiIBullet (LibreOffice
    /// ww8par3.cxx:808-819, :839-845 reads them so; its writer puts the picture index there as 4 bytes: wrtw8num.cxx:355-358).
    /// Null when the level has no picture bullet.
    /// </summary>
    public static int? PictureBulletIndexIn(byte[] grpprl, int start, int length)
    {
        int? index = null;
        bool isPicture = false;
        foreach ((ushort opcode, int operandAt, int operandLength) in Sprms(grpprl, start, length))
        {
            if (opcode == 0x6887 && operandLength >= 4) index = BitConverter.ToInt32(grpprl, operandAt);
            else if (opcode == 0x4888 && operandLength >= 1) isPicture = (grpprl[operandAt] & 1) != 0;
        }
        return isPicture && index >= 0 ? index : null;
    }

    public static bool HasSpecialCharacterFlag(byte[] grpprl, int start, int length)
    {
        foreach ((ushort opcode, int operandAt, _) in Sprms(grpprl, start, length))
            if (opcode == 0x0855) return grpprl[operandAt] == 1;
        return false;
    }

    /// <summary>Toggle operands: 0 off, 1 on, 128 = as the style, 129 = opposite of the style.</summary>
    /// <summary>sprmCKul ([MS-DOC] Kul): the underline kind, mapped as LibreOffice's Read_Underline does
    /// (sw/source/filter/ww8/ww8par6.cxx:3615-3634): 2 = single under words only; 6/20/23/25/26/27/55 = heavy.</summary>
    private static void ApplyUnderlineKind(WordRunFormatting formatting, byte kul)
    {
        formatting.IsUnderlined = kul != 0;
        formatting.IsUnderlineWordsOnly = kul == 2;
        formatting.UnderlineStyleCss = kul switch
        {
            3 => "double",
            4 or 20 => "dotted",
            7 or 9 or 10 or 23 or 25 or 26 or 39 or 55 => "dashed",
            11 or 27 or 43 => "wavy",
            _ => null,
        };
        formatting.IsUnderlineThick = kul is 6 or 20 or 23 or 25 or 26 or 27 or 55;
    }

    private static bool Toggle(byte operand, bool current, bool? styleValue) => operand switch
    {
        0 => false,
        1 => true,
        128 => styleValue ?? current,
        129 => !(styleValue ?? current),
        _ => current,
    };

    /// <summary>Walks a grpprl yielding (opcode, operand offset, operand length); operand size comes from the spra bits.</summary>
    public static IEnumerable<(ushort opcode, int operandAt, int operandLength)> Sprms(byte[] grpprl, int start, int length)
    {
        int position = start, end = Math.Min(grpprl.Length, start + length);
        while (position + 2 <= end)
        {
            ushort opcode = BitConverter.ToUInt16(grpprl, position);
            position += 2;
            int operandLength = (opcode >> 13) switch
            {
                0 or 1 => 1,
                2 or 4 or 5 => 2,
                3 => 4,
                7 => 3,
                _ => -1,                                   // 6: variable
            };
            if (operandLength < 0)
            {
                if (position >= end) yield break;
                // sprmTDefTable: a 2-byte cb that counts the operand PLUS ONE ([MS-DOC] §2.6.3 TDefTableOperand).
                // Reading it as the plain length shifted every later sprm of the paragraph by a byte.
                if (opcode == 0xD608) { operandLength = Math.Max(0, BitConverter.ToUInt16(grpprl, position) - 1); position += 2; }
                else { operandLength = grpprl[position]; position += 1; }
            }
            if (position + operandLength > end) yield break;
            yield return (opcode, position, operandLength);
            position += operandLength;
        }
    }
}
