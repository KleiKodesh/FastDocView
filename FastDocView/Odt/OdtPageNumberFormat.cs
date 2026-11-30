using FastDocView.Html;

namespace FastDocView.Odt;

/// <summary>
/// ODF page number formats for the paged view. style:num-format (ODF 1.3 part 3 19.500: "1", "a", "A", "i", "I", "" or an
/// implementation's own value) with style:num-letter-sync is read as LibreOffice reads it (xmloff xmluconv.cxx:652-711
/// convertNumFormat, <see cref="ListNumberingTypes.FromOdfNumberFormat"/>): any other value is a numbering provider identifier,
/// an unknown one is Arabic.
/// </summary>
internal static class OdtPageNumberFormat
{
    /// <summary>
    /// A page layout's style:num-format as the section's <see cref="WordDocumentSection.PageNumberFormat"/>: the ECMA-376
    /// ST_NumberFormat name LibreOffice's Word export gives the same type (sw docxattributeoutput.cxx:7855-7951
    /// lcl_ConvertNumberingType, used for w:pgNumType w:fmt at :7975). Null for decimal, for an absent attribute (Writer's page
    /// default is Arabic) and for a type the export writes no name for (it writes no w:fmt then: decimal).
    /// </summary>
    public static string? SectionFormat(string? numberFormat, string? letterSync)
    {
        if (numberFormat is null) return null;
        // "" is NUMBER_NONE for a page layout (PageMasterPropHdl.cxx:121, convertNumFormat with bNumberNone) - no page number
        if (ListNumberingTypes.FromOdfNumberFormat(numberFormat, letterSync == "true") is not { } type) return "none";
        string? name = type switch
        {
            // letter sync or not, both are Word's upperLetter / lowerLetter (:7861-7865); Word has no a..z, aa..az form
            ListNumberingType.CharsUpperLetter or ListNumberingType.CharsUpperLetterN => "upperLetter",
            ListNumberingType.CharsLowerLetter or ListNumberingType.CharsLowerLetterN => "lowerLetter",
            ListNumberingType.RomanUpper => "upperRoman",
            ListNumberingType.RomanLower => "lowerRoman",
            ListNumberingType.CharsHebrew => "hebrew2",
            ListNumberingType.NumberHebrew => "hebrew1",
            ListNumberingType.NumberNone => "none",
            ListNumberingType.FullwidthArabic => "decimalFullWidth",
            ListNumberingType.TianGanZh => "ideographTraditional",
            ListNumberingType.DiZiZh => "ideographZodiac",
            ListNumberingType.NumberLowerZh => "taiwaneseCountingThousand",
            ListNumberingType.NumberUpperZhTw => "ideographLegalTraditional",
            ListNumberingType.NumberUpperZh => "chineseLegalSimplified",
            ListNumberingType.NumberTraditionalJa => "japaneseLegal",
            ListNumberingType.AiuFullwidthJa => "aiueoFullWidth",
            ListNumberingType.AiuHalfwidthJa => "aiueo",
            // :7896-7897 swap these two; the names say which is full width (ECMA-376 ST_NumberFormat)
            ListNumberingType.IrohaFullwidthJa => "irohaFullWidth",
            ListNumberingType.IrohaHalfwidthJa => "iroha",
            ListNumberingType.HangulSyllableKo => "ganada",
            ListNumberingType.HangulJamoKo => "chosung",
            ListNumberingType.NumberHangulKo => "koreanCounting",
            ListNumberingType.NumberLegalKo => "koreanLegal",
            ListNumberingType.NumberDigitalKo => "koreanDigital",
            ListNumberingType.NumberDigital2Ko => "koreanDigital2",
            ListNumberingType.CircleNumber => "decimalEnclosedCircle",
            ListNumberingType.CharsArabic => "arabicAlpha",
            ListNumberingType.CharsArabicAbjad => "arabicAbjad",
            ListNumberingType.CharsThai => "thaiLetters",
            ListNumberingType.CharsPersian or ListNumberingType.CharsNepali => "hindiVowels",
            ListNumberingType.CharsCyrillicUpperLetterRu or ListNumberingType.CharsCyrillicUpperLetterNRu => "russianUpper",
            ListNumberingType.CharsCyrillicLowerLetterRu or ListNumberingType.CharsCyrillicLowerLetterNRu => "russianLower",
            ListNumberingType.TextNumber => "ordinal",
            ListNumberingType.TextCardinal => "cardinalText",
            ListNumberingType.TextOrdinal => "ordinalText",
            ListNumberingType.SymbolChicago => "chicago",
            ListNumberingType.ArabicZero => "decimalZero",
            _ => null,
        };
        return name;
    }

    /// <summary>
    /// A page field's own style:num-format as the placeholder's data-format: the field format switch (ECMA-376 17.16.4.3, the
    /// names <see cref="Fields.WordFieldFormat"/> formats) for the same type; null when the field names none (LibreOffice writes
    /// none for the page style's format, txtflde.cxx:2644-2648 PAGE_DESCRIPTOR) or a type with no switch.
    /// </summary>
    public static string? FieldFormat(string? numberFormat, string? letterSync)
    {
        if (string.IsNullOrEmpty(numberFormat)) return null;
        return ListNumberingTypes.FromOdfNumberFormat(numberFormat, letterSync == "true") switch
        {
            ListNumberingType.Arabic => "Arabic",
            ListNumberingType.RomanUpper => "ROMAN",
            ListNumberingType.RomanLower => "roman",
            ListNumberingType.CharsUpperLetter or ListNumberingType.CharsUpperLetterN => "ALPHABETIC",
            ListNumberingType.CharsLowerLetter or ListNumberingType.CharsLowerLetterN => "alphabetic",
            ListNumberingType.NumberHebrew => "Hebrew1",
            ListNumberingType.CharsHebrew => "Hebrew2",
            ListNumberingType.TextNumber => "Ordinal",
            ListNumberingType.TextCardinal => "CardText",
            ListNumberingType.TextOrdinal => "OrdText",
            _ => null,
        };
    }
}
