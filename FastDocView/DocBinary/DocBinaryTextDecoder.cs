using System.Text;

namespace FastDocView.DocBinary;

/// <summary>
/// Decodes .doc piece text: UTF-16LE pieces as-is, 8-bit pieces through a code page's upper half. Word 97+ "compressed"
/// pieces are cp1252 with the 0x80-0x9F mappings [MS-DOC] 2.4.1 lists; Word 6.0 / 95 text is 8-bit in the code page of
/// its fonts' character set (LibreOffice ww8par.cxx ReadPlainChars: GetCurrentCharSet for bVer67), so Hebrew text is
/// cp1255. Hand-rolled tables (generated from the Windows code pages) so no code-page provider is needed on .NET 10.
/// </summary>
public static class DocBinaryTextDecoder
{
    /// <summary>Upper halves (0x80-0xFF) of the single-byte Windows code pages; an undefined byte keeps its value.</summary>
    private static readonly Dictionary<int, string> UpperHalves = new()
    {
        [874] = "\u20AC\u0081\u0082\u0083\u0084\u2026\u0086\u0087\u0088\u0089\u008A\u008B\u008C\u008D\u008E\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u0098\u0099\u009A\u009B\u009C\u009D\u009E\u009F\u00A0\u0E01\u0E02\u0E03\u0E04\u0E05\u0E06\u0E07\u0E08\u0E09\u0E0A\u0E0B\u0E0C\u0E0D\u0E0E\u0E0F\u0E10\u0E11\u0E12\u0E13\u0E14\u0E15\u0E16\u0E17\u0E18\u0E19\u0E1A\u0E1B\u0E1C\u0E1D\u0E1E\u0E1F\u0E20\u0E21\u0E22\u0E23\u0E24\u0E25\u0E26\u0E27\u0E28\u0E29\u0E2A\u0E2B\u0E2C\u0E2D\u0E2E\u0E2F\u0E30\u0E31\u0E32\u0E33\u0E34\u0E35\u0E36\u0E37\u0E38\u0E39\u0E3A\u00DB\u00DC\u00DD\u00DE\u0E3F\u0E40\u0E41\u0E42\u0E43\u0E44\u0E45\u0E46\u0E47\u0E48\u0E49\u0E4A\u0E4B\u0E4C\u0E4D\u0E4E\u0E4F\u0E50\u0E51\u0E52\u0E53\u0E54\u0E55\u0E56\u0E57\u0E58\u0E59\u0E5A\u0E5B\u00FC\u00FD\u00FE\u00FF",
        [1250] = "\u20AC\u0081\u201A\u0083\u201E\u2026\u2020\u2021\u0088\u2030\u0160\u2039\u015A\u0164\u017D\u0179\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u0098\u2122\u0161\u203A\u015B\u0165\u017E\u017A\u00A0\u02C7\u02D8\u0141\u00A4\u0104\u00A6\u00A7\u00A8\u00A9\u015E\u00AB\u00AC\u00AD\u00AE\u017B\u00B0\u00B1\u02DB\u0142\u00B4\u00B5\u00B6\u00B7\u00B8\u0105\u015F\u00BB\u013D\u02DD\u013E\u017C\u0154\u00C1\u00C2\u0102\u00C4\u0139\u0106\u00C7\u010C\u00C9\u0118\u00CB\u011A\u00CD\u00CE\u010E\u0110\u0143\u0147\u00D3\u00D4\u0150\u00D6\u00D7\u0158\u016E\u00DA\u0170\u00DC\u00DD\u0162\u00DF\u0155\u00E1\u00E2\u0103\u00E4\u013A\u0107\u00E7\u010D\u00E9\u0119\u00EB\u011B\u00ED\u00EE\u010F\u0111\u0144\u0148\u00F3\u00F4\u0151\u00F6\u00F7\u0159\u016F\u00FA\u0171\u00FC\u00FD\u0163\u02D9",
        [1251] = "\u0402\u0403\u201A\u0453\u201E\u2026\u2020\u2021\u20AC\u2030\u0409\u2039\u040A\u040C\u040B\u040F\u0452\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u0098\u2122\u0459\u203A\u045A\u045C\u045B\u045F\u00A0\u040E\u045E\u0408\u00A4\u0490\u00A6\u00A7\u0401\u00A9\u0404\u00AB\u00AC\u00AD\u00AE\u0407\u00B0\u00B1\u0406\u0456\u0491\u00B5\u00B6\u00B7\u0451\u2116\u0454\u00BB\u0458\u0405\u0455\u0457\u0410\u0411\u0412\u0413\u0414\u0415\u0416\u0417\u0418\u0419\u041A\u041B\u041C\u041D\u041E\u041F\u0420\u0421\u0422\u0423\u0424\u0425\u0426\u0427\u0428\u0429\u042A\u042B\u042C\u042D\u042E\u042F\u0430\u0431\u0432\u0433\u0434\u0435\u0436\u0437\u0438\u0439\u043A\u043B\u043C\u043D\u043E\u043F\u0440\u0441\u0442\u0443\u0444\u0445\u0446\u0447\u0448\u0449\u044A\u044B\u044C\u044D\u044E\u044F",
        [1252] = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178\u00A0\u00A1\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7\u00A8\u00A9\u00AA\u00AB\u00AC\u00AD\u00AE\u00AF\u00B0\u00B1\u00B2\u00B3\u00B4\u00B5\u00B6\u00B7\u00B8\u00B9\u00BA\u00BB\u00BC\u00BD\u00BE\u00BF\u00C0\u00C1\u00C2\u00C3\u00C4\u00C5\u00C6\u00C7\u00C8\u00C9\u00CA\u00CB\u00CC\u00CD\u00CE\u00CF\u00D0\u00D1\u00D2\u00D3\u00D4\u00D5\u00D6\u00D7\u00D8\u00D9\u00DA\u00DB\u00DC\u00DD\u00DE\u00DF\u00E0\u00E1\u00E2\u00E3\u00E4\u00E5\u00E6\u00E7\u00E8\u00E9\u00EA\u00EB\u00EC\u00ED\u00EE\u00EF\u00F0\u00F1\u00F2\u00F3\u00F4\u00F5\u00F6\u00F7\u00F8\u00F9\u00FA\u00FB\u00FC\u00FD\u00FE\u00FF",
        [1253] = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u0088\u2030\u008A\u2039\u008C\u008D\u008E\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u0098\u2122\u009A\u203A\u009C\u009D\u009E\u009F\u00A0\u0385\u0386\u00A3\u00A4\u00A5\u00A6\u00A7\u00A8\u00A9\u00AA\u00AB\u00AC\u00AD\u00AE\u2015\u00B0\u00B1\u00B2\u00B3\u0384\u00B5\u00B6\u00B7\u0388\u0389\u038A\u00BB\u038C\u00BD\u038E\u038F\u0390\u0391\u0392\u0393\u0394\u0395\u0396\u0397\u0398\u0399\u039A\u039B\u039C\u039D\u039E\u039F\u03A0\u03A1\u00D2\u03A3\u03A4\u03A5\u03A6\u03A7\u03A8\u03A9\u03AA\u03AB\u03AC\u03AD\u03AE\u03AF\u03B0\u03B1\u03B2\u03B3\u03B4\u03B5\u03B6\u03B7\u03B8\u03B9\u03BA\u03BB\u03BC\u03BD\u03BE\u03BF\u03C0\u03C1\u03C2\u03C3\u03C4\u03C5\u03C6\u03C7\u03C8\u03C9\u03CA\u03CB\u03CC\u03CD\u03CE\u00FF",
        [1254] = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u008E\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u009E\u0178\u00A0\u00A1\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7\u00A8\u00A9\u00AA\u00AB\u00AC\u00AD\u00AE\u00AF\u00B0\u00B1\u00B2\u00B3\u00B4\u00B5\u00B6\u00B7\u00B8\u00B9\u00BA\u00BB\u00BC\u00BD\u00BE\u00BF\u00C0\u00C1\u00C2\u00C3\u00C4\u00C5\u00C6\u00C7\u00C8\u00C9\u00CA\u00CB\u00CC\u00CD\u00CE\u00CF\u011E\u00D1\u00D2\u00D3\u00D4\u00D5\u00D6\u00D7\u00D8\u00D9\u00DA\u00DB\u00DC\u0130\u015E\u00DF\u00E0\u00E1\u00E2\u00E3\u00E4\u00E5\u00E6\u00E7\u00E8\u00E9\u00EA\u00EB\u00EC\u00ED\u00EE\u00EF\u011F\u00F1\u00F2\u00F3\u00F4\u00F5\u00F6\u00F7\u00F8\u00F9\u00FA\u00FB\u00FC\u0131\u015F\u00FF",
        [1255] = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u008A\u2039\u008C\u008D\u008E\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u009A\u203A\u009C\u009D\u009E\u009F\u00A0\u00A1\u00A2\u00A3\u20AA\u00A5\u00A6\u00A7\u00A8\u00A9\u00D7\u00AB\u00AC\u00AD\u00AE\u00AF\u00B0\u00B1\u00B2\u00B3\u00B4\u00B5\u00B6\u00B7\u00B8\u00B9\u00F7\u00BB\u00BC\u00BD\u00BE\u00BF\u05B0\u05B1\u05B2\u05B3\u05B4\u05B5\u05B6\u05B7\u05B8\u05B9\u00CA\u05BB\u05BC\u05BD\u05BE\u05BF\u05C0\u05C1\u05C2\u05C3\u05F0\u05F1\u05F2\u05F3\u05F4\u00D9\u00DA\u00DB\u00DC\u00DD\u00DE\u00DF\u05D0\u05D1\u05D2\u05D3\u05D4\u05D5\u05D6\u05D7\u05D8\u05D9\u05DA\u05DB\u05DC\u05DD\u05DE\u05DF\u05E0\u05E1\u05E2\u05E3\u05E4\u05E5\u05E6\u05E7\u05E8\u05E9\u05EA\u00FB\u00FC\u200E\u200F\u00FF",
        [1256] = "\u20AC\u067E\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0679\u2039\u0152\u0686\u0698\u0688\u06AF\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u06A9\u2122\u0691\u203A\u0153\u200C\u200D\u06BA\u00A0\u060C\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7\u00A8\u00A9\u06BE\u00AB\u00AC\u00AD\u00AE\u00AF\u00B0\u00B1\u00B2\u00B3\u00B4\u00B5\u00B6\u00B7\u00B8\u00B9\u061B\u00BB\u00BC\u00BD\u00BE\u061F\u06C1\u0621\u0622\u0623\u0624\u0625\u0626\u0627\u0628\u0629\u062A\u062B\u062C\u062D\u062E\u062F\u0630\u0631\u0632\u0633\u0634\u0635\u0636\u00D7\u0637\u0638\u0639\u063A\u0640\u0641\u0642\u0643\u00E0\u0644\u00E2\u0645\u0646\u0647\u0648\u00E7\u00E8\u00E9\u00EA\u00EB\u0649\u064A\u00EE\u00EF\u064B\u064C\u064D\u064E\u00F4\u064F\u0650\u00F7\u0651\u00F9\u0652\u00FB\u00FC\u200E\u200F\u06D2",
        [1257] = "\u20AC\u0081\u201A\u0083\u201E\u2026\u2020\u2021\u0088\u2030\u008A\u2039\u008C\u00A8\u02C7\u00B8\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u0098\u2122\u009A\u203A\u009C\u00AF\u02DB\u009F\u00A0\u00A1\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7\u00D8\u00A9\u0156\u00AB\u00AC\u00AD\u00AE\u00C6\u00B0\u00B1\u00B2\u00B3\u00B4\u00B5\u00B6\u00B7\u00F8\u00B9\u0157\u00BB\u00BC\u00BD\u00BE\u00E6\u0104\u012E\u0100\u0106\u00C4\u00C5\u0118\u0112\u010C\u00C9\u0179\u0116\u0122\u0136\u012A\u013B\u0160\u0143\u0145\u00D3\u014C\u00D5\u00D6\u00D7\u0172\u0141\u015A\u016A\u00DC\u017B\u017D\u00DF\u0105\u012F\u0101\u0107\u00E4\u00E5\u0119\u0113\u010D\u00E9\u017A\u0117\u0123\u0137\u012B\u013C\u0161\u0144\u0146\u00F3\u014D\u00F5\u00F6\u00F7\u0173\u0142\u015B\u016B\u00FC\u017C\u017E\u02D9",
        [1258] = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u008A\u2039\u0152\u008D\u008E\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u009A\u203A\u0153\u009D\u009E\u0178\u00A0\u00A1\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7\u00A8\u00A9\u00AA\u00AB\u00AC\u00AD\u00AE\u00AF\u00B0\u00B1\u00B2\u00B3\u00B4\u00B5\u00B6\u00B7\u00B8\u00B9\u00BA\u00BB\u00BC\u00BD\u00BE\u00BF\u00C0\u00C1\u00C2\u0102\u00C4\u00C5\u00C6\u00C7\u00C8\u00C9\u00CA\u00CB\u0300\u00CD\u00CE\u00CF\u0110\u00D1\u0309\u00D3\u00D4\u01A0\u00D6\u00D7\u00D8\u00D9\u00DA\u00DB\u00DC\u01AF\u0303\u00DF\u00E0\u00E1\u00E2\u0103\u00E4\u00E5\u00E6\u00E7\u00E8\u00E9\u00EA\u00EB\u0301\u00ED\u00EE\u00EF\u0111\u00F1\u0323\u00F3\u00F4\u01A1\u00F6\u00F7\u00F8\u00F9\u00FA\u00FB\u00FC\u01B0\u20AB\u00FF",
    };

    private static readonly char[] HighCp1252 = UpperHalves[1252].ToCharArray();

    /// <summary>cp1252's upper half (shared; never written).</summary>
    internal static char[] Cp1252UpperHalf => HighCp1252;

    /// <summary>The code page of a BCP 47 language tag's primary language (as <see cref="CodePageOfLanguage"/>).</summary>
    public static int CodePageOfLanguageTag(string? tag)
    {
        if (string.IsNullOrEmpty(tag)) return -1;
        string primary = tag!.Split('-')[0].ToLowerInvariant();
        return primary switch
        {
            "he" or "yi" => 1255,
            "ar" or "fa" or "ur" => 1256,
            "ru" or "uk" or "be" or "bg" or "mk" => 1251,
            "el" => 1253, "tr" => 1254, "vi" => 1258, "th" => 874,
            "et" or "lv" or "lt" => 1257,
            "cs" or "hu" or "pl" or "ro" or "sk" or "sl" or "sq" or "hr" => 1250,
            _ => 1252,
        };
    }

    /// <summary>The upper half of a single-byte code page; null for cp1252 and for code pages without a table here (read as cp1252).</summary>
    public static char[]? UpperHalfOf(int codePage) => codePage != 1252 && UpperHalves.TryGetValue(codePage, out string? half) ? half.ToCharArray() : null;

    /// <summary>
    /// The code page of a font character set (FFN chs, the Windows LOGFONT charsets); -1 for 0 (ANSI), 2 (symbol), 77 (Mac)
    /// and unknown ones - LibreOffice ww8par6.cxx GetFontParams treats an ANSI Word 6/95 font as "don't know" (#i52786#).
    /// </summary>
    public static int CodePageOfCharacterSet(int characterSet) => characterSet switch
    {
        161 => 1253, 162 => 1254, 163 => 1258, 177 => 1255, 178 => 1256, 186 => 1257, 204 => 1251, 222 => 874, 238 => 1250,
        _ => -1,
    };

    /// <summary>
    /// The ANSI code page of a Windows language id (by primary language), the last fallback for Word 6/95 text whose fonts
    /// name none (LibreOffice ww8par.cxx GetCharSetFromLanguage).
    /// </summary>
    public static int CodePageOfLanguage(int languageId) => (languageId & 0x3FF) switch
    {
        0x0D => 1255,                                     // Hebrew
        0x01 or 0x29 or 0x20 => 1256,                     // Arabic, Farsi, Urdu
        0x19 or 0x22 or 0x23 or 0x02 or 0x2F => 1251,     // Russian, Ukrainian, Belarusian, Bulgarian, Macedonian
        0x08 => 1253,                                     // Greek
        0x1F => 1254,                                     // Turkish
        0x2A => 1258,                                     // Vietnamese
        0x1E => 874,                                      // Thai
        0x25 or 0x26 or 0x27 => 1257,                     // Estonian, Latvian, Lithuanian
        0x05 or 0x0E or 0x15 or 0x18 or 0x1B or 0x24 or 0x1C => 1250,   // Czech, Hungarian, Polish, Romanian, Slovak, Slovenian, Albanian
        _ => 1252,
    };

    /// <summary>
    /// The double-byte code page of a font character set: SHIFTJIS 128 = cp932, HANGEUL 129 = cp949, GB2312 134 = cp936,
    /// CHINESEBIG5 136 = cp950 (the Windows LOGFONT charsets; LibreOffice rtl_getTextEncodingFromWindowsCharset); 0 otherwise.
    /// </summary>
    public static int DoubleByteCodePageOfCharacterSet(int characterSet) => characterSet switch
    {
        128 => 932, 129 => 949, 134 => 936, 136 => 950,
        _ => 0,
    };

    /// <summary>The double-byte code page of a Windows language id: Japanese, Korean, Chinese (PRC and Singapore: cp936, else cp950); 0 otherwise.</summary>
    public static int DoubleByteCodePageOfLanguage(int languageId) => (languageId & 0x3FF) switch
    {
        0x11 => 932,
        0x12 => 949,
        0x04 => languageId is 0x0804 or 0x1004 ? 936 : 950,
        _ => 0,
    };

    /// <summary>A lead byte of a double-byte code page (Windows: cp932 0x81-0x9F and 0xE0-0xFC; cp936 / 949 / 950 0x81-0xFE).</summary>
    public static bool IsLeadByte(int codePage, byte value)
        => codePage == 932 ? value is >= 0x81 and <= 0x9F or >= 0xE0 and <= 0xFC : value is >= 0x81 and <= 0xFE;

    // Copy-on-write: readers take the current map without a lock (a lock per character contended under parallel searches); a
    // table is published only once it is fully built, and a new code page replaces the whole map (a handful of code pages).
    private static volatile Dictionary<int, char[]> DoubleByteTables = new();
    private static readonly object DoubleByteTablesWriteLock = new();

    /// <summary>
    /// A lead + trail byte pair in a double-byte code page (cp932 when none is named), from a table built once per code page;
    /// lead 0 = a single byte (cp932's half-width katakana; a lone lead byte or one the code page leaves undefined reads as cp1252). A pair the code page does not define (or a code page the platform
    /// lacks) is U+FFFD.
    /// </summary>
    public static char DecodeDoubleByte(int codePage, byte lead, byte trail)
    {
        if (codePage <= 0) codePage = 932;
        if (!DoubleByteTables.TryGetValue(codePage, out char[]? table)) table = AddDoubleByteTable(codePage);
        return table[lead << 8 | trail];
    }

    private static char[] AddDoubleByteTable(int codePage)
    {
        lock (DoubleByteTablesWriteLock)
        {
            if (DoubleByteTables.TryGetValue(codePage, out char[]? table)) return table;
            table = BuildDoubleByteTable(codePage);
            DoubleByteTables = new Dictionary<int, char[]>(DoubleByteTables) { [codePage] = table };
            return table;
        }
    }

    private static char[] BuildDoubleByteTable(int codePage)
    {
        var table = new char[0x10000];
        for (int i = 0; i < table.Length; i++) table[i] = '\uFFFD';
        Encoding? encoding = Rtf.RtfCodePages.EncodingOf(codePage);
        if (encoding is null) return table;
        var decoder = (Encoding)encoding.Clone();
        decoder.DecoderFallback = new DecoderReplacementFallback("\uFFFD");
        var pair = new byte[2];
        var one = new char[2];
        for (int single = 0x80; single <= 0xFF; single++)
        {
            table[single] = HighCp1252[single - 0x80];   // undefined or a lone lead byte: cp1252, as LibreOffice ww8par.cxx Custom8BitToUnicode falls back
            if (IsLeadByte(codePage, (byte)single)) continue;
            pair[0] = (byte)single;
            if (decoder.GetChars(pair, 0, 1, one, 0) == 1 && one[0] != '\uFFFD') table[single] = one[0];
        }
        for (int lead = 0x81; lead <= 0xFE; lead++)
        {
            if (!IsLeadByte(codePage, (byte)lead)) continue;
            pair[0] = (byte)lead;
            for (int trail = 0x40; trail <= 0xFE; trail++)
            {
                pair[1] = (byte)trail;
                if (decoder.GetChars(pair, 0, 2, one, 0) == 1) table[lead << 8 | trail] = one[0];
            }
        }
        return table;
    }

    public static char DecodeCompressed(byte value) => value < 0x80 ? (char)value : HighCp1252[value - 0x80];

    public static int Decode(byte[] bytes, int byteCount, bool isCompressed, char[] destination, char[]? upperHalf = null)
    {
        if (isCompressed)
        {
            char[] half = upperHalf ?? HighCp1252;
            for (int i = 0; i < byteCount; i++) destination[i] = bytes[i] < 0x80 ? (char)bytes[i] : half[bytes[i] - 0x80];
            return byteCount;
        }
        return Encoding.Unicode.GetChars(bytes, 0, byteCount & ~1, destination, 0);
    }

    public static void Append(StringBuilder text, byte[] bytes, int byteCount, bool isCompressed, char[]? upperHalf = null)
    {
        if (isCompressed)
        {
            char[] half = upperHalf ?? HighCp1252;
            for (int i = 0; i < byteCount; i++) text.Append(bytes[i] < 0x80 ? (char)bytes[i] : half[bytes[i] - 0x80]);
        }
        else text.Append(Encoding.Unicode.GetString(bytes, 0, byteCount & ~1));
    }
}
