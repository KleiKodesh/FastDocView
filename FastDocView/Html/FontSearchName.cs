using System.Text;

namespace FastDocView.Html;

/// <summary>
/// A font family's name as LibreOffice searches it, the same however it is written and in its own language or in English: only letters, digits and
/// ";()" of ASCII, lower case, full-width ASCII made plain, and a name in Chinese, Japanese or Korean turned into its English one by a table
/// (unotools/source/misc/fontdefs.cxx GetEnglishSearchFontName). No font file is read for it, so the answer is the same at a program's first look-up and later.
/// </summary>
internal static class FontSearchName
{
    /// <summary>
    /// GetEnglishSearchFontName's table, only the families Office gives as cloud fonts (Microsoft's page "Cloud fonts in Office", read 2026-12-24).
    /// Corrected against that page, where LibreOffice's entry cannot meet the font: Gungsuh ("gungshu" there), KaiTi ("simkai"), HGMaruGothicMPRO (its
    /// key has a "-", which the function strips). Ours, not in LibreOffice's table: Malgun Gothic and DengXian, which the Office theme names so, and FangSong.
    /// </summary>
    private static readonly Dictionary<string, string> English = new(StringComparer.Ordinal)
    {
        ["游明朝"] = "yumincho", ["游ゴシック"] = "yugothic", ["メイリオ"] = "meiryo",
        ["msゴシック"] = "msgothic", ["mspゴシック"] = "mspgothic", ["ms明朝"] = "msmincho", ["msp明朝"] = "mspmincho",
        ["hgｺﾞｼｯｸe"] = "hggothice", ["hgpｺﾞｼｯｸe"] = "hgpgothice", ["hgsｺﾞｼｯｸe"] = "hgsgothice",
        ["hg明朝e"] = "hgminchoe", ["hgp明朝e"] = "hgpminchoe", ["hgs明朝e"] = "hgsminchoe",
        ["hg創英角ｺﾞｼｯｸub"] = "hgsoeikakugothicub", ["hgp創英角ｺﾞｼｯｸub"] = "hgpsoeikakugothicub", ["hgs創英角ｺﾞｼｯｸub"] = "hgssoeikakugothicub",
        ["hg丸ｺﾞｼｯｸmpro"] = "hgmarugothicmpro",
        ["宋体"] = "simsun", ["新宋体"] = "nsimsun", ["黑体"] = "simhei", ["楷体"] = "kaiti", ["仿宋"] = "fangsong", ["微软雅黑"] = "microsoftyahei", ["等线"] = "dengxian",
        ["細明體"] = "mingliu", ["新細明體"] = "pmingliu", ["微軟正黑體"] = "microsoftjhenghei",
        ["바탕"] = "batang", ["바탕체"] = "batangche", ["궁서"] = "gungsuh", ["궁서체"] = "gungsuhche", ["굴림"] = "gulim", ["굴림체"] = "gulimche",
        ["돋움"] = "dotum", ["돋움체"] = "dotumche", ["맑은고딕"] = "malgungothic",
    };

    public static string Of(string family)
    {
        var kept = new StringBuilder(family.Length);
        bool isTranslated = false;
        foreach (char one in family)
        {
            char c = one is >= '\uFF00' and <= '\uFF5E' ? (char)(one - 0xFF00 + 0x20) : one;
            if (c > 127) isTranslated = true;
            else if (c is >= 'A' and <= 'Z') c += (char)('a' - 'A');
            else if (c is not (>= 'a' and <= 'z' or >= '0' and <= '9' or ';' or '(' or ')')) continue;
            kept.Append(c);
        }
        string name = kept.ToString();
        if (!isTranslated) return name;
        if (English.TryGetValue(name, out string? whole)) return whole;
        // Ours: LibreOffice looks up the whole name alone, so that "游ゴシック Light" is none of its names (PhysicalFontCollection.cxx FindFontFamily goes on
        // to a font alike). The Office theme names its heading font so: what follows the name is kept
        for (int end = name.Length - 1; end > 0 && name[end] <= 127; end--)      // the longest name it begins with: "hgpｺﾞｼｯｸe" ends in a letter of its own
            if (English.TryGetValue(name.Substring(0, end), out string? front)) return front + name.Substring(end);
        return name;
    }
}
