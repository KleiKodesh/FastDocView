using System.Text;

namespace FastDocView.Markup;

/// <summary>
/// Cantillation marks (taamim) as Torat Emet stores them: in 49 books (Tanach with taamim, Chok LeYisrael, "#nik=2") each mark is a code of
/// six characters, every one a backslash or a plus, right after its letter, inside &lt;TF&gt;..&lt;/TF&gt; runs. The program draws each code as
/// one Unicode cantillation mark and a &lt;TF&gt; run in the font "Ezra SIL SR". The table: every code in the library, each matched one to one
/// against the program's exported pages (about 52,000 aligned words). A run of six that is no listed code stays as it is.
/// </summary>
public static class ToratEmetTaamim
{
    // code letters: B = backslash, p = plus
    private static readonly Dictionary<string, char> Marks = new(StringComparer.Ordinal)
    {
        ["pppppB"] = '֗', ["ppppBp"] = '֧', ["pppBBp"] = '֟', ["ppBppB"] = '֓', ["ppBpBp"] = '֣',
        ["ppBBpp"] = '֫', ["ppBBBp"] = '֛', ["pBpppB"] = '֕', ["pBppBp"] = '֥', ["pBpBpp"] = '֭',
        ["pBpBBp"] = '֝', ["pBBppB"] = '֑', ["pBBpBp"] = '֡', ["pBBBpp"] = '֩', ["pBBBBp"] = '֙',
        ["BppppB"] = '֖', ["BpppBp"] = '֦', ["BppBpp"] = '֮', ["BppBBp"] = '֞', ["BppBBB"] = 'ׄ',
        ["BpBppB"] = '֒', ["BpBBpp"] = '֪', ["BpBBBp"] = '֚', ["BBpppB"] = '֔', ["BBppBp"] = '֤',
        ["BBpBpp"] = '֬', ["BBpBBp"] = '֜', ["BBBpBp"] = '֠', ["BBBBpp"] = '֨', ["BBBBBp"] = '֘',
    };

    private const string Font = "<span style='font-family:Ezra SIL SR'>";

    /// <summary>The text with its taamim codes as marks and its &lt;TF&gt; runs as the program's font span (unchanged when it has neither).</summary>
    public static string Decode(string text)
    {
        bool hasCode = text.IndexOf('\\') >= 0 && text.IndexOf('+') >= 0;
        bool hasRun = text.IndexOf("<TF>", StringComparison.OrdinalIgnoreCase) >= 0 || text.IndexOf("</TF>", StringComparison.OrdinalIgnoreCase) >= 0;
        if (!hasCode && !hasRun) return text;
        var result = new StringBuilder(text.Length);
        var code = new StringBuilder(6);
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (hasCode && (c == '\\' || c == '+') && i + 6 <= text.Length && IsCode(text, i, code) && Marks.TryGetValue(code.ToString(), out char mark))
            {
                result.Append(mark);
                i += 5;
                continue;
            }
            if (hasRun && c == '<')
            {
                if (string.Compare(text, i, "<TF>", 0, 4, StringComparison.OrdinalIgnoreCase) == 0) { result.Append(Font); i += 3; continue; }
                if (string.Compare(text, i, "</TF>", 0, 5, StringComparison.OrdinalIgnoreCase) == 0) { result.Append("</span>"); i += 4; continue; }
            }
            result.Append(c);
        }
        return result.ToString();
    }

    private static bool IsCode(string text, int at, StringBuilder code)
    {
        code.Clear();
        for (int k = 0; k < 6; k++)
        {
            char c = text[at + k];
            if (c == '\\') code.Append('B');
            else if (c == '+') code.Append('p');
            else return false;
        }
        return true;
    }
}
