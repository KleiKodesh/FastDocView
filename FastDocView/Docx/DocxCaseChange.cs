namespace FastDocView.Docx;

/// <summary>
/// Word's Change Case (Home > Font Aa) on a paragraph's text: one character for one (char.ToUpperInvariant /
/// ToLowerInvariant per UTF-16 unit, so lengths and edit offsets never move; a character whose case mapping would change its
/// length keeps its own). Sentence case: the first letter of each sentence (after the paragraph's start or after . ! ?
/// and white space) upper, the other letters lower. Title ("Capitalize Each Word"): the first letter of each word upper,
/// the rest lower. As LibreOffice's TransliterationFlags SENTENCE_CASE / TITLE_CASE / TOGGLE_CASE (i18npool
/// transliterationImpl), which also lower the letters they do not capitalize.
/// </summary>
public static class DocxCaseChange
{
    /// <summary><paramref name="text"/> with [<paramref name="from"/>, <paramref name="to"/>) changed by <paramref name="mode"/>.</summary>
    public static string Apply(string text, int from, int to, string mode)
    {
        char[] chars = text.ToCharArray();
        for (int i = from; i < to && i < chars.Length; i++)
        {
            char c = chars[i];
            if (!char.IsLetter(c)) continue;
            chars[i] = mode switch
            {
                "upper" => char.ToUpperInvariant(c),
                "lower" => char.ToLowerInvariant(c),
                "toggle" => char.IsUpper(c) ? char.ToLowerInvariant(c) : char.ToUpperInvariant(c),
                "title" => WordStart(text, i) ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c),
                "sentence" => SentenceStart(text, i) ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c),
                _ => throw new ArgumentException($"Unknown case change \"{mode}\".", nameof(mode)),
            };
        }
        return new string(chars);
    }

    private static bool WordStart(string text, int at) => at == 0 || !(char.IsLetterOrDigit(text[at - 1]) || text[at - 1] is '\'' or '\u2019');

    private static bool SentenceStart(string text, int at)
    {
        int i = at - 1;
        while (i >= 0 && !char.IsLetterOrDigit(text[i]))
        {
            if (text[i] is '.' or '!' or '?') return true;
            i--;
        }
        return i < 0;
    }
}
