using System.Globalization;

namespace FastDocView.Docx;

/// <summary>
/// What a character format or a clearing given at a caret goes over in LibreOffice: the link the caret is in, else the word it is inside (not at an end of), else nothing
/// (sw/source/core/doc/docfmt.cxx SwDoc::ResetAttrs, DocumentContentOperationsManager.cxx lcl_InsAttr). Its words are ICU's default ones (WordType::ANY_WORD:
/// i18npool/source/breakiterator/breakiterator_unicode.cxx getWordBoundary), Unicode's UAX #29: an abbreviation with a quote between Hebrew letters is one.
/// </summary>
internal static class DocxWordAt
{
    /// <summary>The range of the paragraph's text a format at <paramref name="offset"/> takes; empty, at the offset, for none.</summary>
    public static (int From, int To) Of(string paragraphXml, int offset)
    {
        DocxNoteFields.TakenFrom(ref paragraphXml);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].Kind == DocxEditXmlTagKind.Empty) return (offset, offset);
        List<DocxRunEditor.RunRead> runs = DocxRunEditor.ReadAllRuns(paragraphXml, tags);
        List<(int start, int end, string text)> own = runs.Where(run => !run.IsNested).Select(run => (run.Start, run.End, run.Text)).ToList();
        foreach (DocxLinks.Link link in DocxLinks.Of(paragraphXml, own))
            if (link.TextStart <= offset && offset < link.TextEnd) return (link.TextStart, link.TextEnd);

        // a mark or a picture is a character of no word; what stands in a tracked change or a control is not in this text, the word ends there too
        var breaks = new HashSet<int>();
        int position = 0;
        foreach (DocxRunEditor.RunRead run in runs)
            if (!run.IsNested && !run.IsMark) position += run.Text.Length;
            else if (run.IsMark && paragraphXml.IndexOf("softHyphen", run.Start, run.End - run.Start, StringComparison.Ordinal) < 0 || run.Text.Length > 0) breaks.Add(position);
        string text = string.Concat(own.Select(run => run.text));
        bool IsInside(int at) => at > 0 && at < text.Length && !breaks.Contains(at) && !IsBoundary(text, at);
        if (!IsInside(offset)) return (offset, offset);
        int from = offset, to = offset;
        while (IsInside(from)) from--;
        while (IsInside(to)) to++;
        return (from, to);
    }

    private enum Kind : byte { Other, Letter, Hebrew, Number, Connector, Extend, MidLetter, MidNumber, MidBoth, DoubleQuote }

    private static Kind KindAt(string text, int at)
    {
        char c = text[at];
        switch (c)
        {
            case '"': return Kind.DoubleQuote;
            case '\'' or '.' or '\u2018' or '\u2019' or '\u2024' or '\uFE52' or '\uFF07' or '\uFF0E': return Kind.MidBoth;
            case ':' or '\u00B7' or '\u0387' or '\u055F' or '\u05F4' or '\u2027' or '\uFE13' or '\uFE55' or '\uFF1A': return Kind.MidLetter;
            case ',' or ';' or '\u037E' or '\u0589' or '\u060C' or '\u060D' or '\u066C' or '\u07F8' or '\u2044': return Kind.MidNumber;
            case '\u05F3': return Kind.Letter;      // geresh
            case '\u200B': return Kind.Other;
        }
        switch (char.IsLowSurrogate(c) && at > 0 ? CharUnicodeInfo.GetUnicodeCategory(text, at - 1) : CharUnicodeInfo.GetUnicodeCategory(text, at))
        {
            case UnicodeCategory.OtherLetter when c is >= '\u05D0' and <= '\u05F2' or >= '\uFB1D' and <= '\uFB4F': return Kind.Hebrew;
            // ideographs, Hiragana and the scripts without spaces are words of their own in the rules alone
            case UnicodeCategory.OtherLetter when c is >= '\u0E00' and <= '\u0EFF' or >= '\u1000' and <= '\u109F' or >= '\u1780' and <= '\u17FF' or >= '\u2E80' and <= '\uA4CF' or >= '\uF900' and <= '\uFAFF': return Kind.Other;
            case UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter or UnicodeCategory.ModifierLetter or UnicodeCategory.OtherLetter or UnicodeCategory.LetterNumber: return Kind.Letter;
            case UnicodeCategory.DecimalDigitNumber: return Kind.Number;
            case UnicodeCategory.ConnectorPunctuation: return Kind.Connector;
            case UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.Format: return Kind.Extend;
            default: return Kind.Other;
        }
    }

    /// <summary>Whether a word ends at a place inside the text (UAX #29 WB4-WB13b; spaces and signs stand alone).</summary>
    private static bool IsBoundary(string text, int at)
    {
        if (char.IsHighSurrogate(text[at - 1]) && char.IsLowSurrogate(text[at])) return false;
        Kind after = KindAt(text, at);
        if (after == Kind.Extend) return text[at - 1] is '\n' or '\r';
        // marks and format characters belong to what is before them
        (Kind kind, int start) Before(int end)
        {
            int i = end - 1;
            while (i >= 0 && KindAt(text, i) == Kind.Extend) i--;
            if (i > 0 && char.IsLowSurrogate(text[i]) && char.IsHighSurrogate(text[i - 1])) i--;
            return i < 0 ? (Kind.Other, 0) : (KindAt(text, i), i);
        }
        Kind After(int start)
        {
            int i = start + (char.IsHighSurrogate(text[start]) ? 2 : 1);
            while (i < text.Length && KindAt(text, i) == Kind.Extend) i++;
            return i < text.Length ? KindAt(text, i) : Kind.Other;
        }
        static bool IsLetter(Kind kind) => kind is Kind.Letter or Kind.Hebrew;
        static bool IsWord(Kind kind) => IsLetter(kind) || kind is Kind.Number or Kind.Connector;
        (Kind before, int beforeAt) = Before(at);
        if (IsWord(before) && IsWord(after)) return false;
        if (before == Kind.Hebrew && after == Kind.MidBoth && text[at] == '\'') return false;
        if (IsLetter(before) && after is Kind.MidLetter or Kind.MidBoth && IsLetter(After(at))) return false;
        if (before == Kind.Hebrew && after == Kind.DoubleQuote && After(at) == Kind.Hebrew) return false;
        if (before == Kind.Number && after is Kind.MidNumber or Kind.MidBoth && After(at) == Kind.Number) return false;
        if (before is Kind.MidLetter or Kind.MidBoth or Kind.MidNumber or Kind.DoubleQuote)
        {
            Kind first = Before(beforeAt).kind;
            if (before is Kind.MidLetter or Kind.MidBoth && IsLetter(first) && IsLetter(after)) return false;
            if (before == Kind.DoubleQuote && first == Kind.Hebrew && after == Kind.Hebrew) return false;
            if (before is Kind.MidNumber or Kind.MidBoth && first == Kind.Number && after == Kind.Number) return false;
        }
        return true;
    }
}
