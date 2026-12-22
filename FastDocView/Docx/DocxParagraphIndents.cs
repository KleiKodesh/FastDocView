using System.Globalization;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// A paragraph's w:ind (ECMA-376 Part 1 §17.3.1.12) with its two ways to say each indent: twips (w:left / w:start, w:right / w:end,
/// w:firstLine, w:hanging) and hundredths of a character unit (w:leftChars / w:startChars, w:rightChars / w:endChars,
/// w:firstLineChars, w:hangingChars), and what an edit in twips has to write so that Word shows it.
/// <para>Measured in Word 16.0.17932 (scripts/word-home-probe.ps1; table in NOTES "Character-unit indents"):</para>
/// <list type="bullet">
/// <item>A character value other than 0 wins over the twips beside it, and an inherited one (a style's, a list level's) over the
/// paragraph's own twips. 0 turns it off. Word's Increase Indent removes the paragraph's own and writes w:leftChars="0" over a style's.</item>
/// <item>The start indent in character units does not count the hanging part (in either unit), w:left does; and beside w:hangingChars the
/// w:left is not read at all, w:leftChars 0 or not.</item>
/// </list>
/// LibreOffice does the same on export: sw/source/filter/ww8/docxattributeoutput.cxx FormatTextLeftMargin, FormatRightMargin and
/// FormatFirstLineIndent write leftChars / rightChars / firstLineChars or hangingChars = 0 beside the twips when the style's indent is
/// in character units; on import sw/source/writerfilter/dmapper/DomainMapper.cxx lcl_attribute (LN_CT_Ind_*) and DomainMapper_Impl.cxx
/// finishParagraph (tdf#83844, tdf#167721: hangingChars makes w:left count as zero). Difference: LibreOffice adds the hanging part only
/// when it is in character units; Word adds one in twips too, so a start indent that would mix the units goes to twips here.
/// </summary>
internal sealed class DocxParagraphIndents
{
    private static readonly string[] LeftNames = ["start", "left"], RightNames = ["end", "right"];

    /// <summary>Character values (hundredths, first line signed: hanging below 0) and twips, resolved; null where no layer names one.</summary>
    private struct Layer
    {
        public int? LeftChars, RightChars, FirstChars, Left, First;
    }

    private Layer _inherited, _resolved;
    private int _characterUnit;

    /// <param name="held">The paragraph's own w:ind, null when it has none.</param>
    /// <param name="inherited">The w:ind of the layers under it, the furthest first.</param>
    /// <param name="characterUnit">Twips of a character unit, for a character value with no twips beside it.</param>
    public static DocxParagraphIndents Of(string? held, string prefix, IReadOnlyList<XElement> inherited, int characterUnit)
    {
        var indents = new DocxParagraphIndents { _characterUnit = characterUnit };
        foreach (XElement layer in inherited)
            Over(ref indents._inherited, name => (string?)layer.Attribute(DocxStyleCascade.W + name));
        indents._resolved = indents._inherited;
        if (held is not null) Over(ref indents._resolved, name => DocxParagraphPropertyXml.Attribute(held, prefix + name));
        return indents;
    }

    private static void Over(ref Layer target, Func<string, string?> attribute)
    {
        int? Number(string name) => int.TryParse(attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
        int? Either(string[] names, string suffix) { int? first = Number(names[0] + suffix), second = Number(names[1] + suffix); return first ?? second; }
        int? hangingChars = Number("hangingChars"), firstChars = Number("firstLineChars"), hanging = Number("hanging"), first = Number("firstLine");
        target.LeftChars = Either(LeftNames, "Chars") ?? target.LeftChars;
        target.RightChars = Either(RightNames, "Chars") ?? target.RightChars;
        target.FirstChars = (hangingChars is { } chars ? -chars : firstChars) ?? target.FirstChars;
        target.Left = Either(LeftNames, "") ?? target.Left;
        target.First = (hanging is { } twips ? -twips : first) ?? target.First;
    }

    private static bool IsOn(int? characters) => characters is not (null or 0);
    private bool HasCharacterHanging => _resolved.FirstChars is < 0;

    /// <summary>The start indent shown, twips: Word writes it as w:left beside the character value; with none there, worked out. Null when nothing names one.</summary>
    public int? Start => _resolved.Left ?? (IsOn(_resolved.LeftChars) || HasCharacterHanging
        ? Units(_resolved.LeftChars ?? 0) + Math.Max(0, -(First ?? 0)) : null);

    private int? First => _resolved.First ?? (IsOn(_resolved.FirstChars) ? Units(_resolved.FirstChars!.Value) : null);
    private int Units(int characters) => (int)Math.Round(characters * _characterUnit / 100.0);

    /// <summary>The attributes to set (null: removed) for these indents in twips; null = left as it is, on the page and in Word.</summary>
    public Dictionary<string, string?> Changes(int? start, int? end, int? firstLine)
    {
        var changes = new Dictionary<string, string?>(StringComparer.Ordinal);
        // w:left is read only once no hanging in character units stands beside it, and a character start indent moves with the hanging
        if (start is not null && firstLine is null && HasCharacterHanging) firstLine = First;
        else if (start is null && firstLine is not null && (IsOn(_resolved.LeftChars) ? First < 0 || firstLine < 0 : HasCharacterHanging && _resolved.Left is null)) start = Start;
        if (start is { } left)
        {
            (changes["start"], changes["left"]) = (null, Number(left));
            TurnOff(changes, "startChars", "leftChars", _inherited.LeftChars);
        }
        if (end is { } right)
        {
            (changes["end"], changes["right"]) = (null, Number(right));
            TurnOff(changes, "endChars", "rightChars", _inherited.RightChars);
        }
        if (firstLine is { } first)
        {
            changes["firstLine"] = first >= 0 ? Number(first) : null;
            changes["hanging"] = first < 0 ? Number(-first) : null;
            // either name turns off both (measured); LibreOffice takes the one of the new value's sign
            if (first < 0) TurnOff(changes, "firstLineChars", "hangingChars", _inherited.FirstChars);
            else TurnOff(changes, "hangingChars", "firstLineChars", _inherited.FirstChars);
        }
        return changes;
    }

    /// <summary>The attributes a list item loses, so that its level's own indent (<paramref name="level"/>) shows over the style's (the inherited).</summary>
    public Dictionary<string, string?> ListChanges(XElement? level)
    {
        Layer ofLevel = default;
        if (level is not null) Over(ref ofLevel, name => (string?)level.Attribute(DocxStyleCascade.W + name));
        var changes = new Dictionary<string, string?>(StringComparer.Ordinal) { ["left"] = null, ["start"] = null, ["firstLine"] = null, ["hanging"] = null };
        TurnOff(changes, "startChars", "leftChars", ofLevel.LeftChars is null ? _inherited.LeftChars : null);
        TurnOff(changes, "firstLineChars", "hangingChars", ofLevel.FirstChars is null ? _inherited.FirstChars : null);
        return changes;
    }

    private static void TurnOff(Dictionary<string, string?> changes, string other, string name, int? inherited)
    {
        changes[other] = null;
        changes[name] = IsOn(inherited) ? "0" : null;
    }

    private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);
}
