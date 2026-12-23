using System.Globalization;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// A paragraph's w:ind (ECMA-376 Part 1 §17.3.1.12) with its two ways to say each indent: twips (w:left / w:start, w:right / w:end,
/// w:firstLine, w:hanging) and hundredths of a character unit (w:leftChars / w:startChars, w:rightChars / w:endChars,
/// w:firstLineChars, w:hangingChars), and what an edit in twips has to write so that Word shows it.
/// <para>Measured in Word 16 (scripts/word-home-probe.ps1, scripts/word-indent-probe.ps1; tables in NOTES "Character-unit indents"):</para>
/// <list type="bullet">
/// <item>A character value other than 0 wins over the twips beside it, and an inherited one (a table style's, w:pPrDefault's, a style's, a
/// list level's) over the paragraph's own twips. 0 turns it off. A layer's character value takes the twips of the layers under it away too.</item>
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
    /// <summary>Character values (hundredths, first line signed: hanging below 0) and twips, resolved; null where no layer names one.</summary>
    private struct Layer
    {
        public int? LeftChars, RightChars, FirstChars, Left, Right, First;
    }

    /// <summary>One w:ind's attributes, read in one pass (an edit reads thousands of paragraphs).</summary>
    internal struct Attributes
    {
        private int? _start, _left, _end, _right, _firstLine, _hanging, _startChars, _leftChars, _endChars, _rightChars, _firstLineChars, _hangingChars;
        public readonly int? LeftChars => _startChars ?? _leftChars;
        public readonly int? RightChars => _endChars ?? _rightChars;
        public readonly int? FirstChars => _hangingChars is { } hanging ? -hanging : _firstLineChars;
        public readonly int? Left => _start ?? _left;
        public readonly int? Right => _end ?? _right;
        public readonly int? First => _hanging is { } hanging ? -hanging : _firstLine;

        public static Attributes Of(XElement? ind)
        {
            var read = new Attributes();
            if (ind is not null)
                foreach (XAttribute attribute in ind.Attributes())
                    if (attribute.Name.Namespace == DocxStyleCascade.W) read.Set(attribute.Name.LocalName, attribute.Value);
            return read;
        }

        public static Attributes Of(string? ind, string prefix)
        {
            var read = new Attributes();
            foreach (KeyValuePair<string, string> attribute in DocxParagraphPropertyXml.AttributesOf(ind))
                if (attribute.Key.StartsWith(prefix, StringComparison.Ordinal)) read.Set(attribute.Key.Substring(prefix.Length), attribute.Value);
            return read;
        }

        private void Set(string name, string text)
        {
            int? value = int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int number) ? number : null;
            switch (name)
            {
                case "start": _start = value; break;
                case "left": _left = value; break;
                case "end": _end = value; break;
                case "right": _right = value; break;
                case "firstLine": _firstLine = value; break;
                case "hanging": _hanging = value; break;
                case "startChars": _startChars = value; break;
                case "leftChars": _leftChars = value; break;
                case "endChars": _endChars = value; break;
                case "rightChars": _rightChars = value; break;
                case "firstLineChars": _firstLineChars = value; break;
                case "hangingChars": _hangingChars = value; break;
            }
        }
    }

    private Layer _inherited, _resolved;
    private Attributes _held;
    private int _characterUnit, _firstLineUnit;
    /// <summary>A layer under the paragraph's own names character units (whether a nearer one turns them off or not).</summary>
    private bool _leftUnits, _rightUnits, _firstUnits;

    /// <summary>Whether a w:ind names an indent in character units.</summary>
    public static bool HasUnits(XElement? ind) => Attributes.Of(ind) is var read && (IsOn(read.LeftChars) || IsOn(read.RightChars) || IsOn(read.FirstChars));

    /// <param name="held">The paragraph's own w:ind, null when it has none.</param>
    /// <param name="inherited">The w:ind of the layers under it, the furthest first.</param>
    /// <param name="elsewhere">The w:ind of the table style's parts for other cells: their units are turned off too (a row put above makes them this cell's), nothing else of them counts.</param>
    /// <param name="characterUnit">Twips of a character unit of the start and end indent, for a character value with no twips beside it.</param>
    /// <param name="firstLineUnit">The same of the first line's.</param>
    public static DocxParagraphIndents Of(string? held, string prefix, IReadOnlyList<XElement> inherited, int characterUnit, int firstLineUnit, IReadOnlyList<XElement>? elsewhere = null)
    {
        var indents = new DocxParagraphIndents { _characterUnit = characterUnit, _firstLineUnit = firstLineUnit, _held = Attributes.Of(held, prefix) };
        foreach (XElement element in inherited) Over(ref indents._inherited, indents.WithUnitsOf(element));
        if (elsewhere is not null)
            foreach (XElement element in elsewhere) indents.WithUnitsOf(element);
        indents._resolved = indents._inherited;
        Over(ref indents._resolved, indents._held);
        return indents;
    }

    private Attributes WithUnitsOf(XElement element)
    {
        Attributes layer = Attributes.Of(element);
        _leftUnits |= IsOn(layer.LeftChars);
        _rightUnits |= IsOn(layer.RightChars);
        _firstUnits |= IsOn(layer.FirstChars);
        return layer;
    }

    /// <summary>A layer over those under it: units it names without twips beside them make the twips under it (another layer's) count no more.</summary>
    private static void Over(ref Layer target, in Attributes layer)
    {
        static void One(ref int? characters, ref int? twips, int? layerCharacters, int? layerTwips)
        {
            if (IsOn(layerCharacters)) twips = null;
            characters = layerCharacters ?? characters;
            twips = layerTwips ?? twips;
        }
        if (layer.FirstChars is < 0) target.Left = null;     // beside a hanging in character units no w:left is read
        One(ref target.LeftChars, ref target.Left, layer.LeftChars, layer.Left);
        One(ref target.RightChars, ref target.Right, layer.RightChars, layer.Right);
        One(ref target.FirstChars, ref target.First, layer.FirstChars, layer.First);
    }

    private static bool IsOn(int? characters) => characters is not (null or 0);
    private bool HasCharacterHanging => _resolved.FirstChars is < 0;

    /// <summary>The start indent shown, twips: Word writes it as w:left beside the character value; with none there, worked out. Null when nothing names one.</summary>
    public int? Start => _resolved.Left ?? (IsOn(_resolved.LeftChars) || HasCharacterHanging
        ? Units(_resolved.LeftChars ?? 0, _characterUnit) + Math.Max(0, -(First ?? 0)) : null);

    private int? First => _resolved.First ?? (IsOn(_resolved.FirstChars) ? Units(_resolved.FirstChars!.Value, _firstLineUnit) : null);
    private static int Units(int characters, int unit) => (int)Math.Round(characters * unit / 100.0);

    /// <summary>Where the paragraph's first line begins, twips from the margin: where the number or bullet of a new list stands.</summary>
    public int TextStart => (Start ?? 0) + (First ?? 0);

    /// <summary>
    /// The start indent after <paramref name="steps"/> Increase (+) / Decrease (-) Indents: LibreOffice's, sw/source/core/doc/docfmt.cxx
    /// SwDoc::MoveLeftMargin with bModulus: the multiple of the default tab stop at or below it, one more or - when that is above 0 - one less. The
    /// first line keeps its distance. Word stops at the indents of the paragraphs beside it too, and moves a range by one amount.
    /// </summary>
    public int Moved(int steps, int tabStop)
    {
        int start = Start ?? 0;
        for (int i = 0; i < Math.Abs(steps); i++)
        {
            start = start / tabStop * tabStop;
            if (steps > 0) start += tabStop;
            else if (start > 0) start -= tabStop;
        }
        return start;
    }

    /// <summary>
    /// The attributes to set (null: removed) for these indents in twips. Null = left as the page shows it, which is w:left's twips; Word
    /// does not read a w:left beside w:hangingChars, so there it moves to the page's place when the hanging goes to twips.
    /// </summary>
    public Dictionary<string, string?> Changes(int? start, int? end, int? firstLine)
    {
        var changes = new Dictionary<string, string?>(StringComparer.Ordinal);
        // w:left is read only once no hanging in character units stands beside it, and a character start indent moves with the hanging
        if (start is not null && firstLine is null && HasCharacterHanging) firstLine = First;
        else if (start is null && firstLine is not null && (IsOn(_resolved.LeftChars) ? First < 0 || firstLine < 0 : HasCharacterHanging && _resolved.Left is null)) start = Start;
        if (start is { } left)
        {
            (changes["start"], changes["left"]) = (null, Number(left));
            TurnOff(changes, "startChars", "leftChars", _leftUnits || _held.LeftChars == 0);
        }
        if (end is { } right)
        {
            (changes["end"], changes["right"]) = (null, Number(right));
            TurnOff(changes, "endChars", "rightChars", _rightUnits || _held.RightChars == 0);
        }
        if (firstLine is { } first)
        {
            changes["firstLine"] = first >= 0 ? Number(first) : null;
            changes["hanging"] = first < 0 ? Number(-first) : null;
            // either name turns off both (measured); LibreOffice takes the one of the new value's sign
            if (first < 0) TurnOff(changes, "firstLineChars", "hangingChars", _firstUnits || _held.FirstChars == 0);
            else TurnOff(changes, "hangingChars", "firstLineChars", _firstUnits || _held.FirstChars == 0);
        }
        return changes;
    }

    /// <summary>
    /// What a new list or level changes of the paragraph's own w:ind. The Bullets / Numbering button (<paramref name="resets"/>) takes it away, the end
    /// indent with it (LibreOffice sw/source/core/doc/docnum.cxx SwDoc::SetNumRule, SetNumRuleMode::ResetIndentAttrs: RES_MARGIN_FIRSTLINE,
    /// RES_MARGIN_TEXTLEFT, RES_MARGIN_RIGHT), so that the level's shows; a pick from a library and a level change (SwDoc::NumUpDown) leave it. What
    /// Word needs to show the same: an indent of its own that stays is in twips with the units under it turned off (Word adds the level's hanging to a start indent in
    /// character units); where it names none, the units of the styles, which would win over the level's twips, are turned off.
    /// </summary>
    /// <param name="styles">The w:ind of the layers under the list's, a table style's other parts too.</param>
    /// <param name="level">The w:ind of the level the paragraph gets.</param>
    public Dictionary<string, string?> ListOnChanges(IEnumerable<XElement> styles, XElement? level, bool resets)
    {
        Attributes own = resets ? default : _held, ofLevel = Attributes.Of(level);
        var under = new DocxParagraphIndents();
        foreach (XElement style in styles) under.WithUnitsOf(style);
        Dictionary<string, string?> changes = IsOn(own.LeftChars) ? Changes(Start, null, null) : new(StringComparer.Ordinal);
        if (resets) foreach (string name in Names) changes[name] = null;
        if (NeedsZero(under._leftUnits, own.Left, own.LeftChars, ofLevel.LeftChars)) changes["leftChars"] = "0";
        if (!IsOn(own.FirstChars) && NeedsZero(under._firstUnits, own.First, own.FirstChars, ofLevel.FirstChars)) changes["hangingChars"] = "0";
        return changes;

        static bool NeedsZero(bool isUnder, int? twips, int? characters, int? ofLevel) => characters != 0
            && (twips is not null || IsOn(characters) ? isUnder || IsOn(ofLevel) : isUnder && ofLevel is null);
    }
    private static readonly string[] Names = ["left", "start", "right", "end", "firstLine", "hanging", "leftChars", "startChars", "rightChars", "endChars", "firstLineChars", "hangingChars"];

    /// <summary>Character units gone: turned off with a 0 when a layer under the paragraph has some, or when it held a 0 already.</summary>
    private static void TurnOff(Dictionary<string, string?> changes, string other, string name, bool needsZero)
    {
        changes[other] = null;
        changes[name] = needsZero ? "0" : null;
    }

    private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);
}
