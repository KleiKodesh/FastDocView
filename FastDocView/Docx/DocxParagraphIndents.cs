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

    /// <summary>Where the paragraph's text begins, twips from the margin: what a list's number or bullet stands at when it is put on.</summary>
    public int TextStart => (Start ?? 0) + (First ?? 0);
    /// <summary>The place Increase / Decrease Indent moves: the first line's when it hangs, else the start indent.</summary>
    public int Position => (Start ?? 0) + Math.Min(0, First ?? 0);
    /// <summary>The places Increase / Decrease Indent of a paragraph beside this one stops at.</summary>
    public int[] Stops => [Start ?? 0, TextStart];

    /// <summary>
    /// How far one Increase (+) / Decrease (-) Indent moves a paragraph at <paramref name="position"/>, twips: to the next / previous
    /// multiple of the default tab stop, or to a nearer place of the paragraph just before or after it; a decrease never passes 0
    /// (Word, measured: COM Indent / Outdent, the IncreaseIndent / DecreaseIndent commands and the ribbon's buttons agree).
    /// LibreOffice: sw/source/core/doc/docfmt.cxx SwDoc::MoveLeftMargin, multiples of the default tab stop too; the paragraphs around are Word's.
    /// </summary>
    public static int Step(int position, bool increase, int tabStop, IEnumerable<int> stops)
    {
        int target;
        if (increase)
        {
            int place = Math.Max(0, position);
            target = (place / tabStop + 1) * tabStop;
            foreach (int stop in stops) if (stop > place) target = Math.Min(target, stop);
            return target - position;
        }
        target = Math.Max(0, ((int)Math.Ceiling(position / (double)tabStop) - 1) * tabStop);
        foreach (int stop in stops) if (stop < position) target = Math.Max(target, stop);
        return target - position;
    }

    /// <summary>The start indent after a move of <paramref name="by"/> twips (<see cref="Step"/> of the range's first paragraph): a decrease stops at the margin.</summary>
    public int Moved(int by, bool increase) => (Start ?? 0) + (increase ? by : Math.Max(by, -Position));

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
    /// A list put on a plain paragraph: its number or bullet stands where the text began, the text the level's hanging after it, and the
    /// level's own indent shows when the text began at the margin (Word: ListFormat.ApplyNumberDefault, and the Numbering button when it
    /// joins a list. LibreOffice drops the indents instead, the right one too: sw/source/core/doc/docnum.cxx SwDoc::SetNumRule, ResetIndentAttrs).
    /// What <see cref="ListOffChanges"/> needs to find the text's place again is written, unless the styles alone begin the text there: the
    /// level's own w:left when the number happens to land on the level's place, the level's w:hanging for a text at the margin.
    /// </summary>
    /// <param name="level">The w:ind of the level the paragraph gets, over the style's (the inherited).</param>
    /// <param name="listStyle">The w:ind of the layers of the style the item gets with the list: only their units count, which are turned
    /// off (an East Asian Word's List Paragraph has w:firstLineChars="200"). The style goes with the list again, so the text's place is told by the one it has now.</param>
    public Dictionary<string, string?> ListOnChanges(XElement? level, IReadOnlyList<XElement> listStyle)
    {
        var under = new DocxParagraphIndents();
        foreach (XElement style in listStyle) under.WithUnitsOf(style);
        Attributes ofLevel = Attributes.Of(level);
        var changes = new Dictionary<string, string?>(StringComparer.Ordinal) { ["left"] = null, ["start"] = null, ["firstLine"] = null, ["hanging"] = null };
        int hanging = -(ofLevel.First ?? 0), left = TextStart + hanging;
        var styles = new DocxParagraphIndents { _resolved = _inherited, _characterUnit = _characterUnit, _firstLineUnit = _firstLineUnit };
        bool isOfStyles = TextStart == styles.TextStart;
        bool isOfLevel = TextStart == 0 || (isOfStyles && left == ofLevel.Left && !IsOn(ofLevel.LeftChars));
        if (!isOfLevel) changes["left"] = Number(left);
        else if (!isOfStyles) Marker(changes, ofLevel);
        TurnOff(changes, "startChars", "leftChars", isOfLevel ? ofLevel.LeftChars is null && (_leftUnits || under._leftUnits || _held.LeftChars == 0) : _leftUnits || _held.LeftChars == 0 || IsOn(ofLevel.LeftChars));
        TurnOff(changes, "firstLineChars", "hangingChars", ofLevel.FirstChars is null && (_firstUnits || under._firstUnits || _held.FirstChars == 0));
        return changes;
    }

    /// <summary>
    /// A list taken off an item with an indent of its own: the text begins where the number stood (Word's Numbering button; the way back
    /// from <see cref="ListOnChanges"/>). An item at its level's indent has nothing to take off: null; one that names only the level's own
    /// w:hanging began at the margin.
    /// </summary>
    /// <param name="styles">The w:ind of the layers that stay under the paragraph.</param>
    /// <param name="level">The w:ind of the item's level.</param>
    public Dictionary<string, string?>? ListOffChanges(IReadOnlyList<XElement> styles, XElement? level)
    {
        var under = new DocxParagraphIndents();
        foreach (XElement style in styles) under.WithUnitsOf(style);
        Dictionary<string, string?> changes;
        if (_held.Left is null && _held.First is null && !IsOn(_held.LeftChars) && !IsOn(_held.FirstChars))
        {
            if (_held.LeftChars is null && _held.FirstChars is null) return null;
            changes = new Dictionary<string, string?>(StringComparer.Ordinal);
        }
        else
        {
            Attributes ofLevel = Attributes.Of(level);
            bool isAtMargin = IsAtMargin(ofLevel);
            DocxParagraphIndents left = Of(null, "", styles, _characterUnit, _firstLineUnit);
            left._held = _held;
            changes = left.Changes(isAtMargin ? 0 : TextStart, null, 0);
            if (left.First is null or 0) changes["firstLine"] = null;
        }
        // units turned off over the list's own style, with none under them any more
        if (!under._leftUnits) (changes["startChars"], changes["leftChars"]) = (null, null);
        if (!under._firstUnits) (changes["firstLineChars"], changes["hangingChars"]) = (null, null);
        return changes;
    }

    /// <summary>
    /// An item that changes its level: its own start and first line indents go and the new level's show (Word: left=2000 at level 1 is 2160
    /// at level 2; LibreOffice keeps them, sw/source/core/doc/docnum.cxx SwDoc::NumUpDown sets the level alone). The text a list put on at
    /// the margin still names its level's w:hanging, now the new one's, for <see cref="ListOffChanges"/>. Null: it has none of its own.
    /// </summary>
    /// <param name="styles">The w:ind of the layers under the list's, a table style's other parts too: their units stay turned off.</param>
    public Dictionary<string, string?>? LevelChanges(IEnumerable<XElement> styles, XElement? from, XElement? to)
    {
        if (_held.Left is null && _held.First is null && _held.LeftChars is null && _held.FirstChars is null) return null;
        Attributes ofLevel = Attributes.Of(to);
        var under = new DocxParagraphIndents();
        foreach (XElement style in styles) under.WithUnitsOf(style);
        var changes = new Dictionary<string, string?>(StringComparer.Ordinal) { ["left"] = null, ["start"] = null, ["firstLine"] = null, ["hanging"] = null };
        if (IsAtMargin(Attributes.Of(from))) Marker(changes, ofLevel);
        TurnOff(changes, "startChars", "leftChars", ofLevel.LeftChars is null && under._leftUnits);
        TurnOff(changes, "firstLineChars", "hangingChars", ofLevel.FirstChars is null && under._firstUnits);
        return changes;
    }

    /// <summary>What <see cref="ListOnChanges"/> leaves on an item whose text began at the margin: the level's own first line, nothing else.</summary>
    private static void Marker(Dictionary<string, string?> changes, in Attributes level)
    {
        int first = level.First ?? 0;
        changes[first < 0 ? "hanging" : "firstLine"] = Number(Math.Abs(first));
    }

    private bool IsAtMargin(in Attributes level) =>
        _held.Left is null && !IsOn(_held.LeftChars) && !IsOn(_held.FirstChars) && _held.First is { } first && first == (level.First ?? 0) && Start == level.Left;

    /// <summary>Character units gone: turned off with a 0 when a layer under the paragraph has some, or when it held a 0 already.</summary>
    private static void TurnOff(Dictionary<string, string?> changes, string other, string name, bool needsZero)
    {
        changes[other] = null;
        changes[name] = needsZero ? "0" : null;
    }

    private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);
}
