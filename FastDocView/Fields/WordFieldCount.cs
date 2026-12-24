using System.Globalization;

namespace FastDocView.Fields;

/// <summary>
/// What one counted field (SEQ, AUTONUM, LISTNUM) or one heading does to the counters (<see cref="WordFieldSequenceCounters"/>): all an index
/// keeps of it. A field that shows a bookmark's text (REF) or a counter at a bookmark (SEQ with a second argument) is here too, in its place among
/// them: it moves no counter, but shows a caption's number. Equal ones are one object (a scan interns them): ten thousand captions of one label are one.
/// </summary>
public sealed record WordFieldCount
{
    public enum CountKind { Heading, Sequence, AutoNumber, ListNumber, Reference, SequenceAt }

    public CountKind Kind { get; init; }
    /// <summary>A SEQ's identifier, as written; the bookmark a REF shows.</summary>
    public string Name { get; init; } = "";
    /// <summary>The heading's level, LISTNUM's level, or a SEQ's \s: it starts over when a heading of that level or a higher one came since the last SEQ of its name (null: never).</summary>
    public int? Level { get; init; }
    /// <summary>The number set (SEQ \r, LISTNUM \s); null: the next one.</summary>
    public int? Value { get; init; }
    /// <summary>SEQ \c: the number before again.</summary>
    public bool Repeats { get; init; }
    /// <summary>SEQ \h without a format of its own: counted, its number not shown.</summary>
    public bool IsHidden { get; init; }

    public static WordFieldCount OfHeading(int level) => new() { Kind = CountKind.Heading, Level = level };

    /// <summary>The field shows a number of its own.</summary>
    public bool ShowsNumber => Kind is not (CountKind.Heading or CountKind.Reference or CountKind.SequenceAt) && !IsHidden;

    /// <summary>What a field does to the counters, or the bookmark it shows; null: neither.</summary>
    public static WordFieldCount? Of(WordFieldInstruction instruction)
    {
        switch (instruction.Name)
        {
            case "SEQ":
                // no name, no counter: Word 16 shows "Error! No sequence specified." (word-automation-probe run 51444830166, case counters)
                if (instruction.Arguments.Count == 0) return null;
                // a bookmark after the name: the counter's number there, itself not counted (run 51491980241, case counter-at-bookmark)
                if (instruction.Arguments.Count > 1) return new() { Kind = CountKind.SequenceAt, Name = instruction.Arguments[0] };
                int? set = NumberOf(instruction, "\\r"), level = NumberOf(instruction, "\\s");
                return new()
                {
                    Kind = CountKind.Sequence, Name = instruction.Arguments[0], Level = level,
                    // \c beside \s says nothing (case seq-level-of-one-field)
                    Value = set, Repeats = set is null && level is null && instruction.Has("\\c"), IsHidden = HidesNumber(instruction),
                };
            case "AUTONUM": case "AUTONUMLGL": case "AUTONUMOUT": return new() { Kind = CountKind.AutoNumber };
            case "LISTNUM": return new() { Kind = CountKind.ListNumber, Level = Math.Max(1, Math.Min(9, NumberOf(instruction, "\\l") ?? 1)), Value = NumberOf(instruction, "\\s") };
            // \n \r \w: the paragraph's list number, \p: where it is; no text
            case "REF" when instruction.Arguments.Count > 0 && !instruction.Has("\\n") && !instruction.Has("\\r") && !instruction.Has("\\w") && !instruction.Has("\\p"):
                return new() { Kind = CountKind.Reference, Name = instruction.Arguments[0] };
            // { bookmark } is REF bookmark (17.16.5.47)
            case { Length: > 0 } name when name != WordFieldInstruction.NoTypeName && instruction.Arguments.Count == 0 && !WordFieldEvaluator.IsFieldKeyword(name):
                return new() { Kind = CountKind.Reference, Name = instruction.Code.Trim().Split(' ')[0] };
            default: return null;
        }
    }

    /// <summary>
    /// SEQ \h: hidden, but shown again with a \* format; MERGEFORMAT and CHARFORMAT are none (Word 16, word-automation-probe run 51491980241,
    /// case seq-hidden: \* ARABIC and \* hebrew1 show the number, beside \r 20 too).
    /// </summary>
    public static bool HidesNumber(WordFieldInstruction instruction)
        => instruction.Has("\\h") && !instruction.Switches.Any(s => s.Name == "\\*" && s.Argument is { Length: > 0 } format
               && !format.Equals("MERGEFORMAT", StringComparison.OrdinalIgnoreCase) && !format.Equals("CHARFORMAT", StringComparison.OrdinalIgnoreCase));

    private static int? NumberOf(WordFieldInstruction instruction, string name)
        => instruction.SwitchArgument(name) is { Length: > 0 } text && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int number) ? number : null;

    private const string Letters = "HSALRB";

    /// <summary>For the index file: the kind's letter, then name, level, value (r: \c), h (\h), apart by U+0003.</summary>
    public string Serialize()
        => string.Join("\u0003", Letters[(int)Kind] + Name, Level?.ToString(CultureInfo.InvariantCulture) ?? "", Repeats ? "r" : Value?.ToString(CultureInfo.InvariantCulture) ?? "", IsHidden ? "h" : "");

    /// <summary>A record as <see cref="Serialize"/> writes it; anything else: <see cref="InvalidDataException"/> (a damaged index is made again).</summary>
    public static WordFieldCount Parse(string text)
    {
        string[] parts = text.Split('\u0003');
        int kind = text.Length > 0 ? Letters.IndexOf(text[0]) : -1;
        static bool IsNumber(string part, out int? number)
        {
            number = int.TryParse(part, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int value) ? value : null;
            return number is not null || part.Length == 0;
        }
        if (kind >= 0 && parts.Length == 4 && IsNumber(parts[1], out int? level) && IsNumber(parts[2] == "r" ? "" : parts[2], out int? set)
            // a heading and a LISTNUM always have their level
            && (level is not null || (CountKind)kind is not (CountKind.Heading or CountKind.ListNumber)))
            return new() { Kind = (CountKind)kind, Name = parts[0].Substring(1), Level = level, Value = set, Repeats = parts[2] == "r", IsHidden = parts[3] == "h" };
        throw new InvalidDataException("Word index: a counter record could not be read.");
    }
}
