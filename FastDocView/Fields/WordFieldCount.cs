using System.Globalization;

namespace FastDocView.Fields;

/// <summary>
/// What one counted field (SEQ, AUTONUM, LISTNUM) or one heading does to the counters (<see cref="WordFieldSequenceCounters"/>): all an index
/// keeps of it. Equal ones are one object (a scan interns them): ten thousand captions of one label are one.
/// </summary>
public sealed record WordFieldCount
{
    public enum CountKind { Heading, Sequence, AutoNumber, ListNumber }

    public CountKind Kind { get; init; }
    /// <summary>A SEQ's identifier, as written.</summary>
    public string Name { get; init; } = "";
    /// <summary>The heading's level, LISTNUM's level, or the heading level that starts a SEQ over (\s; null: none).</summary>
    public int? Level { get; init; }
    /// <summary>The number set (SEQ \r, LISTNUM \s); null: the next one.</summary>
    public int? Value { get; init; }
    /// <summary>SEQ \c: the number before again.</summary>
    public bool Repeats { get; init; }
    /// <summary>SEQ \h: counted, its number not shown.</summary>
    public bool IsHidden { get; init; }

    public static WordFieldCount OfHeading(int level) => new() { Kind = CountKind.Heading, Level = level };

    /// <summary>What a field does to the counters; null: it does not count.</summary>
    public static WordFieldCount? Of(WordFieldInstruction instruction)
    {
        switch (instruction.Name)
        {
            case "SEQ":
                // Word 16 (word-automation-probe run 51444830166, case counters): SEQ with a bookmark after its name does not count, one with no name is an error
                if (instruction.Arguments.Count != 1) return null;
                int? set = NumberOf(instruction, "\\r");
                return new()
                {
                    Kind = CountKind.Sequence, Name = instruction.Arguments[0], Level = NumberOf(instruction, "\\s"),
                    Value = set, Repeats = set is null && instruction.Has("\\c"), IsHidden = instruction.Has("\\h"),
                };
            case "AUTONUM": case "AUTONUMLGL": case "AUTONUMOUT": return new() { Kind = CountKind.AutoNumber };
            case "LISTNUM": return new() { Kind = CountKind.ListNumber, Level = Math.Max(1, Math.Min(9, NumberOf(instruction, "\\l") ?? 1)), Value = NumberOf(instruction, "\\s") };
            default: return null;
        }
    }

    private static int? NumberOf(WordFieldInstruction instruction, string name)
        => instruction.SwitchArgument(name) is { Length: > 0 } text && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int number) ? number : null;

    /// <summary>For the index file: the kind's letter, then name, level, value (r: \c), h (\h), apart by U+0003.</summary>
    public string Serialize()
        => string.Join("\u0003", "HSAL"[(int)Kind] + Name, Level?.ToString(CultureInfo.InvariantCulture) ?? "", Repeats ? "r" : Value?.ToString(CultureInfo.InvariantCulture) ?? "", IsHidden ? "h" : "");

    public static WordFieldCount Parse(string text)
    {
        string[] parts = text.Split('\u0003');
        int kind = text.Length > 0 ? "HSAL".IndexOf(text[0]) : -1;
        if (kind < 0 || parts.Length != 4) throw new InvalidDataException("Word index: a counter record could not be read.");
        static int? Number(string part) => part.Length == 0 || part == "r" ? null : int.Parse(part, NumberStyles.Integer, CultureInfo.InvariantCulture);
        return new() { Kind = (CountKind)kind, Name = parts[0].Substring(1), Level = Number(parts[1]), Value = Number(parts[2]), Repeats = parts[2] == "r", IsHidden = parts[3] == "h" };
    }
}
