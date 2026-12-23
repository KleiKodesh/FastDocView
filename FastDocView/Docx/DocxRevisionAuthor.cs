using System.Globalization;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Who makes a comment or a tracked change, as the docx names them. The host gives the name and initials (its one setting for both); the library
/// never takes them from the system. Without a name <see cref="UnknownName"/> is written, as LibreOffice does (sw/source/uibase/app/swmodul1.cxx
/// SwModule::GetRedlineAuthor); the host sets it in its own language.
/// </summary>
public sealed record DocxRevisionAuthor
{
    /// <summary>The author written when no name is given.</summary>
    public static string UnknownName { get; set; } = "Unknown Author";

    public DocxRevisionAuthor(string? name, string? initials)
    {
        Name = Clean(name) is { Length: > 0 } given ? given : UnknownName;
        Initials = Clean(initials);
    }

    public string Name { get; }

    /// <summary>Empty when none are given: Word writes w:initials="" then.</summary>
    public string Initials { get; }

    /// <summary>
    /// A w:date as Word writes it, on comments and tracked changes: the local clock's time with a "Z" after it, the seconds 00 (measured in
    /// Word: word-comments-probe.ps1, run 51419015314; the time in UTC is in commentsExtensible.xml, <see cref="UtcDate"/>).
    /// </summary>
    public static string LocalDate(DateTimeOffset at) => Minute(at.DateTime);

    /// <summary>A w16cex:dateUtc as Word writes it: the same moment in UTC, the seconds 00.</summary>
    public static string UtcDate(DateTimeOffset at) => Minute(at.UtcDateTime);

    private static string Minute(DateTime time) => time.ToString("yyyy-MM-dd'T'HH:mm':00Z'", CultureInfo.InvariantCulture);

    /// <summary>The author's entry in people.xml as Word writes it for a name without an account.</summary>
    public string PersonXml(string prefix = "w15:")
    {
        string name = DocxEditXmlText.EscapeAttribute(Name);
        return $"<{prefix}person {prefix}author=\"{name}\"><{prefix}presenceInfo {prefix}providerId=\"None\" {prefix}userId=\"{name}\"/></{prefix}person>";
    }

    /// <summary>The text on one line, without what XML cannot hold.</summary>
    private static string Clean(string? text)
    {
        if (text is null) return "";
        var clean = new StringBuilder(text.Length);
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) clean.Append(c).Append(text[++i]);
            else if (char.IsSurrogate(c) || c is '\uFFFE' or '\uFFFF') continue;
            else clean.Append(char.IsControl(c) ? ' ' : c);
        }
        return clean.ToString().Trim();
    }
}
