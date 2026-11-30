using System.Text;

namespace FastDocView.Markup;

/// <summary>One [FileN] section of a Torat Emet interleave file: a source book and how its text is framed.</summary>
public sealed record ToratEmetInterleaveSource(
    int Number, string Title, string FileName, string Prefix, string Suffix, int Zoom, int SmallFactor, bool IsProtected, int Reshape);

/// <summary>
/// A Torat Emet interleave file ("combined view", MixedDisplay): line 1 the option line, a <c>$</c> title, then an INI body naming the
/// source books that are read verse by verse as one stream. Format (all 93 files of the Books folder, read 2026-11-29):
/// <c>[General]</c> FilesNumber, CommonPrefix, CommonSuffix, CommonMiddle; <c>[FileN]</c> Title, FileName (same folder), Prefix, Suffix
/// (HTML, a single quote doubled inside the quoted value), Zoom, SmallFactor, Protected, Reshape. A value is quoted or bare, a <c>//</c>
/// after it is a comment. Only the head and the INI are parsed here; the source books are opened by <see cref="ToratEmetInterleaveDocument"/>.
/// </summary>
public sealed class ToratEmetInterleaveFile
{
    /// <summary>The bytes read to recognise and parse the file (the 93 real files are 1.5-5 KB).</summary>
    public const int ReadBytes = 64 * 1024;

    public ToratEmetHead Head { get; }
    /// <summary>The file's text encoding (as its head was read).</summary>
    public Encoding Encoding { get; }
    public string? Title { get; }
    public string CommonPrefix { get; }
    public string CommonSuffix { get; }
    public string CommonMiddle { get; }
    public IReadOnlyList<ToratEmetInterleaveSource> Sources { get; }

    private ToratEmetInterleaveFile(ToratEmetHead head, Encoding encoding, string? title, string commonPrefix, string commonSuffix, string commonMiddle, IReadOnlyList<ToratEmetInterleaveSource> sources)
    {
        Head = head;
        Encoding = encoding;
        Title = title;
        CommonPrefix = commonPrefix;
        CommonSuffix = commonSuffix;
        CommonMiddle = commonMiddle;
        Sources = sources;
    }

    /// <summary>
    /// True for a .txt whose line 1 is a Torat Emet option line with MixedDisplay set (not 0) and whose body has a [General] section and a
    /// [File1] section with a FileName - the interleave files. Any other .txt (a book, plain text) is not one.
    /// </summary>
    public static bool IsInterleaveFile(string filePath) => TryRead(filePath) is not null;

    /// <summary>The parsed file, or null when it is not an interleave file.</summary>
    public static ToratEmetInterleaveFile? TryRead(string filePath)
    {
        if (!Path.GetExtension(filePath).Equals(".txt", StringComparison.OrdinalIgnoreCase)) return null;
        byte[] sample;
        using (FileStream file = WordDocumentFileStream.OpenShared(filePath))
        {
            sample = new byte[(int)Math.Min(ReadBytes, file.Length)];
            int total = 0;
            while (total < sample.Length)
            {
                int read = file.Read(sample, total, sample.Length - total);
                if (read <= 0) break;
                total += read;
            }
            if (total < sample.Length) Array.Resize(ref sample, total);
        }
        return TryParse(sample);
    }

    /// <summary>Parses the first bytes of a file (see <see cref="TryRead"/>).</summary>
    public static ToratEmetInterleaveFile? TryParse(byte[] sample)
    {
        int start = 0;
        while (start < sample.Length && sample[start] is (byte)' ' or (byte)'\t') start++;
        bool hasBom = sample.Length >= 3 && sample[0] == 0xEF && sample[1] == 0xBB && sample[2] == 0xBF;
        int bom = hasBom ? 3 : 0;
        if (sample.Length <= bom || sample[bom] != (byte)'&') return null;
        // cheap gate before any decoding: the key must be on line 1
        int lineEnd = Array.IndexOf(sample, (byte)'\n', bom);
        if (lineEnd < 0) lineEnd = sample.Length;
        if (IndexOfAscii(sample, bom, lineEnd, "MixedDisplay=") < 0 || IndexOfAscii(sample, 0, sample.Length, "[General]") < 0) return null;
        (int codePage, int bomLength, _) = MarkupTextEncoding.DetectPlainText(sample, sample.Length);
        if (codePage is MarkupTextEncoding.Utf16LittleEndian or MarkupTextEncoding.Utf16BigEndian) return null;
        Encoding encoding = MarkupTextEncoding.FromCodePage(codePage);
        ToratEmetHead? head = ToratEmetFormat.TryReadHead(sample, bomLength, encoding);
        if (head is null || !head.HasHead) return null;
        string? mixed = head.Get("MixedDisplay")?.Trim();
        if (string.IsNullOrEmpty(mixed) || mixed == "0") return null;

        string text = encoding.GetString(sample, bomLength, sample.Length - bomLength);
        string[] lines = text.Split('\n');
        string? title = null;
        string section = "";
        var general = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var files = new SortedDictionary<int, Dictionary<string, string>>();
        for (int i = 1; i < lines.Length; i++)
        {
            string line = lines[i].Trim();
            if (line.Length == 0 || line.StartsWith("//", StringComparison.Ordinal)) continue;
            if (title is null && line.StartsWith("$ ", StringComparison.Ordinal)) { title = line.Substring(2).Trim(); continue; }
            if (line[0] == '[')
            {
                int close = line.IndexOf(']');
                section = close > 0 ? line.Substring(1, close - 1).Trim() : "";
                continue;
            }
            int equals = line.IndexOf('=');
            if (equals <= 0) continue;
            string key = line.Substring(0, equals).Trim();
            string value = ReadValue(line.Substring(equals + 1));
            if (section.Equals("General", StringComparison.OrdinalIgnoreCase)) general[key] = value;
            else if (section.StartsWith("File", StringComparison.OrdinalIgnoreCase) && int.TryParse(section.Substring(4), out int number) && number > 0)
            {
                if (!files.TryGetValue(number, out Dictionary<string, string>? values)) files[number] = values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                values[key] = value;
            }
        }
        var sources = new List<ToratEmetInterleaveSource>();
        int declared = Number(general, "FilesNumber", int.MaxValue);
        foreach (KeyValuePair<int, Dictionary<string, string>> file in files)
        {
            if (file.Key > declared) break;      // FilesNumber says how many sections count
            if (!file.Value.TryGetValue("FileName", out string? name) || name.Trim().Length == 0) continue;
            file.Value.TryGetValue("Title", out string? sourceTitle);
            file.Value.TryGetValue("Prefix", out string? prefix);
            file.Value.TryGetValue("Suffix", out string? suffix);
            sources.Add(new ToratEmetInterleaveSource(file.Key, sourceTitle ?? "", name.Trim(), prefix ?? "", suffix ?? "",
                                                      Number(file.Value, "Zoom", 0), Number(file.Value, "SmallFactor", 0),
                                                      Number(file.Value, "Protected", 0) != 0, Number(file.Value, "Reshape", 0)));
        }
        if (sources.Count == 0 || sources[0].Number != 1) return null;
        general.TryGetValue("CommonPrefix", out string? commonPrefix);
        general.TryGetValue("CommonSuffix", out string? commonSuffix);
        general.TryGetValue("CommonMiddle", out string? commonMiddle);
        return new ToratEmetInterleaveFile(head, encoding, title, commonPrefix ?? "", commonSuffix ?? "", commonMiddle ?? "", sources);
    }

    /// <summary>A value: quoted or bare; a <c>//</c> after a bare value is a comment. A doubled apostrophe stays as written: the program turns it
    /// into a double quote in Prefix / Suffix / Title (<see cref="ToratEmetInterleaveFrame.Expand"/>).</summary>
    internal static string ReadValue(string raw)
    {
        string value = raw.Trim();
        if (value.Length > 0 && value[0] == '"')
        {
            int close = value.LastIndexOf('"');
            value = close > 0 ? value.Substring(1, close - 1) : value.Substring(1);
        }
        else
        {
            int comment = value.IndexOf("//", StringComparison.Ordinal);
            if (comment >= 0) value = value.Substring(0, comment);
            value = value.Trim();
        }
        return value;
    }

    private static int Number(Dictionary<string, string> values, string key, int fallback)
        => values.TryGetValue(key, out string? text) && int.TryParse(text.Trim(), out int number) ? number : fallback;

    private static int IndexOfAscii(byte[] bytes, int from, int end, string needle)
    {
        for (int at = from; at + needle.Length <= end; at++)
        {
            int i = 0;
            while (i < needle.Length && bytes[at + i] == needle[i]) i++;
            if (i == needle.Length) return at;
        }
        return -1;
    }
}
