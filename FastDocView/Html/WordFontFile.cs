using System.Collections.Concurrent;
using System.Diagnostics;
using System.Text;

namespace FastDocView.Html;

/// <summary>
/// Installed TrueType / OpenType font files (OpenType 1.9 "Font file": the table directory, a 'ttcf' collection header, the
/// name table), read only - nothing is written. Windows says whether a family is installed and which file has its face
/// (<see cref="WindowsFontFamilies"/>); only that file is opened, by whoever reads it. Office's cloud fonts
/// (%LocalAppData%/Microsoft/FontCache/4/CloudFonts, one folder per family, downloaded on demand) are not installed in Windows, but Word
/// draws with them: a family Windows does not have is looked for in the folder of its name, then by the names those files give themselves
/// (<see cref="ReadCloudNames"/>). Not on Windows every look-up is null.
/// A missing style falls back to the nearest installed one (bold italic: bold, italic, regular).
/// </summary>
internal static class WordFontFile
{
    private static readonly ConcurrentDictionary<string, Lazy<(string Path, int Face)?>> Found = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Where Office keeps the fonts it downloads on demand, e.g. the Office theme's Jpan "Yu Mincho"; null when there is no such folder.</summary>
    private static Lazy<string?> CloudFonts = new(() =>
    {
        string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        string folder = local.Length > 0 ? Path.Combine(local, "Microsoft", "FontCache", "4", "CloudFonts") : "";
        return folder.Length > 0 && Directory.Exists(folder) ? folder : null;
    });

    /// <summary>
    /// The cloud fonts by every name their own name tables give: a document made in Japanese names Yu Mincho "游明朝" (so does the Office theme), its folder is
    /// "Yu Mincho". Null until read.
    /// </summary>
    private static volatile Dictionary<string, (string Path, int Face)?[]>? _cloudNames;

    /// <summary>
    /// Reads the names of the cloud fonts: made beside the callers (<see cref="WindowsFontFamilies.Begin"/>), never inside a draw. A font looked up by such a name
    /// before they are read has none for the rest of the process, like one that is not installed: a document is not drawn with two line heights.
    /// LibreOffice does not know these folders (vcl/win/gdi/salfont.cxx WinSalGraphics::GetDevFontList: the system's collection and its own files).
    /// </summary>
    internal static void ReadCloudNames()
    {
        if (CloudFonts.Value is not { } cloud) return;
        var names = new Dictionary<string, (string Path, int Face)?[]>(StringComparer.OrdinalIgnoreCase);
        try
        {
            foreach (string folder in Directory.EnumerateDirectories(cloud))
                foreach (string path in Directory.EnumerateFiles(folder))
                    if (IsFontFile(path)) AddFaces(path, name => names.TryGetValue(name, out var faces) ? faces : names[name] = new (string, int)?[4]);
        }
        catch (Exception exception) when (IsUnreadable(exception)) { }
        _cloudNames = names;
    }

    /// <summary>For the tests: another folder of cloud fonts, its names not read yet.</summary>
    internal static void UseCloudFontsForTest(string? folder)
    {
        CloudFonts = new Lazy<string?>(() => folder);
        _cloudNames = null;
    }

    /// <summary>The font folders: system, per-user installed fonts, Office's cloud fonts (read only). For the tests: a look-up asks Windows.</summary>
    public static IEnumerable<string> Folders()
    {
        string system = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
        if (system.Length > 0) yield return system;
        string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (local.Length > 0) yield return Path.Combine(local, "Microsoft", "Windows", "Fonts");
        if (CloudFonts.Value is { } cloud)
            foreach (string family in Directory.EnumerateDirectories(cloud)) yield return family;
    }

    public static FileStream Open(string path)
    {
        Interlocked.Increment(ref _openedFiles);
        WordDrawTimes.AddFontFile();
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
    }

    /// <summary>For the tests: how many font files this process has opened.</summary>
    internal static long OpenedFiles => Interlocked.Read(ref _openedFiles);
    private static long _openedFiles;

    /// <summary>The file and face of an installed family's regular face; null when no font file has that name.</summary>
    public static (string Path, int Face)? Find(string family) => Find(family, false, false);

    /// <summary>The file and face of an installed family in a style (else the nearest installed style); null when no font file has that name.</summary>
    public static (string Path, int Face)? Find(string family, bool bold, bool italic)
    {
        int style = (bold ? 1 : 0) | (italic ? 2 : 0);
        Lazy<(string Path, int Face)?> found = Found.GetOrAdd(style + "|" + family, _ => new Lazy<(string, int)?>(() => Locate(family, style), LazyThreadSafetyMode.ExecutionAndPublication));
        if (found.IsValueCreated) return found.Value;
        long from = Stopwatch.GetTimestamp();
        try { return found.Value; }
        finally { WordDrawTimes.AddLookUp(family, from); }
    }

    private static (string Path, int Face)? Locate(string family, int style)
    {
        if (WindowsFontFamilies.Find(family, (style & 1) != 0, (style & 2) != 0) is { } installed) return installed;
        if (CloudFonts.Value is not { } cloud) return null;
        if (_cloudNames is { } names) return names.TryGetValue(family, out var known) ? Pick(known, style) : null;
        if (family.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) return null;
        string folder = Path.Combine(cloud, family.TrimEnd('.', ' '));
        if (folder.Length <= cloud.Length + 1 || !Directory.Exists(folder)) return null;
        var faces = new (string Path, int Face)?[4];
        foreach (string path in Directory.EnumerateFiles(folder))
            if (IsFontFile(path)) AddFaces(path, name => string.Equals(name, family, StringComparison.OrdinalIgnoreCase) ? faces : null);
        return Pick(faces, style);
    }

    private static bool IsFontFile(string path) => Path.GetExtension(path).ToLowerInvariant() is ".ttf" or ".otf" or ".ttc";

    /// <summary>The wanted style, else the nearest one (bold italic: bold, italic, regular); null when the family has no face.</summary>
    private static (string Path, int Face)? Pick((string Path, int Face)?[] faces, int style)
    {
        int[] order = style switch { 3 => [3, 1, 2, 0], 2 => [2, 0, 3, 1], 1 => [1, 0, 3, 2], _ => [0, 1, 2, 3] };
        foreach (int s in order) if (faces[s] is { } face) return face;
        return null;
    }

    /// <summary>Records each face of a file under its style, in the faces <paramref name="facesOf"/> gives for each of its names (null: not wanted).</summary>
    private static void AddFaces(string path, Func<string, (string Path, int Face)?[]?> facesOf)
    {
        try
        {
            using FileStream stream = Open(path);
            List<long> offsets = FaceOffsets(stream);
            for (int face = 0; face < offsets.Count; face++)
            {
                var tables = Tables(stream, offsets[face]);
                if (!tables.TryGetValue("name", out var table)) continue;
                int style = -1;
                foreach (string name in Names(Read(stream, table)))
                    if (facesOf(name) is { } faces) faces[style < 0 ? style = StyleOf(stream, tables) : style] ??= (path, face);
            }
        }
        catch (Exception exception) when (IsUnreadable(exception)) { }
    }

    /// <summary>head.macStyle bold (bit 0) | italic (bit 1); regular when there is no head table.</summary>
    private static int StyleOf(Stream stream, Dictionary<string, (long Offset, long Length)> tables)
        => tables.TryGetValue("head", out var head) && head.Length >= 46 ? U16(Read(stream, head), 44) & 3 : 0;

    public static bool IsUnreadable(Exception exception)
        => exception is IOException or UnauthorizedAccessException or EndOfStreamException or ArgumentException or IndexOutOfRangeException or InvalidDataException or NotSupportedException;

    /// <summary>The start of each face: one at 0, or a 'ttcf' collection's table directory offsets.</summary>
    public static List<long> FaceOffsets(Stream stream)
    {
        byte[] header = ReadAt(stream, 0, 12);
        if (U32(header, 0) != 0x74746366) return [0];
        uint count = U32(header, 8);
        byte[] offsets = ReadAt(stream, 12, (int)Math.Min(count, 64u) * 4);
        var faces = new List<long>();
        for (int i = 0; i + 3 < offsets.Length; i += 4) faces.Add(U32(offsets, i));
        return faces;
    }

    /// <summary>Tag -> (offset, length) of a face's tables.</summary>
    public static Dictionary<string, (long Offset, long Length)> Tables(Stream stream, long faceOffset)
    {
        int count = Math.Min(U16(ReadAt(stream, faceOffset + 4, 2), 0), 256);
        byte[] records = ReadAt(stream, faceOffset + 12, count * 16);
        var tables = new Dictionary<string, (long, long)>(StringComparer.Ordinal);
        for (int i = 0; i + 15 < records.Length; i += 16)
            tables[Encoding.ASCII.GetString(records, i, 4)] = (U32(records, i + 8), U32(records, i + 12));
        return tables;
    }

    public static byte[] Read(Stream stream, (long Offset, long Length) table)
    {
        if (table.Length is < 0 or > 64 * 1024 * 1024) throw new InvalidDataException("font table too large");
        return ReadAt(stream, table.Offset, (int)table.Length);
    }

    /// <summary>The family, typographic family and full names (IDs 1 / 16 / 4) in every language, Windows Unicode records.</summary>
    public static List<string> Names(byte[] name) => Names(name, null);

    /// <summary>The names of one kind: <paramref name="typographicFamily"/> true = ID 16 only, false = IDs 1 / 4; null = all three.</summary>
    public static List<string> Names(byte[] name, bool? typographicFamily)
    {
        var names = new List<string>();
        int count = U16(name, 2), strings = U16(name, 4);
        for (int i = 0; i < Math.Min(count, 1024) && 6 + i * 12 + 12 <= name.Length; i++)
        {
            int at = 6 + i * 12;
            int platform = U16(name, at), encoding = U16(name, at + 2), id = U16(name, at + 6), length = U16(name, at + 8), offset = U16(name, at + 10);
            if (id is not (1 or 4 or 16) || (typographicFamily == true && id != 16) || (typographicFamily == false && id == 16) || platform != 3 || encoding is not (0 or 1) || strings + offset + length > name.Length) continue;
            names.Add(Encoding.BigEndianUnicode.GetString(name, strings + offset, length));
        }
        return names;
    }

    private static byte[] ReadAt(Stream stream, long offset, int length)
    {
        stream.Position = offset;
        byte[] buffer = new byte[length];
        int read = 0;
        while (read < length)
        {
            int got = stream.Read(buffer, read, length - read);
            if (got <= 0) throw new EndOfStreamException();
            read += got;
        }
        return buffer;
    }

    public static int U16(byte[] b, int at) => at + 1 < b.Length ? b[at] << 8 | b[at + 1] : throw new EndOfStreamException();
    public static int S16(byte[] b, int at) => (short)U16(b, at);
    public static uint U32(byte[] b, int at) => at + 3 < b.Length ? (uint)(b[at] << 24 | b[at + 1] << 16 | b[at + 2] << 8 | b[at + 3]) : throw new EndOfStreamException();
}
